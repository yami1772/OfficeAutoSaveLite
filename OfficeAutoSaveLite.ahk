;@Ahk2Exe-Base C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe
;@Ahk2Exe-ExeName OfficeAutoSaveLite.exe
;@Ahk2Exe-SetMainIcon WordAutoSave.ico
; ==============================================================================
; Office 全能自动保存服务 (精简版) - AHK v2.0+
; 支持 Word、Excel、PPT 独立开关 | 纯后台 COM 静默保存 | 绝不抢占焦点
; 兼容本地与 OneDrive/SharePoint 云端文档，自动生成带时间戳的历史归档副本
; ==============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Force
Persistent(true)

; --- 全局参数与默认配置 ---
global AppName           := "Office 自动保存 (精简版)"
global AppVersion       := "v2.1"
global ConfigFile       := A_ScriptDir "\OfficeAutoSaveLite.ini"
global IconFile         := A_ScriptDir "\WordAutoSave.ico"

global SaveIntervalMin  := 3                              ; 定时保存间隔 (分钟)
global TimerEnabled     := true                           ; 是否开启定时同步
global EnableBackupCopy := true                           ; 是否保存带时间戳的副本
global EnableSubfolder  := true                           ; 是否按文档名建子目录归档
global EnableAutoCleanup := true                          ; 是否开启近密远疏自动精简 (进回收站)
global KeepDays         := 30                             ; 历史副本最大保留天数
global BackupDir        := A_MyDocuments "\OfficeBackups" ; 副本备份目录
global StartMinimized   := false                          ; 启动时是否最小化到托盘

; --- 独立组件开关 ---
global EnableWord       := true                           ; 是否自动保存 Word (.docx/.doc)
global EnableExcel      := true                           ; 是否自动保存 Excel (.xlsx/.xls)
global EnablePPT        := true                           ; 是否自动保存 PPT (.pptx/.ppt)

global LastSaveTime     := "尚未执行"
global LastSaveResult   := "等待首次执行..."
global SecondsRemaining := 0

; --- 初始化 ---
LoadConfig()
InitTrayMenu()
InitGui()
StartTimer()

; 启动时如无特别配置则显示主面板 (自动记忆窗口尺寸)
if (!StartMinimized) {
    savedW := 540
    savedH := 395
    try {
        savedW := Max(520, Integer(IniRead(ConfigFile, "Settings", "GuiW", "540")))
        savedH := Max(380, Integer(IniRead(ConfigFile, "Settings", "GuiH", "395")))
    } catch {
        savedW := 540
        savedH := 395
    }
    MyGui.Show("w" savedW " h" savedH)
}

; 全局快捷键: Ctrl + Alt + S 立即手动触发保存与副本归档
^!s::
{
    TriggerSaveNow()
}

; ==============================================================================
; 核心保存逻辑 (COM 静默后台执行 + 本地/OneDrive 云端文档历史副本备份)
; ==============================================================================
AutoSaveRoutine()
{
    global TimerEnabled, SecondsRemaining, SaveIntervalMin
    if (!TimerEnabled)
        return

    SecondsRemaining := SaveIntervalMin * 60
    ExecuteSaveCore(false)
}

ExecuteSaveCore(isManual := false)
{
    global LastSaveTime, LastSaveResult
    global EnableBackupCopy, EnableSubfolder, EnableAutoCleanup, KeepDays, BackupDir
    global EnableWord, EnableExcel, EnablePPT
    static lastBackupMap := Map()

    currentTime := FormatTime(, "yyyy-MM-dd HH:mm:ss")
    timestamp   := FormatTime(, "yyyyMMdd_HHmmss")

    if (!EnableWord && !EnableExcel && !EnablePPT) {
        LastSaveTime := currentTime
        LastSaveResult := "⚪ 未开启任何 Office 组件备份 (请在下方勾选)"
        UpdateGuiDisplay()
        return
    }

    savedCount    := 0
    cleanCount    := 0
    backupCount   := 0
    failedCount   := 0
    lastCopiedDoc := ""
    appTypeStats  := Map("Word", 0, "Excel", 0, "PPT", 0)

    ; 1. 穿透获取所有启用的 Office 目标文档
    items := []
    if (EnableWord) {
        for d in GetOfficeWordDocs()
            items.Push({ doc: d, type: "Word" })
    }
    if (EnableExcel) {
        for d in GetOfficeExcelDocs()
            items.Push({ doc: d, type: "Excel" })
    }
    if (EnablePPT) {
        for d in GetOfficePptDocs()
            items.Push({ doc: d, type: "PPT" })
    }

    if (items.Length == 0) {
        LastSaveTime := currentTime
        enabledDesc := []
        if (EnableWord)  enabledDesc.Push("Word")
        if (EnableExcel) enabledDesc.Push("Excel")
        if (EnablePPT)   enabledDesc.Push("PPT")
        
        typeStr := ""
        for idx, t in enabledDesc
            typeStr .= (idx > 1 ? "/" : "") t
        
        LastSaveResult := "⚪ 未检测到打开的 " typeStr " 文档"
        UpdateGuiDisplay()
        return
    }

    ; 2. 确保备份目录存在
    if (EnableBackupCopy && BackupDir != "") {
        try {
            if (!DirExist(BackupDir))
                DirCreate(BackupDir)
        }
    }

    ; 3. 逐个文档处理
    for item in items {
        docObj  := item.doc
        docType := item.type
        docName := "未知文档"
        docPath := ""
        try docName := docObj.Name
        try docPath := docObj.FullName

        ; 跳过未命名新文档 (无物理保存路径，防止弹出“另存为”对话框打扰用户)
        isUntitled := false
        try {
            if (docObj.Path == "")
                isUntitled := true
        }
        if (isUntitled)
            continue

        ; 跳过只读文档
        isReadOnly := false
        try isReadOnly := docObj.ReadOnly
        if (isReadOnly)
            continue

        ; 检查是否已被修改
        isSaved := true
        try {
            if (docType == "PPT") {
                ; PowerPoint 中 pres.Saved 为 msoTriState: -1(msoTrue/未修改), 0(msoFalse/有修改)
                isSaved := (docObj.Saved != 0)
            } else {
                ; Word 和 Excel 中 doc.Saved / wb.Saved 为布尔值
                isSaved := docObj.Saved
            }
        }

        needSave := (!isSaved || isManual)

        try {
            ; 原生 COM 静默后台存盘 (零窗口切换，零焦点抢占)
            if (needSave) {
                docObj.Save()
                savedCount++
                appTypeStats[docType]++
            } else {
                cleanCount++
            }

            ; 4. 若开启副本备份，智能解析真实物理路径并生成时间戳副本
            if (EnableBackupCopy && BackupDir != "") {
                localPath := ResolveLocalDocPath(docPath, docName)

                if (localPath != "" && FileExist(localPath)) {
                    fSize := FileGetSize(localPath)
                    fTime := FileGetTime(localPath, "M")
                    cacheKey := localPath
                    fSig := fSize "_" fTime

                    ; 手动触发、首次归档或文件内容发生变动时生成新时间戳副本
                    if (isManual || !lastBackupMap.Has(cacheKey) || lastBackupMap[cacheKey] != fSig) {
                        SplitPath(localPath, &oFileName, &oDir, &oExt, &oNameNoExt)
                        destDir := BackupDir
                        if (EnableSubfolder) {
                            safeSub := SanitizeFolderName(oNameNoExt)
                            destDir := BackupDir "\" safeSub
                            if (!DirExist(destDir))
                                DirCreate(destDir)
                        }
                        targetFile := destDir "\" oNameNoExt "_" timestamp "." oExt
                        FileCopy(localPath, targetFile, 1)
                        lastBackupMap[cacheKey] := fSig
                        backupCount++
                        lastCopiedDoc := oNameNoExt "_" timestamp "." oExt

                        ; 触发该文档的近密远疏自动精简 (超期/冗余副本安全移入回收站)
                        if (EnableAutoCleanup) {
                            PruneDocBackups(destDir, oNameNoExt, oExt, KeepDays)
                        }
                    }
                }
            }
        } catch as err {
            failedCount++
        }
    }

    ; 5. 更新状态与时间
    LastSaveTime := currentTime

    if (backupCount > 0) {
        LastSaveResult := "🟢 成功保存并生成副本: " lastCopiedDoc (backupCount > 1 ? " 等共 " backupCount " 份" : "")
    } else if (savedCount > 0) {
        detail := []
        if (appTypeStats["Word"] > 0)  detail.Push("Word:" appTypeStats["Word"])
        if (appTypeStats["Excel"] > 0) detail.Push("Excel:" appTypeStats["Excel"])
        if (appTypeStats["PPT"] > 0)   detail.Push("PPT:" appTypeStats["PPT"])
        
        detailStr := ""
        for idx, s in detail
            detailStr .= (idx > 1 ? ", " : " (") s
        if (detailStr != "") detailStr .= ")"

        LastSaveResult := "🟢 成功存盘 " savedCount " 个文档" detailStr
    } else if (cleanCount > 0) {
        LastSaveResult := "🟢 全部文档已是最新，无修改 (共检查 " cleanCount " 个)"
    } else if (failedCount > 0) {
        LastSaveResult := "🔴 保存遇阻 (部分文档繁忙或被锁定)"
    } else {
        LastSaveResult := "⚪ 检查完成，无待保存文档"
    }

    UpdateGuiDisplay()
}

; 立即手动触发保存
TriggerSaveNow()
{
    global SecondsRemaining, SaveIntervalMin
    SecondsRemaining := SaveIntervalMin * 60
    ExecuteSaveCore(true)
}

; ==============================================================================
; 智能路径解析器: 将本地路径或 OneDrive / SharePoint 网址转换为本地真实文件路径
; ==============================================================================
ResolveLocalDocPath(docFullName, docName)
{
    if (docFullName == "")
        return ""

    ; 1. 本地绝对路径 (如 C:\xxx, D:\xxx) 且文件存在直接返回
    if (!InStr(docFullName, "://") && FileExist(docFullName))
        return docFullName

    ; 2. URL 统一解码
    url := UriDecode(docFullName)
    url := StrReplace(url, "/", "\")

    ; 3. 从注册表提取所有 OneDrive 本地同步根目录
    oneDriveRoots := []
    try {
        loop reg "HKCU\Software\Microsoft\OneDrive\Accounts", "K" {
            acctKey := A_LoopRegName
            userFolder := RegRead("HKCU\Software\Microsoft\OneDrive\Accounts\" acctKey, "UserFolder", "")
            if (userFolder != "" && DirExist(userFolder))
                oneDriveRoots.Push(userFolder)
        }
    }
    for defaultPath in [A_MyDocuments "\OneDrive", "C:\Users\" A_UserName "\OneDrive", "D:\OneDrive"] {
        if (DirExist(defaultPath))
            oneDriveRoots.Push(defaultPath)
    }

    ; 4. 尝试匹配 OneDrive / SharePoint 的相对路径
    pos := InStr(url, "\Documents\")
    if (pos > 0) {
        relPath := SubStr(url, pos + 11) ; 截取 \Documents\ 之后的内容
        for root in oneDriveRoots {
            testPath := root "\" relPath
            if FileExist(testPath)
                return testPath
        }
    }

    ; 5. 兜底搜索: 在所有 OneDrive 本地目录下搜索该文件名
    if (docName != "") {
        for root in oneDriveRoots {
            loop files root "\" docName, "R" {
                return A_LoopFilePath
            }
        }
    }

    ; 6. 再次尝试原路径
    if FileExist(docFullName)
        return docFullName

    return ""
}

; UTF-8 百分号 URL 编码解码器 (彻底支持中文路径如 %E6%96%87%E6%A1%A3 -> 文档)
UriDecode(str)
{
    pos := 1
    while RegExMatch(str, "i)(%[0-9a-f]{2})+", &m, pos) {
        bytes := StrSplit(SubStr(m[0], 2), "%")
        buf := Buffer(bytes.Length, 0)
        for i, b in bytes
            NumPut("UChar", "0x" b, buf, i - 1)
        decoded := StrGet(buf, "UTF-8")
        str := SubStr(str, 1, m.Pos - 1) . decoded . SubStr(str, m.Pos + m.Len)
        pos := m.Pos + StrLen(decoded)
    }
    return str
}

; ==============================================================================
; 获取所有活动 Word 文档 (双轨探测: ROT + _WwG 原生对象模型 + WPS)
; ==============================================================================
GetOfficeWordDocs()
{
    docs := []
    processedPaths := Map()

    ; 轨 1: 尝试从 Windows ROT 获取活动 Word
    try {
        rotApp := ComObjActive("Word.Application")
        if (IsObject(rotApp)) {
            try rotApp.DisplayAlerts := 0
            for d in rotApp.Documents {
                p := ""
                try p := d.FullName
                if (p != "" && !processedPaths.Has(p)) {
                    docs.Push(d)
                    processedPaths[p] := true
                }
            }
        }
    }

    ; 轨 2: 深入 Word 窗口 (ahk_class OpusApp) 的底层 _WwG 控件捕获
    static IID_IDispatch := "{00020400-0000-0000-C000-000000000046}"
    static OBJID_NATIVEOM := 0xFFFFFFF0 ; -16

    try {
        wordHwnds := WinGetList("ahk_class OpusApp")
        for topHwnd in wordHwnds {
            try {
                ctrls := WinGetControlsHwnd(topHwnd)
                for cHwnd in ctrls {
                    try {
                        if (WinGetClass(cHwnd) == "_WwG") {
                            IID := Buffer(16, 0)
                            DllCall("ole32\CLSIDFromString", "WStr", IID_IDispatch, "Ptr", IID)
                            ptr := 0
                            hr := DllCall("oleacc\AccessibleObjectFromWindow", "Ptr", cHwnd, "UInt", OBJID_NATIVEOM, "Ptr", IID, "Ptr*", &ptr, "HRESULT")
                            if (hr == 0 && ptr != 0) {
                                disp := ComValue(9, ptr)
                                try {
                                    wDoc := disp.Document
                                    if (IsObject(wDoc)) {
                                        p := ""
                                        try p := wDoc.FullName
                                        if (p != "" && !processedPaths.Has(p)) {
                                            docs.Push(wDoc)
                                            processedPaths[p] := true
                                        }
                                    }
                                }
                                try {
                                    wApp := disp.Application
                                    if (IsObject(wApp)) {
                                        try wApp.DisplayAlerts := 0
                                        for d in wApp.Documents {
                                            p := ""
                                            try p := d.FullName
                                            if (p != "" && !processedPaths.Has(p)) {
                                                docs.Push(d)
                                                processedPaths[p] := true
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }
    }

    ; 轨 3: 兼容 WPS 文字 (Kwps.Application / Wps.Application)
    try {
        wpsApp := ComObjActive("Kwps.Application")
        if (IsObject(wpsApp)) {
            for d in wpsApp.Documents {
                p := ""
                try p := d.FullName
                if (p != "" && !processedPaths.Has(p)) {
                    docs.Push(d)
                    processedPaths[p] := true
                }
            }
        }
    } catch {
        try {
            wpsApp := ComObjActive("Wps.Application")
            if (IsObject(wpsApp)) {
                for d in wpsApp.Documents {
                    p := ""
                    try p := d.FullName
                    if (p != "" && !processedPaths.Has(p)) {
                        docs.Push(d)
                        processedPaths[p] := true
                    }
                }
            }
        }
    }

    return docs
}

; ==============================================================================
; 获取所有活动 Excel 工作簿 (双轨探测: ROT + EXCEL7 原生对象模型 + WPS表格)
; ==============================================================================
GetOfficeExcelDocs()
{
    docs := []
    processedPaths := Map()

    ; 轨 1: 尝试从 Windows ROT 获取活动 Excel
    try {
        rotApp := ComObjActive("Excel.Application")
        if (IsObject(rotApp)) {
            try rotApp.DisplayAlerts := false
            for wb in rotApp.Workbooks {
                p := ""
                try p := wb.FullName
                if (p != "" && !processedPaths.Has(p)) {
                    docs.Push(wb)
                    processedPaths[p] := true
                }
            }
        }
    }

    ; 轨 2: 深入 Excel 窗口 (ahk_class XLMAIN) 的底层 EXCEL7 控件捕获
    static IID_IDispatch := "{00020400-0000-0000-C000-000000000046}"
    static OBJID_NATIVEOM := 0xFFFFFFF0

    try {
        xlHwnds := WinGetList("ahk_class XLMAIN")
        for topHwnd in xlHwnds {
            try {
                ctrls := WinGetControlsHwnd(topHwnd)
                for cHwnd in ctrls {
                    try {
                        if (WinGetClass(cHwnd) == "EXCEL7") {
                            IID := Buffer(16, 0)
                            DllCall("ole32\CLSIDFromString", "WStr", IID_IDispatch, "Ptr", IID)
                            ptr := 0
                            hr := DllCall("oleacc\AccessibleObjectFromWindow", "Ptr", cHwnd, "UInt", OBJID_NATIVEOM, "Ptr", IID, "Ptr*", &ptr, "HRESULT")
                            if (hr == 0 && ptr != 0) {
                                disp := ComValue(9, ptr)
                                try {
                                    xlApp := disp.Application
                                    if (IsObject(xlApp)) {
                                        try xlApp.DisplayAlerts := false
                                        for wb in xlApp.Workbooks {
                                            p := ""
                                            try p := wb.FullName
                                            if (p != "" && !processedPaths.Has(p)) {
                                                docs.Push(wb)
                                                processedPaths[p] := true
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }
    }

    ; 轨 3: 兼容 WPS 表格 (Ket.Application / Et.Application)
    try {
        etApp := ComObjActive("Ket.Application")
        if (IsObject(etApp)) {
            for wb in etApp.Workbooks {
                p := ""
                try p := wb.FullName
                if (p != "" && !processedPaths.Has(p)) {
                    docs.Push(wb)
                    processedPaths[p] := true
                }
            }
        }
    } catch {
        try {
            etApp := ComObjActive("Et.Application")
            if (IsObject(etApp)) {
                for wb in etApp.Workbooks {
                    p := ""
                    try p := wb.FullName
                    if (p != "" && !processedPaths.Has(p)) {
                        docs.Push(wb)
                        processedPaths[p] := true
                    }
                }
            }
        }
    }

    return docs
}

; ==============================================================================
; 获取所有活动 PowerPoint 演示文稿 (双轨探测: ROT + WPS演示)
; ==============================================================================
GetOfficePptDocs()
{
    docs := []
    processedPaths := Map()

    ; 轨 1: 尝试从 Windows ROT 获取活动 PowerPoint
    try {
        pptApp := ComObjActive("PowerPoint.Application")
        if (IsObject(pptApp)) {
            try pptApp.DisplayAlerts := 1 ; ppAlertsNone
            for pres in pptApp.Presentations {
                p := ""
                try p := pres.FullName
                if (p != "" && !processedPaths.Has(p)) {
                    docs.Push(pres)
                    processedPaths[p] := true
                }
            }
        }
    }

    ; 轨 2: 兼容 WPS 演示 (Kwpp.Application / Wpp.Application)
    try {
        wppApp := ComObjActive("Kwpp.Application")
        if (IsObject(wppApp)) {
            for pres in wppApp.Presentations {
                p := ""
                try p := pres.FullName
                if (p != "" && !processedPaths.Has(p)) {
                    docs.Push(pres)
                    processedPaths[p] := true
                }
            }
        }
    } catch {
        try {
            wppApp := ComObjActive("Wpp.Application")
            if (IsObject(wppApp)) {
                for pres in wppApp.Presentations {
                    p := ""
                    try p := pres.FullName
                    if (p != "" && !processedPaths.Has(p)) {
                        docs.Push(pres)
                        processedPaths[p] := true
                    }
                }
            }
        }
    }

    return docs
}

; ==============================================================================
; 定时器控制
; ==============================================================================
StartTimer()
{
    global TimerEnabled, SecondsRemaining, SaveIntervalMin
    TimerEnabled := true
    SecondsRemaining := SaveIntervalMin * 60
    SetTimer(TickCountdown, 1000)
    UpdateGuiDisplay()
    SaveConfig()
}

StopTimer()
{
    global TimerEnabled
    TimerEnabled := false
    SetTimer(TickCountdown, 0)
    UpdateGuiDisplay()
    SaveConfig()
}

ToggleTimer()
{
    global TimerEnabled
    if (TimerEnabled)
        StopTimer()
    else
        StartTimer()
}

TickCountdown()
{
    global TimerEnabled, SecondsRemaining
    if (!TimerEnabled)
        return

    SecondsRemaining--
    if (SecondsRemaining <= 0) {
        AutoSaveRoutine()
    } else {
        UpdateTrayTip()
    }
}

; ==============================================================================
; 精简 GUI 控制面板 (自适应多分辨率，多组件独立勾选)
; ==============================================================================
InitGui()
{
    global MyGui, IconFile
    global txtStatusDot, txtSyncStatus, txtLastResult, txtLastTime
    global chkWord, chkExcel, chkPPT
    global chkBackup, chkSubfolder, chkCleanup, edtKeepDays, edtBackupDir, edtInterval, btnToggle, btnSaveNow
    global sep1, sep2, sep3, btnBrowse, btnOpenDir, btnMin, lblRes, lblTime

    MyGui := Gui("+Resize +MinSize520x380", AppName " " AppVersion)
    MyGui.BackColor := "FFFFFF"
    MyGui.SetFont("s9", "Microsoft YaHei UI")

    if FileExist(IconFile) {
        try TraySetIcon(IconFile)
    }

    ; 1. 顶部状态指示栏 (纯色几何圆点 ● 绝不出现灰圈)
    txtStatusDot := MyGui.Add("Text", "xm ym w24 Center", "●")
    txtStatusDot.SetFont("s18 Bold c00C853")

    txtSyncStatus := MyGui.Add("Text", "x+6 yp+3 w275", "定时自动同步: [运行中]")
    txtSyncStatus.SetFont("s10 Bold c008800", "Microsoft YaHei UI")

    btnToggle := MyGui.Add("Button", "x+10 yp-4 w80 h28", "暂停同步")
    btnToggle.SetFont("s9 norm", "Microsoft YaHei UI")
    btnToggle.OnEvent("Click", (*) => ToggleTimer())

    btnSaveNow := MyGui.Add("Button", "x+8 yp w80 h28", "立即保存")
    btnSaveNow.SetFont("s9 norm", "Microsoft YaHei UI")
    btnSaveNow.OnEvent("Click", (*) => TriggerSaveNow())

    ; 分割线 1
    sep1 := MyGui.Add("Text", "xm y+12 w495 0x10")

    ; 2. 备份组件独立开关
    lblScope := MyGui.Add("Text", "xm y+10 w75", "备份组件:")
    lblScope.SetFont("s9 Bold")

    chkWord := MyGui.Add("Checkbox", "x+5 yp", "Word 文档 (.docx)")
    chkWord.SetFont("s9 norm")
    chkWord.Value := EnableWord ? 1 : 0
    chkWord.OnEvent("Click", OnComponentToggled)

    chkExcel := MyGui.Add("Checkbox", "x+15 yp", "Excel 表格 (.xlsx)")
    chkExcel.SetFont("s9 norm")
    chkExcel.Value := EnableExcel ? 1 : 0
    chkExcel.OnEvent("Click", OnComponentToggled)

    chkPPT := MyGui.Add("Checkbox", "x+15 yp", "PPT 演示 (.pptx)")
    chkPPT.SetFont("s9 norm")
    chkPPT.Value := EnablePPT ? 1 : 0
    chkPPT.OnEvent("Click", OnComponentToggled)

    ; 分割线 2
    sep2 := MyGui.Add("Text", "xm y+12 w495 0x10")

    ; 3. 最近保存状态与时间
    lblRes := MyGui.Add("Text", "xm y+10 w75", "最近状态:")
    lblRes.SetFont("s9 Bold")
    txtLastResult := MyGui.Add("Text", "x+5 yp w415 c222222", LastSaveResult)
    txtLastResult.SetFont("s9 norm")

    lblTime := MyGui.Add("Text", "xm y+8 w75", "保存时间:")
    lblTime.SetFont("s9 Bold")
    txtLastTime := MyGui.Add("Text", "x+5 yp w415 c222222", LastSaveTime)
    txtLastTime.SetFont("s9 norm")

    ; 分割线 3
    sep3 := MyGui.Add("Text", "xm y+10 w495 0x10")

    ; 4. 副本备份设置 (自定义路径 + 时间戳后缀)
    chkBackup := MyGui.Add("Checkbox", "xm y+10", "保存历史副本到自定义路径 (自动加时间戳后缀)")
    chkBackup.SetFont("s9 norm")
    chkBackup.Value := EnableBackupCopy ? 1 : 0
    chkBackup.OnEvent("Click", OnBackupCheckboxChanged)

    edtBackupDir := MyGui.Add("Edit", "xm y+6 w405 ReadOnly", BackupDir)
    btnBrowse := MyGui.Add("Button", "x+8 yp-1 w82 h26", "选择目录...")
    btnBrowse.SetFont("s9 norm")
    btnBrowse.OnEvent("Click", OnBrowseBackupDir)

    ; 4.1 目录归类与自动精简策略 (方案1 + 方案3)
    chkSubfolder := MyGui.Add("Checkbox", "xm y+10", "按文档分文件夹")
    chkSubfolder.SetFont("s9 norm")
    chkSubfolder.Value := EnableSubfolder ? 1 : 0
    chkSubfolder.OnEvent("Click", OnSubfolderChanged)

    chkCleanup := MyGui.Add("Checkbox", "x+15 yp", "近密远疏精简 (超")
    chkCleanup.SetFont("s9 norm")
    chkCleanup.Value := EnableAutoCleanup ? 1 : 0
    chkCleanup.OnEvent("Click", OnCleanupChanged)

    edtKeepDays := MyGui.Add("Edit", "x+2 yp-3 w38 Number Center", KeepDays)
    edtKeepDays.OnEvent("LoseFocus", OnKeepDaysChanged)
    lblDaysUnit := MyGui.Add("Text", "x+4 yp+3", "天进回收站)")
    lblDaysUnit.SetFont("s9 norm")

    ; 5. 保存间隔与底部控制
    lblInterval := MyGui.Add("Text", "xm y+12", "保存间隔:")
    lblInterval.SetFont("s9 norm")
    edtInterval := MyGui.Add("Edit", "x+6 yp-3 w45 Number Center", SaveIntervalMin)
    lblMinUnit := MyGui.Add("Text", "x+5 yp+3", "分钟")
    lblMinUnit.SetFont("s9 norm")
    edtInterval.OnEvent("LoseFocus", OnIntervalChanged)

    btnOpenDir := MyGui.Add("Button", "x+75 yp-3 w90 h26", "打开备份夹")
    btnOpenDir.SetFont("s9 norm")
    btnOpenDir.OnEvent("Click", (*) => OpenBackupFolder())

    btnMin := MyGui.Add("Button", "x+8 yp w70 h26", "后台隐藏")
    btnMin.SetFont("s9 norm")
    btnMin.OnEvent("Click", (*) => MyGui.Hide())

    ; 绑定窗口缩放与自适应布局事件
    MyGui.OnEvent("Size", GuiSize)
    MyGui.OnEvent("Close", OnGuiClose)

    UpdateGuiDisplay()
}

; 窗口缩放自适应布局 (跨多显示器、多DPI缩放时保证右侧按钮永远不被裁切)
GuiSize(GuiObj, MinMax, Width, Height)
{
    global btnSaveNow, btnToggle, txtSyncStatus, sep1, sep2, sep3
    global txtLastResult, txtLastTime, edtBackupDir, btnBrowse, btnMin, btnOpenDir

    if (MinMax == -1) {
        GuiObj.Hide()
        return
    }

    if (!IsSet(btnSaveNow) || !btnSaveNow)
        return

    marginRight := 15

    ; 顶部按钮靠右排列
    btnSaveNow.Move(Width - marginRight - 80)
    btnToggle.Move(Width - marginRight - 80 - 8 - 80)

    ; 同步状态文本自适应宽度
    rightBound := Width - marginRight - 80 - 8 - 80
    txtSyncStatus.GetPos(&tx)
    txtSyncStatus.Move(, , Max(120, rightBound - tx - 10))

    ; 分割线自适应宽度
    if (IsSet(sep1) && sep1)
        sep1.Move(, , Max(300, Width - 30))
    if (IsSet(sep2) && sep2)
        sep2.Move(, , Max(300, Width - 30))
    if (IsSet(sep3) && sep3)
        sep3.Move(, , Max(300, Width - 30))

    ; 状态与时间文本自适应宽度
    txtLastResult.GetPos(&rx)
    txtLastResult.Move(, , Max(150, Width - rx - marginRight))

    txtLastTime.GetPos(&lx)
    txtLastTime.Move(, , Max(150, Width - lx - marginRight))

    ; 路径编辑框与浏览按钮
    btnBrowse.Move(Width - marginRight - 85)
    edtBackupDir.GetPos(&ex)
    edtBackupDir.Move(, , Max(150, Width - marginRight - 85 - ex - 10))

    ; 底部按钮靠右
    btnMin.Move(Width - marginRight - 70)
    btnOpenDir.Move(Width - marginRight - 70 - 10 - 95)
}

OnGuiClose(GuiObj)
{
    global MyGui, ConfigFile
    try {
        MyGui.GetPos(, , &w, &h)
        IniWrite(w, ConfigFile, "Settings", "GuiW")
        IniWrite(h, ConfigFile, "Settings", "GuiH")
    }
    GuiObj.Hide()
    return true
}

UpdateGuiDisplay()
{
    global MyGui, txtStatusDot, txtSyncStatus, txtLastResult, txtLastTime, btnToggle
    global TimerEnabled, LastSaveResult, LastSaveTime, SecondsRemaining

    if (!IsSet(txtSyncStatus) || !txtSyncStatus)
        return

    if (TimerEnabled) {
        txtStatusDot.SetFont("s18 Bold c00C853") ; 亮纯绿
        txtStatusDot.Text := "●"
        mins := Floor(SecondsRemaining / 60)
        secs := Mod(SecondsRemaining, 60)
        txtSyncStatus.SetFont("s10 Bold c008800")
        txtSyncStatus.Text := "定时自动同步: [运行中] (" Format("{:02d}:{:02d}", mins, secs) ")"
        btnToggle.Text := "暂停同步"
    } else {
        txtStatusDot.SetFont("s18 Bold cD50000") ; 亮纯红
        txtStatusDot.Text := "●"
        txtSyncStatus.SetFont("s10 Bold cD50000")
        txtSyncStatus.Text := "定时自动同步: [已暂停]"
        btnToggle.Text := "开启同步"
    }

    txtLastResult.Text := LastSaveResult
    txtLastTime.Text   := LastSaveTime
    UpdateTrayTip()
}

UpdateTrayTip()
{
    global TimerEnabled, LastSaveResult, AppName, SecondsRemaining
    statusTag := TimerEnabled ? "[运行中]" : "[已暂停]"
    mins := Floor(SecondsRemaining / 60)
    secs := Mod(SecondsRemaining, 60)
    timeStr := Format("{:02d}:{:02d}", mins, secs)
    try {
        A_IconTip := AppName "`n" statusTag " (倒计时 " timeStr ")`n" SubStr(LastSaveResult, 1, 30)
    }
}

OnComponentToggled(*)
{
    global chkWord, chkExcel, chkPPT
    global EnableWord, EnableExcel, EnablePPT
    EnableWord  := (chkWord.Value == 1)
    EnableExcel := (chkExcel.Value == 1)
    EnablePPT   := (chkPPT.Value == 1)
    SaveConfig()
}

OnBackupCheckboxChanged(*)
{
    global chkBackup, EnableBackupCopy
    EnableBackupCopy := (chkBackup.Value == 1)
    SaveConfig()
}

OnSubfolderChanged(*)
{
    global chkSubfolder, EnableSubfolder
    EnableSubfolder := (chkSubfolder.Value == 1)
    SaveConfig()
}

OnCleanupChanged(*)
{
    global chkCleanup, EnableAutoCleanup
    EnableAutoCleanup := (chkCleanup.Value == 1)
    SaveConfig()
}

OnKeepDaysChanged(*)
{
    global edtKeepDays, KeepDays
    try {
        val := Integer(edtKeepDays.Value)
        if (val < 1)
            val := 1
        KeepDays := val
        edtKeepDays.Value := KeepDays
        SaveConfig()
    }
}

; ------------------------------------------------------------------------------
; 目录名安全清洗 & 近密远疏历史副本精简 (GFS 策略，超期安全移入回收站)
; ------------------------------------------------------------------------------
SanitizeFolderName(name)
{
    cleaned := Trim(name, " .")
    cleaned := RegExReplace(cleaned, '[\\/:*?"<>|]', "_")
    return (cleaned != "") ? cleaned : "Document"
}

; 保留策略:
;   - 永远保底保留最新 1 份
;   - 24 小时内: 全部保留
;   - 1 ~ 7 天: 每天保留当天最新 1 份
;   - 7 ~ maxDays 天: 每周保留当周最新 1 份
;   - 超过 maxDays 天: 安全移入回收站
PruneDocBackups(docDir, nameNoExt, ext, maxDays := 30)
{
    if (!DirExist(docDir) || nameNoExt == "" || ext == "")
        return 0

    now := A_Now
    items := []
    prefix := nameNoExt "_"
    escapedPrefix := "\Q" prefix "\E"
    escapedExt := "\Q" ext "\E"
    pattern := "^" escapedPrefix "(\d{8})_(\d{6})\." escapedExt "$"

    Loop Files, docDir "\" nameNoExt "_*." ext {
        if (RegExMatch(A_LoopFileName, pattern, &m)) {
            ts := m[1] m[2]
            items.Push({ path: A_LoopFileFullPath, ts: ts, dateStr: m[1] })
        }
    }

    if (items.Length <= 1)
        return 0

    ; 按时间戳从新到旧排序 (使用简单的冒泡/插入排序，AHK v2 数组无内置 Sort)
    n := items.Length
    Loop n - 1 {
        i := A_Index
        j := i + 1
        while (j <= n) {
            if (items[j].ts > items[i].ts) {
                tmp := items[i]
                items[i] := items[j]
                items[j] := tmp
            }
            j++
        }
    }

    keptDays  := Map()
    keptWeeks := Map()
    recycledCount := 0

    for idx, it in items {
        yw := FormatTime(it.ts, "YWeek")

        ; 永远保留最新第 1 份，并记录其所属日/周桶避免同日/同周重复保留
        if (idx == 1) {
            keptDays[it.dateStr] := true
            keptWeeks[yw] := true
            continue
        }

        ageHours := DateDiff(now, it.ts, "Hours")
        ageDays  := ageHours / 24.0
        keep := false

        if (ageHours < 24) {
            keep := true
        } else if (ageDays <= 7) {
            if (!keptDays.Has(it.dateStr)) {
                keptDays[it.dateStr] := true
                keep := true
            }
        } else if (ageDays <= maxDays) {
            if (!keptWeeks.Has(yw)) {
                keptWeeks[yw] := true
                keep := true
            }
        }

        if (!keep) {
            try {
                FileRecycle(it.path)
                recycledCount++
            }
        }
    }
    return recycledCount
}

OnBrowseBackupDir(*)
{
    global edtBackupDir, BackupDir
    selected := FileSelect("D", BackupDir, "请选择 Office 历史副本备份目录")
    if (selected != "") {
        BackupDir := selected
        edtBackupDir.Value := BackupDir
        SaveConfig()
    }
}

OnIntervalChanged(*)
{
    global edtInterval, SaveIntervalMin, SecondsRemaining
    try {
        val := Integer(edtInterval.Value)
        if (val < 1)
            val := 1
        SaveIntervalMin := val
        SecondsRemaining := SaveIntervalMin * 60
        SaveConfig()
    }
}

OpenBackupFolder()
{
    global BackupDir
    if (BackupDir != "") {
        try {
            if (!DirExist(BackupDir))
                DirCreate(BackupDir)
            Run('explorer.exe "' BackupDir '"')
        }
    }
}

; ==============================================================================
; 托盘菜单
; ==============================================================================
InitTrayMenu()
{
    global IconFile
    Tray := A_TrayMenu
    Tray.Delete()

    Tray.Add("显示控制面板 (&O)", (*) => MyGui.Show())
    Tray.Add("立即保存所有文档 (&S)", (*) => TriggerSaveNow())
    Tray.Add()
    Tray.Add("开启 / 暂停同步 (&T)", (*) => ToggleTimer())
    Tray.Add("打开副本备份文件夹 (&B)", (*) => OpenBackupFolder())
    Tray.Add()
    Tray.Add("退出服务 (&X)", (*) => ExitApp())

    Tray.Default := "显示控制面板 (&O)"
    Tray.ClickCount := 2

    if FileExist(IconFile) {
        try TraySetIcon(IconFile)
    }
}

; ==============================================================================
; 配置读取与持久化
; ==============================================================================
LoadConfig()
{
    global SaveIntervalMin, TimerEnabled, EnableBackupCopy, EnableSubfolder, EnableAutoCleanup, KeepDays, BackupDir, StartMinimized, ConfigFile
    global EnableWord, EnableExcel, EnablePPT
    try {
        SaveIntervalMin   := Integer(IniRead(ConfigFile, "Settings", "Interval", "3"))
        TimerEnabled      := (IniRead(ConfigFile, "Settings", "TimerEnabled", "1") = "1")
        EnableBackupCopy  := (IniRead(ConfigFile, "Settings", "EnableBackupCopy", "1") = "1")
        EnableSubfolder   := (IniRead(ConfigFile, "Settings", "EnableSubfolder", "1") = "1")
        EnableAutoCleanup := (IniRead(ConfigFile, "Settings", "EnableAutoCleanup", "1") = "1")
        KeepDays          := Max(1, Integer(IniRead(ConfigFile, "Settings", "KeepDays", "30")))
        BackupDir         := IniRead(ConfigFile, "Settings", "BackupDir", A_MyDocuments "\OfficeBackups")
        StartMinimized    := (IniRead(ConfigFile, "Settings", "StartMinimized", "0") = "1")
        EnableWord        := (IniRead(ConfigFile, "Settings", "EnableWord", "1") = "1")
        EnableExcel       := (IniRead(ConfigFile, "Settings", "EnableExcel", "1") = "1")
        EnablePPT         := (IniRead(ConfigFile, "Settings", "EnablePPT", "1") = "1")
    }
}

SaveConfig()
{
    global SaveIntervalMin, TimerEnabled, EnableBackupCopy, EnableSubfolder, EnableAutoCleanup, KeepDays, BackupDir, StartMinimized, ConfigFile
    global EnableWord, EnableExcel, EnablePPT
    try {
        IniWrite(SaveIntervalMin,               ConfigFile, "Settings", "Interval")
        IniWrite(TimerEnabled ? "1" : "0",      ConfigFile, "Settings", "TimerEnabled")
        IniWrite(EnableBackupCopy ? "1" : "0",  ConfigFile, "Settings", "EnableBackupCopy")
        IniWrite(EnableSubfolder ? "1" : "0",   ConfigFile, "Settings", "EnableSubfolder")
        IniWrite(EnableAutoCleanup ? "1" : "0", ConfigFile, "Settings", "EnableAutoCleanup")
        IniWrite(KeepDays,                      ConfigFile, "Settings", "KeepDays")
        IniWrite(BackupDir,                     ConfigFile, "Settings", "BackupDir")
        IniWrite(StartMinimized ? "1" : "0",    ConfigFile, "Settings", "StartMinimized")
        IniWrite(EnableWord ? "1" : "0",        ConfigFile, "Settings", "EnableWord")
        IniWrite(EnableExcel ? "1" : "0",       ConfigFile, "Settings", "EnableExcel")
        IniWrite(EnablePPT ? "1" : "0",         ConfigFile, "Settings", "EnablePPT")
    }
}
