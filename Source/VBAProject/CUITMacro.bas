Attribute VB_Name = "CUITMacro"
' ============================================================
' 模块：CUITMacro（模板主模块，提供 Ribbon 按钮回调与公共过程）
' 内容：1) 全局常量/变量：错误码、封面基础信息、版本号与仓库地址
'       2) 题注/编号插入：图、表、定义、定理、推论、引理、问题、结论、算法
'       3) 标题与列表样式应用、列表级别与编号调整
'       4) 页面设置检查与恢复、模板样式检查与恢复（CheckEnsureStyles）
'       5) 交叉引用插入（InsertCrossReference_ 及其辅助过程）
'       6) 文本清理（多余空格、中文标点）与模板更新检查
' 约定：*_RibbonFun 为 customUI14.xml 中 Ribbon 控件绑定的回调入口。
' ============================================================
'
' ---------------- 全局常量与全局变量 ----------------
' 自定义错误码：ERR_CANCEL 表示用户取消（静默退出，不弹窗）；
'               ERR_USRMSG 表示面向用户的提示（仅提示，不视为严重错误）
Global Const ERR_CANCEL = vbObjectError + 1
Global Const ERR_USRMSG = vbObjectError + 2
Global Const C_TITLE = "毕业论文"

' 论文基础信息（由 BaseInfoForm 窗体写入，各模块共享）
Public titleCN As String
Public titleEN As String
Public studentName As String
Public studentNo As String
Public firstTeacherName As String
Public firstTeacherTitle As String
Public otherTeacherName As String
Public otherTeacherTitle As String
Public mathTypeFound As Boolean
Public axMathFound As Boolean

' 当前模板版本号（构建脚本 makeVBAProjectFile.py 会按 Version.txt 自动替换本行）
Const Version = "v3.0.1"

' 项目仓库地址（用于“关于”对话框与“检查更新”）
Const TEXT_GithubUrl = "https://github.com/sk8boy/cuit_thesis_template"
Const TEXT_GiteeUrl = "https://gitee.com/tiejunwang/cuit_thesis_template"

' 交叉引用相关常量：书签前缀；失效引用批注标题（当前版本未使用，预留）
Const BookmarkPrefix = "_"
Const RefBrokenCommentTitle = "$_REFERENCE_BROKEN_COMMENT$"

' “关于”对话框展示的模板信息
Const TEXT_AppName = "成都信息工程大学学士学位论文模板"
Const TEXT_Author = "王铁军 @ 成都信息工程大学 计算机学院"
Const TEXT_Description = "为使用 Word 撰写学士学位论文的同学提供一个快速上手的模板，根据学校最新2026版要求更新。"
Const TEXT_VersionPrompt = "版本："
Const TEXT_NonCommecialPrompt = "仅限非商业用途。"


' 过程：UpdatePages_RibbonFun（Ribbon：更新正文页数）
' 功能：让用户输入正文起始章节标题（默认“绪论”），在“标题 1”样式段落中
'       定位该标题，计算 正文页数 = 文档总页数 - 起始页 + 1，写入文档变量
'       BodyPageCount，随后刷新页脚中的域和目录中含该变量的 DocVariable 域。
' 说明：整体包在一条自定义撤销记录中。
Public Sub UpdatePages_RibbonFun(ByVal control As IRibbonControl)
    Dim rng As Range
    Dim startPage As Integer, endPage As Integer
    Dim bodyPageCount As Integer
    Dim keyword As String
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    
    ' 设置搜索条件
    keyword = InputBox(prompt:="正文起始章节标题", title:="请输入正文起始章节的标题", Default:="绪论")

    If keyword = "" Then Exit Sub

    ' 初始化搜索范围
    Set rng = ActiveDocument.content
    rng.Find.ClearFormatting
    rng.Find.Style = ActiveDocument.Styles("标题 1")
    
    ' 执行搜索（结合关键字和样式）
    With rng.Find
        .text = keyword
        .Forward = True
        .Wrap = wdFindStop
        .Execute
        If .found Then
            ur.StartCustomRecord "更新正文页数"
            
            ' 找到匹配关键字且样式正确的段落
            startPage = rng.Information(wdActiveEndPageNumber)
            
            ' 获取文档总页数
            endPage = ActiveDocument.content.Information(wdNumberOfPagesInDocument)
            bodyPageCount = endPage - startPage + 1
            
            ' 存储为文档变量
            ActiveDocument.Variables("BodyPageCount").Value = bodyPageCount
            MsgBox "正文页数: 共" & bodyPageCount & "页", vbInformation, C_TITLE
            'ActiveDocument.Fields.Add Range:=Selection.Range, Type:=wdFieldDocVariable, Text:="BodyPageCount"
            ' 同步页脚域并更新目录中引用 BodyPageCount 的 DocVariable 域
            UpdateFooterFields
            UpdatePagesInToc
            Application.ScreenRefresh
            ur.EndCustomRecord
        Else
            MsgBox "未找到符合关键字 '" & keyword & "' 且样式为 '" & ActiveDocument.Styles("标题 1") & "' 的段落！", vbExclamation, C_TITLE
        End If
    End With
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "更新论文正文页数时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：UpdateFooterFields
' 功能：遍历所有节，刷新未链接到前一节的主页脚、首页页脚、偶数页页脚中的域
'       （使页脚页码等跟随正文页数变化）。
Private Sub UpdateFooterFields()
    Dim sec As Section
    Dim ftr As HeaderFooter
    
    On Error Resume Next
    ' 遍历所有节
    For Each sec In ActiveDocument.Sections
        ' 更新主页脚
        Set ftr = sec.Footers(wdHeaderFooterPrimary)
        If ftr.LinkToPrevious = False Then
            ftr.Range.Fields.Update
        End If
        
        ' 更新首页页脚（如果不同）
        If sec.PageSetup.DifferentFirstPageHeaderFooter Then
            Set ftr = sec.Footers(wdHeaderFooterFirstPage)
            If ftr.LinkToPrevious = False Then
                ftr.Range.Fields.Update
            End If
        End If
        
        ' 更新奇偶页页脚（如果不同）
        If sec.PageSetup.OddAndEvenPagesHeaderFooter Then
            Set ftr = sec.Footers(wdHeaderFooterEvenPages)
            If ftr.LinkToPrevious = False Then
                ftr.Range.Fields.Update
            End If
        End If
    Next sec
    
    'MsgBox "页脚中的域已更新完成!", vbInformation, C_TITLE
End Sub

' 过程：UpdatePagesInToc
' 功能：遍历文档所有域，对域代码中含 BodyPageCount 的 DocVariable 域执行更新
'       （用于目录等位置显示的正文页数）。
Private Sub UpdatePagesInToc()
    Dim fld As Field
    
    On Error Resume Next
    For Each fld In ActiveDocument.Fields
        If fld.Type = wdFieldDocVariable Then
            ' 检查特定的变量名
            If InStr(1, fld.Code.text, "BodyPageCount", vbTextCompare) > 0 Then
                fld.Update
                ' 可以在此处更新变量的值
                ' ActiveDocument.Variables("MyVariable").Value = "新值"
            End If
        End If
    Next fld
    
    'MsgBox "文档变量域更新完成!", vbInformation, C_TITLE
End Sub


' 完整的更新函数 - 处理所有情况
' 过程：UpdateContentControl
' 功能：按标题找到文档中第一个内容控件并更新其内容（供窗体与文档事件调用）。
' 参数：title - 内容控件标题；val - 要写入的文本。
' 要点：- 下拉列表控件仅在列表中已有该项时才允许写入，值不在列表时回退为第一项；
'       - 写入前临时解除 LockContents/LockContentControl，写完恢复原锁定状态；
'       - 出错时在 ErrorHandler 中尽量恢复控件原有锁定状态。
Public Sub UpdateContentControl(ByVal title As String, ByVal val As String)
    Dim cc As ContentControl
    Dim originalLockState As Boolean
    Dim originalControlLockState As Boolean
    Dim docProtected As Boolean
    Dim docProtectionType As WdProtectionType
    Dim isDropdown As Boolean
    Dim entry As ContentControlListEntry
    Dim found As Boolean
    Dim idx As Integer
    
    On Error GoTo ErrorHandler
    
    ' 1. 查找控件
    Set cc = ActiveDocument.SelectContentControlsByTitle(title).item(1)
    
    If cc Is Nothing Then
        MsgBox "控件 '" & title & "' 不存在！", vbExclamation
        Exit Sub
    End If
    
    ' 2. 检查是否是下拉列表
    isDropdown = (cc.Type = wdContentControlDropdownList)
    
    If isDropdown Then
        ' 检查值是否在下拉列表中
        idx = 0
        For Each entry In cc.DropdownListEntries
            idx = idx + 1
            If entry.text = val Then
                found = True
                Exit For
            End If
        Next entry
        
        If Not found Then
            ' 如果值不在列表中，使用第一个选项
            If cc.DropdownListEntries.Count > 0 Then
                val = cc.DropdownListEntries(1).text
                MsgBox "值不在列表中，已自动选择: '" & val & "'", vbInformation
            Else
                MsgBox "下拉列表没有可用选项！", vbExclamation
                Exit Sub
            End If
        End If
    End If
    
    ' 3. 保存并临时解锁控件
    originalLockState = cc.LockContents
    originalControlLockState = cc.LockContentControl
    
    cc.LockContents = False
    cc.LockContentControl = False
    
    ' 4. 更新值
    If isDropdown Then
        cc.DropdownListEntries(idx).Select
    Else
        cc.Range.text = val
    End If
    
    ' 5. 恢复控件锁定状态
    cc.LockContents = originalLockState
    cc.LockContentControl = originalControlLockState
    
    ' MsgBox "控件 '" & title & "' 已更新为: " & val, vbInformation
    Exit Sub
    
ErrorHandler:
    ' 错误处理：恢复所有状态
    On Error Resume Next
    cc.LockContents = originalLockState
    cc.LockContentControl = originalControlLockState
    
    If docProtected Then
        ActiveDocument.Protect Type:=docProtectionType, NoReset:=False
    End If
    On Error GoTo 0
    
    MsgBox "更新失败: " & err.Description & vbCrLf & _
           "错误代码: " & err.Number, vbCritical
End Sub

' 过程：DiagnoseIssue（调试工具，当前未被调用）
' 功能：弹窗输出“声明表格密级”内容控件的类型、锁定状态、当前值及文档保护状态，
'       若为下拉控件还会列出全部选项，便于排查内容控件相关问题。
Public Sub DiagnoseIssue()
    Dim cc As ContentControl
    Dim msg As String
    
    On Error Resume Next
    Set cc = ActiveDocument.SelectContentControlsByTitle("声明表格密级").item(1)
    On Error GoTo 0
    
    If cc Is Nothing Then
        MsgBox "控件 '" & title & "' 不存在！"
        Exit Sub
    End If
    
    msg = "=== 诊断报告 ===" & vbCrLf
    msg = msg & "控件类型: " & cc.Type & vbCrLf
    msg = msg & "LockContents: " & cc.LockContents & vbCrLf
    msg = msg & "LockContentControl: " & cc.LockContentControl & vbCrLf
    msg = msg & "当前值: '" & cc.Range.text & "'" & vbCrLf
    msg = msg & "文档保护类型: " & ActiveDocument.ProtectionType & vbCrLf
    msg = msg & "文档是否保护: " & (ActiveDocument.ProtectionType <> wdNoProtection) & vbCrLf
    
    ' 如果是下拉列表，显示所有选项
    If cc.Type = wdContentControlDropdownList Then
        msg = msg & vbCrLf & "=== 下拉列表选项 ===" & vbCrLf
        Dim entry As ContentControlListEntry
        Dim i As Integer
        i = 1
        For Each entry In cc.DropdownListEntries
            msg = msg & i & ". '" & entry.text & "'" & vbCrLf
            i = i + 1
        Next entry
    End If
    
    MsgBox msg, vbInformation, "诊断结果"
End Sub

' 过程：InsertPicNo_RibbonFun（Ribbon：插入图编号）
' 功能：在光标处生成图题编号“图<章号>-<序号>”：章号由 STYLEREF 域引用
'       当前“标题 1”的编号，序号由 SEQ 域按章自动递增；随后应用“论文图题”样式。
Public Sub InsertPicNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入图编号"
    With ActiveDocument
        ' 获取当前章编号
        selection.TypeText "图"
        Set currentRange = selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 图 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    selection.TypeText " "
    If Not ApplyParaStyle("论文图题", 0, False) Then err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "插入图编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertTblNo_RibbonFun（Ribbon：插入表编号）
' 功能：在光标处生成表题编号“表<章号>-<序号>”（STYLEREF + SEQ 域组合），
'       随后应用“论文表题”样式。
Public Sub InsertTblNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入表编号"
    selection.TypeText "表"
    Set currentRange = selection.Range
    With ActiveDocument
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 表 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    selection.TypeText " "
    If Not ApplyParaStyle("论文表题", 0, False) Then err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "插入表编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertDefNo_RibbonFun（Ribbon：插入定义编号）
' 功能：生成“定义<章号>-<序号>：”并从“论文定义”样式起排，随后把编号部分
'       （段首到冒号）设为加粗、中文黑体、西文 Times New Roman。
Public Sub InsertDefNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入定义编号"
    With ActiveDocument
        ' 获取当前章编号
        selection.TypeText "定义"
        Set currentRange = selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 定义 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    selection.TypeText "："
    currentPos = selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "插入自定义编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertTheoremNo_RibbonFun（Ribbon：插入定理编号）
' 功能：生成“定理<章号>-<序号>：”，套用“论文定义”样式并加粗编号部分。
Public Sub InsertTheoremNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入定理编号"
    With ActiveDocument
        ' 获取当前章编号
        selection.TypeText "定理"
        Set currentRange = selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 定理 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    selection.TypeText "："
    currentPos = selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "插入定理编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertCorollaryNo_RibbonFun（Ribbon：插入推论编号）
' 功能：生成“推论<章号>-<序号>：”，套用“论文定义”样式并加粗编号部分。
Public Sub InsertCorollaryNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入推论编号"
    With ActiveDocument
        ' 获取当前章编号
        selection.TypeText "推论"
        Set currentRange = selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 推论 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    selection.TypeText "："
    currentPos = selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "插入推论编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertLemmaNo_RibbonFun（Ribbon：插入引理编号）
' 功能：生成“引理<章号>-<序号>：”，套用“论文定义”样式并加粗编号部分。
Public Sub InsertLemmaNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入引理编号"
    With ActiveDocument
        ' 获取当前章编号
        selection.TypeText "引理"
        Set currentRange = selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 引理 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    selection.TypeText "："
    currentPos = selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "插入引理编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertProblemNo_RibbonFun（Ribbon：插入问题编号）
' 功能：生成“问题<章号>-<序号>：”，套用“论文定义”样式并加粗编号部分。
Public Sub InsertProblemNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入问题编号"
    With ActiveDocument
        ' 获取当前章编号
        selection.TypeText "问题"
        Set currentRange = selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 问题 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    selection.TypeText "："
    currentPos = selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "插入问题编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertConclusionNo_RibbonFun（Ribbon：插入结论编号）
' 功能：生成“结论<章号>-<序号>：”，套用“论文定义”样式并加粗编号部分。
Public Sub InsertConclusionNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入结论编号"
    With ActiveDocument
        ' 获取当前章编号
        selection.TypeText "结论"
        Set currentRange = selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 结论 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    selection.TypeText "："
    currentPos = selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "插入结论编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertAlgorithmTbl_RibbonFun（Ribbon：插入算法）
' 功能：先调用 InsertAlgorithmNo 插入算法标题行，再在其后插入 3 行 2 列的算法表：
'       左列依次为“输入”“输出”“伪代码”，右侧为内容区（伪代码列用宋体/
'       Courier New 9 磅、固定行距 12 磅）。
Public Sub InsertAlgorithmTbl_RibbonFun(ByVal control As IRibbonControl)
    Dim tbl As Table
    Dim rng As Range
    Dim i As Integer
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入算法"
    
    Set rng = selection.Range
    rng.Collapse Direction:=wdCollapseEnd
    
    InsertAlgorithmNo
    
    Set rng = selection.Paragraphs(1).Range
    rng.Collapse Direction:=wdCollapseEnd
    rng.InsertParagraphAfter
    
    ' 插入表格（3行 x 2列）
    Set tbl = ActiveDocument.Tables.Add(rng, 3, 2)
    
    ' 设置表格样式和列宽
    With tbl
        ' 表格宽度为100%页面
        .PreferredWidthType = wdPreferredWidthPercent
        .PreferredWidth = 100
        .Columns(1).PreferredWidth = 10
        .Columns(2).PreferredWidth = 90
        ' 边框样式
        .Borders.Enable = True
        .Borders.InsideLineStyle = wdLineStyleSingle
        .Borders.OutsideLineStyle = wdLineStyleSingle
    End With
    
    ' 填充表格内容
    With tbl
        ' 第一行：输入
        .Cell(1, 1).Range.Style = "论文表格文字"
        .Cell(1, 1).Range.text = "输入"
        .Cell(1, 1).Range.Bold = True
        .Cell(1, 1).VerticalAlignment = wdCellAlignVerticalCenter
        .Cell(1, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
        .Cell(1, 2).Range.Style = "论文表格文字"
        
        ' 第二行：输出
        .Cell(2, 1).Range.Style = "论文表格文字"
        .Cell(2, 1).Range.text = "输出"
        .Cell(2, 1).Range.Bold = True
        .Cell(2, 1).VerticalAlignment = wdCellAlignVerticalCenter
        .Cell(2, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
        .Cell(2, 2).Range.Style = "论文表格文字"
        
        ' 第三行：伪代码
        .Cell(3, 1).Range.Style = "论文表格文字"
        .Cell(3, 1).Range.text = "伪代码"
        .Cell(3, 1).Range.Bold = True
        .Cell(3, 1).VerticalAlignment = wdCellAlignVerticalCenter
        .Cell(3, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
        .Cell(3, 2).Range.Style = "论文表格文字"
    End With
    
    ' 设置字体和缩进（伪代码部分）
    With tbl.Cell(3, 2).Range
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.FirstLineIndent = 0
        .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
        .ParagraphFormat.LineSpacing = 12
        .ParagraphFormat.Alignment = wdAlignParagraphLeft
        .Font.NameFarEast = "宋体"
        .Font.NameAscii = "Courier New"
        .Font.Bold = False
        .Font.Size = 9
    End With
    ur.EndCustomRecord
    Exit Sub

ERROR_HANDLER:
    ShowErrorMsg err, "插入算法时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertAlgorithmNo_RibbonFun（Ribbon：插入算法编号）
' 功能：Ribbon 入口，直接转调 InsertAlgorithmNo。
Public Sub InsertAlgorithmNo_RibbonFun(ByVal control As IRibbonControl)
    InsertAlgorithmNo
End Sub

' 过程：InsertAlgorithmNo
' 功能：在光标处生成“算法<章号>-<序号>”并按“论文算法标题”样式格式化；
'       供“插入算法编号”按钮与 InsertAlgorithmTbl_RibbonFun 复用。
Private Sub InsertAlgorithmNo()
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入算法编号"
    With ActiveDocument
        ' 获取当前章编号
        selection.TypeText "算法"
        Set currentRange = selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 算法 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    selection.TypeText " "
    If Not ApplyParaStyle("论文算法标题", 0, False) Then err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "插入算法编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：ShowInfoDialog_RibbonFun（Ribbon：论文基础信息）
' 功能：显示 BaseInfoForm 窗体，用于录入封面/扉页基础信息。
Public Sub ShowInfoDialog_RibbonFun(ByVal control As IRibbonControl)
    BaseInfoForm.Show
End Sub


' 过程：H1_RibbonFun（Ribbon：标题 1）
' 功能：将当前段落样式设为“标题 1”（只能作用于单个段落）。
Public Sub H1_RibbonFun(control As IRibbonControl)
    ' Applies the "heading1" style To max 1 paragraph
    ' Remove SpaceBefore from a directly following "heading2"
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题1样式"
    If Not ApplyParaStyle("标题 1", 0, False) Then err.Raise ERR_CANCEL
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用标题1样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：H2_RibbonFun（Ribbon：标题 2）
' 功能：将当前段落样式设为“标题 2”。
Public Sub H2_RibbonFun(control As IRibbonControl)
    ' Applies the "heading2" style To max 1 paragraph
    ' Remove space before, If H2 directly follows H1
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题2样式"
    If Not ApplyParaStyle("标题 2", 0, False) Then err.Raise ERR_CANCEL
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用标题2样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：H3_RibbonFun（Ribbon：标题 3）
' 功能：将当前段落样式设为“标题 3”；若上一段为“标题 1/2”，
'       则去掉当前段落的段前间距（避免连排标题间距过大）。
Public Sub H3_RibbonFun(control As IRibbonControl)
    ' Applies the built-in Heading 3 style To max 1 paragraph
    ' Remove vertical space before paragraph If H3 directly follows H2 Or H1
    Dim ur As UndoRecord
    Dim SaveRange As Range
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题3样式"
    Set SaveRange = selection.Range
    'Apply the built-in Heading 3 style (paragraph style)
    If Not ApplyParaStyle("标题 3", 0, False) Then err.Raise ERR_CANCEL
    SaveRange.Select
    With selection
        'Remove space before, If H3 directly follows H2 Or H1
        If Not .Paragraphs(1).Previous Is Nothing Then
            If (.Paragraphs(1).Previous.Style = "标题 2") Or (.Paragraphs(1).Previous.Style = "标题 1") Then
                .Paragraphs(1).SpaceBefore = 0
            End If
        End If
    End With
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用标题3样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：H4_RibbonFun（Ribbon：标题 4）
' 功能：将当前段落样式设为“标题 4”；若上一段为“标题 1/2/3”，则去掉段前间距。
Public Sub H4_RibbonFun(control As IRibbonControl)
    ' Applies the built-in Heading 4 style To max 1 paragraph
    ' Remove vertical space before paragraph If H4 directly follows H3, H2, Or H1
    Dim ur As UndoRecord
    Dim SaveRange As Range
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题4样式"
    Set SaveRange = selection.Range
    'Apply the built-in Heading 4 style (paragraph style)
    If Not ApplyParaStyle("标题 4", 0, False) Then err.Raise ERR_CANCEL
    SaveRange.Select
    With selection
        'Remove space before, If H4 directly follows H3, H2 Or H1
        If Not .Paragraphs(1).Previous Is Nothing Then
            If (.Paragraphs(1).Previous.Style = "标题 3") Or (.Paragraphs(1).Previous.Style = "标题 2") Or (.Paragraphs(1).Previous.Style = "标题 1") Then
                .Paragraphs(1).SpaceBefore = 0
            End If
        End If
    End With
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用标题4样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：H5_RibbonFun（Ribbon：标题 5）
' 功能：将当前段落样式设为“标题 5”；若上一段为“标题 1~4”，则去掉段前间距。
Public Sub H5_RibbonFun(control As IRibbonControl)
    ' Applies the built-in Heading 5 style To max 1 paragraph
    ' Remove vertical space before paragraph If H4 directly follows H3, H2, Or H1
    Dim ur As UndoRecord
    Dim SaveRange As Range
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题5样式"
    Set SaveRange = selection.Range
    'Apply the built-in Heading 5 style (paragraph style)
    If Not ApplyParaStyle("标题 5", 0, False) Then err.Raise ERR_CANCEL
    SaveRange.Select
    With selection
        'Remove space before, If H5 directly follows H4, H3, H2 Or H1
        If Not .Paragraphs(1).Previous Is Nothing Then
            If (.Paragraphs(1).Previous.Style = "标题 4") Or (.Paragraphs(1).Previous.Style = "标题 3") Or (.Paragraphs(1).Previous.Style = "标题 2") Or (.Paragraphs(1).Previous.Style = "标题 1") Then
                .Paragraphs(1).SpaceBefore = 0
            End If
        End If
    End With
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用标题5样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：H6_RibbonFun（Ribbon：标题 6）
' 功能：将当前段落样式设为“标题 6”；若上一段为“标题 1~5”，则去掉段前间距。
Public Sub H6_RibbonFun(control As IRibbonControl)
    ' Applies the built-in Heading 6 style To max 1 paragraph
    ' Remove vertical space before paragraph If H4 directly follows H3, H2, Or H1
    Dim ur As UndoRecord
    Dim SaveRange As Range
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题6样式"
    Set SaveRange = selection.Range
    'Apply the built-in Heading 6 style (paragraph style)
    If Not ApplyParaStyle("标题 6", 0, False) Then err.Raise ERR_CANCEL
    SaveRange.Select
    With selection
        'Remove space before, If H5 directly follows H5, H4, H3, H2 Or H1
        If Not .Paragraphs(1).Previous Is Nothing Then
            If (.Paragraphs(1).Previous.Style = "标题 5") Or (.Paragraphs(1).Previous.Style = "标题 4") Or (.Paragraphs(1).Previous.Style = "标题 3") Or (.Paragraphs(1).Previous.Style = "标题 2") Or (.Paragraphs(1).Previous.Style = "标题 1") Then
                .Paragraphs(1).SpaceBefore = 0
            End If
        End If
    End With
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用标题6样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：MakeBulletItem_RibbonFun（Ribbon：无序列表）
' 功能：将选区段落应用“论文无序列表”样式（支持多段落）。
Public Sub MakeBulletItem_RibbonFun(control As IRibbonControl)
    'Applies the "论文无序列表" style
    Dim ur As UndoRecord
    Dim objLastSelPara As Paragraph
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用无序列表样式"
    Set objLastSelPara = selection.Paragraphs(selection.Paragraphs.Count)
    'Apply the "bulletitem" style
    If Not ApplyParaStyle("论文无序列表", 0, True) Then err.Raise ERR_CANCEL
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用无序列表样式时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：MakeNumNoIndentItem_RibbonFun（Ribbon：无缩序号）
' 功能：将选区段落应用“论文无缩序号”样式（支持多段落）。
Public Sub MakeNumNoIndentItem_RibbonFun(control As IRibbonControl)
    'Applies the "论文无缩序号" style
    Dim ur As UndoRecord
    Dim objLastSelPara As Paragraph
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用无缩序号样式"
    Set objLastSelPara = selection.Paragraphs(selection.Paragraphs.Count)
    'Apply the "dashitem" style
    If Not ApplyParaStyle("论文无缩序号", 0, True) Then err.Raise ERR_CANCEL
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用无缩序号样式时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：MakeNumItem_RibbonFun（Ribbon：有序列表）
' 功能：将选区段落应用“论文有序列表”样式（支持多段落）。
Public Sub MakeNumItem_RibbonFun(control As IRibbonControl)
    'Applies the "论文有序列表" style
    'Adjust the indent To the number of "numitem" paragraph in the current group
    Dim ur As UndoRecord
    Dim objLastNumPara As Paragraph
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用有序列表样式"
    'Save the first And last paragraph
    Set objLastNumPara = selection.Paragraphs(selection.Paragraphs.Count)
    'Apply the "numitem" style
    If Not ApplyParaStyle("论文有序列表", 0, True) Then err.Raise ERR_CANCEL
    '    CalcNumIndent Selection.Paragraphs(1), Selection.Paragraphs(Selection.Paragraphs.Count)
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用有序列表样式时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：CalcNumIndent（当前未启用，调用处已注释）
' 功能：按当前一组“论文有序列表”（一级）段落的数量（<10 / <100 / 其他）
'       批量调整左缩进（0.4 / 0.55 / 0.7 cm）与悬挂缩进（-0.1 cm），
'       使序号宽度变化时正文仍对齐。
' 参数：objFirstNumPara / objLastNumPara - 选区首尾段落（按引用传入，
'       并向外扩展到整组列表的首尾）。
Private Sub CalcNumIndent(ByRef objFirstNumPara As Paragraph, ByRef objLastNumPara As Paragraph)
    Dim objRange As Range
    
    'Check For valid input
    If objFirstNumPara Is Nothing Then Exit Sub
    If objLastNumPara Is Nothing Then Exit Sub
    'Only calculate indents For list level 1
    If ActiveDocument.Range(objFirstNumPara.Range.Start, objLastNumPara.Range.End).ListFormat.ListLevelNumber <> 1 Then Exit Sub
    'Check For "论文有序列表" paragraphs before the current selection
    Do
        If objFirstNumPara.Previous Is Nothing Then Exit Do
        If objFirstNumPara.Previous.Style <> "论文有序列表" Then Exit Do
        If objFirstNumPara.Previous.Range.ListFormat.ListLevelNumber <> 1 Then Exit Do
        Set objFirstNumPara = objFirstNumPara.Previous
    Loop
    'Check For "论文有序列表" paragraphs after the current selection
    Do
        If objLastNumPara.Next Is Nothing Then Exit Do
        If objLastNumPara.Next.Range.ListFormat.ListLevelNumber <> 1 Then Exit Do
        If objLastNumPara.Next.Style <> "论文有序列表" Then Exit Do
        Set objLastNumPara = objLastNumPara.Next
    Loop
    With ActiveDocument.Range(objFirstNumPara.Range.Start, objLastNumPara.Range.End)
        Select Case .Paragraphs.Count
            Case Is < 10
                .ParagraphFormat.LeftIndent = CentimetersToPoints(0.4)
                .ParagraphFormat.FirstLineIndent = -CentimetersToPoints(0.1)
            Case Is < 100
                .ParagraphFormat.LeftIndent = CentimetersToPoints(0.55)
                .ParagraphFormat.FirstLineIndent = -CentimetersToPoints(0.1)
            Case Else
                .ParagraphFormat.LeftIndent = CentimetersToPoints(0.7)
                .ParagraphFormat.FirstLineIndent = -CentimetersToPoints(0.1)
        End Select
    End With
End Sub

' 过程：ListLevelUp_RibbonFun（Ribbon：提升列表级别）
' 功能：把选中列表段落的编号级别 +1（即增加一级缩进）。
'       仅对“论文有序列表/论文无序列表/论文无缩序号”有效，最高 6 级。
Public Sub ListLevelUp_RibbonFun(control As IRibbonControl)
    'Increases the current list level, i.e. the indentation
    'Only available For lists
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "提升列表级别"
    If selection.Style Is Nothing Then
        err.Raise ERR_USRMSG, , "只能选择相同样式的段落!"
    End If
    Select Case selection.ParagraphFormat.Style
        Case "论文有序列表", "论文无序列表", "论文无缩序号"
            If selection.Range.ListFormat.ListLevelNumber > 9 Then
                err.Raise ERR_USRMSG, , "只能选择相同样式的段落!"
            ElseIf selection.Range.ListFormat.ListLevelNumber > 6 Then
                err.Raise ERR_USRMSG, , "已经达到了列表的最大级别!"
            End If
            selection.Range.ListFormat.ListLevelNumber = selection.Range.ListFormat.ListLevelNumber + 1
        Case Else
            err.Raise ERR_USRMSG, , "该功能仅对无序列表、有序列表、无所列表有效!"
    End Select
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg err, "尝试提升列表级别时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：ListLevelDown_RibbonFun（Ribbon：降低列表级别）
' 功能：把选中列表段落的编号级别 -1（即减少一级缩进）；已是一级时静默取消。
Public Sub ListLevelDown_RibbonFun(control As IRibbonControl)
    'Decreases the current list level, i.e. the indentation
    'Only available For lists
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "降低列表级别"
    If selection.Style Is Nothing Then
        err.Raise ERR_USRMSG, , "只能选择相同样式的段落!"
    End If
    Select Case selection.ParagraphFormat.Style
        Case "论文无序列表", "论文无缩序号"
            If selection.Range.ListFormat.ListLevelNumber < 2 Then
                err.Raise ERR_CANCEL
            End If
            selection.Range.ListFormat.ListLevelNumber = selection.Range.ListFormat.ListLevelNumber - 1
        Case "论文有序列表"
            If selection.Range.ListFormat.ListLevelNumber < 2 Then
                err.Raise ERR_CANCEL
            End If
            selection.Range.ListFormat.ListLevelNumber = selection.Range.ListFormat.ListLevelNumber - 1
            '          CalcNumIndent Selection.Paragraphs(1), Selection.Paragraphs(Selection.Paragraphs.Count)
        Case Else
            err.Raise ERR_USRMSG, , "该功能仅对无序列表、有序列表、无所列表有效!"
    End Select
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg err, "尝试降低列表级别时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：RestartNumbering_RibbonFun（Ribbon：切换序号）
' 功能：对当前自动编号列表切换/重置编号：当前编号值 >1 时重新从 1 开始，
'       否则继续原有编号（重新应用当前列表模板）。
Public Sub RestartNumbering_RibbonFun(control As IRibbonControl)
    'Restarts the numbering (If in a numbered list) from the first selected paragraphs
    Dim ur As UndoRecord
    Dim objLF As ListFormat
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "切换序号"
    
    selection.Collapse wdCollapseStart
    If selection.Paragraphs.Count < 1 Then err.Raise ERR_CANCEL
    Set objLF = selection.Paragraphs(1).Range.ListFormat
    If objLF Is Nothing Then
        err.Raise ERR_USRMSG, , "该功能仅对自动编号列表有效!"
    ElseIf objLF.ListTemplate Is Nothing Then
        err.Raise ERR_USRMSG, , "该功能仅对自动编号列表有效!"
    End If
    If objLF.ListValue > 1 Then
        objLF.ApplyListTemplate objLF.ListTemplate, False, wdListApplyToWholeList
    Else
        objLF.ApplyListTemplate objLF.ListTemplate, True, wdListApplyToWholeList
    End If
    '    CalcNumIndent Selection.Paragraphs(1), Selection.Paragraphs(Selection.Paragraphs.Count)
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg err, "切换序号时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：RestoreSettings_RibbonFun（Ribbon：模板检查恢复）
' 功能：依次恢复标准页面设置（RestorePageSetup）并检查恢复全部模板样式
'       （CheckEnsureStyles）。
Public Sub RestoreSettings_RibbonFun(control As IRibbonControl)
    RestorePageSetup
    CheckEnsureStyles
End Sub

' 过程：RestorePageSetup
' 功能：检查文档页面设置是否符合模板要求；不符时先询问用户，
'       确认后按 A4 纵向恢复页面参数、逐节套用规范页边距并设置断字选项。
'       （Document_Open 事件也会自动调用）
Public Sub RestorePageSetup()
    Dim ur As UndoRecord
    Dim sec As Section
    
    On Error GoTo ERROR_HANDLER
    If StdPageSetup Then Exit Sub
    If MsgBox("当前论文的页面尺寸设置不满足模板要求!" & vbCrLf & _
            "是否应用标准模板页面尺寸？", vbExclamation + vbYesNo, C_TITLE) = vbNo Then
        Exit Sub
    End If
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "恢复页面设置"
    With ActiveDocument.PageSetup
        .PageHeight = MillimetersToPoints(297)
        .PageWidth = MillimetersToPoints(210)
        .Orientation = wdOrientPortrait
        .Gutter = 0
        .OddAndEvenPagesHeaderFooter = False
        .DifferentFirstPageHeaderFooter = False
        .VerticalAlignment = wdAlignVerticalTop
        .LineNumbering.Active = False
        .SuppressEndnotes = False
        .MirrorMargins = False
        .TwoPagesOnOne = False
    End With
    ' 页边距要逐节套用：第 1 节沿用封面等前置部分的规范值，其余节用正文规范值
    For Each sec In ActiveDocument.Sections
        ApplySectionMargins sec
    Next sec
    'Switch on hyphenation
    With ActiveDocument
        .AutoHyphenation = False
        .HyphenateCaps = True
        'Set the hyphenation zone To 20pt, approx. 7mm
        .HyphenationZone = 20
        .ConsecutiveHyphensLimit = 0
    End With
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "检查论文页面设置时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 第 1 节：上下 25mm、左右 30mm
' 其余节：上下 25.4mm（2.54cm）、左右 31.7mm（3.17cm）
' 过程：ApplySectionMargins
' 功能：为指定节设置规范页边距：第 1 节上下 25mm、左右 30mm；
'       其余节上下 25.4mm、左右 31.7mm；页眉/页脚距边界 15/17.5mm。
Private Sub ApplySectionMargins(ByVal sec As Section)
    With sec.PageSetup
        If sec.Index = 1 Then
            .TopMargin = MillimetersToPoints(25)
            .BottomMargin = MillimetersToPoints(25)
            .LeftMargin = MillimetersToPoints(30)
            .RightMargin = MillimetersToPoints(30)
        Else
            .TopMargin = MillimetersToPoints(25.4)
            .BottomMargin = MillimetersToPoints(25.4)
            .LeftMargin = MillimetersToPoints(31.7)
            .RightMargin = MillimetersToPoints(31.7)
        End If
        .HeaderDistance = MillimetersToPoints(15)
        .FooterDistance = MillimetersToPoints(17.5)
    End With
End Sub

' 校验单个节的页边距是否与该节应有的规范值一致
' 过程：SectionMarginsOK
' 功能：检查单个节的上下左右页边距及页眉/页脚距离是否均与规范值一致
'       （容差 1 磅），全部一致返回 True。
Private Function SectionMarginsOK(ByVal sec As Section) As Boolean
    Dim vVert As Double
    Dim vHorz As Double
    
    On Error Resume Next
    If sec.Index = 1 Then
        vVert = MillimetersToPoints(25)
        vHorz = MillimetersToPoints(30)
    Else
        vVert = MillimetersToPoints(25.4)
        vHorz = MillimetersToPoints(31.7)
    End If
    With sec.PageSetup
        If Abs(.TopMargin - vVert) > 1 Then
            Exit Function
        End If
        If Abs(.BottomMargin - vVert) > 1 Then
            Exit Function
        End If
        If Abs(.LeftMargin - vHorz) > 1 Then
            Exit Function
        End If
        If Abs(.RightMargin - vHorz) > 1 Then
            Exit Function
        End If
        If Abs(.HeaderDistance - MillimetersToPoints(15)) > 1 Then
            Exit Function
        End If
        If Abs(.FooterDistance - MillimetersToPoints(17.5)) > 1 Then
            Exit Function
        End If
    End With
    SectionMarginsOK = True
End Function

' 过程：StdPageSetup
' 功能：检查文档页面设置（纸张、方向、装订线、奇偶页/首页不同、行号、
'       尾注、镜像边距、双页拼版、各节页边距、自动断字等）是否符合模板标准；
'       任一不符立即返回 False（False 表示需要恢复）。
Private Function StdPageSetup() As Boolean
    Dim sec As Section
    On Error Resume Next
    With ActiveDocument.PageSetup
        If Abs(.PageHeight - MillimetersToPoints(297)) > 1 Then
            Exit Function
        End If
        If Abs(.PageWidth - MillimetersToPoints(210)) > 1 Then
            Exit Function
        End If
        If .Orientation <> wdOrientPortrait Then
            Exit Function
        End If
        If .Gutter <> 0 Then
            Exit Function
        End If
        If .OddAndEvenPagesHeaderFooter Then
            Exit Function
        End If
        If .DifferentFirstPageHeaderFooter Then
            Exit Function
        End If
        If .VerticalAlignment <> wdAlignVerticalTop Then
            Exit Function
        End If
        If .LineNumbering.Active Then
            Exit Function
        End If
        If .SuppressEndnotes Then
            Exit Function
        End If
        If .MirrorMargins Then
            Exit Function
        End If
        If .TwoPagesOnOne Then
            Exit Function
        End If
    End With
    ' 各节的规范页边距不同，逐节核对，任一节不符即视为需要恢复
    For Each sec In ActiveDocument.Sections
        If Not SectionMarginsOK(sec) Then
            Exit Function
        End If
    Next sec
    With ActiveDocument
        If .AutoHyphenation Then
            Exit Function
        End If
        If Not .HyphenateCaps Then
            Exit Function
        End If
        'Skip the other hyphenation options, i.e. retain personal settings
    End With
    StdPageSetup = True
End Function

' 过程：CheckEnsureStyles（模板检查恢复的核心）
' 功能：确保 Ribbon 中可用的全部模板样式在文档中存在且规格正确：
'       逐个调用 AddMissingStyle，对缺失（或类型被改名备份后新建）的样式
'       重新设置段落/字体格式（论文正文、摘要、关键词、代码、各类标题、
'       定义、表格、图题/表题、算法标题、参考文献标题、致谢标题、
'       作者成果、标题 1~6、三个列表样式、TOC 1~3 等），
'       最后调用 FixHeadingIndents / FixListStyleIndents 修正标题与列表缩进。
' 注意：1) 修改“论文无缩序号”样式时 Word 会重排并清除提升段落的直接 numPr，
'          故先把光标临时移出该类段落，结束后恢复原选区；
'       2) 列表样式不重写图库/不重链列表模板，避免编号位置漂移。
Private Sub CheckEnsureStyles()
    ' Make sure that all styles that are available through the custom ribbon are also present in
    ' this document
    Dim ur As UndoRecord
    Dim objStyle As Style
    Dim i As Integer
    Dim myListTemplate As ListTemplate
    Dim selStart As Long, selEnd As Long
    Dim p As Paragraph
    Dim bMoved As Boolean
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "检查并恢复缺失的样式"

    ' 绕过 Word 固有行为：修改"论文无缩序号"样式会把光标所在提升段(a/b)的直接 numPr 重排清掉。
    ' 仅当光标正停在无缩序号段落时才把选区移到正文段落（找不到则首段），完成后移回；其余情况不动光标。
    bMoved = False
    If Selection.Paragraphs(1).Style.NameLocal = "论文无缩序号" Then
        selStart = Selection.Start
        selEnd = Selection.End
        For Each p In ActiveDocument.Paragraphs
            If p.Style.NameLocal = "论文正文" Then
                p.Range.Select
                bMoved = True
                Exit For
            End If
        Next p
        If Not bMoved Then
            ActiveDocument.Paragraphs(1).Range.Select
            bMoved = True
        End If
        Selection.Collapse wdCollapseStart
    End If
    
    ' 以下按样式逐块“检查 + 重设”规范格式：
    ' AddMissingStyle 负责保证样式存在（缺失则新建；类型不符则把旧样式改名备份后新建），
    ' 其返回 True 时 objStyle 即为该样式对象，随后的 With 块统一重设其全部格式
    If AddMissingStyle("论文正文", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 2
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文摘要正文", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文摘要正文"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 2
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文摘要标题", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文摘要正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel1
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文关键词", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文关键词"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.WidowControl = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文程序代码", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文程序代码"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 12
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .ParagraphFormat.TabStops.Add 11.35, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 22.7, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 34, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 45.35, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 56.7, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 68.5, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 79.4, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 90.7, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 102.05, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 113.4, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 124.75, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 136.1, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 147.4, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 158.75, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 170.1, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 181.45, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 192.8, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 204.1, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 215.45, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 226.8, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 238.15, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 249.5, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 260.8, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 272.15, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 283.5, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 294.85, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 306.2, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 317.5, wdAlignTabLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Courier New"
            .Font.Bold = False
            .Font.Size = 9
            .QuickStyle = True
            With .Shading
                .Texture = wdTextureNone
                .ForegroundPatternColor = wdColorAutomatic
                .BackgroundPatternColor = -603917569
            End With
            With .Borders(wdBorderLeft)
                .LineStyle = wdLineStyleSingle
                .LineWidth = wdLineWidth050pt
                .Color = wdColorAutomatic
            End With
            With .Borders(wdBorderRight)
                .LineStyle = wdLineStyleSingle
                .LineWidth = wdLineWidth050pt
                .Color = wdColorAutomatic
            End With
            With .Borders(wdBorderTop)
                .LineStyle = wdLineStyleSingle
                .LineWidth = wdLineWidth050pt
                .Color = wdColorAutomatic
            End With
            With .Borders(wdBorderBottom)
                .LineStyle = wdLineStyleSingle
                .LineWidth = wdLineWidth050pt
                .Color = wdColorAutomatic
            End With
            .Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
            With .Borders
                .DistanceFromTop = 1
                .DistanceFromLeft = 4
                .DistanceFromBottom = 1
                .DistanceFromRight = 4
                .Shadow = False
            End With
        End With
        With Options
            .DefaultBorderLineStyle = wdLineStyleSingle
            .DefaultBorderLineWidth = wdLineWidth050pt
            .DefaultBorderColor = wdColorAutomatic
        End With
    End If
    If AddMissingStyle("论文题目", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文题目"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.Hyphenation = False
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文封面表格文字", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文封面表格文字"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "仿宋_GB2312"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 14
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文定义", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .ParagraphFormat.CharacterUnitFirstLineIndent = 2
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.WidowControl = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceMultiple
            .ParagraphFormat.LineSpacing = Application.LinesToPoints(1.25)
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "仿宋_GB2312"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文表格文字", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文表格文字"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.WidowControl = True
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 10.5
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文表题", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文表题"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.Hyphenation = False
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 10.5
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文算法标题", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.Hyphenation = False
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 10.5
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文图题", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.Hyphenation = False
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 10.5
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文图", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文图题"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文参考文献标题", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "书目"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel1
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文致谢标题", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel1
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("论文作者成果", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文作者成果"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
            ActiveDocument.ListTemplates(1).ListLevels(1).LinkedStyle = "论文作者成果"
        End With
    End If
    If AddMissingStyle("论文作者成果标题", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文作者成果"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel1
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("标题 1", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel1
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
            ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(1).LinkedStyle = "标题 1"
        End With
    End If
    If AddMissingStyle("标题 2", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel2
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 14
            .QuickStyle = True
            ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(2).LinkedStyle = "标题 2"
        End With
    End If
    If AddMissingStyle("标题 3", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel3
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 12
            .QuickStyle = True
            ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(3).LinkedStyle = "标题 3"
        End With
    End If
    If AddMissingStyle("标题 4", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel4
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 12
            .QuickStyle = True
            ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(4).LinkedStyle = "标题 4"
        End With
    End If
    If AddMissingStyle("标题 5", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel5
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 12
            .QuickStyle = True
            ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(5).LinkedStyle = "标题 5"
        End With
    End If
    If AddMissingStyle("标题 6", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel6
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
            ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(6).LinkedStyle = "标题 6"
        End With
    End If
    If AddMissingStyle("论文无序列表", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .Font.Bold = False
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            ' 列表样式必然已存在，编号链接由模板自带：不重写图库级别、不 LinkToListTemplate。
            ' 重链会铸新 numId 并清掉提升段(a/b)的直接 numPr；编号位置漂移由 FixListStyleIndents 归位。
        End With
    End If
    If AddMissingStyle("论文无缩序号", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            ' 无缩序号是列表样式：首行缩进完全由编号级(NumberPosition=0.85cm)提供。
            ' 样式级不能写 FirstLineIndent/CharacterUnitFirstLineIndent（哪怕写 0）：给样式 pPr
            ' 添加 w:ind 会触发 Word 重排，清掉光标所在提升段的直接 numPr，故样式级不写任何缩进
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .Font.Bold = False
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            ' 列表样式必然已存在，编号链接由模板自带：不重写图库级别、不 LinkToListTemplate。
            ' 重链会铸新 numId 并清掉提升段(a/b)的直接 numPr；编号位置漂移由 FixListStyleIndents 归位。
        End With
    End If
    If AddMissingStyle("论文有序列表", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .Font.Bold = False
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            ' 列表样式必然已存在，编号链接由模板自带：不重写图库级别、不 LinkToListTemplate。
            ' 重链会铸新 numId 并清掉提升段(a/b)的直接 numPr；编号位置漂移由 FixListStyleIndents 归位。
        End With
    End If
    If AddMissingStyle("TOC 1", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("TOC 2", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 2
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    If AddMissingStyle("TOC 3", wdStyleTypeParagraph, objStyle) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 4
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    
    ' 标题缩进有两个来源：样式自身的绝对缩进(w:left)，以及编号级别的缩进(w:ind)。
    ' 上面各样式块只写了 CharacterUnitLeftIndent(对应 w:leftChars)，清不掉 w:left，故在此统一归零
    FixHeadingIndents
    ' 三个列表样式的编号位置也要按"样式实际链接的模板"归位：
    ' 上面各块写的是 ListGalleries 里的图库对象，值不会同步到文档已存在的编号定义上
    FixListStyleIndents
    If bMoved Then ActiveDocument.Range(selStart, selEnd).Select
    MsgBox "已经检查了所有的模板样式，并对必要的样式进行了恢复!", vbInformation Or vbOKOnly, C_TITLE
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "检查并恢复缺失的样式时出错: "
    On Error Resume Next
    If bMoved Then ActiveDocument.Range(selStart, selEnd).Select
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 将链接到"标题 1"至"标题 9"的列表级别位置归零
' 依据：模板的 abstractNum 21（heading 1-9 通过 numId 17 挂在上面）各级自带
' w:ind left=hanging=432 缇，即 0.76cm 左缩进；编号级别的段落属性优先级高于样式，
' 所以只改样式的 CharacterUnitLeftIndent 压不住，必须改列表级别本身。
' 归零标题样式的缩进：样式自身的绝对缩进 + 编号级别的编号位置与文本位置
' 样式级 CharacterUnitLeftIndent 只写 w:leftChars，清不掉 w:left（旧文档里常是 432/576/720 缇，
' 即 0.76/1.02/1.27 厘米）；而编号级别自带的 w:ind 优先级又高于样式，所以两处都要归零才干净。
' 过程：FixHeadingIndents
' 功能：将“标题 1~9”样式自身的左缩进/首行缩进，以及链接到它们的
'       列表级别（NumberPosition / TextPosition）全部归零。
Private Sub FixHeadingIndents()
    Dim doc As Document
    Dim objStyle As Style
    Dim listTemp As ListTemplate
    Dim lvl As ListLevel
    Dim i As Integer
    Dim nStyle As Integer
    Dim nList As Integer

    Set doc = ActiveDocument
    On Error Resume Next
    For i = 1 To 9
        Set objStyle = doc.Styles("标题 " & i)
        If Err.Number = 0 Then
            With objStyle.ParagraphFormat
                .LeftIndent = 0
                .CharacterUnitLeftIndent = 0
                .FirstLineIndent = 0
                .CharacterUnitFirstLineIndent = 0
            End With
            If Err.Number = 0 Then nStyle = nStyle + 1
        End If
        Err.Clear
        Set objStyle = Nothing
    Next i

    For Each listTemp In doc.ListTemplates
        For i = 1 To 9
            Set lvl = listTemp.ListLevels(i)
            If Err.Number = 0 Then
                If lvl.LinkedStyle = "标题 " & i Then
                    lvl.NumberPosition = 0
                    lvl.TextPosition = 0
                    If Err.Number = 0 Then nList = nList + 1
                End If
            End If
            Err.Clear
            Set lvl = Nothing
        Next i
    Next listTemp
    On Error GoTo 0
    Debug.Print "FixHeadingIndents 归零: 样式 " & nStyle & " 个, 编号级别 " & nList & " 个"
End Sub

' 归位三个列表样式在文档中实际生效的编号位置与样式缩进
' 只遍历 doc.ListTemplates，绝不改 ListGalleries（改图库会污染本机 Word 的全局设置）
' 一律"值不同才写"：写编号级别属性会让宿主重建 w:tmpl / w:lvl@w:tplc 指纹，段落上依赖
' 旧指纹的直接 numPr 会被清掉（提升过的列表级别丢失），且编号级 w:left 每轮多加一个
' NumberPosition(482 缇 = 24.1 磅)，缩进无限增长；收敛后不再写入，两个副作用同时止住
' 比较用 Abs() > 1 的容差：宿主按整缇存值，精确相等可能永不收敛
' 过程：FixListStyleIndents
' 功能：把文档中已链接到“论文无缩序号/论文有序列表/论文无序列表”的
'       列表级别归位：无缩序号 NumberPosition=0.85cm、无文本位置、尾部空格；
'       有序/无序列表 NumberPosition=0.85cm、TextPosition=1.7cm、尾部制表符；
'       并同步有序/无序列表样式的缩进（左 1.7cm、悬挂 -0.85cm）。
Private Sub FixListStyleIndents()
    Dim doc As Document
    Dim listTemp As ListTemplate
    Dim lvl As ListLevel
    Dim objStyle As Style
    Dim i As Integer
    Dim n As Integer
    Dim bHit As Boolean
    Dim nm As String
    Dim pNum As Double
    Dim pTxt As Double
    Dim pSuff As Long
    Dim sLeft As Double
    Dim sFirst As Double
    Dim sCharFirst As Long

    Set doc = ActiveDocument
    On Error Resume Next
    For Each listTemp In doc.ListTemplates
        For i = 1 To 9
            Set lvl = listTemp.ListLevels(i)
            If Err.Number = 0 Then
                nm = lvl.LinkedStyle
                bHit = False
                Select Case nm
                    Case "论文无缩序号"
                        pNum = CentimetersToPoints(0.85)
                        pTxt = 0
                        pSuff = wdTrailingSpace
                        bHit = True
                    Case "论文有序列表"
                        pNum = CentimetersToPoints(0.85)
                        pTxt = CentimetersToPoints(1.7)
                        pSuff = wdTrailingTab
                        bHit = True
                    Case "论文无序列表"
                        pNum = CentimetersToPoints(0.85)
                        pTxt = CentimetersToPoints(1.7)
                        pSuff = wdTrailingTab
                        bHit = True
                End Select
                If bHit Then
                    If Abs(lvl.NumberPosition - pNum) > 1 Then lvl.NumberPosition = pNum
                    If Abs(lvl.TextPosition - pTxt) > 1 Then lvl.TextPosition = pTxt
                    If lvl.TrailingCharacter <> pSuff Then lvl.TrailingCharacter = pSuff
                    Err.Clear
                    Set objStyle = doc.Styles(nm)
                    If Err.Number = 0 Then
                        If nm = "论文无缩序号" Then
                            ' 无缩序号的缩进完全由编号级(NumberPosition/TextPosition)提供，样式级绝不写缩进：
                            ' 列表样式读 ParagraphFormat.FirstLineIndent 会返回编号派生值(24.1磅)而非 0，
                            ' 一旦写回(哪怕 0)就给样式 pPr 落 w:ind，触发 Word 重排清掉光标所在提升段的直接 numPr
                        Else
                            ' 编号悬挂 0.85 厘米，文字回到 1.7 厘米
                            sLeft = CentimetersToPoints(1.7)
                            sFirst = CentimetersToPoints(-0.85)
                            sCharFirst = 0
                            ' 必须先写绝对磅值再写字符单位：只写 CharacterUnit 系属性清不掉已存在的 w:left
                            With objStyle.ParagraphFormat
                                If Abs(.LeftIndent - sLeft) > 1 Then .LeftIndent = sLeft
                                If Abs(.FirstLineIndent - sFirst) > 1 Then .FirstLineIndent = sFirst
                                If .CharacterUnitLeftIndent <> 0 Then .CharacterUnitLeftIndent = 0
                                If .CharacterUnitFirstLineIndent <> sCharFirst Then .CharacterUnitFirstLineIndent = sCharFirst
                            End With
                        End If
                        If Err.Number = 0 Then n = n + 1
                    End If
                    Err.Clear
                    Set objStyle = Nothing
                End If
            End If
            Err.Clear
            Set lvl = Nothing
        Next i
    Next listTemp
    On Error GoTo 0
    Debug.Print "FixListStyleIndents 处理的列表级别数: " & n
End Sub

' 判断样式是否已经挂到某个编号级别上（对应 numbering.xml 中 w:lvl 的 w:pStyle 反向链接）
' 给三个列表样式块做门控：已链接就不要再重写图库模板的编号级别。实测重写会让宿主把该
' 级别当成新的列表模板，重新生成 w:tmpl / w:lvl@w:tplc 的 GUID；段落的直接 numPr 依赖
' tplc 指纹，指纹一变就被视为陈旧数据清掉，提升过的列表级别(如 a/b)会掉回样式级别。
' 同时编号级 w:left 每轮叠加一个 NumberPosition，缩进随执行次数无限增长。
' 只读 doc.ListTemplates（文档内实际生效的模板），绝不读写 ListGalleries
' 过程：CheckHeadingListGallery（调试用，当前未被调用）
' 功能：弹窗告知“标题 1”在轮廓编号列表库中是否存在对应的列表模板。
Private Sub CheckHeadingListGallery()
    Dim headingLevel As Integer
    Dim listTempl As ListTemplate
    
    ' 设置要检查的标题级别(1-9)
    headingLevel = 1
    
    ' 获取标题级别的列表模板(来自列表库)
    On Error Resume Next
    Set listTempl = ListGalleries(wdOutlineNumberGallery).ListTemplates(headingLevel)
    On Error GoTo 0
    
    If Not listTempl Is Nothing Then
        MsgBox "标题" & headingLevel & "在列表库中关联的列表模板存在"
        ' 可以进一步检查这个模板是否在文档中使用
    Else
        MsgBox "标题" & headingLevel & "在列表库中没有预定义的列表模板"
    End If
End Sub

' 过程：StyleExists
' 功能：判断文档中是否存在指定名称的样式（存在返回 True）。
Private Function StyleExists(ByVal StyleName As String) As Boolean
    Dim objStyle As Style
    
    On Error Resume Next
    'Try To find the style in the document
    Set objStyle = ActiveDocument.Styles(StyleName)
    StyleExists = Not (objStyle Is Nothing)
End Function

' 过程：AddMissingStyle
' 功能：确保指定样式在文档中存在并返回其对象（NewStyle）。
' 行为：- 样式不存在：新建（列表样式无法自动新建，抛 ERR_USRMSG 提示）；
'       - 样式存在且类型正确：直接返回该样式；
'       - 样式存在但类型不符：把旧样式改名为“<样式名> backupN”后新建。
' 返回：True 表示 NewStyle 可用（调用方随后重设其格式）。
Private Function AddMissingStyle(ByVal StyleName As String, ByRef StyleType As WdStyleType, ByRef NewStyle As Style) As Boolean
    Dim i As Long
    
    If Not StyleExists(StyleName) Then
        If StyleType = wdStyleTypeList Then
            'Auto-creation of list styles is Not supported in this version
            err.Raise ERR_USRMSG, , "列表样式 '" & StyleName & "' 已被删除，无法自动恢复！"
        End If
    Else
        Set NewStyle = ActiveDocument.Styles(StyleName)
        If NewStyle.Type = StyleType Then
            'Style exists And the style type is correct --> Exit
            AddMissingStyle = True
            Exit Function
        ElseIf StyleType = wdStyleTypeList Then
            'Auto-creation of list styles is Not supported in this version
            err.Raise ERR_USRMSG, , "列表样式 '" & StyleName & "' 已经被修改, 无法自动恢复！"
        Else
            'Style exists, but the style type is incorrect --> rename the existing style
            Do
                'Look For a free name
                If Not StyleExists(StyleName & " backup" & i) Then
                    Exit Do
                End If
                i = i + 1
            Loop
            'Rename the style
            ActiveDocument.Styles(StyleName).NameLocal = StyleName & " backup" & i
        End If
    End If
    'Add a New style As a copy of the normal style
    Set NewStyle = ActiveDocument.Styles.Add(StyleName, StyleType)
    NewStyle.Font = ActiveDocument.Styles(wdStyleNormal).Font
    If StyleType <> wdStyleTypeParagraph Then
        NewStyle.ParagraphFormat = ActiveDocument.Styles(wdStyleNormal).ParagraphFormat
        NewStyle.AutomaticallyUpdate = False
    End If
    AddMissingStyle = Not (NewStyle Is Nothing)
    Exit Function
End Function

' 过程：LoadCuitRibbon_RibbonFun（Ribbon 加载回调）
' 功能：Ribbon 加载时激活“CuitTab”选项卡（CheckAddIns 调用已停用）。
Public Sub LoadCuitRibbon_RibbonFun(IRibbon As IRibbonUI)
    On Error Resume Next
    IRibbon.ActivateTab ("CuitTab")
    ' CheckAddIns
End Sub

' 过程：ApplyParaStyle
' 功能：将当前选区（一个或多个段落）应用指定段落样式，并把光标折叠到
'       段落开头（方便继续输入）。
' 参数：StyleName - 样式名；BuiltInStyleID - 非 0 时按 Word 内置样式 ID 查找；
'       booMultiPara - 为 False 时多段落选区会报错（仅允许单段落）。
' 返回：成功 True；样式不存在时以 ERR_USRMSG 提示用户。
Private Function ApplyParaStyle(ByVal StyleName As String, ByVal BuiltInStyleID As Integer, ByVal booMultiPara As Boolean) As Boolean
    ' Applies a paragraph style To the current selection
    ' - If the booMultiPara flag is Not active, the Function is cancelled For multi-paragraph selections
    ' - Set the cursor To the beginning of the current paragraph
    Dim objStyle As Style
    
    On Error Resume Next
    If BuiltInStyleID <> 0 Then
        Set objStyle = ActiveDocument.Styles(BuiltInStyleID)
    Else
        Set objStyle = ActiveDocument.Styles(StyleName)
    End If
    On Error GoTo ERROR_HANDLER
    If objStyle Is Nothing Then
        err.Raise ERR_USRMSG, , "该模版中找不到预定义的段落类型 '" & StyleName & "'." & vbCrLf & _
        "请使用'模板检查恢复'按钮对其进行恢复！"
    End If
    'If objStyle <> "论文正文" Then Exit Function
    With selection
        'check whether text is highlighted
        If .Start <> .End Then
            'some text is selected
            If (.End > .Paragraphs(1).Range.End) Then
                'multiple paragraphs are selected
                If Not booMultiPara Then
                    'If Not supported, cancel
                    err.Raise ERR_USRMSG, , "该功能只能应用于一个段落!"
                End If
            End If
        End If
        .ParagraphFormat.Style = objStyle
        'collapse the selection
        .Collapse wdCollapseStart
        'go up, If the cursor is Not at the beginning of the paragraph
        If .Start > .Paragraphs(1).Range.Start Then
            .MoveUp wdParagraph, 1
        End If
    End With
    ApplyParaStyle = True
    Exit Function
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用段落样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Function

' 过程：ApplyCharStyle
' 功能：将当前选区应用指定字符样式；若没有选中文本，
'       则向左右扩展到空格/换行边界后再应用。
' 参数：StyleName - 样式名；BuiltInStyleID - 非 0 时按内置样式 ID 查找。
Private Function ApplyCharStyle(ByVal StyleName As String, ByVal BuiltInStyleID As Integer) As Boolean
    ' Applies a character style To the current selection
    ' If there is no highlighted selection, expand it, Until the Next space of paragraph is found
    Dim objStyle As Style
    
    On Error Resume Next
    If BuiltInStyleID <> 0 Then
        Set objStyle = ActiveDocument.Styles(BuiltInStyleID)
    Else
        Set objStyle = ActiveDocument.Styles(StyleName)
    End If
    On Error GoTo ERROR_HANDLER
    If objStyle Is Nothing Then
        err.Raise ERR_USRMSG, , "该模版中找不到预定义的字符类型 '" & StyleName & "'." & vbCrLf & _
        "请使用'模板检查恢复'按钮对其进行恢复！"
    End If
    If objStyle <> "论文正文" Then Exit Function
    With selection
        'If no text is highlighted, expand the selection up To the Next space Or paragraph
        If .Start = .End Then
            .MoveStartUntil " " & vbCrLf, wdBackward
            .MoveEndUntil " " & vbCrLf, wdForward
        End If
        .Style = objStyle
    End With
    ApplyCharStyle = True
    Exit Function
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用字符样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Function

' 过程：MakeStandard_RibbonFun（Ribbon：应用正文样式）
' 功能：把选区恢复为“论文正文”默认格式：
'       - 字体（名称/斜体/加粗）与段落样式定义不一致，或仅选中段落内部分文字时，
'         调用 ApplyCharStyle 清除字符级格式；
'       - 否则把选区各段应用“论文正文”样式（首段已是该样式时改为清字符格式）。
'       处理结束后恢复原选区。
Public Sub MakeStandard_RibbonFun(control As IRibbonControl)
    ' 1. Different styles selected -> apply the default paragraph style
    ' 2. The font is Not the paragraph standard -> apply the default character format
    ' 3. Part of a paragraph selection -> apply the default character format
    ' 4. All other cases: apply the default paragraph style, If Not yet present. If present, apply the default character format
    ' The default paragraph format can be "p1a" Or "normal", depending from the context
    Dim ur As UndoRecord
    Dim booApplyCharFormat As Boolean
    Dim objFirstPara As Paragraph
    Dim objRangeSave As Range
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用正文样式"
    If selection.ParagraphFormat.Style Is Nothing Then
        booApplyCharFormat = False
    ElseIf (selection.Font.name <> selection.ParagraphFormat.Style.Font.name) Or _
            (selection.Font.Italic <> selection.ParagraphFormat.Style.Font.Italic) Or _
            (selection.Font.Bold <> selection.ParagraphFormat.Style.Font.Bold) Then
        booApplyCharFormat = True
    ElseIf selection.Start = selection.End Then
        booApplyCharFormat = False
    ElseIf InStr(1, selection.text, Chr(13)) = 0 Then
        booApplyCharFormat = True
    Else
        booApplyCharFormat = False
    End If
    Set objRangeSave = selection.Range
    If booApplyCharFormat Then
        ApplyCharStyle "论文正文", 0
    Else
        'NormalSpacing control
        'Separate the first paragraph
        Set objFirstPara = selection.Paragraphs(1)
        If objFirstPara Is Nothing Then err.Raise ERR_CANCEL
        'If more than one paragraph is selected, first format the rest of the selection
        If selection.End > objFirstPara.Range.End Then
            selection.MoveStart wdParagraph, 1
            ApplyParaStyle "论文正文", 0, True
        End If
        objFirstPara.Range.Select
        If selection.Style = ActiveDocument.Styles("论文正文").NameLocal Then
            ApplyCharStyle "论文正文", 0
        Else
            ApplyParaStyle "论文正文", 0, True
        End If
    End If
    Application.ScreenRefresh
    ur.EndCustomRecord
    
    objRangeSave.Select
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "应用正文样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：MakeProgCode_RibbonFun（Ribbon：源代码）
' 功能：将选中的段落应用“论文程序代码”样式。
Public Sub MakeProgCode_RibbonFun(control As IRibbonControl)
    Dim ur As UndoRecord
    
    On Error Resume Next
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用源代码样式"
    ApplyParaStyle "论文程序代码", 0, True
    Application.ScreenRefresh
    ur.EndCustomRecord
End Sub

' 过程：OpenCrossReferenceDialog（调试用，当前未被调用）
' 功能：尝试打开 Word 内置“交叉引用”对话框并预填引用类型/条目。
Sub OpenCrossReferenceDialog()
    '未使用
    With Application.Dialogs(wdDialogInsertCrossReference)
        ' 设置默认参数（可选）
        .ReferenceType = "图"  ' 引用类型：标题、书签、脚注等
        '        SendKeys "%r{down 1}", True
        '        .ReferenceKind = wdNumberRelativeContext
        '        SendKeys "%h", True
        .ReferenceItem = "图1-2 论文结构图"
        .Show
    End With
End Sub

' 过程：CheckAddIns（当前调用已注释）
' 功能：遍历已加载模板，检测是否安装了 MathType 或 AxMath，
'       结果写入全局变量 mathTypeFound / axMathFound。
Private Sub CheckAddIns()
    '检查MathType和AxMath是否安装了
    Dim addInTemplate As Template
    
    On Error Resume Next
    mathTypeFound = False
    axMathFound = False
    
    For Each addInTemplate In Application.Templates
        If InStr(1, addInTemplate.name, "AxMath", vbTextCompare) > 0 Then
            axMathFound = True
            Exit For
        ElseIf InStr(1, addInTemplate.name, "MathType", vbTextCompare) > 0 Then
            mathTypeFound = True
            Exit For
        End If
    Next
End Sub

' 过程：NestedField（实验代码，当前未被调用）
' 功能：试验在 MACROBUTTON 域内嵌套 SEQ 域（AMEqn / AMChap / 表）的写法。
Sub NestedField()
    ' 未使用
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    
    selection.TypeText "图"
    Set currentRange = selection.Range
    With ActiveDocument
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "MACROBUTTON AMMPlaceRM \* MERGEFORMAT -", False) '创建空白域，并写入域代码
        Set aRange = .Range(aField.Code.End - 2, aField.Code.End - 2)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "SEQ AMEqn \h \* MERGEFORMAT", False) '在aRange对象位置插入域
        Set aRange = .Range(aField.Code.End - 2, aField.Code.End - 2)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "SEQ AMChap \c \* Arabic \* MERGEFORMAT", False) '在aRange对象位置插入域
        Set aRange = .Range(aField.Code.End - 1, aField.Code.End)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "SEQ 表 \* ARABIC \s 1", False) '在aRange对象位置插入域
        aField.Update '更新域，效果等同于显示域结果
    End With
    selection.TypeText " "
End Sub

' 过程：ToggleFieldCode（调试工具，当前未被调用）
' 功能：更新全部域并切换域代码显示。
Sub ToggleFieldCode()
    ' 未使用
    ActiveDocument.Fields.Update
    ActiveDocument.Fields.ToggleShowCodes
End Sub

' 过程：FindListTemplateLinkedToHeading（调试工具，当前未被调用）
' 功能：在文档列表模板中查找链接到“标题 1”样式的模板，并弹窗显示其名称与位置。
Sub FindListTemplateLinkedToHeading()
    ' 未使用
    Dim doc As Document
    Dim listTemp As ListTemplate
    Dim lvl As ListLevel
    Dim targetStyleName As String
    Dim foundTemplate As ListTemplate
    Dim listTempIdx As Integer
    Dim listLvlIdx As Integer
    
    Set doc = ActiveDocument
    listTempIdx = 0
    listLvlIdx = 0
    targetStyleName = "标题 1" ' 替换为需要查找的标题样式名
    
    ' 遍历所有列表模板
    For Each listTemp In doc.ListTemplates
        listTempIdx = listTempIdx + 1
        ' 检查每个列表层级是否链接到目标样式
        listLvlIdx = 0
        For Each lvl In listTemp.ListLevels
            listLvlIdx = listLvlIdx + 1
            If lvl.LinkedStyle = targetStyleName Then
                Set foundTemplate = listTemp
                Exit For
            End If
        Next lvl
        If Not foundTemplate Is Nothing Then Exit For
    Next listTemp
    
    ' 输出结果
    If Not foundTemplate Is Nothing Then
        MsgBox "标题样式 """ & targetStyleName & """ 链接到列表模板: " & foundTemplate.name, vbInformation, C_TITLE
        MsgBox "listTempIdx: " & listTempIdx & "listLvlIdx: " & listLvlIdx, vbInformation, C_TITLE
    Else
        MsgBox "未找到链接到样式 """ & targetStyleName & """ 的列表模板。", vbExclamation, C_TITLE
    End If
End Sub

' 过程：TestStyle（调试工具，当前未被调用）
' 功能：弹窗显示文档第一个列表模板的名称。
Sub TestStyle()
    ' 未使用
    Dim StyleName As String
    'StyleName = "论文题目"
    'MsgBox "样式'" & StyleName & "'" & StyleExists(StyleName), vbOKOnly, C_TITLE
    'MsgBox "列表名称：" & ActiveDocument.Styles("标题 1").ListTemplate.name, vbOKOnly, C_TITLE
    '    For Each lt In ListGalleries(wdOutlineNumberGallery).ListTemplates
    '        MsgBox lt.name
    '    Next lt
    
    MsgBox "name: " & ActiveDocument.ListTemplates(1).name, vbInformation, C_TITLE
End Sub

' 过程：ListAllBookmarks（调试工具，当前未被调用）
' 功能：新建文档，列出当前文档全部书签的名称与位置文本。
Sub ListAllBookmarks()
    ' 未使用
    Dim bm As bookmark
    Dim i As Integer
    Dim doc As Document
    
    Set doc = ActiveDocument
    i = 1
    
    ' 创建新文档显示结果
    Dim newDoc As Document
    Set newDoc = Documents.Add
    newDoc.content.text = "文档中共有 " & doc.Bookmarks.Count & " 个书签：" & vbCrLf & vbCrLf
    
    ' 列出所有书签
    For Each bm In doc.Bookmarks
        newDoc.content.InsertAfter i & ". 书签名称: " & bm.name & vbCrLf
        newDoc.content.InsertAfter "   位置文本: " & bm.Range.text & vbCrLf & vbCrLf
        i = i + 1
    Next bm
    
    ' 格式化输出文档
    newDoc.content.Paragraphs.Format.SpaceAfter = 0
    newDoc.Range(0, 0).Select
End Sub

'***** Purpose *************************************************************
'
' Comfortably insert cross references in MSWord
'
'***************************************************************************

'***** Useage **************************************************************
'
' 1) Put the cursor To the location in the document where the
'    crossreference shall be inserted,
'    Then press the keyboard shortcut.
'    A temporary bookmark is inserted
'    (If their display is enabled, grey square brackets will appear).
' 2) Move the cursor To the location To where the crossref shall point.
'    Supported are:
'    * Bookmarks
'        e.g. "[42]" (bibliographic reference)
'    * Headlines
'    * Subtitles of Figures, Abbildungen, Tables, Tabellen, etc.
'        (preferably these should be realised via { SEQ Table} etc.)
'        Examples:
'            - { SEQ Figure}: "Figure 123", "Figure 12-345"
'            - { SEQ Table} : "Table 123", "Table 12-345"
'            - { SEQ Ref}   : "[42]"
'    * More of the above can be configured, see below.
'    Hint: Recommendation For large documents: use the navigation pane
'          (View -> Navigation -> Headlines) To quickly find the
'          destination location.
'    Hint: Cross references To hidden text are Not possible
'    Hint: The macro may fail trying To cross reference To locations that
'          have heavily been edited (deletions / moves) While
'          "track changes" (markup mode) was active.
' 3) Press the keyboard shortcut again.
'    The cursor will jump back To the location of insertion
'    And the crossref will have been inserted. Done!
' 4) Additional Function:
'    Positon the cursor at a cross reference field
'    (If you have configured chained cross reference fields,
'    put the cursor To the last field in the chain).
'    Press the keyboard shortcut.
'    - The field display toggles To the Next configured option,
'      e.g. from "see Chapter 1" To "cf. Introduction".
'    - Subsequently added cross references will use the latest format
'      (persistent Until Word is exited).
'
'    You can configure multiple options on how the cross references
'    shall be inserted,
'       e.g. As "Figure 12" Or "Figure 12 - Overview" etc..
'    See below under "=== Configuration" on how
'    To modify the default configuration.
'    Once configured, you can toggle between the different options
'    one after the other As follows:
'    - put the cursor inside a cross reference field, Or immediately
'      behind it (it is generally recommended To Set <Field shading>
'      To <Always> (see https://wordribbon.tips.net/T006107_Controlling_Field_Shading.html)
'      in order To have fields highlighted by grey background.
'    - press the keyboard shortcut
'    - that field toggles its display To be according To the Next option
'    - the current selection is remembered For subsequent
'      cross reference inserts (persistent Until closure of Word)
'
'***************************************************************************

' ============================================================================================
'
' === Main code / entry point
'
' ============================================================================================
' 过程：InsertCrossReference_RibbonFun（Ribbon：插入交叉引用）
' 功能：调用 InsertCrossReference_ 完成交叉引用的插入或显示格式切换；
'       随后把光标前移 1 个字符检查是否落在 REF 域上，是则清除该域的直接
'       格式并套用“论文正文”样式，使引用外观与正文保持一致。
Public Sub InsertCrossReference_RibbonFun(control As IRibbonControl)
    'Private Sub test_InsertCrossReference()
    Dim rng As Range
    
    Call InsertCrossReference_
    
    ' 消除交叉引用的格式，使其和论文正文样式一直并更新
    Set rng = selection.Range
    If rng.Start > 0 Then
        rng.MoveStart wdCharacter, -1
        If rng.Fields.Count > 0 Then
            rng.Fields(1).Select
            selection.ClearFormatting
            selection.Style = ActiveDocument.Styles("论文正文")
            selection.Collapse Direction:=wdCollapseEnd
        Else
            rng.MoveStart wdCharacter, 1
        End If
    End If
End Sub

' 过程：InsertCrossReference_
' 功能：分两步（同键切换激活）的交叉引用插入/格式切换主过程：
'       第 1 次触发：若光标不在 REF 域内，在当前位置添加临时书签 tempforInsert
'                   并进入插入模式；此时把光标移到目标元素处等待再次触发。
'       第 2 次触发：识别目标元素类型（列表编号项、标题、SEQ 题注、书签），
'                   计算其在 Word 交叉引用表中的索引，回到书签位置按当前
'                   配置选项插入 REF/PAGEREF 域，并删除临时书签。
'       光标在已有 REF/PAGEREF 域内时：切换该引用在配置选项间的显示格式。
' 说明：配置串 cfgHeadline / cfgBookmark / cfgFigureTE 可在本过程上部修改；
'       若存在 UF_PreferenceMgr 用户窗体则优先从注册表中读取配置。
Function InsertCrossReference_(Optional isActiveState As Variant)
    ' Preparation:
    ' 1) Make sure, the following References are ticked in the VBA editor:
    '       - Microsoft VBScript Regular Expressions 5.5
    '    How To Do it: https://www.datanumen.com/blogs/add-object-library-reference-vba/
    '    Since 200902, this is no longer necessary.
    ' 2) Put this macro code in a VBA module in your document Or document template.
    '    It is recommended To put it into <normal.dot>,
    '    Then the functionality is available in any document.
    ' 3) Assign a keyboard shortcut To this macro (recommendation: Alt+Q)
    '    This works like this (in Office 2010):
    '      - File -> Options -> Adapt Ribbon -> Keyboard Shortcuts: Modify...
    '      - Select from Categories: Macros
    '      - Select form Macros: [name of the Macro]
    '      - Assign keyboard shortcut...
    ' 4) Alternatively To 3) Or in addition To the shortcut, you can assign this
    '    macro To the ribbon button "Insert -> CrossReference".
    '    However, Then you will Not be able any more To access Word's dialog
    '    For inserting cross references.
    '      To assign this Sub To the ribbon button "Insert -> CrossReference",
    '      just rename this Sub To "InsertCrossReference" (without underscore).
    '      To de-assign, re-rename it To something like
    '      "InsertCrossReference_" (With underscore).
    '
    ' Revision History:
    ' 151204 Beginn der Revision History
    ' 160111 Kann jetzt auch umgehen mit Numerierungen mit Bindestrich ?la "Figure 1-1"
    ' 160112 Jetzt auch Querverweise m鰃lich auf Dokumentenreferenzen ?la "[66]" mit Feld " SEQ Ref "
    ' 160615 Felder werden upgedatet falls n鰐ig
    ' 180710 Support f黵 "Nummeriertes Element"
    ' 181026 Generischerer Code f黵 Figure|Table|Abbildung
    ' 190628 New Function: toggle To insert numeric Or text references ("\r")
    ' 190629 Explanations And UI changed To English
    ' 190705 More complete And better configurable inserts
    ' 190709 Expanded configuration possibilities due To text sequences
    ' 200901 Function <IsInArray()> can cope With empty arrays
    ' 200902 Late binding is used To reference the RegExp-library ()
    ' 201112 Support For the \#0 switch
    
    Static isActive As Boolean ' remember whether we are in insertion mode
    Static cfgPHeadline As Integer ' ptr To current config For Headlines
    Static cfgPBookmark As Integer ' ptr To current config For Bookmarks
    Static cfgPFigureTE As Integer ' ptr To current config For Figures, Tables, ...
    
    Dim paramRefType As Variant ' type of reference (WdReferenceType)
    Dim paramRefKind As Variant ' kind of reference (WdReferenceKind)
    Dim paramRefText As Variant ' content of the field
    Dim novbCrLf As String ' dito, but w/o trailing CrLf
    Dim paramRefRnge As Range                ' range containing the reference
    Dim paramRefReal As String ' which of the three configurations
    
    Dim storeTracking As Variant ' temporarily remember the status of "TrackRevisions"
    Dim prompt As String ' text For msgbox
    Dim response        As Variant              ' user's response To msgbox
    Dim lastpos As Variant
    Dim retry           As Boolean
    Dim found As Boolean
    Dim Index As Variant
    Dim linktype As Variant
    Dim searchstring As String
    Dim allowed As Boolean
    Dim SEQLettering As String
    Dim SEQCategory As String
    Dim Codetext As String
    
    ' ============================================================================================
    ' === Configuration
    ' (This is the (default) configuration that was used before there was any Preference Management.
    '  We leave this in the code To still be able To run InsertCrossReference
    '  without Preference Management.)
    ' The following defines how the crossreferences are inserted.
    ' You may reconfigure according To your preferences. Or just use the defined defaults.
    '
    ' For a basic understanding, it is helpful To know the hierarchy of configurations:
    '   configurations
    '       options
    '           parts
    '               switches
    '
    ' There are three configurations according To the three types of fields:
    '   cfgHeadline For Headlines
    '   cfgBookmark For Bookmark
    '   cfgFigureTE For Figures/Tables/Equations/...
    '
    ' For each configuration, multiple options can be configured.
    ' These are the options between which you can toggle. Accordingly, a certain reference
    ' would be displayed e.g As
    '    Figure 1 - System overview
    '    Figure 1
    '    System overview
    '    ...
    '
    ' Each option can have multiple parts, where parts are
    '   either Field code sequences          (example: <REF \h \r>)
    '   Or     text       sequences          (example: <see chapter >).
    ' Text sequences must be enclosed in <'> (example: <' - '>).
    ' The <? is used To represent a non-breaking space.
    '
    ' Each Field code sequence can have multiple switches (example: <\h \r>).
    '
    '
    ' When Word is started, the configurations always default To the first option.
    ' When you toggle, you switch To the Next option of the configuration. After the last defined
    ' option, the first reappears. Toggling applies To the selected type of fields only,
    ' thus there are three independent toggles For Headlines, Bookmarks And FigureTEs.
    ' After toggling, the selected option is remembered For subsequent inserts of the
    ' respective type. The memory is persistent Until Word is closed.
    ' The individual options are defined in the configuration string, one after the other,
    ' seperated by the sign <|>.
    '
    ' The meaning of the individual switches is similar To the switches of Word's {REF} field:
    '   Main switches:
    '     <REF>,<R>     element's name
    '     <PAGEREF>,<P> insert pagenumber instead of reference
    '     <' '>         text sequence, allows To combine cross references To things like
    '                   <(see chapter 32 on page 48 BELOW)>
    '   Modifier switches:
    '     <\r>          Number instead of text
    '     <\p>          insert <above> Or <below> (Or whatever it is in your local language)
    '     <\n>          no context                              (Not applicable To cfgFigure)
    '     <\w>          full context                            (Not applicable To cfgFigure)
    '     <\c>          combination of category + number + text (Not applicable To cfgBookmark)
    '     <\h>          insert the cross reference As a hyperlink
    '
    '
    Dim cfgHeadline As String ' configurations For Headlines
    Dim cfgBookmark As String ' configurations For Bookmarks
    Dim cfgFigureTE As String ' configurations For Figures, Tables, ...
    
    ' Configuration For Headlines:
    cfgHeadline = "R \r  |REF |R \r '??R  |'(see chapter 'R \r' on page 'PAGEREF')'|R \r ' on p.?PAGEREF|R \p       "
    '             "number|text|number?皌ext| (see chapter  XX    on page YY       ) |number on p.癤X      |above/below"
    '
    ' Configuration For Bookmarks:
    cfgBookmark = "R    |PAGEREF|R \p       |R  ' (see? R \p    ')'"
    '             "text |pagenr |above/below|text (see癮bove/below) "
    '
    ' Configuration For Figures, Tables, Equations, ...:
    '    cfgFigureTE = "R \r     |R \r    '??R  |R   |P     |R \p       |R \c            |R \#0 "
    '             "Figure xx|Figure xx - desc|desc|pagenr|above/below|Figure xxTabdesc|xx    "
    
    ' Favourite configuration of User1:
    '    cfgHeadline = "R \r|'chapter? R \r|R \r'??R"     ' number | text | number - text
    '    cfgBookmark = "R"                                   ' text   | pagenumber
    cfgFigureTE = "R \r" ' Fig XX | description | combi
    
    ' Here you can define additional default parameters which shall generally be appended:
    ' Here we define
    '   - that cross references shall always be inserted As hyperlinks
    '   - that the /* MERGEFORMAT switch shall be Set
    Dim cfgHeadlineAddDefaults As String ' additional default switches For Headlines
    Dim cfgBookmarkAddDefaults As String ' additional default switches For Bookmarks
    Dim cfgFigureTEAddDefaults As String ' additional default switches For Figures, Tables, ...
    
    cfgHeadlineAddDefaults = "\h \* MERGEFORMAT "
    cfgBookmarkAddDefaults = "\h \* MERGEFORMAT "
    '    cfgFigureTEAddDefaults = "\h \* MERGEFORMAT "
    cfgFigureTEAddDefaults = "\h "
    '
    ' Define here the subtitles that shall be recognised. Add more As you wish:
    Const subtitleTypes = "Figure|Fig.|Abbildung|Abb.|Table|Tab.|Tabelle|Equation|Eq.|Gleichung"
    '
    ' Use regex-Syntax To define how To determine subtitles from headers:
    ' ("? is a special character that will be replaced With the above <subtitleTypes>.)
    Const subtitleRecog = "((^(?)([\s\xa0]+)([-\.\d]+):?([\s\xa0]+)(.*))"
    ' Above example:
    '   To be recognised As a subtitle the string
    '      - must start With one of the keywords in <subtitlTypes>
    '      - be followed by one Or more of (whitespaces Or character xa0=160=&nbsp;)
    '      - be followed by one Or more digits Or dots Or minuses (Or any combination thereof)
    '      - be followed by zero Or one colon
    '      - be followed by one Or more of (whitespaces Or character xa0=160=&nbsp;)
    '      - be followed by zero Or more additional characters
    '
    ' === End of Configuration
    ' ============================================================================================
    
    Dim ur As UndoRecord
    
    ' === Is there a Preference Management?
    ' We want To be able To use this routine With And without a PreferenceMgr, thus:
    Dim tmpVal As String
    Dim obj As Object
    Dim Config As Object
    Set Config = CreateObject("Scripting.Dictionary")
    
    Set obj = Nothing
    On Error Resume Next
    Set obj = UserForms.Add("UF_PreferenceMgr")
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入交叉引用"
    
    If obj Is Nothing Then
        ' === There is *no* Preference Management.
        ' === Read hard-coded configuration from above into variables ============================
        '        cfgHeadline = Replace(cfgHeadline, "?, Chr(160))
        '        cfgHeadline = AddDefaults(cfgHeadline, cfgHeadlineAddDefaults)
        '        cfgBookmark = Replace(cfgBookmark, "?, Chr(160))
        '        cfgBookmark = AddDefaults(cfgBookmark, cfgBookmarkAddDefaults)
        '        cfgFigureTE = Replace(cfgFigureTE, "?, Chr(160))
        '        cfgFigureTE = AddDefaults(cfgFigureTE, cfgFigureTEAddDefaults)
        '        cfgAHeadline = Split(CStr(cfgHeadline), "|")
        '        cfgABookmark = Split(CStr(cfgBookmark), "|")
        '        cfgAFigureTE = Split(CStr(cfgFigureTE), "|")
        
        ' === Chapters:
        tmpVal = Replace(cfgHeadline, "?", Chr(160))
        tmpVal = AddDefaults(tmpVal, cfgHeadlineAddDefaults)
        Config("cfgCrRf_Ch_FormatA") = Split(CStr(tmpVal), "|")
        
        ' === Bookmarks:
        tmpVal = Replace(cfgBookmark, "?", Chr(160))
        tmpVal = AddDefaults(tmpVal, cfgBookmarkAddDefaults)
        Config("cfgCrRf_BM_FormatA") = Split(CStr(tmpVal), "|")
        
        ' === Figures, Tables, Equations, ...:
        tmpVal = Replace(cfgFigureTE, "?", Chr(160))
        tmpVal = AddDefaults(tmpVal, cfgFigureTEAddDefaults)
        Config("cfgCrRf_ST_FormatA") = Split(CStr(tmpVal), "|")
        Config("cfgCrRf_ST_KeyWd") = Split(subtitleTypes, "|")
        Config("cfgCrRf_ST_KeyRx") = subtitleRecog
        
    Else
        ' === There *is* Preference Management.
        ' Let him Do his initialisations:
        Call obj.doInit
        
        ' === Read configuration from registry into variables ====================================
        Dim arry() As Variant
        arry = obj.GetConfigValues()
        
        Dim i As Long
        Dim theNam As String
        Dim theVal As String
        Dim varNam As String
        Dim doSplit As Boolean
        Dim withBlanks As Boolean
        For i = 0 To UBound(arry, 2)
            If arry(1, i) = False Then
                MsgBox "Missing registry Setting <" & arry(0, i) & ">. Using default value.", vbOKOnly + vbExclamation, "Registry error"
                Stop ' Not yet implemented
            Else
                theNam = CStr(arry(0, i))
                If theNam Like "*KeyWd" Then
                    withBlanks = False
                Else
                    withBlanks = True
                End If
                theVal = Replace(strPrepare(CStr(arry(1, i)), withBlanks), Chr(13), "|")
                
                Select Case True
                    Case theNam Like "*AddDf"
                        tmpVal = AddDefaults(tmpVal, theVal)
                        varNam = "cfg" & rgex(theNam, "(.*_.*)_", "$1") & "_FormatA"
                        doSplit = True
                    Case theNam Like "*MainS"
                        ' store only temporarily - the real storing is done when the additional defaults follow
                        tmpVal = theVal
                        varNam = ""
                        doSplit = False
                    Case theNam Like "*_KeyWd"
                        tmpVal = theVal
                        varNam = "cfg" & theNam
                        doSplit = True
                    Case Else
                        tmpVal = theVal
                        varNam = "cfg" & theNam
                        doSplit = False
                End Select
                If varNam <> "" Then
                    'Debug.Print
                    'Debug.Print varNam
                    'Debug.Print tmpVal
                    If doSplit = False Then
                        Config(varNam) = tmpVal
                    Else
                        Config(varNam) = Split(CStr(tmpVal), "|")
                    End If
                End If
            End If
        Next
    End If
    
    ActiveWindow.View.ShowFieldCodes = False
    
    'Debug.Print cfgPHeadline
    ' Where To insert the XRef:
    ' ============================================================================================
    ' === Check If we are in Insertion-Mode Or Not ===============================================
    ' === 模式判断：isActive=False 表示尚未进入插入模式（第 1 次触发） ===
    If Not (isActive) Then
        ' ========================================================================================
        ' ===== We are Not in Insertion-Mode!  ==> just remember the position To jump back later
        If ActiveDocument.Bookmarks.Exists("tempforInsert") Then
            ActiveDocument.Bookmarks.item("tempforInsert").Delete
        End If
        
        ' Special Function: If the cursor is inside a wdFieldRef-field, Then
        ' - toggle the display among the configured options
        ' - remember the New status For future inserts.
        ' 若光标位于已有 REF/PAGEREF 域内，则按其当前格式切换到配置中的下一选项并退出
        Index = CursorInField(selection.Range) ' would fail, If .View.ShowFieldCodes = True
        If Index <> 0 Then
            ' ====================================================================================
            ' ===== Toggle display:
            Dim myOption As String
            Dim myRefType As Integer
            Dim fText0 As String '
            Dim fText2 As String ' Refnumber
            Dim Element As Variant
            Dim needle As String
            Dim optionstring As String
            Dim idx As Integer
            
            ' == Read And clean the code from the field:
            fText0 = ActiveDocument.Fields(Index).Code ' Original
            fText2 = fText0
            fText2 = Replace(fText2, "PAGE", "")        ' change from PAGEREF To REF
            fText2 = regEx(fText2, "REF\s+(\S+)")       ' Get the reference-name
            needle = Replace(Config("cfgCrRf_ST_KeyRx"), "?", Join(Config("cfgCrRf_ST_KeyWd"), "|"))
            
            Select Case True
                    ' == It is a subtitle:
                Case Left(fText2, 4) = "_Ref" And isSubtitle(fText2, needle)
                    myRefType = wdRefTypeNumberedItem
                    'Debug.Print "Subtitle:", cfgPFigureTE, myOption
                    idx = MultifieldDelete(Config("cfgCrRf_ST_FormatA"), cfgPFigureTE, fText0, Index, needle, True)
                    If idx = -1 Then Exit Function
                    
                    cfgPFigureTE = (idx + 1) Mod (UBound(Config("cfgCrRf_ST_FormatA")) + 1)
                    myOption = Config("cfgCrRf_ST_FormatA")(cfgPFigureTE)
                    Application.StatusBar = "New Cross reference format For Subtitles: <" & myOption & ">."
                    
                    paramRefText = ActiveDocument.Bookmarks(fText2).Range.Paragraphs(1).Range.text
                    ' Call MultifieldDelete(Config("cfgCrRf_ST_FormatA"), cfgPFigureTE, fText0, Index, needle, True)
                    paramRefType = RegExReplace(paramRefText, needle, "$2")
                    found = getXRefIndex(paramRefType, CleanHidden(ActiveDocument.Bookmarks(fText2).Range.Paragraphs(1).Range), Index)
                    Call InsertCrossRefs(1, myOption, paramRefType, Index, , True)
                    
                    ' == It is a headline:
                Case Left(fText2, 4) = "_Ref"
                    myRefType = wdRefTypeHeading
                    'Debug.Print "Headline:", cfgPHeadline, myOption
                    idx = MultifieldDelete(Config("cfgCrRf_Ch_FormatA"), cfgPHeadline, fText0, Index)
                    If idx = -1 Then Exit Function
                    
                    cfgPHeadline = (idx + 1) Mod (UBound(Config("cfgCrRf_Ch_FormatA")) + 1)
                    myOption = Config("cfgCrRf_Ch_FormatA")(cfgPHeadline)
                    Application.StatusBar = "New Cross reference format For Headlines: <" & myOption & ">."
                    Call InsertCrossRefs(2, myOption, myRefType, Index, fText2, True)
                    
                    ' == It is a bookmark:
                Case Else
                    myRefType = wdRefTypeBookmark
                    'Debug.Print "Bookmark:", cfgBookmark, myOption
                    idx = MultifieldDelete(Config("cfgCrRf_BM_FormatA"), cfgPBookmark, fText0, Index)
                    If idx = -1 Then Exit Function
                    
                    cfgPBookmark = (idx + 1) Mod (UBound(Config("cfgCrRf_BM_FormatA")) + 1)
                    myOption = Config("cfgCrRf_BM_FormatA")(cfgPBookmark)
                    Application.StatusBar = "New Cross reference format For Bookmarks: <" & myOption & ">."
                    
                    'debug.print rgex(Trim(fText0), "(REF|PAGEREF)\s+(\S+)", "$2")
                    Call InsertCrossRefs(2, myOption, myRefType, fText2, fText2, True)
            End Select
            Exit Function ' Finished changing the display of the reference.
            
        Else
            ' ====================================================================================
            ' ===== Insert temporary Bookmark:
            ' Remember the current position within the document by putting a bookmark there:
            ' 首次触发：用临时书签记住插入位置，进入插入模式，等待第 2 次触发
            ActiveDocument.Bookmarks.Add name:="tempforInsert", Range:=selection.Range
            isActive = True ' remember that we are in Insertion-Mode
            '            Call RibbonControl.setAButtonState("BtnTCrossRef", True)
        End If
        
        ' Stelle, wo die zu referenzierende Stelle ist
    Else
        ' ================================
        ' ===== We ARE in Insertion-Mode! ==> jump back To bookmark And insert the XRef
        '        Call RibbonControl.setAButtonState("BtnTCrossRef", True)    ' Though the user has toggled the button, we still want it To be pressed
        
        ' ===== Find out the type of the element To cross-reference To.
        '       It could be a Headline, Figure, Bookmark, ...
        paramRefType = ""
        ' 第 2 次触发：根据光标所在段落的列表类型判断要引用的元素类型
        Select Case selection.Paragraphs(1).Range.ListFormat.ListType
            Case wdListSimpleNumbering ' bullet lists, numbered Elements
                paramRefType = wdRefTypeNumberedItem
                paramRefKind = wdNumberRelativeContext
                paramRefText = selection.Paragraphs(1).Range.ListFormat.ListString & _
                " " & Trim(selection.Paragraphs(1).Range.text)
                paramRefText = Replace(paramRefText, Chr(13), "")
                found = getXRefIndex(paramRefType, paramRefText, Index)
                
            Case wdListOutlineNumbering ' Headlines
                paramRefType = wdRefTypeHeading
                ' The following two lines of code fix a strange behaviour of Word (Bug?),
                '    see http://www.office-forums.com/threads/word-2007-insertcrossreference-wrong-number.1882212/#post-5869968
                paramRefType = wdRefTypeNumberedItem
                paramRefReal = "Headline"
                paramRefKind = wdNumberRelativeContext
                ' paramRefText = Selection.Paragraphs(1).Range.ListFormat.ListString
                ' Sometimes (probably in documents where things have been deleted With track changes), the command
                '    Selection.Paragraphs(1).Range.ListFormat.ListString
                ' doesn't work correctly. Therefore, we Get the numbering differently:
                Dim oDoc As Document
                Dim oRange As Range
                Set oDoc = ActiveDocument
                Set oRange = oDoc.Range(Start:=selection.Range.Start, End:=selection.Range.End)
                'Debug.Print oRange.ListFormat.ListString
                paramRefText = oRange.ListFormat.ListString
                found = getXRefIndex(paramRefType, paramRefText, Index)
                
            Case wdListNoNumbering ' SEQ-numbered items, Bookmarks And Figure/Table/Equation/...
                'paramRefText = Trim(Selection.Paragraphs(1).Range.text)
                Set paramRefRnge = selection.Paragraphs(1).Range
                paramRefText = Trim(paramRefRnge.text)
                With selection.Paragraphs(1)
                    ' There could be different fields. We look For the first of type <wdFieldSequence>:
                    For i = 1 To .Range.Fields.Count
                        If .Range.Fields(i).Type = wdFieldSequence Then
                            Exit For
                        End If
                    Next
                    If i > .Range.Fields.Count Then
                        paramRefType = ""
                        found = False
                        GoTo trybookmark
                    End If
                    Codetext = UnCAPS(.Range.Fields(i).Code)
                    If ((Left(Codetext, 8) = " SEQ Ref") And _
                            (.Range.Bookmarks.Count = 1)) Then
                        ' == a) SEQ-numbered item, a bibliographic reference ?la <[32] Jackson, 1939, page 37>:
                        paramRefType = wdRefTypeBookmark
                        paramRefKind = wdContentText
                        paramRefReal = "Bookmark"
                        paramRefText = .Range.Bookmarks(1).name
                        found = getXRefIndex(paramRefType, paramRefText, Index)
                    Else
                        ' Bookmark Or Figure/Table/Equation/...
                        ' Get the Lettering:
                        paramRefRnge.End = paramRefRnge.Fields(i).result.End
                        SEQLettering = Trim(paramRefRnge.text)
                        ' *) Hyphen in something like "Figure 1-2" is strangely chr(30), thus this correction:
                        SEQLettering = Replace(SEQLettering, Chr(30), "-")
                        'SEQLettering = Replace(SEQLettering, Chr(160), "")
                        ' Get the category:
                        Set paramRefRnge = selection.Paragraphs(1).Range
                        ' Extract the Category, e.g. in " SEQ Fig. \* ARABIC" that is "Fig.":
                        'SEQCategory = Trim(paramRefRnge.Fields(i).Code.Words(3))
                        SEQCategory = regEx(paramRefRnge.Fields(i).Code, "\S+\s+(\S+)")
                        
                        ' Try To insert it As a Figure/Table/...
                        ' == b) Figure/Table/...
                        paramRefReal = "FigureTE"
                        paramRefType = SEQCategory
                        paramRefKind = wdOnlyLabelAndNumber
                        found = getXRefIndex(paramRefType, SEQLettering, Index)
                        
trybookmark:
                        If found = False Then
                            ' OK, it was Not a Figure/Table/Equation/...
                            ' Let's check If we are in a bookmark:
                            
                            ' Bookmarks can overlap. Therefore we need an iteration.
                            ' For user experience, it is best If we Select the innermost bookmark (= the shortest):
                            Dim bname As String
                            Dim bmlen As Variant
                            Dim bmlen2 As Long
                            bmlen = ""
                            For Each Element In selection.Bookmarks
                                bmlen2 = Len(Element.Range.text)
                                If bmlen2 < bmlen Or bmlen = "" Then
                                    bname = Element.name
                                    bmlen = Len(Element.Range.text)
                                End If
                            Next
                            If bmlen <> "" Then
                                ' == c) bookmark
                                paramRefReal = "Bookmark"
                                paramRefType = wdRefTypeBookmark
                                paramRefText = bname
                                found = getXRefIndex(paramRefType, paramRefText, Index)
                            End If
                        End If
                    End If
                End With
            Case Else ' Everything Else
                ' nothing To Do
        End Select ' Now we know what element it is
        
        ' ===== Check, If we can cross-reference To this element:
cannot:
        If paramRefType = "" Then
            ' Sorry, we cannot...
            prompt = "无法在此处插入交叉引用。" & vbNewLine & "请尝试在其他位置插入交叉引用，或者取消。"
            response = MsgBox(prompt, 1)
            If response = vbCancel Then
                selection.GoTo what:=wdGoToBookmark, name:="tempforInsert"
                If ActiveDocument.Bookmarks.Exists("tempforInsert") Then
                    ActiveDocument.Bookmarks.item("tempforInsert").Delete
                End If
                isActive = False
                '                Call RibbonControl.setAButtonState("BtnTCrossRef", False)
            End If
            GoTo CleanExit
        End If
        
        
        ' ===== Insert the cross-reference:
        retry = False
retryfinding:
        If (found = False) And (retry = False) Then
            ' Refresh, ohne dass es als 膎derung getracked wird:
            storeTracking = ActiveDocument.TrackRevisions
            ActiveDocument.TrackRevisions = False
            ' 未直接找到目标时：临时关闭修订记录，从头遍历文档中的 SEQ 域刷新题注编号，再重试查找
            selection.HomeKey Unit:=wdStory
            
            Do ' alle SEQ-Felder abklappern
                lastpos = selection.End
                selection.GoTo what:=wdGoToField, name:="SEQ"
                'On Error Resume Next
                Debug.Print "Err.Number = " & err.Number
                allowed = False
                If paramRefType = wdRefTypeNumberedItem Then
                    allowed = True
                Else
                    If IsInArray(paramRefType, Config("cfgCrRf_ST_KeyWd")) Then
                        allowed = True
                        searchstring = " SEQ " & linktype
                        If Left(selection.NextField.Code.text, Len(searchstring)) = searchstring Then
                            selection.Fields.Update
                        End If
                    End If
                End If
                If allowed = False Then
                    novbCrLf = regEx(paramRefText, "([^\n\r]+)")
                    prompt = "无法插入这个交叉引用。" & vbCrLf & _
                        vbCrLf & _
                        "尝试插入指向" & vbCrLf & _
                        "   <" & novbCrLf & ">" & vbCrLf & _
                        "的引用无效，请检查无效的引用信息。" & vbCrLf & _
                        vbCrLf & _
                        "诊断数据:" & vbCrLf & _
                        "   paramRefType = <" & paramRefType & ">" & vbCrLf & _
                        "   paramRefKind = <" & paramRefKind & ">" & vbCrLf & _
                        "   paramRefText = <" & novbCrLf & ">"
                    MsgBox prompt, vbOKOnly, "错误 - 无法插入交叉引用"
                    GoTo CleanExit
                End If
                
            Loop While (lastpos <> selection.End)
            retry = True
            ActiveDocument.TrackRevisions = storeTracking
            GoTo retryfinding
        End If
        
        ' Jetzt das eigentliche Einf黦en des Querverweises an der urspr黱glichen Stelle:
        ' 回到最初记录的位置，按识别结果与当前配置选项插入交叉引用
        selection.GoTo what:=wdGoToBookmark, name:="tempforInsert"
        If found = True Then
            ' Read the correct array the currently selected options:
            Select Case paramRefReal
                Case "Headline"
                    optionstring = Config("cfgCrRf_Ch_FormatA")(cfgPHeadline)
                    ' paramRefType = Not 1, but 0
                Case "Bookmark"
                    optionstring = Config("cfgCrRf_BM_FormatA")(cfgPBookmark)
                    ' paramRefType = 2
                Case Else
                    optionstring = Config("cfgCrRf_ST_FormatA")(cfgPFigureTE)
                    ' paramRefType = 0
            End Select
            
            Call InsertCrossRefs(1, optionstring, paramRefType, Index)
        Else
            If paramRefText = False Then
                paramRefText = paramRefRnge.text
            End If
            prompt = ""
            prompt = vbCrLf & prompt & "paramRefType = <" & paramRefType & ">" & _
                vbCrLf & prompt & "paramRefKind = <" & paramRefKind & ">" & _
                vbCrLf & prompt & "paramRefText = <" & paramRefText & ">"
            MsgBox prompt, vbOKOnly, "Error - Reference Not found:"
            Stop
        End If
        
        ' 插入完成：退出插入模式，并（在下方）清理临时书签
        isActive = False
        '        Call RibbonControl.setAButtonState("BtnTCrossRef", False)
        
       On Error Resume Next
        If ActiveDocument.Bookmarks.Exists("tempforInsert") Then
            ActiveDocument.Bookmarks.item("tempforInsert").Delete
        End If
       On Error GoTo 0
    End If 'If Not (isActive) Then
CleanExit:
    isActiveState = CBool(isActive)
    
    ur.EndCustomRecord
    Exit Function
    
ERROR_HANDLER:
    ShowErrorMsg err, "插入交叉引用时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Function

'Sub trial()
'    Dim thing As Variant
'    Dim i As Integer
'    Dim StryRng  As Object
'
'    Debug.Print ActiveDocument.StoryRanges.count
'
'    Debug.Print UBound(ActiveDocument.GetCrossReferenceItems("Figure"))
'    thing = ActiveDocument.GetCrossReferenceItems("Figure")(1)
'
'
'    Dim pRange As Range ' The story range, To Loop through each story in the document
'    Dim sShape As Shape ' For the text boxes, which Word considers shapes
'    Dim strText As String
'
'    For Each pRange In ActiveDocument.StoryRanges    'Loop through all of the stories
'        Debug.Print pRange.StoryType, pRange.storyLength
'        Debug.Print UBound(pRange.GetCrossReferenceItems("Figure"))
'    Next
'
'
'For i = 1 To 12
'    If StryRng Is Nothing Then 'First Section object's Header range
'        Set StryRng = ActiveDocument.StoryRanges.item(1)
'    Else
'        Set StryRng = StryRng.NextStoryRange 'ie. Next Section's Header
'    End If
'    With StryRng
'        Debug.Print i, .StoryType, .storyLength
'    End With
'Next
'    'Debug.Print i, ActiveDocument.StoryRanges.item(i).StoryType, ActiveDocument.StoryRanges(i).storyLength
'
'
'    'Debug.Print UBound(ActiveDocument.StoryRanges.item(wdMainTextStory).GetCrossReferenceItems("Figure"))
'    thing = ActiveDocument.GetCrossReferenceItems("Figure")(1)
'    'thing = ActiveDocument.GetCrossReferenceItems("Figure").
'    Debug.Print ActiveDocument.StoryRanges.Application.ActiveDocument.name
'
'
'    'debug.Print ActiveDocument.StoryRanges.
'    Debug.Print ActiveDocument.StoryRanges.item(wdTextFrameStory).text
'    'Debug.Print UBound(ActiveDocument.StoryRanges.item(wdTextFrameStory).GetCrossReferenceItems(3))
'
'End Sub

' ============================================================================================
'
' === Worker routines
'
' ============================================================================================
' 过程：CleanHidden
' 功能：取指定范围第一段的可见文本（先包含隐藏文字确定段落范围，
'       再排除隐藏文字取出文本），用于题注/书签文本的比对。
Private Function CleanHidden(RangeIn As Range) As String
    Dim Range2 As Range
    Dim Range4 As Range
    Dim thetext As String
    
    'Set Range1 = Selection.Range
    
    ' 1.) Remove all but 1st paragraph
    'Debug.Print RangeIn.Paragraphs.Count
    Set Range2 = RangeIn.Duplicate   ' clone, Not a ptr !
    With Range2.TextRetrievalMode
        .IncludeHiddenText = True ' include it, even If currently hidden
        .IncludeFieldCodes = False
    End With
    '    If Range2.Paragraphs.Count > 1 Then
    '        Debug.Print "More than 1 paragraph!"
    '    End If
    Set Range4 = Range2.Paragraphs(1).Range
    
    ' 2.) Remove hidden text
    Range4.TextRetrievalMode.IncludeHiddenText = False
    
    ' *) Remove that strange hidden character at the end
    thetext = Range4.text
    '    thetext = Left(thetext, Len(thetext) - 1)
    
    CleanHidden = thetext
End Function

' 过程：AddDefaults
' 功能：给配置字符串中每个 REF/PAGEREF 代码段（单引号字面量之前的部分）
'       追加默认开关（如 hyperlink 与 MERGEFORMAT）。
Private Function AddDefaults(ByRef thestring, tobeAdded As String) As String
    'AddDefaults = RegExReplace(theString, "(R(EF)?|P(AGEREF)?)", "$1" & " " & tobeAdded)
    ' https://regex101.com/r/QT00K9/1
    AddDefaults = RegExReplace(thestring, "(R(EF)?[^|']*|P(AGEREF)?[^|']*)", "$1" & " " & tobeAdded)
    
    '    theString = theString & "|"
    '    tobeAdded = " " & tobeAdded
    '    AddDefaults = Replace(theString, "|", tobeAdded & "|")
    '    AddDefaults = Left(AddDefaults, Len(AddDefaults) - 1)
End Function

' 过程：InsertCrossRefs
' 功能：按配置选项向当前选区插入（或改写）一段交叉引用。选项字符串由多个
'       部件依次组成：域代码部件（如 REF \r）交给 Insert1CrossRef 处理；
'       文本部件（配置中用单引号包起来的文字）直接插入。
' 参数：mode - 0 改写现有域开关；1 用 Selection.InsertCrossReference 插入；
'              2 用 Fields.Add 直接插入完整域代码
'       optionstring - 当前选项字符串
'       paramRefType - 引用类型（wdRefTypeBookmark / 其他）
'       Index - 目标在 Word 引用项目表中的索引或书签名
'       refcode - 目标书签名（_Ref...），用于拼接域代码
'       moveCursor - True 时最后把光标退回到最后一个域之后，便于继续切换格式
Private Function InsertCrossRefs(mode As Integer, _
        optionstring As String, _
        ByVal paramRefType As Variant, _
        Index As Variant, _
        Optional ByVal refcode As String = "", _
    Optional moveCursor As Boolean = False)
    ' Parameters:
    '   <mode>=0    update by manipulating switches
    '         =1    insert via .InsertCrossReference
    '         =2    insert via .Fields.Add
    '   <optionstring>: current option (possibly With multiple parts And multiple switches)
    '   <paramRefType>: the Type of cross reference:
    '                       2 For bookmarks
    '                       0 For everything Else
    '   <index>       : the index of source in Word's internal table Or
    '                   the name of the bookmark
    '   <refcode>     : the reference's name, e.g. _REF6537428
    
    Dim i As Integer '
    Dim thepart As Variant
    Dim isCode As Boolean
    Dim thePartOld As Variant
    Dim isCodeOld As Boolean
    Dim refcode2 As String
    
    thePartOld = ""
    i = 0
    If Len(optionstring) = 0 Then
        MsgBox "InsertCrossRefs detected a non-valid option: <" & optionstring & ">."
        Exit Function
    End If
    Do
        thePartOld = thepart
        isCodeOld = isCode
        i = i + 1
        ' Get the Next part (there could be multiple...)
        thepart = GetPart(optionstring, i, isCode)
        If thepart = Error Then
            ' We have reached the last part!
            
            ' One thing before we return:
            ' If we got the parameter <moveCursor>
            ' (which will be the Case If we have done a replacement, rather than a New
            ' insert) Then we want the cursor positioned behind the last field, even If
            ' the last part was a text - like this the user can continue To toggle.
            ' Hence we have To move the cursor a bit back:
            If (moveCursor = True) And (Len(thePartOld) > 0) And (isCodeOld = False) Then
                selection.MoveLeft wdCharacter, Len(thePartOld)
            End If
            Exit Do
        End If
        
        ' If it's a text, insert it
        If isCode = False Then
            Application.selection.InsertAfter thepart
            Application.selection.Move wdCharacter, 1
        Else
            ' It is a code sequence:
            ' When we modify With method = <0>, we have received a fieldcode <refcode>.
            ' We use this code To Do the modification.
            ' If there are any additional insertions, these must be done With the .Fields.Add-method.
            ' Therefore, we have To prepare a proper fieldcode For that method.
            Call ReplaceAbbrev(thepart)
            If mode = 2 Then
                ' The complete code must be provided in refcode2. The other params are unused.
                refcode2 = " " & regEx(thepart, "(PAGEREF|REF|P|R)")
                refcode2 = refcode2 & " " & refcode
                refcode2 = refcode2 & " " & rgex(CStr(thepart), "(PAGEREF|REF|P|R)(.*)", "$2")
            Else
                ' we must provide:
                ' 1) paramRefType
                '   nothing To Do
                
                ' 2) index
                '   nothing To Do
                
                ' 3) thePart3: Fieldcode w/o RefNr w/ switches
                '   nothing To Do
                
                ' 4)
                refcode2 = "Not used"
                
            End If
            
            If Insert1CrossRef(mode, paramRefType, Index, thepart, refcode2) = False Then
                Exit Do
            End If
            
            If mode = 0 Then
                ' We have modified the first field.
                ' Any additional fields shall be inserted With the .Fields.Add-method.
                mode = 2
            End If
        End If
        
    Loop While True
End Function

' 过程：Insert1CrossRef
' 功能：插入或改写单个交叉引用域（按 mode 选择实现方式）。
' 参数：mode=0 - 改写已有域：param2 为域索引，param3 为开关串，param4 为书签名；
'       mode=1 - 用 Selection.InsertCrossReference 生成：param1 引用类型，
'                param2 引用项索引，param3 域代码串（解析主开关 REF/PAGEREF
'                及修饰开关 \r/\n/\w/\c/\h/\p/\#0，并追加其余开关）；
'       mode=2 - 用 Fields.Add 直接写入完整域代码（param4）。
' 返回：True 成功；False 参数/域代码无效。
Private Function Insert1CrossRef(mode As Integer, Optional param1 As Variant, _
        Optional param2 As Variant, _
        Optional param3 As Variant, _
        Optional param4 As Variant) As Boolean
    ' Parameter <mode>=0    update by manipulating switches     ==>
    '                 =1    insert via .InsertCrossReference
    '                       ==> param1: wdReferenceKind
    '                       ==> param2: wdReferenceItem / RefNr
    '                       ==> param3: Fieldcode w/o RefNr w/ switches
    '                       ==> param4: Not used
    '                 =2    insert via .Fields.Add
    '                       ==> param1: Not used
    '                       ==> param2: Not used
    '                       ==> param3: Not used
    '                       ==> param4: Fieldcode w/ RefNr w/ switches
    ' Returns: True : upon successful completion
    '          False: when an invalid paramter was detected
    Dim inclHyperlink As Boolean
    Dim inclPosition As Boolean
    Dim param0 As Variant
    Dim myCode As String
    Dim idx As Integer
    
    Select Case mode
        Case 0 ' update by manipulating switches
            With ActiveDocument.Fields(param2)
                If InStr(1, param3, "PAGEREF") Then
                    myCode = "PAGEREF "
                    param3 = Replace(param3, "PAGEREF", "")
                Else
                    myCode = "REF "
                End If
                myCode = myCode & param4 & " " & param3
                .Code.text = " " & myCode & " "
                
                ' If the cursor is now behind the field, it must be moved back:
                If selection.End > .result.End Then
                    selection.Move wdCharacter, -1
                End If
                selection.Fields.Update
                ' Now, the cursor will be exactly behind the field. That's fine.
                
                ' If the cursor is now in front of the field, it must be moved forward:
                If selection.Start < .result.Start Then
                    selection.Start = .result.End
                End If
            End With
            
        Case 1 ' Insert New via .InsertCrossReference
            Dim mainSwitches() As String
            Dim mainFound As Boolean
            Dim Element As Variant
            Dim rmatch As Variant
            ' Check the main switches:
            mainSwitches = Split("PAGEREF|P|REF|R", "|")
            mainFound = False
            For Each Element In mainSwitches
                rmatch = regEx(param3, "(\b" & Trim(Element) & "\b)")
                If rmatch <> False Then
                    'If InStr(1, param3, element) Then
                    mainFound = True
                    param3 = Trim(Replace(param3, rmatch, ""))
                    If Left(Element, 1) = "R" Then
                        param3 = "REF " & param3
                        param0 = wdContentText
                        If Not (IsNumeric(param1)) Then param0 = wdOnlyCaptionText
                    Else
                        param3 = "PAGEREF " & param3
                        param0 = wdPageNumber
                    End If
                    Exit For
                End If
            Next
            If mainFound = False Then
                MsgBox "Insert1CrossRef: non-valid code encountered: <" & param3 & ">"
                Insert1CrossRef = False
                Exit Function
            End If
            
            ' ===== Check the modifier switches:
            If InStr(1, param3, "\n") Then
                param0 = wdNumberNoContext
                param3 = Replace(param3, "\n", "")
            ElseIf InStr(1, param3, "\w") Then
                param0 = wdNumberFullContext
                param3 = Replace(param3, "\w", "")
            ElseIf InStr(1, param3, "\c") Then
                param0 = wdEntireCaption
                param3 = Replace(param3, "\c", "")
                If Not (IsNumeric(param1)) Then param0 = wdEntireCaption
            ElseIf InStr(1, param3, "\r") Then
                param0 = wdNumberRelativeContext
                param3 = Replace(param3, "\r", "")
                If Not (IsNumeric(param1)) Then param0 = wdOnlyLabelAndNumber
            End If
            
            If InStr(1, param3, "\h") Then
                inclHyperlink = True
                param3 = Replace(param3, "\h", "")
            Else
                inclHyperlink = False
            End If
            If InStr(1, param3, "\p") Then
                inclPosition = True
                param3 = Replace(param3, "\p", "")
            Else
                inclPosition = False
            End If
            If InStr(1, param3, "\#0") Then
                param0 = wdOnlyLabelAndNumber
            End If
            
            ' ===== Insert the cross reference, Not all parameters might already be correct:
            '                                  RefType, RefKind, RefIndx, hyperlink,  position     sepNr , seperator
            Call selection.InsertCrossReference(param1, param0, param2, inclHyperlink, inclPosition, False, "")
            
            param3 = Replace(param3, "PAGEREF", "")
            param3 = Replace(param3, "REF", "")
            
            ' Make sure, the cursor is still in the field
            Do
                idx = CursorInField(selection.Range)
                If idx <> 0 Then Exit Do
                selection.MoveLeft wdCharacter, 1
            Loop While True
            
            
            ' ===== Append any leftover switches:
            ' Unfortunately, the order DOES matter in some cases (\#0 must be the FIRST switch), thus:
            If InStr(1, param3, "\#0") Then
                param3 = Replace(param3, "\#0", "")
                'Debug.Print RegExReplace(ActiveDocument.Fields(idx).Code.text, "(Ref\d+)(\s?)", "$1 \#0 ")
                ActiveDocument.Fields(idx).Code.text = RegExReplace(ActiveDocument.Fields(idx).Code.text, "(Ref\d+)(\s?)", "$1 \#0 ")
                ActiveDocument.Fields(idx).Update
            End If
            ActiveDocument.Fields(idx).Code.text = ActiveDocument.Fields(idx).Code.text & " " & param3 & " "
            'Application.StatusBar = "Cross Reference inserted of type <" & param3 & ">."
            
        Case 2 ' Insert New via .Fields.Add
            selection.Fields.Add Range:=selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
            selection.TypeText text:=Trim(param4)
            selection.Fields.Update
            
            ' Put Cursor behind the New field:
            selection.Move wdCharacter, 1
            selection.Fields.Update
            'Application.StatusBar = "Cross Reference inserted <" & param4 & ">."
            
        Case Else
            Stop
    End Select
    
    Insert1CrossRef = True
End Function

' 过程：MultifieldDelete
' 功能：光标位于某交叉引用（可能是“域 + 文字”组成的多部件组合）内时，
'       在配置选项数组 optionArray 中按顺序检测当前显示格式属于哪个选项：
'       逐部件比对文本内容与域代码（题注类还会用标题文本核对显示结果），
'       找到后把整段组合剪切删除，并返回该选项的索引。
' 参数：optionArray - 配置的各选项；optionPtr - 当前选项指针（找到后原地更新）；
'       myCode - 原域代码；Index - 光标所在域的索引；
'       checkbyText - 题注类识别用的正则；includeLast - 预留参数。
' 返回：找到的选项索引；-1 表示未找到或出错。
Private Function MultifieldDelete(optionArray As Variant, _
        ByRef optionPtr As Integer, _
        myCode As String, _
        ByRef Index, _
        Optional checkbyText As String = "", _
        Optional includeLast As Boolean = False) As Integer
    ' Returns: -1 On Error
    '          Else the index of the found format
    ' The Parameters:
    '   optionArray  (in): Array of the configured options
    '   optioPtrr    (IO): ptr To the current Option within the array
    '   myCode           : Not used
    '   index        (in): index of the field Or name of the bookmark
    '   checkbyText  (in): For the type FigureTE
    '   includeLast  (in): Not used
    
    Dim i As Integer ' Loop over options
    Dim j As Integer ' Loop over parts
    Dim theCode As String ' the field's code
    Dim myRange As Range            ' a moving range used To verify the content of each part
    Dim theOption As String ' the current option
    Dim thepart As String ' the current part
    Dim isCode As Boolean ' whether the part is field code Or text
    Dim matchfound As Boolean ' To keep track of the check results
    Dim idx As Integer ' index of the current field in Word's array
    Dim theEnd As Long ' To remember the end of the current multithing
    Dim lOptionPtr As Integer ' a local copy of the optionPtr, which we increment While searching
    Dim textOK As Boolean
    Dim fulltext As String
    Dim expctd As String
    Dim thetext As String
    
    MultifieldDelete = -1
    
    ' Create a dummy Range:
    Set myRange = ActiveDocument.Range
    
    ' Loop over the options:
    For i = 0 To UBound(optionArray)
        lOptionPtr = (optionPtr + i) Mod (UBound(optionArray) + 1)
        theOption = optionArray(lOptionPtr)
        'Debug.Print theOption
        If Len(theOption) = 0 Then
            MsgBox "MultifieldDelete has encountered an invalid option <" & theOption & ">."
            Exit Function
        End If
        
        ' Loop over the parts of one option:
        j = 0
        Do While True
            matchfound = True
            j = j - 1
            thepart = GetPart(theOption, j, isCode)
            If j = 0 Then
                ' There is no Next part, so Exit
                Exit Do
            End If
            If thepart = Error Then
                ' We have checked all parts
                Exit Do
            End If
            
            If j = -1 Then
                ' Make sure, the Cursor is immediately behind the field:
                ActiveDocument.Fields(Index).Update
                Set myRange = selection.Range
                
                ' If it is a multipart thingy, include the last text in our Range:
                If isCode = False Then
                    myRange.MoveEnd wdCharacter, Len(thepart)
                    myRange.Start = myRange.End
                End If
                
                ' Remember the end of the multithing:
                theEnd = myRange.End
                
            End If
            
            If isCode = False Then
                myRange.MoveStart wdCharacter, -Len(thepart)
                If myRange.text = thepart Then
                    ' OK, matched
                Else
                    ' Mismatch
                    matchfound = False
                    Exit Do
                End If
                myRange.MoveEnd wdCharacter, -Len(thepart)
            Else
                ' It is a Code
                ' Check, If there is a field:
                Call ReplaceAbbrev(thepart)
                idx = CursorInField(myRange)
                If idx = 0 Then
                    matchfound = False
                    Exit Do
                End If
                
                If checkbyText <> "" Then
                    ' This is For the type FigureTE.
                    ' Here, the switches \r, \c are Not applicable,
                    ' rather the Ref points To different bookmarks.
                    fulltext = ActiveDocument.Bookmarks(regEx(myCode, "(_Ref\d+)")).Range.Paragraphs(1).Range.text
                    fulltext = CleanHidden(ActiveDocument.Bookmarks(regEx(myCode, "(_Ref\d+)")).Range.Paragraphs(1).Range)
                    textOK = False
                    If InStr(1, thepart, "PAGEREF") Then
                        textOK = True ' because there is no real check
                    ElseIf InStr(1, thepart, "\p") Then ' above/below
                        textOK = True ' because there is no real check
                    ElseIf InStr(1, thepart, "\r") Then
                        ' Category And number
                        thepart = Trim(Replace(thepart, "\r", ""))
                        expctd = RegExReplace(fulltext, checkbyText, "$3$4$5")
                    ElseIf InStr(1, thepart, "\c") Then
                        ' Full subtitle
                        thepart = Trim(Replace(thepart, "\c", ""))
                        expctd = fulltext
                    ElseIf InStr(1, thepart, "\#0") Then
                        'thePart = Trim(Replace(thePart, "\#0", ""))
                        expctd = regEx(fulltext, "\D(\d+)")
                        ' Number only
                    Else
                        ' Description only
                        expctd = RegExReplace(fulltext, checkbyText, "$7")
                    End If
                    If textOK = False Then
                        thetext = ActiveDocument.Fields(idx).result.text
                        expctd = Replace(expctd, Chr(13), "")
                        If StrComp(thetext, expctd, vbTextCompare) = 0 Then
                            textOK = True
                        End If
                    End If
                    'Else
                    theCode = ActiveDocument.Fields(idx).Code.text
                    theCode = Trim(RegExReplace(theCode, "(REF|PAGEREF)\s+(\S+)", "$1")) ' Remove the bookmark name
                    'End If
                Else
                    textOK = True ' because there is no check
                    theCode = ActiveDocument.Fields(idx).Code
                    theCode = Trim(RegExReplace(theCode, "(REF|PAGEREF)\s+(\S+)", "$1")) ' Remove the bookmark name
                End If
                
                ' Check, If the Field codes match
                ' (present code from options (thePart) vs what's in the document (theCode):
                If CodesComply(theCode, thepart) = False Or textOK = False Then
                    matchfound = False
                    Exit Do
                End If
                myRange.MoveStart wdCharacter, -Len(ActiveDocument.Fields(idx).result.text)
                myRange.MoveEnd wdCharacter, -Len(ActiveDocument.Fields(idx).result.text)
            End If
            
        Loop ' over the parts
        If matchfound Then
            MultifieldDelete = lOptionPtr
            optionPtr = lOptionPtr
            Exit For ' no need To check the other options
        End If
    Next ' over the options
    
    If matchfound = False Then
        ' Not successful in finding the pattern
        Exit Function
    End If
    
    If Abs(j) > 1 Then
        ' It was a multifield
    Else
        ' It was a single field
    End If
    
    ' Delete the whole thing:
    ' Word may try To be smart by removing a lonely blank before Or after the cut-out part.
    ' As we Do Not want that, it gets a bit complicated:
    Dim theStart As Long
    Dim LenStory As Long
    Dim LenCut As Long
    myRange.End = theEnd
    theStart = myRange.Start
    LenStory = ActiveDocument.StoryRanges(wdMainTextStory).StoryLength
    LenCut = theEnd - theStart
    myRange.Cut
    ' Because Word may try To be smart by removing a lonely blank:
    If selection.Start < theStart Then
        selection.InsertBefore (" ")
        selection.Move wdCharacter, 1
    End If
    If ActiveDocument.StoryRanges(wdMainTextStory).StoryLength < LenStory - LenCut Then
        selection.InsertAfter (" ")
        selection.Move wdCharacter, -1
    End If
End Function

' 过程：strPrepare
' 功能：把注册表/文本框中保存的配置字符串整理为内部使用的格式：
'       去掉双引号注释、去除换行、把非字面量的 | 转为换行、处理 <? 与 \' 转义，
'       并按 withBlanks 决定是保留每行空白（格式串）还是用 | 压缩（关键字串）。
Private Function strPrepare(string1 As String, Optional withBlanks As Boolean = True) As String
    ' Prepare a configuration string from registry/textbox For use in <InsertCrossReference>.
    ' Therefore, we have To Do the following:
    '   a) strip away comments
    '   b) remove line breaks
    '   c) break into individual configs
    '   d) Treat the special character <? vs <\?
    '   e) Treat escaped <apo>s
    '   f) Trim To have one blank at beginning And end of each line
    
    '   a) strip away comments
    string1 = strRemoveComments(string1)
    
    '   b) remove line breaks
    string1 = Replace(string1, vbNewLine, "")
    
    '   c) break into individual configs, one per line
    '       We can be sure, that there are no more vbNewLines.
    '       Thus we replace the <|> (If they are Not literals) by <vbNewLine>
    string1 = strReplaceNonLits(string1, "|", vbNewLine)
    
    '   d) Treat the special character <? / <\?
    '       Treat <? (representing protected blank Chr(160)) And <\? (representing literal <?):
    string1 = Replace(string1, "?", Chr(160))           ' replace <? by protected blank
    string1 = Replace(string1, "\" & Chr(160), "?")     ' If the <? was escaped (<\?), restore it back To the pound <?
    
    '   e) Treat escaped <apo>s
    string1 = Replace(string1, "\" & "'", "'")
    
    '   f) Trim To have one blank at beginning And end of each line
    If withBlanks = True Then
        string1 = RegExReplace(string1, "\n *", " ")                ' Replace multiple blanks after linebreak by exactly one
        string1 = RegExReplace(string1, "(\S)([\r\n])", "$1 $2")    ' If a line ends Not on a blank, add one
        string1 = RegExReplace(string1, "(\S) {2,}([\r])", "$1 $2") ' Reduce multiple blanks at end of line To one
        string1 = " " & Trim(string1) & " "
    Else
        string1 = Trim(string1) ' Remove possible blanks at beginning & end
        string1 = RegExReplace(string1, "[\r\n]+ *", "|")           ' Replace linebreak And single Or multiple blanks after it by the divider "|"
        'string1 =
    End If
    
    strPrepare = string1
End Function

' 过程：CodesComply
' 功能：比较两个 REF/PAGEREF 域代码的“开关集合”是否等价：
'       把期望代码中的每个开关单词从待检代码中逐一移除，
'       最终两者都为空（允许开关顺序任意）时返回 True。
Private Function CodesComply(ByVal CodeToBCheck As String, ByVal CodeExpected As String) As Boolean
    Dim Element As Variant
    
    CodeToBCheck = Trim(CodeToBCheck)
    CodeExpected = Trim(CodeExpected)
    Call ReplaceAbbrev(CodeExpected)
    
    ' Code complies, If there are exactly the same elements. Order is arbitrary.
    ' Extract the individual words With a regex:
    Dim extract As Object
    Dim re As Object
    Set re = CreateObject("vbscript.regexp")
    re.Global = True
    re.Pattern = "\S+"                  ' Word by Word
    Set extract = re.Execute(CodeExpected)
    
    For Each Element In extract
        If InStr(1, CodeToBCheck, Element) > 0 Then
            CodeToBCheck = Trim(Replace(CodeToBCheck, Element, ""))
        Else
            CodesComply = False
            Exit Function
        End If
    Next
    
    ' If there is nothing leftover now in theCode except "REF", we have a match:
    If Len(CodeToBCheck) > 0 Then
        CodesComply = False
        Exit Function
    Else
        CodesComply = True
    End If
End Function

' 过程：getXRefIndex
' 功能：根据引用类型与目标文本，取得目标在 Word 交叉引用项目表中的索引：
'       书签 - 直接把文本作为书签名返回；
'       其他 - 遍历 GetCrossReferenceItems(RefType) 查找匹配项。
' 参数：RefType - 引用类型；text - 待匹配文本；Index - 输出：索引或书签名。
' 返回：找到 True，否则 False。
Private Function getXRefIndex(RefType, text, Index As Variant) As Boolean
    
    Dim thisitem As String
    Dim i As Integer
    
    text = Trim(text)
    If Right(text, 1) = Chr(13) Then
        text = Left(text, Len(text) - 1)
    End If
    
    getXRefIndex = False
    If RefType = wdRefTypeBookmark Then
        ' The "index" is the bookmark name:
        Index = text
        getXRefIndex = True
    Else
        ' In all other cases, we need To find the index
        ' by searching through Word's CrossReferenceItems(RefType):
        Index = -1
        For i = 1 To UBound(ActiveDocument.GetCrossReferenceItems(RefType))
            thisitem = Trim(Left(Trim(ActiveDocument.GetCrossReferenceItems(RefType)(i)), Len(text)))
            text = Replace(text, Chr(160), " ")
            If StrComp(thisitem, text, vbTextCompare) = 0 Then
                getXRefIndex = True
                Index = i
                Exit For
            End If
        Next
        
        ' Regarding the issue that crossrefs are only found in the document body,
        ' but Not If they are within Textboxes:
        '
        ' Microsoft says (https://learn.microsoft.com/en-gb/office/vba/api/word.selection.insertcrossreference)
        ' that <Selection.InsertCrossReference()> can be used With <ReferenceItem> where
        ' "this argument specifies the item number Or name in the Reference type box in the Cross-reference dialog box".
        ' We have found out, that the dialog box
        ' - first lists the cross references in the document body (wdMainTextStory ?)
        ' - Then  lists the cross references in the text boxes (wdTextFrameStory).
        ' This is True independent of the order of the elements in the document, so:
        ' first all Xrefs in the document, Then all Xrefs in the TextFrames.
        '
        ' Idea therefore: If the XRef was Not found in the document body, Then search in the TextFrames.
        ' This is what the below code does. It finds the XRef And returns the index,
        ' i.e. the ordinal of the XRef within the TextFrame XRefs.
        ' Then If we add this ordinal To the number of XRefs in the document body,
        ' we exactly Get the "item number [..] in the Cross-reference dialog box", i.e. the Index. Sounds good so far.
        ' However, when pass this Index To <Selection.InsertCrossReference()> To actually insert the XRef,
        ' Then this Function crashes, apparently believing that the given index is out-of-bounds.
        ' So there is currently no solution. :-(
        '        If Index = -1 Then
        '            ' Not yet found, Then it is probably in another story:
        '            Index = UBound(ActiveDocument.GetCrossReferenceItems(RefType))
        '            Dim ctr As Integer
        '            Dim pRange As Object
        '            i = 0
        '            For Each pRange In ActiveDocument.StoryRanges    'Loop through all of the stories (https://www.msofficeforums.com/word-vba/38383-Loop-through-all-shapes-all-stories-Not.html#post125397)
        '                Debug.Print pRange.StoryType, pRange.storyLength, Left(pRange.text, 80)
        '                If pRange.StoryType = wdTextFrameStory Then
        '                    i = i + 1
        '                    thisitem = Trim(Left(Trim(pRange.text), Len(text)))
        '                    text = Replace(text, Chr(160), " ")
        '                    If StrComp(thisitem, text, vbTextCompare) = 0 Then
        '                        getXRefIndex = True
        '                        Index = Index + i
        '                        Exit For
        '                    End If
        '                End If
        '            Next
        '        End If
        
    End If
End Function

' 过程：isSubtitle
' 功能：判断书签所在段落的首段文本是否符合题注识别正则
'       （用于区分图表题注与普通标题）。
' 参数：bookmark - 书签名；regexneedle - 题注识别正则。
Private Function isSubtitle(bookmark As String, regexneedle As String) As Boolean
    Dim thetext As String
    
    isSubtitle = False
    
    If ActiveDocument.Bookmarks.Exists(bookmark) = False Then
        Exit Function
    End If
    
    thetext = ActiveDocument.Bookmarks(bookmark).Range.Paragraphs(1).Range.text
    thetext = Replace(thetext, Chr(160), " ")
    If regEx(thetext, regexneedle) <> False Then
        isSubtitle = True
    End If
End Function

' 过程：ReplaceAbbrev
' 功能：把配置串中的缩写主开关 R / P（按词边界匹配）分别展开为 REF / PAGEREF。
' 返回：找到并替换返回 True；找不到关键字则弹窗提示并返回 False。
Private Function ReplaceAbbrev(thestring) As Boolean
    Dim rmatch As Variant
    Dim needle As String
    Dim repl As String
    
    ReplaceAbbrev = False
    
    needle = "(PAGEREF|P|REF|R)\b" '\b is For word boundary
    'needle = "(OKKLJLK|O|ZUI|Z)\b"
    rmatch = regEx(thestring, needle)
    If rmatch = False Then
        MsgBox "Expected keyword Not found in <" & thestring & ">."
        Exit Function
    End If
    
    If Left(rmatch, 1) = "P" Then
        repl = "PAGEREF"
    Else
        repl = "REF"
    End If
    thestring = RegExReplace(thestring, needle, repl)
    thestring = Trim(thestring)
    
    ReplaceAbbrev = True
End Function

' 过程：ChangeFields（调试/批量工具，当前未被调用）
' 功能：遍历文档所有 REF 域，演示把 REF 改写为 PAGEREF 的流程；
'       当前循环体在调试输出后即跳过（skipsome），实际不会修改文档。
Private Sub ChangeFields()
    Dim objDoc As Document
    Dim objFld As Field
    Dim sFldStr As String
    Dim i As Long, lFldStart As Long
    
    Set objDoc = ActiveDocument
    ' Loop through fields in the ActiveDocument
    For Each objFld In objDoc.Fields
        ' If the field is a cross-ref, Do something To it.
        If objFld.Type = wdFieldRef Then
            Debug.Print objFld.result.text
            GoTo skipsome
            'Make sure the code of the field is visible. You could also just toggle this manually before running the macro.
            objFld.ShowCodes = True
            'I hate using Selection here, but it's probably the most straightforward way To Do this. Select the field, find its start, And Then move the cursor over so that it sits right before the 'R' in REF.
            objFld.Select
            selection.Collapse wdCollapseStart
            selection.MoveStartUntil "R"
            'Type 'PAGE' To turn 'REF' into 'PAGEREF'. This turns a text reference into a page number reference.
            selection.TypeText "PAGE"
            'Update the field so the change is reflected in the document.
            objFld.Update
            objFld.ShowCodes = True
skipsome:
        End If
    Next objFld
End Sub

' ============================================================================================
'
' === Helper routines
'
' ============================================================================================
' ============================================================================================
' === Navigation
' ============================================================================================
' 过程：CursorInField
' 功能：判断给定范围（通常为光标）是否落在某个 REF/PAGEREF 域的结果区域内
'       （允许紧贴域后 1 个字符），是则返回该域的索引，否则返回 0。
Private Function CursorInField(theRange As Range) As Long
    ' If the cursor is currently positioned in a Word field of type wdFieldRef,
    ' Then this Function returns the index of this field.
    ' Else it returns 0.
    
    Dim item As Variant
    
    CursorInField = 0
    'Debug.Print Selection.Start
    
    ' There is Selection.Fields Or Range.Fields, which looks promising To find
    ' the field over which the cursor stands.
    ' But the fields are only listed If the range Or selection overlaps them fully,
    ' Not on partly overlap.
    ' Therefore, we just iterate over all the fields And check their start- And end-position
    ' against the position of the cursor.
    For Each item In ActiveDocument.Fields
        'If Item.index < 50 Then Debug.Print Item.index, Item.Type, Item.Result.Start, Item.Result.End, Item.Result.Case
        If item.Type = wdFieldRef Or item.Type = wdFieldPageRef Then ' wdFieldRef:=3
            If item.result.Start <= theRange.Start And _
                item.result.End >= theRange.Start - 1 Then ' -1 allows that the cursor may stand immediately behind the field
                CursorInField = item.Index
                'Debug.Print "CursorInField: yes"
                Exit Function
            End If
        End If
    Next
End Function

' ============================================================================================
' === Use of arrays
' ============================================================================================
' 过程：IsInArray
' 功能：判断字符串是否在数组中（支持空数组、可选忽略大小写）。
Private Function IsInArray(ByVal stringToBeFound As String, arr As Variant, Optional CaseInsensitive As Boolean = False) As Boolean
    Dim i
    Dim dummy As Integer
    
    ' First check, If the array is possibly empty:
    On Error Resume Next
    dummy = UBound(arr) ' this throws an error on empty arrays, source: https://stackoverflow.com/questions/26290781/check-If-array-is-empty-vba-excel/26290860
    If err.Number <> 0 Then
        ' The Array is empty!
        IsInArray = False
        Exit Function
    End If
    On Error GoTo 0
    
    If CaseInsensitive = True Then
        For i = LBound(arr) To UBound(arr)
            If LCase(arr(i)) = LCase(stringToBeFound) Then
                IsInArray = True
                Exit Function
            End If
        Next i
    Else
        For i = LBound(arr) To UBound(arr)
            If arr(i) = stringToBeFound Then
                IsInArray = True
                Exit Function
            End If
        Next i
    End If
    IsInArray = False
End Function

' ============================================================================================
' === Regex
' ============================================================================================
' 过程：RegExReplace
' 功能：用 VBScript 正则对字符串做全局替换（可选多行模式），返回替换结果。
Private Function RegExReplace(Quelle As Variant, Expression As Variant, replacement As Variant, Optional multiline As Boolean = False) As String
    ' Beispiel f黵 einen Aufruf:
    ' (w黵de bei mehrfachen Backslashes hintereinander jeweils den ersten wegnehmen)
    ' result = RegExReplace(input, "\\(\\+)", "$1")
    
    'Dim re     As New RegExp
    Dim re As Object
    Set re = CreateObject("vbscript.regexp")
    
    re.Global = True
    re.multiline = multiline
    re.Pattern = Expression
    RegExReplace = re.Replace(Quelle, replacement)
End Function

' 过程：regEx
' 功能：用正则匹配字符串，返回第一个匹配的第一个子匹配文本；
'       无匹配或出错时返回 False。
Private Function regEx(Quelle As Variant, Expression As String) As Variant
    Dim extract As Object
    Dim re As Object
    Set re = CreateObject("vbscript.regexp")
    
    re.Global = True
    re.Pattern = Expression
    Set extract = re.Execute(Quelle)
    On Error Resume Next
    regEx = extract.item(0).submatches.item(0)
    If Error <> "" Then
        regEx = False
    End If
End Function

' 过程：rgex
' 功能：带输出模板的正则提取：对 strInput 应用 matchPattern，按 outputPattern
'       （可含 $0~$n 引用）格式化输出。
'       behaviour 为空取第 1 个匹配、为数字取第 n 个匹配、为 "*" 返回全部匹配
'       （格式为“{数量}|{结果1}|{结果2}|...”）。无匹配时返回 False。
Private Function rgex(strInput As String, matchPattern As String, _
    Optional ByVal outputPattern As String = "$0", Optional ByVal behaviour As String = "") As Variant
    ' How it works:
    ' It takes 2-3 parameters.
    '    A text To use the regular expression on.
    '    A regular expression.
    '    A format string specifying how the result should look. It can contain $0, $1, $2, And so on.
    '         $0 is the entire match, $1 And up correspond To the respective match groups in the regular expression.
    '         Defaults To $0.
    '    If the expression matches multiple times, by default only the first match ("0") is considered.
    '         This can be modified by the Optional parameter.
    '         It can contain 1, 2, 3, ... For the 1st, 2nd, 3rd, ... match Or "*" To return the complete array of matches.
    '
    ' Some examples
    ' Extracting an email address:
    ' =rgex("Peter Gordon: some@email.com, 47", "\w+@\w+\.\w+")
    ' =rgex("Peter Gordon: some@email.com, 47", "\w+@\w+\.\w+", "$0")
    ' Results in: some@email.com
    ' Extracting several substrings:
    ' =rgex("Peter Gordon: some@email.com, 47", "^(.+): (.+), (\d+)$", "E-Mail: $2, Name: $1")
    ' Results in: E-Mail: some@email.com, Name: Peter Gordon
    ' To take apart a combined string in a single cell into its components in multiple cells:
    ' =rgex("Peter Gordon: some@email.com, 47", "^(.+): (.+), (\d+)$", "$" & 1)
    ' =rgex("Peter Gordon: some@email.com, 47", "^(.+): (.+), (\d+)$", "$" & 2)
    ' Results in: Peter Gordon some@email.com ...
    '
    ' Prerequisites: Verweis auf
    ' Microsoft VBScript Regular Expressions 5.5  |c:\windows\SysWOW64\vbscript.dll\3
    '
    ' Modified from source: https://stackoverflow.com/questions/22542834/how-To-use-regular-expressions-regex-in-microsoft-excel-both-in-cell-And-loops/22542835
    
    'Dim inputRegexObj As New VBScript_RegExp_55.RegExp, outputRegexObj As New VBScript_RegExp_55.RegExp, outReplaceRegexObj As New VBScript_RegExp_55.RegExp
    Dim inputRegexObj As Object
    Dim outputRegexObj As Object
    Dim outReplaceRegexObj As Object
    Dim inputMatches As Object
    Dim replaceMatches As Object
    Dim replaceMatch As Object
    Dim replaceNumber As Integer
    Dim ixi As Integer
    Dim ixf As Integer
    Dim ix As Integer
    Dim sepr As String
    Dim outputres As String
    
    Set inputRegexObj = CreateObject("vbscript.regexp")
    Set outputRegexObj = CreateObject("vbscript.regexp")
    Set outReplaceRegexObj = CreateObject("vbscript.regexp")
    
    With inputRegexObj
        .Global = True
        .multiline = True
        .IgnoreCase = False
        .Pattern = matchPattern
    End With
    With outputRegexObj
        .Global = True
        .multiline = True
        .IgnoreCase = False
        .Pattern = "\$(\d+)"
    End With
    With outReplaceRegexObj
        .Global = True
        .multiline = True
        .IgnoreCase = False
    End With
    
    Select Case behaviour
        Case "":  ' No parameter given: by default use match 0
            ixi = 0 ' index initial
            ixf = ixi ' index final
        Case IsNumeric(behaviour):  ' They want a specific match
            ixi = CInt(behaviour) - 1 ' => 1st match has index 0
            ixf = ixi
        Case "*":  ' They want all matches
            ixi = 0
            ixf = -1  ' preliminary value
        Case Else
            MsgBox "errorhasoccured"
    End Select
    
    Set inputMatches = inputRegexObj.Execute(strInput)
    If inputMatches.Count = 0 Then ' Nothing found
        rgex = False
    ElseIf (ixi + 1 > inputMatches.Count) Then ' There is no x-th match-group
        rgex = False
    Else ' Something was found
        rgex = ""
        sepr = ""
        If ixf = -1 Then  ' Now we can determine, how many matches To return
            ixf = inputMatches.Count - 1
            ' Outputformat will be: "{Nr of results}|{Result 1}|{Result 2}|..|{Result N}"
            sepr = "|"
            rgex = CStr(inputMatches.Count)
        End If
        
        ' Reduce results To the requested match-group:
        Set replaceMatches = outputRegexObj.Execute(outputPattern)
        
        For ix = ixi To ixf
            For Each replaceMatch In replaceMatches
                replaceNumber = replaceMatch.submatches(0)
                outReplaceRegexObj.Pattern = "\$" & replaceNumber
                
                If replaceNumber = 0 Then
                    outputres = outReplaceRegexObj.Replace(outputPattern, inputMatches(ix).Value)
                Else
                    If replaceNumber > inputMatches(ix).submatches.Count Then
                        'rgex = "A To high $ tag found. Largest allowed is $" & inputMatches(0).SubMatches.Count & "."
                        rgex = Error 'CVErr(vbErrValue)
                        Exit Function
                    Else
                        outputres = outReplaceRegexObj.Replace(outputPattern, inputMatches(ix).submatches(replaceNumber - 1))
                    End If
                End If
            Next
            rgex = rgex & sepr & outputres
        Next
    End If
End Function

' 过程：GetPart
' 功能：从配置选项字符串中取出第 thePosition 个部件（正数从前数、负数从后数），
'       部件之间以单引号 ' 分隔，代码与文本交替出现；同时通过 isCode 返回该部件
'       是域代码还是文本；越界时返回空串并把 thePosition 置 0。
Private Function GetPart(thestring, thePosition, Optional ByRef isCode As Boolean) As Variant
    ' thePosition counts  1, 2, ...
    '                 Or -1, -2, ... To find from behind
    ' It is an I/O-parameter And will be reset To 0 in Case of error.
    
    Dim extract As Object
    Dim idx As Integer
    Dim re As Object
    Set re = CreateObject("vbscript.regexp")
    
    ' 1) Get the different parts
    thestring = Trim(thestring)
    re.Global = True
    re.Pattern = "[^']+(?='|$)" '"[^'|$]+(?='|^)"
    Set extract = re.Execute(thestring)
    
    ' 2) Check If the index is out of bounds:
    If Abs(thePosition) > extract.Count Then
        thePosition = 0
        GetPart = ""
        Exit Function
    End If
    If thePosition = 0 Then
        MsgBox "GetPart() has received invalid index <" & thePosition & ">."
        Stop
    End If
    If thePosition < 0 Then
        ' Find from behind
        idx = extract.Count + thePosition
    Else
        idx = thePosition - 1
    End If
    
    ' 3) Extract the desired item
    GetPart = extract.item(idx)
    If Len(GetPart) = 0 Then
        MsgBox "GetPart() has encountered invalid part: <" & GetPart & ">."
        Stop
    End If
    
    ' 4) As an additional information, return whether this is a string Or a code
    If (Left(thestring, 1) = "'") Then
        isCode = False
    Else
        isCode = True
    End If
    If ((idx Mod 2) > 0) Then
        isCode = Not (isCode)
    End If
End Function

' ============================================================================================
' === String manipulation
' ============================================================================================
' 过程：strReplaceNonLits
' 功能：替换字符串中“不在单引号字面量内”的子串（支持转义引号），
'       用于把配置串中非字面量的 | 替换为换行等。
Private Function strReplaceNonLits(string1, tbremoved, tbinserted) As String
    Const apo = "'" ' special character For literals
    
    Dim p0, p1 As Long
    Dim l1 As Long
    Dim s2 As String
    
    p0 = 1
    Do While p0 <> 0
        '        Debug.Print "===== " & p0
        '        Debug.Print string1
        ' Find first
        p1 = InStr(p0, string1, tbremoved, vbTextCompare)
        If p1 = 0 Then Exit Do
        
        ' b) Check If it is Not enclosed in <apos>:
        s2 = Mid(string1, 1, p1) ' extract from start To the <cmt>
        s2 = Replace(s2, "\" & apo, "\@")                               ' transform escaped apos (<\apo>) To <\@> For the Next step
        l1 = Len(s2)
        s2 = Replace(s2, apo, "")                                       ' remove the remaining <apo>s, these are the non-escaped ones
        If (l1 - Len(s2)) Mod 2 = 0 Then
            ' outside of <apo>, Then Do the replacement
            string1 = Mid(string1, 1, p1 - 1) & tbinserted & Mid(string1, p1 + Len(tbremoved))
            p0 = p1 + Len(tbinserted)
        Else
            ' inside  of <apo>, Then Do nothing
            p0 = p1 + 1
        End If
    Loop
    strReplaceNonLits = string1
End Function

' 过程：strRemoveComments
' 功能：删除配置串中不在单引号字面量内的双引号注释（从双引号到行尾），
'       同样识别 \' 转义引号。
Private Function strRemoveComments(string1) As String
    Const eol = vbNewLine ' end of line; (vbNewLine=chr(13)+chr(10) )
    Const apo = "'" ' special character For literals
    Const cmt = """" ' special character For comments
    
    Dim p0, p1, p2, p3 As Long ' positions
    Dim l1 As Long ' lengths
    Dim s2 As String ' string To check For <apo>s
    
    p0 = 1
    Do While p0 <> 0
        ' a) Find first <cmt>.
        p1 = InStr(p0, string1, cmt, vbTextCompare)
        If p1 = 0 Then Exit Do
        
        ' b) Check If it is Not enclosed in <apos>:
        p2 = InStrRev(string1, eol, p1, vbTextCompare) ' find start of line (= previous eol+len(eol))
        If p2 = 0 Then ' no previous start of line,
            p2 = 1 '   Then the line starts at 1
        Else
            p2 = p2 + Len(eol) '   Else the line starts after the eol
        End If
        s2 = Mid(string1, p2, p1 - p2) ' extract from start To the <cmt>
        s2 = Replace(s2, "\" & apo, "\@")                               ' transform escaped apos (<\apo>) To <\@> For the Next step
        l1 = Len(s2)
        s2 = Replace(s2, apo, "")                                       ' remove the remaining <apo>s, these are the non-escaped ones
        If (l1 - Len(s2)) Mod 2 = 0 Then ' If the number is even, we are outside <' '>
            ' outside of <apo>, Then remove <cmt> And rest of line
            p3 = InStr(p1, string1, eol, vbTextCompare) ' find Next end of line
            string1 = Mid(string1, 1, p1 - 1) & Mid(string1, p3) ' remove from <cmt> (incl) To end of line (excl)
            p0 = (p1 - 1) + 1 + Len(eol) ' where To continue the search
        Else
            ' inside  of <apo>, Then leave the <cmt>
            p0 = p1 + 1
            
        End If
    Loop
    
    strRemoveComments = string1
End Function

' 过程：UnCAPS
' 功能：临时取消范围的“全部大写”字体格式并返回其文本
'       （读取 SEQ 域代码时避免被全大写显示干扰）。
Private Function UnCAPS(aInput As Variant) As String
    Dim result As String
    
    aInput.Font.AllCaps = False
    result = aInput.text
    
    UnCAPS = result
End Function

' ============================================================================================
'
' === The end
'
' ============================================================================================

' 过程：About_RibbonFun（Ribbon：关于）
' 功能：弹窗显示模板名称、简介、非商业用途提示、版本号、作者与项目地址。
Public Sub About_RibbonFun(ByVal control As IRibbonControl)
    MsgBox TEXT_AppName + vbCrLf _
         + vbCrLf _
         + TEXT_Description + vbCrLf _ + vbCrLf _
         + TEXT_NonCommecialPrompt + vbCrLf + vbCrLf _
         + TEXT_VersionPrompt + Version + vbCrLf _
         + TEXT_Author + vbCrLf _ + vbCrLf _
         + TEXT_GiteeUrl + vbCrLf _
         + TEXT_GithubUrl, _
        vbOKOnly + vbInformation, C_TITLE
End Sub

' 过程：GetLatestVersion_Github_RibbonFun（Ribbon：GitHub 发布页）
' 功能：用资源管理器打开 GitHub 仓库地址。
Public Sub GetLatestVersion_Github_RibbonFun(ByVal control As IRibbonControl)
    On Error GoTo errHandle
    
    Shell "explorer.exe " & TEXT_GithubUrl
    
    Exit Sub
    
errHandle:
    If err.Number = ERR_USRMSG Then
        MsgBox err.Description, vbExclamation, C_TITLE
    ElseIf err.Number <> ERR_CANCEL Then
        MsgBox "发生错误 (MakeStandard): " & err.Description, vbCritical, C_TITLE
    End If
End Sub

' 过程：GetLatestVersion_Gitee_RibbonFun（Ribbon：Gitee 发布页）
' 功能：用资源管理器打开 Gitee 仓库地址。
Public Sub GetLatestVersion_Gitee_RibbonFun(ByVal control As IRibbonControl)
    On Error GoTo errHandle
    
    Shell "explorer.exe " & TEXT_GiteeUrl
    
    Exit Sub
    
errHandle:
    If err.Number = ERR_USRMSG Then
        MsgBox err.Description, vbExclamation, C_TITLE
    ElseIf err.Number <> ERR_CANCEL Then
        MsgBox "发生错误 (MakeStandard): " & err.Description, vbCritical, C_TITLE
    End If
End Sub

' 在选中段落或整个文档中，删除中英文字符间、段落开始前、段落结束后、中文标点前后的空格（不会删除英文间的空格）
' 过程：RemoveSpaces_RibbonFun（Ribbon：删除多余空格）
' 功能：对选区（未选中文本时先询问，确认后对整个文档）依次执行：
'       1) 删除中文与相邻英文/数字之间的空格；
'       2) 删除中文标点前、后的多余空格；
'       3) 删除段落标记(^13)与手动换行(^l)前后的行首/行尾空格。
Public Sub RemoveSpaces_RibbonFun(ByVal control As IRibbonControl)
    Dim myRange As Range
    Dim response As VbMsgBoxResult
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "删除多余空格"
    
    ' 判断是否有选中文本
    If selection.Type <> wdSelectionIP Then
        ' 如果有选中文本，只在选区内操作
        Set myRange = selection.Range
    Else
        ' 如果没有选中文本，在整个文档操作
        Set myRange = ActiveDocument.content
        response = MsgBox("没有选中文本，将在整个文档中清理空格。" & vbCrLf & _
                         "是否继续？", vbQuestion + vbYesNoCancel, "确认继续操作")
        ' 检查用户选择
        If response = vbCancel Or response = vbNo Then
            ur.EndCustomRecord
            Exit Sub
        End If
    End If

    ' 删除中文文本中英文单词间的空格（中英文混排时）
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "([!一-龠 ，。！？；：（）【】《》、“”‘’])([ ]@)([一-龠，。！？；：“”‘’（）【】《》、])"  ' 非中文字母字符+空格+中文字符
        .replacement.text = "\1\3"  ' 删除空格
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "([一-龠，。！？；：（）【】《》、“”‘’])([ ]@)([!一-龠 ，。！？；：“”‘’（）【】《》、])"  ' 中文字符+空格+非中文字母字符
        .replacement.text = "\1\3"  ' 删除空格
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    ' 删除中文标点符号前的空格
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "([ ]@)([，。！？；：（）【】《》、“”‘’])"  ' 空格+中文标点
        .replacement.text = "\2"  ' 删除空格
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    ' 删除中文标点符号后的空格（除了某些英文标点后可能需要空格的情况）
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "([，。！？；：（）【】《》、“”‘’])([ ]@)"  ' 中文标点+空格
        .replacement.text = "\1"  ' 删除空格
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    ' 删除行首空格
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "^13[ ]@"  ' 段落标记后的空格
        .replacement.text = "^13"  ' 只保留段落标记
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    ' 删除行尾空格
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "[ ]@^13"  ' 空格+段落标记
        .replacement.text = "^13"  ' 只保留段落标记
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
        ' 删除行首空格
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "^l[ ]@"  ' 段落标记后的空格
        .replacement.text = "^l"  ' 只保留段落标记
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    ' 删除行尾空格
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "[ ]@^l"  ' 空格+段落标记
        .replacement.text = "^l"  ' 只保留段落标记
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    MsgBox "多余空格清理完成！"
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "删除多余空格时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 在选中段落或整个文档中，使用中文标点替换中文字符间的英文标点
' 过程：ReplacePunctuationInChinese_RibbonFun（Ribbon：替换英文标点）
' 功能：对选区（未选中文本时先询问，确认后对整个文档），把夹在两个中文字符
'       之间的英文标点 , . ? ! : ; 替换为对应的中文全角标点。
Public Sub ReplacePunctuationInChinese_RibbonFun(ByVal control As IRibbonControl)
    Dim myRange As Range
    Dim response As VbMsgBoxResult
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "替换英文标点"
    
    ' 判断是否有选中文本
    If selection.Type <> wdSelectionIP Then
        Set myRange = selection.Range
    Else
        Set myRange = ActiveDocument.content
        response = MsgBox("没有选中文本，将在整个文档中替换英文标点。" & vbCrLf & _
                         "是否继续？", vbQuestion + vbYesNoCancel, "确认继续操作")
        ' 检查用户选择
        If response = vbCancel Or response = vbNo Then
            ur.EndCustomRecord
            Exit Sub
        End If
    End If
    
    ' 定义要替换的标点对
    Dim punctPairs As Variant
    punctPairs = Array( _
        ",", "，", _
        ".", "。", _
        "\?", "？", _
        "\!", "！", _
        ":", "：", _
        ";", "；" _
    )
    
    ' 逐个替换标点（在中文字符上下文中的）
    Dim i As Long
    For i = LBound(punctPairs) To UBound(punctPairs) Step 2
        With myRange.Find
            .ClearFormatting
            .replacement.ClearFormatting
            .text = "([一-龠])(" & punctPairs(i) & ")([一-龠])"
            .replacement.text = "\1" & punctPairs(i + 1) & "\3"
            .MatchWildcards = True
            .Execute Replace:=wdReplaceAll
        End With
    Next i
    
    MsgBox "标点替换完成！", vbInformation
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "替换英文标点时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：CheckUpdate_RibbonFun（Ribbon：检查更新）
' 功能：请求 Gitee Releases API（owner=tiejunwang，repo=cuit_thesis_template）
'       获取最新发布 tag，与当前 Version 比较；有新版本则询问后打开 Gitee 发布页，
'       否则提示当前已是最新版本。
Public Sub CheckUpdate_RibbonFun(ByVal control As IRibbonControl)
    Dim http As Object
    Dim url As String
    Dim response As String
    Dim latestVersion As String
    Dim currentVersion As String
    Dim json As Object
    
    ' 设置当前版本和项目版本库信息
    currentVersion = Mid$(Version, 2) ' 当前版本号
    Dim repoOwner As String
    Dim repoName As String
    'repoOwner = "sk8boy"      ' GitHub用户名
    repoOwner = "tiejunwang"      ' Gitee用户名
    repoName = "cuit_thesis_template"  ' 仓库名称
    
    On Error GoTo ERROR_HANDLER
    
    ' 创建HTTP对象
    Set http = CreateObject("MSXML2.XMLHTTP")
    
    ' GitHub API URL - 获取最新发布版本
    'url = "https://api.github.com/repos/" & repoOwner & "/" & repoName & "/releases/latest"
    url = "https://gitee.com/api/v5/repos/" & repoOwner & "/" & repoName & "/releases/latest"
    
    ' 发送GET请求
    With http
        .Open "GET", url, False
        .setRequestHeader "Content-Type", "application/json"
        .setRequestHeader "User-Agent", "VBA-GitHub-Updater" ' GitHub要求User-Agent
        .send
    End With
    
    ' 检查响应状态
    If http.Status <> 200 Then
        MsgBox "无法连接到GitHub: HTTP " & http.Status, vbExclamation
        Exit Sub
    End If
    
    ' 获取响应内容
    response = http.responseText
    
    ' 解析JSON响应（简单文本处理方式）
    latestVersion = ExtractVersionFromJSON(response)

    If latestVersion = "" Then
        MsgBox "无法解析版本信息", vbExclamation
        Exit Sub
    End If
    
    ' 比较版本
    If CompareVersions(latestVersion, currentVersion) > 0 Then
        ' 有新版本
        Dim userChoice As VbMsgBoxResult
        userChoice = MsgBox("发现新版本: " & latestVersion & vbCrLf & _
                           "当前版本: " & currentVersion & vbCrLf & vbCrLf & _
                           "是否打开Gitee发布页面？", vbQuestion + vbYesNo, "发现更新")
        
        If userChoice = vbYes Then
            ' 打开浏览器前往发布页面
            'Shell "explorer.exe " & "https://github.com/" & repoOwner & "/" & repoName & "/releases/latest"
            Shell "explorer.exe " & "https://gitee.com/" & repoOwner & "/" & repoName & "/releases/latest"
        End If
    Else
        MsgBox "当前已是最新版本: " & currentVersion, vbInformation
    End If
    
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg err, "检查模板更新时出错: "
End Sub

' 从JSON响应中提取版本号
' 过程：ExtractVersionFromJSON
' 功能：从 Gitee 返回的 JSON 文本中提取 tag_name 字段的值，并去掉前缀 v。
Private Function ExtractVersionFromJSON(jsonText As String) As String
    Dim versionTag As String
    Dim startPos As Long
    Dim endPos As Long
    
    ' 查找 "tag_name" 字段
    startPos = InStr(1, jsonText, """tag_name"":""")
    If startPos > 0 Then
        startPos = startPos + Len("""tag_name"":""")
        endPos = InStr(startPos, jsonText, """")
        If endPos > startPos Then
            versionTag = Mid(jsonText, startPos, endPos - startPos)
            ' 移除可能的"v"前缀
            If Left(versionTag, 1) = "v" Then
                versionTag = Mid(versionTag, 2)
            End If
            ExtractVersionFromJSON = versionTag
        End If
    End If
End Function

' 比较版本号 (返回: 1=version1>version2, 0=相等, -1=version1<version2)
' 过程：CompareVersions
' 功能：按点号分段比较两个版本号（缺段按 0 处理），
'       返回 1 / 0 / -1 分别表示 version1 大于 / 等于 / 小于 version2。
Private Function CompareVersions(version1 As String, version2 As String) As Integer
    Dim v1Parts() As String
    Dim v2Parts() As String
    Dim i As Integer
    
    ' 分割版本号
    v1Parts = Split(version1, ".")
    v2Parts = Split(version2, ".")
    
    ' 比较每个部分
    For i = 0 To IIf(UBound(v1Parts) > UBound(v2Parts), UBound(v1Parts), UBound(v2Parts))
        Dim v1Part As Long
        Dim v2Part As Long
        
        ' 获取当前部分，如果不存在则设为0
        If i <= UBound(v1Parts) Then
            v1Part = val(v1Parts(i))
        Else
            v1Part = 0
        End If
        
        If i <= UBound(v2Parts) Then
            v2Part = val(v2Parts(i))
        Else
            v2Part = 0
        End If
        
        ' 比较
        If v1Part > v2Part Then
            CompareVersions = 1
            Exit Function
        ElseIf v1Part < v2Part Then
            CompareVersions = -1
            Exit Function
        End If
    Next i
    
    ' 所有部分都相等
    CompareVersions = 0
End Function

' 过程：ShowErrorMsg
' 功能：统一错误处理：ERR_USRMSG 仅提示错误描述；ERR_CANCEL 静默；
'       其余弹窗显示“上下文消息 + 错误描述”（严重错误图标）。
Private Sub ShowErrorMsg(err As ErrObject, msg As String)
    If err.Number = ERR_USRMSG Then
        MsgBox err.Description, vbExclamation, C_TITLE
    ElseIf err.Number <> ERR_CANCEL Then
        MsgBox msg & vbCrLf & vbCrLf & err.Description, vbCritical, C_TITLE
    End If
End Sub

' 过程：ChangeTemplate_RibbonFun（Ribbon：更换模板）
' 功能：弹出文件对话框选择 .dot / .dotm 模板；从文件名解析版本号，
'       若不含版本信息或版本不高于当前版本，则警告并让用户确认是否继续；
'       确认后把当前文档的 AttachedTemplate 切换为所选模板，
'       同时关闭“打开时更新样式”以免覆盖文档已有格式。
Public Sub ChangeTemplate_RibbonFun(ByVal control As IRibbonControl)
    Dim fd As FileDialog
    Dim chosenFile As String
    Dim filePath As String
    Dim newVersion As String
    Dim changeFile As Boolean
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "替换论文模板"
    changeFile = True
    
    ' 1. 创建并初始化一个“打开文件”对话框
    Set fd = Application.FileDialog(msoFileDialogOpen)
    With fd
        ' 2. 设置对话框属性
        .title = "请选择新的模板文件" ' 设置对话框标题
        .InitialFileName = Environ("USERPROFILE") & "\Documents\" ' 设置初始路径
        .AllowMultiSelect = False ' 设置为False，只允许选择单个文件
        
        ' 3. 清除现有过滤器并添加新的
        .Filters.Clear
        .Filters.Add "Template Files", "*.dot; *.dotm"
        .Filters.Add "All Files", "*.*"
        
        ' 4. 显示对话框 (-1 为成功点击打开，0 为取消)
        If .Show = -1 Then
            ' 5. 获取用户选择的第一个（也是唯一一个）文件的完整路径
            filePath = .SelectedItems(1)
            
            newVersion = ExtractVersionFromFilePath(filePath)
            
            If newVersion = "" Or CompareVersions(newVersion, Version) <= 0 Then
                Dim userChoice As VbMsgBoxResult
                userChoice = MsgBox("警告：文件 " & filePath & " 中不包含任何版本信息或不是更高版本的模板。" & vbCrLf & _
                           "确认继续替换成该模板文件？", vbQuestion, "确认替换模板文件")
                
                If Not userChoice = vbYes Then
                    changeFile = False
                End If
            End If
            
            If changeFile Then
                With ActiveDocument
                    .UpdateStylesOnOpen = False
                    .AttachedTemplate = filePath
                End With
    
                MsgBox "已更新本文档使用的模板: " & vbNewLine & filePath, vbInformation
            End If
        End If
    End With
    
    ' 6. 释放对象
    Set fd = Nothing

    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "替换论文模板时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：ExtractVersionFromFilePath
' 功能：从文件名中提取版本号：找到字母 v 后，连续读取数字与点号组成的部分，
'       供“更换模板”校验新旧版本使用。
Private Function ExtractVersionFromFilePath(filePath As String) As String
    Dim fileName As String
    Dim vPosition As Long
    Dim startPos As Long
    Dim i As Long
    Dim versionString As String
    Dim currentChar As String
    
    ' 1. 从完整路径中提取文件名（不含路径和扩展名）
    fileName = Mid(filePath, InStrRev(filePath, "\") + 1) ' 获取带扩展名的文件名
    fileName = Left(fileName, InStrRev(fileName, ".") - 1) ' 去除扩展名
    
    ' 2. 查找 "v" 或 "V" 的位置（不区分大小写）
    vPosition = InStr(1, fileName, "v", vbTextCompare)
    If vPosition = 0 Then
        ExtractVersion = "未找到版本信息"
        Exit Function
    End If
    
    ' 3. 设置版本信息开始位置（v字母之后）
    startPos = vPosition + 1
    versionString = ""
    
    ' 4. 从v后面开始遍历字符，直到遇到非版本字符（非数字、非点号）
    For i = startPos To Len(fileName)
        currentChar = Mid(fileName, i, 1)
        
        ' 如果是数字或点号，则认为是版本号的一部分
        If IsNumeric(currentChar) Or currentChar = "." Then
            versionString = versionString & currentChar
        ' 遇到其他非版本字符则停止
        Else
            Exit For
        End If
    Next i
    
    ' 5. 返回结果
    If versionString = "" Then
        ExtractVersion = ""
    Else
        ExtractVersion = versionString
    End If
End Function
