VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} BaseInfoForm 
   Caption         =   "论文基础信息"
   ClientHeight    =   8180
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   8000
   OleObjectBlob   =   "BaseInfoForm.frx":0000
   StartUpPosition =   1  '所有者中心
End
Attribute VB_Name = "BaseInfoForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


' ============================================================
' 窗体：BaseInfoForm（论文基础信息录入窗体）
' 作用：集中录入封面/扉页所需的基础信息（中英文题目、作者、学号、
'       学院、专业、导师及其职称等），点击“确定”后通过
'       UpdateContentControl 将内容写回文档中同名标题的内容控件。
' 说明：文本框等控件布局保存在同名 BaseInfoForm.frx 中。
' ============================================================
'
' 过程：OkBtn_Click（“确定”按钮）
' 功能：读取各文本框内容 -> 存入全局变量 -> 同步到文档内容控件
'       -> 关闭窗体；整个过程包在一条自定义撤销记录中，可一键撤销。
Private Sub OkBtn_Click() ' 确定按钮
    Dim ur  As UndoRecord

    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "更新基础信息"

    ' 把各文本框内容保存到全局变量，供其他模块及后续操作使用
    titleCN = tbTitleCN.Value
    titleEN = tbTitleEN.Value
    studentName = tbName.Value
    studentNo = tbStudentNo.Value
    college = tbCollege.Value
    major = tbMajor.Value
    firstTeacherName = tbFirstTeacherName.Value
    firstTeacherTitle = tbFirstTeacherTitle.Value
    otherTeacherName = tbOtherTeacherName.Value
    otherTeacherTitle = tbOtherTeacherTitle.Value

    ' 将去首尾空格后的内容同步到文档内容控件（按标题取第一个匹配控件）
    ' 中文题目在封面与扉页各有一处，分别写入“封面中文题目”与“论文题目”
    UpdateContentControl "封面中文题目", Trim(titleCN)
    
    UpdateContentControl "论文题目", Trim(titleCN)

    UpdateContentControl "封面英文题目", Trim(titleEN)

    UpdateContentControl "作者", Trim(studentName)
    
    UpdateContentControl "学号", Trim(studentNo)
    
    UpdateContentControl "学院", Trim(college)
    
    UpdateContentControl "专业", Trim(major)
    
    ' 导师姓名需同时写入“导师”与“指导老师”两个内容控件
    UpdateContentControl "导师", Trim(firstTeacherName)
    
    UpdateContentControl "指导老师", Trim(firstTeacherName)

    UpdateContentControl "职称", Trim(firstTeacherTitle)

    UpdateContentControl "辅助导师", Trim(otherTeacherName)

    UpdateContentControl "辅助导师职称", Trim(otherTeacherTitle)

    Unload Me ' 关闭窗体

    ur.EndCustomRecord
    Exit Sub

' 错误处理：ERR_USRMSG 仅提示用户；ERR_CANCEL 为用户取消，静默退出；
'           其余错误按严重错误弹窗提示。
ERROR_HANDLER:
    If err.Number = ERR_USRMSG Then
        MsgBox err.Description, vbExclamation, C_TITLE
    ElseIf err.Number <> ERR_CANCEL Then
        MsgBox "更新基础信息时发生错误: " & err.Description, vbCritical, C_TITLE
    End If
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：CancelBtn_Click（“取消”按钮）
' 功能：关闭窗体，不做任何修改。
Private Sub CancelBtn_Click() ' 取消按钮
    Unload Me
End Sub

' 过程：GetContentControl
' 功能：按标题查找文档中第一个内容控件并返回其文本。
' 参数：title - 内容控件标题
' 返回：控件文本；去首尾空格后为空则返回空字符串；
'       控件不存在或出错时同样返回空字符串。
Private Function GetContentControl(title As String) As String
    On Error GoTo ErrorHandler
    
    Dim cc As ContentControl
    Dim content As String
    
    ' 按标题取文档中第一个匹配的内容控件（不存在时会出错，由 ErrorHandler 兜底）
    Set cc = ActiveDocument.SelectContentControlsByTitle(title).item(1)
    content = cc.Range.text
    
    ' 去除首尾空格后检查是否为空
    If Trim(content) = "" Then
        GetContentControl = ""
    Else
        GetContentControl = content
    End If
    
    Exit Function
    
ErrorHandler:
    GetContentControl = ""
End Function


' 过程：UserForm_Initialize
' 功能：窗体初始化。先读取文档内容控件当前值存入全局变量，再将非占位符
'       的内容回填到对应文本框（仍为模板占位符时不回填，保持空白便于录入）。
Private Sub UserForm_Initialize()
    titleCN = GetContentControl("封面中文题目")
    titleEN = GetContentControl("封面英文题目")
    studentName = GetContentControl("作者")
    studentNo = GetContentControl("学号")
    college = GetContentControl("学院")
    major = GetContentControl("专业")
    firstTeacherName = GetContentControl("导师")
    firstTeacherTitle = GetContentControl("职称")
    otherTeacherName = GetContentControl("辅助导师")
    otherTeacherTitle = GetContentControl("辅助导师职称")
    
    ' 以下逐项回填文本框：内容与模板默认占位符相同则视为未填写，不显示
    If titleCN <> "论文中文题目" Then
        tbTitleCN.Value = titleCN
    End If
    
    If titleEN <> "Thesis Title" Then
        tbTitleEN.Value = titleEN
    End If
    
    If studentName <> "姓名" Then
        tbName.Value = studentName
    End If
    
    If studentNo <> "学号" Then
        tbStudentNo.Value = studentNo
    End If
    
    If college <> "学院" Then
        tbCollege.Value = college
    End If
    
    If major <> "专业" Then
        tbMajor.Value = major
    End If
    
    If firstTeacherName <> "导师姓名" Then
        tbFirstTeacherName.Value = firstTeacherName
    End If
    
    If firstTeacherTitle <> "职称" Then
        tbFirstTeacherTitle.Value = firstTeacherTitle
    End If
    
    If otherTeacherName <> "导师姓名" Then
        tbOtherTeacherName.Value = otherTeacherName
    End If
    
    If otherTeacherTitle <> "职称" Then
        tbOtherTeacherTitle.Value = otherTeacherTitle
    End If
End Sub

