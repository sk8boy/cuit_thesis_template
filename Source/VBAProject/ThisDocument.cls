VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisDocument"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

' ============================================================
' 模块：ThisDocument（文档类模块，代码随 Word 文档保存）
' 作用：响应文档级事件：
'   Document_Open                  打开文档时刷新 SEQ 序号域、恢复页面设置
'   Document_ContentControlOnExit  离开“论文密级”下拉控件时联动更新声明页
' ============================================================
'
' 过程：Document_Open
' 功能：打开文档时自动执行。刷新全文中所有 SEQ（题注/编号）域；
'       将文档标记为已保存（避免仅因自动更新域而弹出保存提示）；
'       最后调用 RestorePageSetup 检查并恢复标准页面设置。
Private Sub Document_Open()
    Dim ur  As UndoRecord
    Dim objField  As Field

    On Error Resume Next
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "更新所有序号"
    'Update fields
    ' 只更新 SEQ 域（图表、公式等自动序号），其余域保持原样
    For Each objField In ActiveDocument.Fields
       If objField.Type = wdFieldSequence Then
          objField.Update
       End If
    Next
    ur.EndCustomRecord
    'If no other change is made (except for updating the fields), allow closing without saving
    ActiveDocument.Saved = True
    'Check for standard page setup
    RestorePageSetup
End Sub

' 如果是文档中的内容控件下拉列表
' 过程：Document_ContentControlOnExit
' 功能：离开内容控件时触发。仅当离开的是“论文密级”下拉框时，
'       按其当前取值调用 UpdateControlsBySelection 做联动处理。
Private Sub Document_ContentControlOnExit(ByVal ContentControl As ContentControl, Cancel As Boolean)
    ' 检查是否是触发下拉列表
    If ContentControl.title = "论文密级" Then
        Dim selectedValue As String
        selectedValue = ContentControl.Range.text
        Call UpdateControlsBySelection(selectedValue)
    End If
End Sub

' 核心控制函数
' 过程：UpdateControlsBySelection
' 功能：按“论文密级”的取值联动更新声明页：
'       公开 - 清空保密期限/解密时间/密级文字/签名时间等并锁定相关控件；
'       其他 - 将所选密级写入声明页，并解锁保密期限、解密时间等控件。
' 参数：selection - “论文密级”下拉框当前选中的文本
Private Sub UpdateControlsBySelection(ByVal selection As String)
    Dim cc As ContentControl
    Dim controlGroup As String
    
    ' 定义控件分组
    Dim editableGroup As Collection
    Dim readonlyGroup As Collection
    
    Set editableGroup = New Collection
    Set readonlyGroup = New Collection

    ' 根据不同选项配置控件权限
    Select Case selection
        ' 公开：清空涉密字段并锁定为不可编辑
        Case "公开"
            UpdateContentControl "保密期限", "    "
            UpdateContentControl "解密时间", "年 月 日"
            UpdateContentControl "声明表格密级", "    "
            UpdateContentControl "声明文字密级", "     "
            UpdateContentControl "密级作者签名时间", "年 月 日"
            UpdateContentControl "密级导师签名时间", "年 月 日"
            UpdateContentControl "密级保密办审核时间", "年 月 日"
            Call SetGroupEditable(Array("保密期限", "解密时间", "密级作者签名时间", "密级导师签名时间", "密级保密办审核时间"), False)
            
        ' 涉密（内部、秘密等）：密级写入声明页，解锁涉密字段供填写
        Case Else
            UpdateContentControl "声明表格密级", selection
            UpdateContentControl "声明文字密级", selection
            Call SetGroupEditable(Array("保密期限", "解密时间", "密级作者签名时间", "密级导师签名时间", "密级保密办审核时间"), True)
            
    End Select
End Sub

' 批量设置控件组
' 过程：SetGroupEditable
' 功能：按标题数组批量设置一组内容控件的锁定状态。
' 参数：titles   - 内容控件标题数组
'       editable - True 允许编辑；False 锁定（内容不可改且控件不可删）
' 说明：LockContents 控制控件内容能否编辑；
'       LockContentControl 控制控件本身能否被删除。
Private Sub SetGroupEditable(ByVal titles As Variant, ByVal editable As Boolean)
    Dim i As Integer
    Dim cc As ContentControl
    
    For i = LBound(titles) To UBound(titles)
        For Each cc In ActiveDocument.ContentControls
            If cc.title = titles(i) Then
                cc.LockContents = Not editable ' 控件内容是否可编辑
                cc.LockContentControl = Not editable ' 控件本身是否可被删除
                Exit For
            End If
        Next cc
    Next i
End Sub

' 获取所有控件标题
' 过程：GetAllControlTitles
' 功能：返回文档中所有内容控件的标题组成的数组。
' 说明：当前版本未被调用，保留作调试/扩展用途。
Private Function GetAllControlTitles() As Variant
    Dim titles() As String
    Dim cc As ContentControl
    Dim i As Integer
    
    ' 按内容控件总数预分配数组，再逐个填入标题
    ReDim titles(0 To ActiveDocument.ContentControls.Count - 1)
    i = 0
    
    For Each cc In ActiveDocument.ContentControls
        titles(i) = cc.title
        i = i + 1
    Next cc
    
    GetAllControlTitles = titles
End Function


