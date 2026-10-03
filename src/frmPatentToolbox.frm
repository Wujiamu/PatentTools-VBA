VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPatentToolbox
   Caption         =   "专利文档工具箱"
   ClientHeight    =   6900
   ClientLeft      =   240
   ClientTop       =   915
   ClientWidth     =   7800
   OleObjectBlob   =   "frmPatentToolbox.frx":0000
   StartUpPosition =   1  '所有者中心
End
Attribute VB_Name = "frmPatentToolbox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mBusy As Boolean
Private mCloseRequested As Boolean

Private Sub UserForm_Initialize()
    Me.Caption = "专利文档工具箱"
    lblStatus.Caption = "就绪。"
    UpdateDocumentInfo
End Sub
Private Sub UserForm_Activate()
    If Not mBusy Then UpdateDocumentInfo
End Sub

Private Sub cmdClaimFigureTag_Click()
    RunToolFromButton "claim-figure-tag"
End Sub

Private Sub cmdEmbodimentFigureTag_Click()
    RunToolFromButton "embodiment-figure-tag"
End Sub

Private Sub cmdClaimToInvention_Click()
    RunToolFromButton "claim-to-invention"
End Sub

Private Sub cmdHeaderSync_Click()
    RunToolFromButton "header-sync"
End Sub

Private Sub cmdCleanFormatFull_Click()
    RunToolFromButton "clean-format-full"
End Sub

Private Sub cmdCleanFormatSelection_Click()
    RunToolFromButton "clean-format-selection"
End Sub

Private Sub cmdRefresh_Click()
    UpdateDocumentInfo
    lblStatus.Caption = "状态已刷新。"
End Sub

Private Sub cmdClose_Click()
    mCloseRequested = True
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    mCloseRequested = True
End Sub

Private Sub RunToolFromButton(ByVal toolId As String)
    If mBusy Then Exit Sub

    mBusy = True
    On Error GoTo ErrorHandler

    UpdateDocumentInfo
    lblStatus.Caption = "正在执行，请稍候……"

    ' 隐藏面板，使 Word 文档和当前选区重新成为用户操作焦点。
    Me.Hide
    DoEvents

    Dim succeeded As Boolean
    succeeded = modToolDispatcher.RunPatentTool(toolId)

    If Not mCloseRequested Then
        UpdateDocumentInfo
        If succeeded Then
            lblStatus.Caption = "执行完成。"
        Else
            lblStatus.Caption = "执行失败，请根据提示检查文档。"
        End If
        Me.Show vbModeless
    End If

    mBusy = False
    Exit Sub

ErrorHandler:
    mBusy = False
    If Not mCloseRequested Then Me.Show vbModeless
    MsgBox "面板调用失败：" & Err.Description, vbCritical, "专利文档工具箱"
End Sub

Private Sub UpdateDocumentInfo()
    On Error GoTo NoDocument

    If Documents.Count = 0 Then GoTo NoDocument

    Dim docName As String
    Dim selectionLength As Long

    docName = ActiveDocument.Name
    selectionLength = Selection.Range.End - Selection.Range.Start
    lblDocumentInfo.Caption = "活动文档：" & docName & "    |    当前选区：" & CStr(selectionLength) & " 个字符"
    Exit Sub

NoDocument:
    lblDocumentInfo.Caption = "活动文档：未检测到 Word 文档    |    当前选区：不可用"
End Sub
