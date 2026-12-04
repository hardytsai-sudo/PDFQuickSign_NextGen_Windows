Attribute VB_Name = "PDFQuickSignButton"
Option Explicit

' 傳統版 Outlook：把本巨集加入「快速存取工具列」就會有一個簽署按鈕。
' 先啟動 PDFQuickSign.exe 一次，程式會登錄 EXE 所在位置。
Public Sub PDFQuickSign_Sign()
    On Error GoTo Failure
    Dim message As Outlook.MailItem
    Dim explorer As Outlook.Explorer
    Dim inspector As Outlook.Inspector
    Dim registry As Object
    Dim fso As Object
    Dim handoff As Object
    Dim launchExe As String
    Dim jobPath As String
    Dim tempDir As String
    Dim command As String
    Dim i As Long
    Dim hasPDF As Boolean

    Set explorer = Application.ActiveExplorer
    If Not explorer Is Nothing Then
        If explorer.Selection.Count > 1 Then
            MsgBox "一次請只選取一封郵件，避免回覆錯誤收件人。", vbExclamation, "PDF 快速簽名"
            Exit Sub
        End If
        If explorer.Selection.Count = 1 Then
            If TypeOf explorer.Selection.Item(1) Is Outlook.MailItem Then
                Set message = explorer.Selection.Item(1)
            End If
        End If
    End If
    If message Is Nothing Then
        Set inspector = Application.ActiveInspector
        If Not inspector Is Nothing Then
            If TypeOf inspector.CurrentItem Is Outlook.MailItem Then
                Set message = inspector.CurrentItem
            End If
        End If
    End If
    If message Is Nothing Then
        MsgBox "請先選取一封含 PDF 附件的郵件。", vbExclamation, "PDF 快速簽名"
        Exit Sub
    End If

    For i = 1 To message.Attachments.Count
        If LCase$(Right$(message.Attachments.Item(i).FileName, 4)) = ".pdf" Then
            hasPDF = True
            Exit For
        End If
    Next i
    If Not hasPDF Then
        MsgBox "這封郵件沒有 PDF 附件。", vbInformation, "PDF 快速簽名"
        Exit Sub
    End If
    If Len(message.EntryID) = 0 Then
        MsgBox "這封郵件尚未有 Outlook 識別碼，請先儲存或選擇已收到的郵件。", vbExclamation
        Exit Sub
    End If

    Set registry = CreateObject("WScript.Shell")
    launchExe = registry.RegRead("HKCU\Software\PDFQuickSign\ExePath")
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(launchExe) Then
        MsgBox "找不到 PDFQuickSign.exe；請先雙擊 EXE 啟動一次。", vbCritical
        Exit Sub
    End If

    tempDir = fso.GetSpecialFolder(2)
    jobPath = fso.BuildPath(tempDir, "PDFQuickSign_" & fso.GetTempName & ".txt")
    Set handoff = fso.CreateTextFile(jobPath, True, False)
    handoff.WriteLine message.EntryID
    handoff.WriteLine message.Parent.StoreID
    handoff.Close

    ' 直接啟動唯一的 EXE，不使用 cmd.exe 或 BAT。
    command = Chr$(34) & launchExe & Chr$(34) & _
              " --outlook-job " & Chr$(34) & jobPath & Chr$(34)
    registry.Run command, 1, False
    Exit Sub
Failure:
    MsgBox "無法開啟 PDF 快速簽名：" & Err.Description & vbCrLf & _
           "請先在固定位置執行 PDFQuickSign.exe 一次，再從 Outlook 按鈕啟動。", vbExclamation
End Sub
