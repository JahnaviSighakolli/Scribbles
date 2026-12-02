
Public Function DeployThisWorkbookEvents(ByVal targetWB As Workbook) As Boolean

    Dim sourceCM As Object
    Dim targetCM As Object
    Dim sourceCode As String
    Dim lineCount As Long

    On Error GoTo ErrorHandler

    If targetWB Is Nothing Then Exit Function

    'Read event code from Master.xlsm
    Set sourceCM = ThisWorkbook.VBProject.VBComponents("ThisWorkbook").CodeModule

    lineCount = sourceCM.CountOfLines

    If lineCount = 0 Then
        MsgBox "No ThisWorkbook event code found in Master.xlsm."
        Exit Function
    End If

    sourceCode = sourceCM.Lines(1, lineCount)

    'Get target ThisWorkbook code module
    Set targetCM = targetWB.VBProject.VBComponents("ThisWorkbook").CodeModule

    'Do not overwrite existing code
    If targetCM.CountOfLines > 0 Then
        MsgBox "Target ThisWorkbook is not empty. Deployment skipped."
        Exit Function
    End If

    'Insert event code
    targetCM.AddFromString sourceCode

    DeployThisWorkbookEvents = True
    Exit Function

ErrorHandler:
    MsgBox "ThisWorkbook event deployment failed: " & Err.Description
    DeployThisWorkbookEvents = False

End Function
