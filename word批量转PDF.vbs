On Error Resume Next

Const wdExportFormatPDF = 17

Set oWord = CreateObject("Word.Application")
Set fso = CreateObject("Scripting.FileSystemObject")
Set fds = fso.GetFolder(".")

For Each ff In fds.Files
    If (LCase(Right(ff.Name, 4)) = ".doc" Or LCase(Right(ff.Name, 4)) = "docx") And Left(ff.Name, 1) <> "~" Then
        Set oDoc = oWord.Documents.Open(ff.Path)
        oDoc.ExportAsFixedFormat Left(ff.Path, InStrRev(ff.Path, ".")) & "pdf", wdExportFormatPDF
        If Err.Number <> 0 Then
            MsgBox Err.Description
        End If
        oDoc.Close
    End If
Next

oWord.Quit
Set oDoc = Nothing
Set oWord = Nothing

MsgBox "All done!"
