Attribute VB_Name = "modTestSaveRetry"
'---------------------------------------------------------------------------------------
' Module    : modTestSaveRetry
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/29/2026
' Purpose   : Tests for the errors that make SaveComponentAsText try again.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
Option Private Module
'@Folder("Tests.Core")
'@Tag("unit")


Public Sub TestFailedSaveIsRetried()
    TestAssert CanRetrySaveError(3002), "3002, could not open file"
    TestAssert CanRetrySaveError(3021), "3021, no current record"
    TestAssert CanRetrySaveError(3709), "3709, search key not found"
    TestAssert CanRetrySaveError(2486), "an error that has not been seen before"
End Sub


Public Sub TestMissingDataMacroIsNotRetried()
    TestAssert Not CanRetrySaveError(2950), "2950, table without a data macro"
    TestAssert Not CanRetrySaveError(0), "0, no error"
End Sub


Public Sub TestSaveWithoutFileIsDetected()

    Dim strFile As String

    ' GetTempFile leaves an empty file, which is what remains when nothing is written
    strFile = GetTempFile
    TestAssert Not HasFileContent(strFile), "an empty file does not count as saved"
    WriteFile "content", strFile
    TestAssert HasFileContent(strFile), "a file with content counts as saved"
    DeleteFile strFile
    TestAssert Not HasFileContent(strFile), "a missing file does not count as saved"

End Sub


Public Sub TestRetryDoesNotNeedTheFailedFile()

    Dim strFailed As String
    Dim strNext As String
    Dim intHandle As Integer
    Dim lngError As Long

    ' A failed attempt can leave a file that is still open and cannot be deleted
    strFailed = GetTempFile
    WriteFile "partial", strFailed
    intHandle = FreeFile
    Open strFailed For Binary Access Read Write Lock Read Write As #intHandle

    lngError = TryReplaceTempFile(strFailed, strNext)
    TestAssert lngError = 0, "a locked file does not raise an error, got " & lngError
    TestAssert FSO.FileExists(strFailed), "the locked file could not be deleted"
    TestAssert Len(strNext) > 0 And strNext <> strFailed, "the next attempt uses another file"
    TestAssert FSO.FileExists(strNext) And Not HasFileContent(strNext), "the next file starts empty"
    Close #intHandle

    ' Without a lock, the failed file is deleted
    DeleteFile strNext
    strNext = ReplaceTempFile(strFailed)
    TestAssert Not FSO.FileExists(strFailed), "a failed file that is not locked is deleted"
    DeleteFile strNext

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TryReplaceTempFile
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/30/2026
' Purpose   : Call ReplaceTempFile and return the error number, or 0 if there was none.
'---------------------------------------------------------------------------------------
'
Private Function TryReplaceTempFile(strFile As String, ByRef strNext As String) As Long
    LogUnhandledErrors
    On Error Resume Next
    strNext = ReplaceTempFile(strFile)
    TryReplaceTempFile = Err.Number
    Err.Clear
End Function
