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
