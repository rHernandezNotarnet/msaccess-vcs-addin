Attribute VB_Name = "modTestSaveRetry"
'---------------------------------------------------------------------------------------
' Module    : modTestSaveRetry
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/29/2026
' Purpose   : Tests for exports that fail: when to try again, and what must stay as it was.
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
    Dim lngErr As Long
    Dim strErr As String

    On Error GoTo ErrHandler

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

CleanUp:
    On Error Resume Next
    Close #intHandle
    DeleteFile strFailed
    DeleteFile strNext
    Err.Clear
    If lngErr <> 0 Then TestAssert False, "retry file error " & lngErr & ": " & strErr
    Exit Sub

ErrHandler:
    lngErr = Err.Number
    strErr = Err.Description
    Resume CleanUp

End Sub


Public Sub TestTempQueryIsExportedOnRetry()

    Dim dbs As DAO.Database
    Dim strName As String
    Dim strLocked As String
    Dim strFile As String
    Dim intHandle As Integer
    Dim lngError As Long
    Dim lngErr As Long
    Dim strErr As String

    On Error GoTo ErrHandler

    Set dbs = CurrentDb
    strName = "qryTEMP_TestRetry"
    If QueryExists(dbs, strName) Then dbs.QueryDefs.Delete strName
    dbs.CreateQueryDef strName, "SELECT 1"

    ' The first attempt cannot write to its file, the next one uses another file
    strLocked = GetTempFile
    strFile = strLocked
    intHandle = FreeFile
    Open strLocked For Binary Access Read Write Lock Read Write As #intHandle
    lngError = TryExportTempQuery(dbs, strName, strFile)
    Close #intHandle

    TestAssert lngError = 0, "the query is exported in the end, got error " & lngError
    TestAssert strFile <> strLocked And HasFileContent(strFile), "the export is in another file"
    TestAssert Not QueryExists(dbs, strName), "the temporary query is deleted"

CleanUp:
    On Error Resume Next
    Close #intHandle
    dbs.QueryDefs.Delete strName
    DeleteFile strLocked
    DeleteFile strFile
    Err.Clear
    If lngErr <> 0 Then TestAssert False, "temporary query error " & lngErr & ": " & strErr
    Exit Sub

ErrHandler:
    lngErr = Err.Number
    strErr = Err.Description
    Resume CleanUp

End Sub


Public Sub TestTempQueryErrorIsRaised()

    Dim strFile As String
    Dim lngError As Long

    ' All the attempts fail, as there is no such query
    strFile = GetTempFile
    lngError = TryExportTempQuery(CurrentDb, "qryTEMP_DoesNotExist", strFile)
    TestAssert lngError <> 0, "the caller knows that there is no export"
    TestAssert Not FSO.FileExists(strFile), "the temporary file is deleted"

End Sub


Public Sub TestUcs2CheckLeavesNoQuery()

    Dim blnFirst As Boolean
    Dim dbs As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim intFound As Integer

    Set dbs = CurrentDb
    blnFirst = RequiresUcs2(False)
    TestAssert RequiresUcs2 = blnFirst, "the cached value is the same"
    dbs.QueryDefs.Refresh
    For Each qdf In dbs.QueryDefs
        If qdf.Name Like "qryTEMP_UCS2_*" Then intFound = intFound + 1
    Next qdf
    TestAssert intFound = 0, "no temporary query remains, found " & intFound

End Sub


Public Sub TestSourceStaysWhenExportIsNotReadable()

    Dim strFolder As String
    Dim strSource As String
    Dim strTempFile As String
    Dim lngError As Long
    Dim lngErr As Long
    Dim strErr As String

    On Error GoTo ErrHandler

    strFolder = GetTempFolder & PathSep
    strTempFile = GetTempFile

    ' Access left an empty file, which cannot be parsed
    strSource = strFolder & "frmTest.form"
    WriteFile "previous form", strSource
    WriteFile "previous class", strFolder & "frmTest.cls"
    WriteFile "{}", strFolder & "frmTest.json"
    lngError = TrySaveTempFileAsSource(acForm, "frmTest", strTempFile, strSource, New clsDbForm)
    TestAssert lngError <> 0, "form: the caller knows that it failed"
    TestAssert HasFileContent(strSource), "form: the previous source file stays"
    TestAssert HasFileContent(strFolder & "frmTest.cls"), "form: the previous class file stays"
    TestAssert HasFileContent(strFolder & "frmTest.json"), "form: the previous json file stays"

    strSource = strFolder & "mcrTest.macro"
    WriteFile "previous macro", strSource
    lngError = TrySaveTempFileAsSource(acMacro, "mcrTest", strTempFile, strSource, New clsDbMacro)
    TestAssert lngError <> 0, "macro: the caller knows that it failed"
    TestAssert HasFileContent(strSource), "macro: the previous source file stays"

CleanUp:
    On Error Resume Next
    DeleteFile strTempFile
    If Len(strFolder) > 0 Then FSO.DeleteFolder StripSlash(strFolder), True
    Err.Clear
    If lngErr <> 0 Then TestAssert False, "source stays error " & lngErr & ": " & strErr
    Exit Sub

ErrHandler:
    lngErr = Err.Number
    strErr = Err.Description
    Resume CleanUp

End Sub


Public Sub TestReadOnlySourceIsReplaced()

    Dim strFolder As String
    Dim strSource As String
    Dim strTempFile As String
    Dim lngError As Long
    Dim lngErr As Long
    Dim strErr As String

    On Error GoTo ErrHandler

    ' Some version control systems leave the source files read-only
    strFolder = GetTempFolder & PathSep
    strSource = strFolder & "mcrTest.macro"
    WriteFile "previous macro", strSource
    SetAttr strSource, vbReadOnly

    strTempFile = GetTempFile
    WriteFile "Version =196611" & vbCrLf & "ColumnsShown =0" & vbCrLf & "Begin" & vbCrLf & _
        "    Action =""Beep""" & vbCrLf & "End", strTempFile
    lngError = TrySaveTempFileAsSource(acMacro, "mcrTest", strTempFile, strSource, New clsDbMacro)
    TestAssert lngError = 0, "a read-only source file is not an error, got " & lngError
    TestAssert InStr(ReadFile(strSource), "Beep") > 0, "it has the new content"

CleanUp:
    On Error Resume Next
    DeleteFile strTempFile
    If Len(strFolder) > 0 Then FSO.DeleteFolder StripSlash(strFolder), True
    Err.Clear
    If lngErr <> 0 Then TestAssert False, "read-only source error " & lngErr & ": " & strErr
    Exit Sub

ErrHandler:
    lngErr = Err.Number
    strErr = Err.Description
    Resume CleanUp

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TryExportTempQuery
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/30/2026
' Purpose   : Call ExportTempQuery and return the error number, or 0 if there was none.
'---------------------------------------------------------------------------------------
'
Private Function TryExportTempQuery(dbs As DAO.Database, strName As String, ByRef strFile As String) As Long
    LogUnhandledErrors
    On Error Resume Next
    ExportTempQuery dbs, strName, strFile
    TryExportTempQuery = Err.Number
    Err.Clear
End Function


'---------------------------------------------------------------------------------------
' Procedure : TrySaveTempFileAsSource
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/30/2026
' Purpose   : Call SaveTempFileAsSource and return the error number, or 0 if there was none.
'---------------------------------------------------------------------------------------
'
Private Function TrySaveTempFileAsSource(intType As AcObjectType, strName As String, _
    strTempFile As String, strSource As String, cComponent As IDbComponent) As Long
    LogUnhandledErrors
    On Error Resume Next
    SaveTempFileAsSource intType, strName, strTempFile, strSource, cComponent
    TrySaveTempFileAsSource = Err.Number
    Err.Clear
End Function


'---------------------------------------------------------------------------------------
' Procedure : QueryExists
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/30/2026
' Purpose   : True if the database has a query with this name.
'---------------------------------------------------------------------------------------
'
Private Function QueryExists(dbs As DAO.Database, strName As String) As Boolean
    Dim qdf As DAO.QueryDef
    dbs.QueryDefs.Refresh
    For Each qdf In dbs.QueryDefs
        If qdf.Name = strName Then QueryExists = True
    Next qdf
End Function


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
