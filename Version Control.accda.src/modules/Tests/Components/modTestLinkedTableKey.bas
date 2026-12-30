Attribute VB_Name = "modTestLinkedTableKey"
'---------------------------------------------------------------------------------------
' Module    : modTestLinkedTableKey
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/30/2026
' Purpose   : Tests for reading the primary key of a linked table: a key that could not be
'           : read must not look like a table without a key.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
Option Private Module
'@Folder("Tests.Components")
'@Tag("integration")


Private Const TEST_WITH_KEY As String = "vcs_test_key_with"
Private Const TEST_WITHOUT_KEY As String = "vcs_test_key_without"
Private Const TEST_DROPPED As String = "vcs_test_key_dropped"


Public Sub TestLinkedTableKey()

    Dim strFolder As String
    Dim strBackEnd As String
    Dim dbsBack As DAO.Database
    Dim strKey As String
    Dim strError As String
    Dim lngErr As Long
    Dim strErr As String

    On Error GoTo ErrHandler

    DropLinks
    strFolder = GetTempFolder("vcs_linked_key")
    strBackEnd = strFolder & PathSep & "backend.accdb"
    Set dbsBack = DBEngine.CreateDatabase(strBackEnd, dbLangGeneral)
    dbsBack.Execute "CREATE TABLE [" & TEST_WITH_KEY & "] ([Numero] LONG, [Tipo Doc] TEXT(5)," & _
        " CONSTRAINT [pk] PRIMARY KEY ([Numero], [Tipo Doc]))", dbFailOnError
    dbsBack.Execute "CREATE TABLE [" & TEST_WITHOUT_KEY & "] ([Numero] LONG)", dbFailOnError
    dbsBack.Execute "CREATE TABLE [" & TEST_DROPPED & "] ([Numero] LONG CONSTRAINT [pk] PRIMARY KEY)", dbFailOnError
    LinkTable TEST_WITH_KEY, strBackEnd
    LinkTable TEST_WITHOUT_KEY, strBackEnd
    LinkTable TEST_DROPPED, strBackEnd
    dbsBack.Execute "DROP TABLE [" & TEST_DROPPED & "]", dbFailOnError
    dbsBack.Close

    TestAssert GetLinkedTableKey(TEST_WITH_KEY, strKey, strError), "with a key: it can be read. " & strError
    TestAssert strKey = "[Numero], [Tipo Doc]", "with a key: the fields of the key, got " & strKey

    TestAssert GetLinkedTableKey(TEST_WITHOUT_KEY, strKey, strError), "without a key: it can be read. " & strError
    TestAssert Len(strKey) = 0, "without a key: the key is empty, got " & strKey

    ' The link is there, but its table cannot be opened
    TestAssert Not GetLinkedTableKey(TEST_DROPPED, strKey, strError), "not readable: it is not a table without a key"
    TestAssert Len(strError) > 0, "not readable: the error is returned"

CleanUp:
    On Error Resume Next
    DropLinks
    If Len(strFolder) > 0 Then RemoveFolder strFolder
    Err.Clear
    If lngErr <> 0 Then TestAssert False, "linked table key error " & lngErr & ": " & strErr
    Exit Sub

ErrHandler:
    lngErr = Err.Number
    strErr = Err.Description
    Resume CleanUp

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestUnavailableBackEndIsTriedAgain
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/30/2026
' Purpose   : A back end that could not be opened is skipped for the rest of the operation,
'           : but the next one tries it again, even if no other back end was opened.
'---------------------------------------------------------------------------------------
'
Public Sub TestUnavailableBackEndIsTriedAgain()

    Dim strConnect As String
    Dim blnLogActive As Boolean
    Dim intErrorLevel As eErrorLevel
    Dim lngErr As Long
    Dim strErr As String

    On Error GoTo ErrHandler

    blnLogActive = Log.Active
    intErrorLevel = Operation.ErrorLevel
    strConnect = ";DATABASE=" & GetTempFolder("vcs_no_backend") & PathSep & "missing.accdb"

    CloseBackEndConnections
    TestAssert Not TestBackEndConnection(strConnect), "the back end cannot be opened"
    Log.Active = True
    MarkBackEndUnavailable strConnect, "Table1"
    TestAssert IsBackEndUnavailable(strConnect), "it is skipped during this operation"
    CloseBackEndConnections
    TestAssert Not IsBackEndUnavailable(strConnect), "the next operation tries it again"

CleanUp:
    On Error Resume Next
    Log.Active = blnLogActive
    ' The warning was the expected outcome, so it should not color the test run.
    Operation.ErrorLevel = intErrorLevel
    CloseBackEndConnections
    FSO.DeleteFolder FSO.GetParentFolderName(Mid$(strConnect, Len(";DATABASE=") + 1)), True
    Err.Clear
    If lngErr <> 0 Then TestAssert False, "unavailable back end error " & lngErr & ": " & strErr
    Exit Sub

ErrHandler:
    lngErr = Err.Number
    strErr = Err.Description
    Resume CleanUp

End Sub


'---------------------------------------------------------------------------------------
' Procedure : LinkTable
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/30/2026
' Purpose   : Link a table of the back end with the same name.
'---------------------------------------------------------------------------------------
'
Private Sub LinkTable(strTable As String, strBackEnd As String)
    Dim dbs As DAO.Database
    Dim tdf As DAO.TableDef
    Set dbs = CurrentDb
    Set tdf = dbs.CreateTableDef(strTable)
    tdf.Connect = ";DATABASE=" & strBackEnd
    tdf.SourceTableName = strTable
    dbs.TableDefs.Append tdf
    SharedDb.TableDefs.Refresh
End Sub


'---------------------------------------------------------------------------------------
' Procedure : DropLinks
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/30/2026
' Purpose   : Delete the links of these tests, if they exist.
'---------------------------------------------------------------------------------------
'
Private Sub DropLinks()
    Dim dbs As DAO.Database
    Dim varName As Variant
    Set dbs = CurrentDb
    LogUnhandledErrors
    On Error Resume Next
    For Each varName In Array(TEST_WITH_KEY, TEST_WITHOUT_KEY, TEST_DROPPED)
        dbs.TableDefs.Delete varName
    Next varName
    SharedDb.TableDefs.Refresh
    Err.Clear
End Sub


'---------------------------------------------------------------------------------------
' Procedure : RemoveFolder
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 12/30/2026
' Purpose   : Delete a temporary folder. Access can keep the back end open for a moment.
'---------------------------------------------------------------------------------------
'
Private Sub RemoveFolder(strFolder As String)
    LogUnhandledErrors
    On Error Resume Next
    FSO.DeleteFolder strFolder, True
    Err.Clear
End Sub
