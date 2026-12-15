Attribute VB_Name = "modMovedBackendTest"
Option Compare Database
Option Explicit

' Moved data file test, run by tools\Test-MovedBackend.ps1 in a scratch front
' end in a temp folder (never a user's front end). It links every table of a
' copy of the built data file, moves that file to another folder, and runs
' the start-up check modSignIn runs before the first form,
' KitEnsureBackend(PROBE_TABLE, BE_FILE), with the app's own probe table and
' data file name.
' Cancel must leave the links as they were and the app closed; a file that
' isn't the data file must be refused and asked for again; the moved file
' must relink every table. KitSetBackendTestPicks answers the Open window, so
' no window opens. Returns "PASS: ..." or "FAIL: ...".
Private Const PROBE As String = "tblSettings"   ' modSignIn's PROBE_TABLE

Private Function StartUp() As Boolean
    StartUp = KitEnsureBackend(PROBE, BE_FILE)
End Function

Public Function TestMovedBackend(ByVal dataFile As String, ByVal workDir As String) As String
    Dim names As Variant, i As Long, n As Long, lg As String, f As Integer
    Dim moved As String, junk As String, fileName As String, silent As Boolean, moveErr As Long
    silent = g_Silent: g_Silent = True       ' an unexpected error fails the run instead of showing a message
    On Error GoTo Failed
    fileName = Mid$(dataFile, InStrRev(dataFile, "\") + 1)
    MkDir workDir & "\moved"
    moved = workDir & "\moved\" & fileName
    junk = workDir & "\not-the-data-file.accdb"
    names = DataTables(dataFile)
    n = UBound(names) + 1
    If n = 0 Then Err.Raise 5, , "The data file has no tables."
    If KitLinkTables(dataFile, names) <> n Then Err.Raise 5, , "Not every table linked to the data file."
    Expect StartUp(), "Start-up refused the data file where it is"
    moveErr = MoveFile(dataFile, moved)
    Expect moveErr = 0, "The data file couldn't be moved (error " & moveErr & ")"
    Expect Not KitBackendReachable(PROBE), "The data file still reached after it moved"

    ' Cancel at the Open window.
    KitSetBackendTestPicks Array("")
    Expect Not StartUp(), "Cancel at the moved data file's window opened the app"
    lg = KitBackendTestLog()
    Expect InStr(lg, "data file can't be found where it was") > 0 And InStr(1, lg, dataFile, vbTextCompare) > 0, _
        "Not told where the data file was: " & lg
    Expect InStr(lg, "PICK: Find " & BE_FILE) > 0, "Not asked to find " & BE_FILE & ": " & lg
    Expect InStr(lg, "can't open without its data file") > 0, "Not told the app can't open without it: " & lg
    For i = 0 To n - 1
        Expect StrComp(KitBackendPath(CStr(names(i))), dataFile, vbTextCompare) = 0, "Cancel changed the link of " & names(i)
    Next

    ' A file that isn't the data file, then the moved file.
    f = FreeFile: Open junk For Output As #f: Print #f, "not a database": Close #f
    KitSetBackendTestPicks Array(junk, moved)
    Expect StartUp(), "The moved data file wasn't accepted"
    lg = KitBackendTestLog()
    Expect (Len(lg) - Len(Replace(lg, "PICK: ", ""))) \ 6 = 2 And InStr(lg, "in the next window, or Cancel") > 0, _
        "A file that isn't the data file wasn't refused and asked for again: " & lg
    For i = 0 To n - 1
        Expect StrComp(KitBackendPath(CStr(names(i))), moved, vbTextCompare) = 0, names(i) & " not relinked to the moved data file"
        Expect DCount("*", CStr(names(i))) >= 0, names(i) & " can't be read after the relink"
    Next
    TestMovedBackend = "PASS: data file moved; the user was told where it was and asked to find it; Cancel kept the links; " & _
        "a wrong file was refused; all " & n & " tables relinked to the moved file"
    GoTo Cleanup
Failed:
    TestMovedBackend = "FAIL: " & Err.Description
Cleanup:
    On Error Resume Next
    KitSetBackendTestPicks Empty
    g_Silent = silent
    For i = 0 To n - 1
        CurrentDb.TableDefs.Delete CStr(names(i))
    Next
End Function

' Renames a file, trying again for a moment while Access lets go of a file
' it has just linked or read. Returns 0, or the last error number.
Private Function MoveFile(ByVal fromPath As String, ByVal toPath As String) As Long
    Dim tries As Long, t As Single
    For tries = 1 To 10
        On Error Resume Next
        Err.Clear
        Name fromPath As toPath
        MoveFile = Err.Number
        On Error GoTo 0
        If MoveFile = 0 Then Exit Function
        t = Timer: Do While Timer - t < 0.2 And Timer >= t: DoEvents: Loop
    Next
End Function

Private Sub Expect(ByVal ok As Boolean, ByVal what As String)
    If Not ok Then Err.Raise 5, "TestMovedBackend", what
End Sub

' The data file's own tables (not system or hidden ones).
Private Function DataTables(ByVal path As String) As Variant
    Dim db As DAO.Database, t As DAO.TableDef, s As String
    Set db = DBEngine.OpenDatabase(path, False, True)
    For Each t In db.TableDefs
        If (t.Attributes And dbSystemObject) = 0 And Left$(t.Name, 4) <> "MSys" And Left$(t.Name, 1) <> "~" _
            And Len(t.Connect) = 0 Then s = s & vbTab & t.Name
    Next
    db.Close
    If Len(s) = 0 Then DataTables = Split("") Else DataTables = Split(Mid$(s, 2), vbTab)
End Function
