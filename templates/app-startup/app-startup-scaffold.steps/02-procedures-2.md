---
step: 02-procedures-2
title: "The procedures, part 2 of 3 (from CurrentBackEndPath)"
platform_facts: [mcp-module-import, mcp-line-numbers, vbe-line-continuation]
---

**Who reads this:** the AI assistant, carrying out this step of the build.
### CurrentBackEndPath — `Private Function` → `String`

```vba
Private Function CurrentBackEndPath() As String
    ' [SCAFFOLD] Where do this front end's links currently point? Returns the path held by
    '            the first file link found, or an empty string when there are none - which
    '            is how a single-file database identifies itself, without asking anyone.
    '            Which links count, and how the path is dug out of one, is PathFromConnect's
    '            job - there is more than one shape and getting it wrong fails silently.
    Dim db  As DAO.Database
    Dim tdf As DAO.TableDef

    Set db = CurrentDb

    For Each tdf In db.TableDefs
        CurrentBackEndPath = PathFromConnect(tdf.Connect)
        If Len(CurrentBackEndPath) > 0 Then Exit For
    Next tdf
End Function
```

### PathFromConnect — `Private Function` → `String`

```vba
Private Function PathFromConnect(ByVal strConnect As String) As String
    ' [SCAFFOLD] Given what one link records, return the Access file it points at, or an
    '            empty string if it doesn't point at one. This is the single place that
    '            decides what counts as a link to this application's data file.
    '            Exactly TWO shapes name an Access file, and both are ten characters long:
    '              ";DATABASE=" - an ordinary link, path immediately after
    '              "MS Access;" - a link to a file that HAS A DATABASE PASSWORD, which
    '                             records the password first: MS Access;PWD=x;DATABASE=y
    '            Testing the START of the string, rather than searching anywhere in it, is
    '            what keeps a spreadsheet or text-file link out - those carry ";DATABASE="
    '            too, further along ("Excel 12.0 Xml;HDR=YES;...;DATABASE=..."), and
    '            repointing one at an .accdb would break it.
    Dim lngStart As Long
    Dim lngEnd   As Long
    Dim strTail  As String

    Select Case Left$(strConnect, 10)
        Case ";DATABASE=", "MS Access;"
            ' one of ours - carry on
        Case Else
            Exit Function
    End Select

    lngStart = InStr(1, strConnect, ";DATABASE=", vbTextCompare)
    If lngStart = 0 Then Exit Function

    strTail = Mid$(strConnect, lngStart + 10)

    ' Whatever follows the path is separated from it by a semicolon.
    lngEnd = InStr(strTail, ";")
    If lngEnd > 0 Then strTail = Left$(strTail, lngEnd - 1)

    PathFromConnect = strTail
End Function
```

### BackEndExtras — `Private Function` → `String`

```vba
Private Function BackEndExtras() As String
    ' [SCAFFOLD] Everything OpenDatabase needs about the back end BESIDES its path. Today
    '            that means one thing: the database password, where the back end has one.
    '            Returned in the form OpenDatabase wants - ";PWD=<password>" - or an empty
    '            string, which OpenDatabase accepts happily.
    '            Read out of the links the front end already holds, so nobody types a
    '            password and none is stored anywhere new. Note what that means: a link to
    '            a password-protected file carries the password IN CLEAR TEXT, readable by
    '            anyone who can open the front end. That is Access's doing, not this
    '            scaffold's, but it is worth knowing before choosing to use one.
    Dim db     As DAO.Database
    Dim tdf    As DAO.TableDef
    Dim lngStart As Long
    Dim lngEnd   As Long
    Dim strTail  As String

    Set db = CurrentDb

    For Each tdf In db.TableDefs
        If Left$(tdf.Connect, 10) = "MS Access;" Then
            lngStart = InStr(1, tdf.Connect, ";PWD=", vbTextCompare)
            If lngStart > 0 Then
                strTail = Mid$(tdf.Connect, lngStart + 5)
                lngEnd = InStr(strTail, ";")
                If lngEnd > 0 Then strTail = Left$(strTail, lngEnd - 1)
                BackEndExtras = ";PWD=" & strTail
                Exit For
            End If
        End If
    Next tdf
End Function
```

### ConnectWithNewPath — `Private Function` → `String`

```vba
Private Function ConnectWithNewPath(ByVal strConnect As String, _
                                    ByVal strNewPath As String) As String
    ' [SCAFFOLD] Swap the file path inside a link's Connect string and change nothing else.
    '            Building a fresh ";DATABASE=" & path string instead would be shorter and
    '            would silently throw away a database password, after which RefreshLink
    '            fails and the relink reports failure for a reason nobody can see.
    Dim lngStart As Long
    Dim lngEnd   As Long
    Dim strTail  As String

    lngStart = InStr(1, strConnect, ";DATABASE=", vbTextCompare)
    If lngStart = 0 Then Exit Function

    strTail = Mid$(strConnect, lngStart + 10)
    lngEnd = InStr(strTail, ";")

    If lngEnd > 0 Then
        ' Something follows the path - keep it, starting at its semicolon.
        ConnectWithNewPath = Left$(strConnect, lngStart + 9) & strNewPath & Mid$(strTail, lngEnd)
    Else
        ConnectWithNewPath = Left$(strConnect, lngStart + 9) & strNewPath
    End If
End Function
```

### BackEndIsReachable — `Private Function` → `Boolean`

```vba
Private Function BackEndIsReachable(ByVal strPath As String) As Boolean
    ' [SCAFFOLD] Two questions in one: can this file be opened at all, and is it THIS
    '            application's back end? The second question is the guard against a picked
    '            file that opens perfectly and holds the wrong data.
    '            Returns False by default. "No" usually arrives as an error: a missing file, an
    '            unreachable server, a file that isn't a database, a table that isn't there.
    '            Each of those is a planned condition answered with False where it happens
    '            (error-handling.md 4.1); anything else passes on.
    Dim dbBackEnd         As DAO.Database
    Dim tdf               As DAO.TableDef
    Dim strExtras         As String
    Dim lngErr            As Long
    Dim strErrSource      As String
    Dim strErrDescription As String

    If Len(Dir$(strPath)) = 0 Then Exit Function

    ' BackEndExtras supplies the database password where the back end has one - without it
    ' the open below fails on a file that is perfectly reachable, and the person is told
    ' their own data file is the wrong file.
    strExtras = BackEndExtras()

    ' Opened read-only and non-exclusively, so this check never blocks anyone else, and
    ' closed again a few lines later.
    On Error Resume Next
    Set dbBackEnd = DBEngine.OpenDatabase(strPath, False, True, strExtras)
    lngErr = Err.Number: strErrSource = Err.Source: strErrDescription = Err.Description
    On Error GoTo 0
    Select Case lngErr
        Case 0
        Case DbErr.FileNotFound, DbErr.PathInvalid, DbErr.DiskOrNetwork, DbErr.NotADatabase, _
             DbErr.DatabaseCorrupt, DbErr.WrongPassword, DbErr.FileLocked, DbErr.FileNoAccess
            Exit Function                ' not reachable, or not a database: the answer is no
        Case Else
            Err.Raise lngErr, strErrSource, strErrDescription
    End Select

    ' [BUSINESS LOGIC] name a table this application's back end must contain. Asking for a
    '            table that isn't there raises DbErr.ItemNotFound, which is exactly the answer wanted.
    On Error Resume Next
    Set tdf = dbBackEnd.TableDefs("<ATableOnlyThisBackEndHas>")
    lngErr = Err.Number: strErrSource = Err.Source: strErrDescription = Err.Description
    On Error GoTo 0
    Set tdf = Nothing
    dbBackEnd.Close
    Select Case lngErr
        Case 0
            BackEndIsReachable = True
        Case DbErr.ItemNotFound
            ' a database, but not this application's: the answer is no
        Case Else
            Err.Raise lngErr, strErrSource, strErrDescription
    End Select
End Function
```
