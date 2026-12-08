Option Explicit
Dim rs, a, b, p
Set rs = CreateObject("ADODB.Recordset")
rs.Fields.Append "id", 3
rs.Open
rs.AddNew "id", 10
rs.AddNew "id", 20
rs.MoveFirst
a = rs.Bookmark
rs.MoveLast
b = rs.Bookmark
Sub Compare(label, lhs, rhs)
    On Error Resume Next
    Err.Clear
    p = rs.CompareBookmarks(lhs, rhs)
    If Err.Number <> 0 Then p = "error " & (Err.Number And &HFFFF&)
    WScript.Echo label & " | " & p
    On Error GoTo 0
End Sub
Compare "fresh 0/0", 0, 0
Compare "fraction", CDbl(1.5), b
Compare "negative", CDbl(-1), b
Compare "bool", True, a
Compare "second invalid integral", 1, 17
Compare "second type mismatch", 1, Null
rs.Sort = "id DESC"
Compare "sorted first vs last", a, b
rs.Filter = "id = 20"
Compare "filtered a vs b", a, b
Compare "filtered b vs b", b, b
rs.MovePrevious
Compare "BOF current vs real", 0, b
Compare "BOF current vs current", 0, 0
rs.MoveFirst
rs.MoveNext
Compare "EOF current vs real", 0, b
Compare "EOF current vs current", 0, 0
rs.Filter = 0
rs.MoveLast
rs.Delete
rs.MoveFirst
Compare "deleted against existing", b, a
