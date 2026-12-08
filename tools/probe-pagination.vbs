Option Explicit
Dim rs, mode, target, label, problem
For Each mode In Array("position", "page", "size")
    For Each target In Array(-2147483648, -3, -1, 0, 1, 2, 3, 4, 2147483647)
        Set rs = CreateObject("ADODB.Recordset")
        rs.Fields.Append "id", 3
        rs.Open
        rs.AddNew "id", 10
        rs.AddNew "id", 20
        rs.AddNew "id", 30
        rs.PageSize = 2
        rs.MoveFirst
        rs.MoveNext
        Err.Clear
        On Error Resume Next
        Select Case mode
            Case "position": rs.AbsolutePosition = target
            Case "page": rs.AbsolutePage = target
            Case "size": rs.PageSize = target
        End Select
        problem = Err.Number
        On Error GoTo 0
        WScript.Echo mode & " " & target & " | " & (problem And &HFFFF&) & _
            " | position " & rs.AbsolutePosition & " | page " & rs.AbsolutePage & _
            " | size " & rs.PageSize & " | count " & rs.PageCount
        rs.Close
    Next
Next
Set rs = CreateObject("ADODB.Recordset")
rs.Fields.Append "id", 3
rs.Open
WScript.Echo "empty | pos=" & rs.AbsolutePosition & " page=" & _
    rs.AbsolutePage & " size=" & rs.PageSize & " count=" & rs.PageCount
Set rs = CreateObject("ADODB.Recordset")
On Error Resume Next
rs.PageSize = 0
WScript.Echo "closed size 0 | " & (Err.Number And &HFFFF&) & " | " & rs.PageSize
Err.Clear
rs.AbsolutePosition = 0
WScript.Echo "closed position 0 | " & (Err.Number And &HFFFF&)
Err.Clear
rs.AbsolutePage = 0
WScript.Echo "closed page 0 | " & (Err.Number And &HFFFF&)
On Error GoTo 0
rs.Fields.Append "id", 3
rs.Open
rs.AddNew "id", 1
rs.MoveFirst
rs.MovePrevious
WScript.Echo "before first | pos=" & rs.AbsolutePosition & " page=" & rs.AbsolutePage
rs.MoveLast
rs.MoveNext
WScript.Echo "after last | pos=" & rs.AbsolutePosition & " page=" & rs.AbsolutePage
