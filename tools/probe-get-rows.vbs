' Run with 64-bit System32\cscript.exe //NoLogo on Windows with Microsoft ADO.
Option Explicit

Dim label, rs, rows, number, output, field, record, savedBookmark
For Each label In Array("all", "one row", "one field", "zero rows", _
                        "negative rows", "zero rows at EOF", "EOF", _
                        "start current", "start first", "start last", _
                        "start saved bookmark", "start with missing field")
    Set rs = CreateObject("ADODB.Recordset")
    rs.Fields.Append "id", 3
    rs.Fields.Append "name", 200, 12, 32 ' adFldIsNullable
    rs.Open
    rs.AddNew Array("id", "name"), Array(1, "alpha")
    rs.AddNew Array("id", "name"), Array(2, Null)
    If Left(label, 6) = "start " Then
        rs.AddNew Array("id", "name"), Array(3, "gamma")
    End If
    rs.MoveFirst
    If label = "EOF" Or label = "zero rows at EOF" Then
        rs.MoveLast
        rs.MoveNext
    End If
    Select Case label
        Case "start current": rs.MoveNext
        Case "start first": rs.MoveLast: rs.MoveNext
        Case "start saved bookmark", "start with missing field"
            rs.MoveNext
            savedBookmark = rs.Bookmark
            WScript.Echo "middle bookmark subtype = " & VarType(savedBookmark)
            rs.MoveLast
            If label = "start saved bookmark" Then rs.MoveNext
    End Select

    Err.Clear
    On Error Resume Next
    Select Case label
        Case "one row": rows = rs.GetRows(1)
        Case "one field": rows = rs.GetRows(, , "name")
        Case "zero rows", "zero rows at EOF": rows = rs.GetRows(0)
        Case "negative rows": rows = rs.GetRows(-2)
        Case "start current": rows = rs.GetRows(1, 0)
        Case "start first": rows = rs.GetRows(1, 1)
        Case "start last": rows = rs.GetRows(1, 2)
        Case "start saved bookmark": rows = rs.GetRows(1, savedBookmark)
        Case "start with missing field"
            rows = rs.GetRows(1, savedBookmark, "missing")
        Case Else: rows = rs.GetRows()
    End Select
    number = Err.Number
    On Error GoTo 0
    If number <> 0 Then
        output = "error " & (number And &HFFFF&)
    Else
        output = "fields " & LBound(rows, 1) & ".." & UBound(rows, 1) _
                 & ", records " & LBound(rows, 2) & ".." & UBound(rows, 2)
        For record = LBound(rows, 2) To UBound(rows, 2)
            output = output & " |"
            For field = LBound(rows, 1) To UBound(rows, 1)
                If IsNull(rows(field, record)) Then
                    output = output & " <null>"
                Else
                    output = output & " " & rows(field, record)
                End If
            Next
        Next
    End If
    WScript.Echo label & " | " & output & " | position=" & rs.AbsolutePosition
    Set rs = Nothing
Next
