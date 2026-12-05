' Run with 64-bit System32\cscript.exe //NoLogo on Windows with Microsoft ADO.
Option Explicit

Dim label, rs, output, number
For Each label In Array("defaults", "one row", "last row", _
                        "empty separators", "custom separators", _
                        "too many rows", "zero rows", "negative rows", _
                        "invalid format", "EOF", "BOF", "empty", "closed", _
                        "invalid format at EOF", "negative rows at EOF", _
                        "closed invalid format", "closed negative rows")
    Set rs = CreateObject("ADODB.Recordset")
    rs.Fields.Append "id", 3
    rs.Fields.Append "name", 200, 12, 32 ' adFldIsNullable
    rs.Open
    If label <> "empty" Then
        rs.AddNew Array("id", "name"), Array(1, "alpha")
        rs.AddNew Array("id", "name"), Array(2, Null)
        rs.MoveFirst
    End If
    Select Case label
        Case "EOF", "invalid format at EOF", "negative rows at EOF"
            rs.MoveLast
            rs.MoveNext
        Case "BOF"
            rs.MovePrevious
        Case "last row"
            rs.MoveLast
        Case "closed", "closed invalid format", "closed negative rows"
            rs.Close
    End Select

    output = ""
    Err.Clear
    On Error Resume Next
    Select Case label
        Case "one row": output = rs.GetString(2, 1)
        Case "empty separators": output = rs.GetString(2, -1, "", "", "<null>")
        Case "custom separators": output = rs.GetString(2, -1, "|", ";", "<null>")
        Case "too many rows": output = rs.GetString(2, 99)
        Case "zero rows": output = rs.GetString(2, 0)
        Case "negative rows", "negative rows at EOF", "closed negative rows"
            output = rs.GetString(2, -2)
        Case "invalid format", "invalid format at EOF", "closed invalid format"
            output = rs.GetString(1)
        Case Else: output = rs.GetString()
    End Select
    number = Err.Number
    On Error GoTo 0
    If number <> 0 Then output = "error " & (number And &HFFFF&)
    output = Replace(Replace(output, vbTab, "\t"), vbCr, "\r")
    If rs.State = 1 Then
        output = output & " | BOF=" & rs.BOF & " EOF=" & rs.EOF _
                 & " position=" & rs.AbsolutePosition
    End If
    WScript.Echo label & " | " & output
    Set rs = Nothing
Next
