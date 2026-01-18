Attribute VB_Name = "Module2"
Public Function countwordsinline(ByVal sourceline As String) As Long
    Dim nextspaceindex As Long
    sourceline = sourceline & " "
'Every word has space at its end
    nextspaceindex = InStr(sourceline, " ")
    While nextspaceindex <> 0
        If nextspaceindex <> 1 Then countwordsinline = countwordsinline + 1
        sourceline = Mid$(sourceline, nextspaceindex + 1)
        nextspaceindex = InStr(sourceline, " ")
    Wend
End Function
'
Public Function countwords(ByVal source As String) As Long
    Dim endindex As Long
    source = source & Chr$(13)
    endindex = InStr(source, Chr$(13))
    While (endindex <> 0)
        countwords = countwords + countwordsinline(Mid$(source, 1, endindex - 1))
        source = Mid$(source, endindex + 2)
'VB vbCrLf contains 2 Characters
        endindex = InStr(source, Chr$(13))
    Wend
End Function
'
