Attribute VB_Name = "mdlDosya"
Public Sub oku(DosyaAdi As String)
Dim TextLine As String
Dim str As String
Dim grup As String
Dim i As Integer

fMainForm.grdInvitro.Clear 1
fMainForm.grdInvivo.Clear 1

Open DosyaAdi For Input As #1  ' Open file.

Do While Not EOF(1)   ' Loop until end of file.
    Line Input #1, TextLine   ' Read line into variable.
    
    If TextLine = "[INVITRO]" Then
        grup = "invitro"
        Line Input #1, TextLine
        i = 1: j = 1
    End If
    
    If TextLine = "[INVIVO]" Then
        grup = "invivo"
        Line Input #1, TextLine
        i = 1: j = 1
    End If
    
    If TextLine = "[Hopfenberg]" Then
        grup = "hopfenberg"
        Line Input #1, TextLine
        i = 1: j = 1
    End If
    
    Do While 1
        strToken str, TextLine, Chr(9)
        
        Select Case grup
            Case "invitro"
                fMainForm.grdInvitro.TextMatrix(i, j) = SayiYap(str)
                j = j + 1
            Case "invivo"
                fMainForm.grdInvivo.TextMatrix(i, j) = str
                j = j + 1
            Case "hopfenberg"
                ind = Val(str)
                fMainForm.optHopfenberg(ind).Value = True
                
            Case Else
        End Select
        
        If TextLine = "" Then Exit Do
    Loop
    i = i + 1
    j = 1
Loop
Close #1   ' Close file.

End Sub

Public Sub kaydet(tip As Integer)

If DosyaAdi = "" Then Exit Sub
Open DosyaAdi For Output As #1  ' Open file.

    Dim i As Integer
    Dim j As Integer
    Dim t As Double
    
    i = 1
    Print #1, "[INVITRO]"
    Do While IsNumeric(fMainForm.grdInvitro.TextMatrix(i, 1))
        verix(i) = SayiYap(fMainForm.grdInvitro.TextMatrix(i, 1))
        For j = 1 To fMainForm.grdInvitro.Cols - 1
            If IsNumeric(fMainForm.grdInvitro.TextMatrix(i, j)) Then
               If j <> 1 Then Print #1, vbTab;
               Print #1, fMainForm.grdInvitro.TextMatrix(i, j);
            End If
        Next j
        Print #1,
        i = i + 1
        DoEvents
    Loop
    
    i = 1
    Print #1, "[INVIVO]"
    Do While IsNumeric(fMainForm.grdInvivo.TextMatrix(i, 1))
        verix(i) = SayiYap(fMainForm.grdInvivo.TextMatrix(i, 1))
        For j = 1 To fMainForm.grdInvivo.Cols - 1
            If IsNumeric(fMainForm.grdInvivo.TextMatrix(i, j)) Then
               If j <> 1 Then Print #1, vbTab;
               Print #1, fMainForm.grdInvivo.TextMatrix(i, j);
            End If
        Next j
        Print #1,
        i = i + 1
        DoEvents
    Loop

    
    Print #1, "[Hopfenberg]"
    For i = 0 To 4
        If fMainForm.optHopfenberg(i).Value = True Then Print #1, i: Exit For
    Next i
Close #1

End Sub

