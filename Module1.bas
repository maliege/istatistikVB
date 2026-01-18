Attribute VB_Name = "Module1"
Public Declare Function ShellExecute Lib "shell32.dll" _
    Alias "ShellExecuteA" (ByVal hwnd As Long, _
    ByVal lpOperation As String, ByVal lpFile As String, _
    ByVal lpParameters As String, ByVal lpDirectory As String, _
    ByVal nShowCmd As Long) As Long
Public fMainForm As frmMain
Type SonucType
    KineticForm As String
    RKineticForm As String
    Name As String
    a As Double
    b As Double
    r As Double
    skt As Double
End Type

Type KineticType
    KineticFormX As String
    KineticFormY As String
    RKineticForm As String
    No As Integer
    Name As String
End Type

Public Kinetics(1 To 9) As KineticType

Global Const MAXARRAY = 100
Global Const PmArrayBase = 1
Public verix(1 To MAXARRAY), veriy(1 To MAXARRAY) As Double
Public InvivoX(1 To MAXARRAY), InvitroX(1 To MAXARRAY) As Double
Public InvivoY(1 To MAXARRAY), InvitroY(1 To MAXARRAY) As Double
Public KorelasyonX(1 To MAXARRAY) As Double
Public KorelasyonY(1 To MAXARRAY) As Double
Public KorelasyonT(1 To MAXARRAY) As Double
Public KorelasyonTInvivo(1 To MAXARRAY) As Double
Public KorelasyonTInvitro(1 To MAXARRAY) As Double

Public sonuclar(1 To 9, 1 To 9) As SonucType
Public Sonuc(1 To 9) As SonucType

Public HopfenbergKatsayisi As Integer

Public InvitroN As Integer
Public InvivoN As Integer
Public KorelasyonN As Integer
Public n As Integer
Public genel As Long 'Ileride degistirilecek
Public DosyaAdi As String


Sub Main()
    frmSplash.Show
    frmSplash.Refresh
    
    Kinetics(1).Name = "Zero Order"
    Kinetics(2).Name = "First Order"
    Kinetics(3).Name = "Higuchi"
    Kinetics(4).Name = "Hixon Crowel"
    Kinetics(5).Name = "RRSBW"
    Kinetics(6).Name = "Langenbucher"
    Kinetics(7).Name = "M. Langenbucher"
    Kinetics(8).Name = "Hopfenberg"
    Kinetics(9).Name = "BTa"
    
    Kinetics(1).RKineticForm = "x"
    Kinetics(2).RKineticForm = "100-Exp(x)"
    Kinetics(3).RKineticForm = "100-Value"
    Kinetics(4).RKineticForm = "100 - (100 ^ (1 / 3) - x) ^ 3"
    Kinetics(5).RKineticForm = "(100 * Exp(Exp(x)) - 100) / (Exp(Exp(x)))"
    Kinetics(6).RKineticForm = "100 - (100 * (1 - x) ^ 3)"
    Kinetics(7).RKineticForm = "100 - (100 * (1 - x ^ 3))"
    Kinetics(8).RKineticForm = "100 * (1 - x ^ " & HopfenbergKatsayisi & ")"
    Kinetics(9).RKineticForm = "100 - (100 * ((1 - Exp(x)) ^ 3))"
    
    Kinetics(1).KineticFormX = "Time (Hour)"
    Kinetics(2).KineticFormX = "Time (Hour)"
    Kinetics(3).KineticFormX = "Sqr(Time)"
    Kinetics(4).KineticFormX = "Time (Hour)"
    Kinetics(5).KineticFormX = "Ln(Time)"
    Kinetics(6).KineticFormX = "Ln(Time-Minute)"
    Kinetics(7).KineticFormX = "Ln(Time-Minute)"
    Kinetics(8).KineticFormX = "Time (Minute)"
    Kinetics(9).KineticFormX = "Ln(Time-Minute)"
    
    Kinetics(1).KineticFormY = "100 - y"
    Kinetics(2).KineticFormY = "Ln(y)"
    Kinetics(3).KineticFormY = "100 - y"
    Kinetics(4).KineticFormY = "100^(1/3)-y^(1/3)"
    Kinetics(5).KineticFormY = "Ln(Ln(100 / y))"
    Kinetics(6).KineticFormY = "(1 - (y / 100) ^ (1 / 3))"
    Kinetics(7).KineticFormY = "(1 - y / 100) ^ (1 / 3)"
    Kinetics(8).KineticFormY = "(y / 100) ^ (1 / HopfenbergKatsayisi)"
    Kinetics(9).KineticFormY = "Ln(1 - ((y) / 100) ^ (1 / 3))"
    Set fMainForm = New frmMain
    Load fMainForm
    For i = 1# To 30000: DoEvents: Next i
    Unload frmSplash
    

    
    fMainForm.Show
    

End Sub

Public Sub ExecuteLink(ByVal sLinkTo As String)
'
' Execute the passed Link
'
    On Error Resume Next
'
    Dim lRet As Long
    Dim lOldCursor As Long
'
    lOldCursor = Screen.MousePointer
'
    Screen.MousePointer = vbHourglass
'
    lRet = ShellExecute(0, "open", sLinkTo, "", vbNull, SW_SHOWNORMAL)
'
    If lRet >= 0 And lRet <= 0 Then
        Screen.MousePointer = vbDefault
        MsgBox "error Opening Link to " & sLinkTo & vbCrLf & _
             vbCrLf & Err.LastDllError, , "ExecuteLink"
    End If
    Screen.MousePointer = vbDefault
'
End Sub

Public Sub HamVerileriAl(tablo As VSFlexGrid, gx() As Double, gy() As Double, gn As Integer)
Dim i As Integer
Dim j As Integer
Dim k As Integer

Dim toplam As Double
Dim t As Double
    
    toplam = 0: i = 1: k = 1
    
    Do While IsNumeric(tablo.TextMatrix(i, 1))
        yn = 0
        For j = 2 To tablo.Cols - 1
            If IsNumeric(tablo.TextMatrix(i, j)) Then
                toplam = toplam + SayiYap(tablo.TextMatrix(i, j))
                yn = yn + 1
            End If
        Next j
        
        
         gx(k) = SayiYap(tablo.TextMatrix(i, 1))
         gy(k) = toplam / yn
         yn = 0
         toplam = 0
         i = i + 1
         k = k + 1
         DoEvents
    Loop

    gn = k - 1
    If gn <= 0 Then Exit Sub
    If gy(1) > gy(gn) Then
        For i = 1 To gn
            gy(i) = 100 - gy(i)
        Next i
    End If
    
End Sub

Public Sub VerileriAl(tablo As VSFlexGrid, tip As Integer)
    Dim i As Integer
    Dim j As Integer
    Dim k As Integer
    
    Dim toplam As Double
    Dim t As Double
    
    toplam = 0: i = 1: k = 1
    
    Do While IsNumeric(tablo.TextMatrix(i, 1))
        If SayiYap(tablo.TextMatrix(i, 1)) > 0 Then
            
            yn = 0
            For j = 2 To tablo.Cols - 1
                If IsNumeric(tablo.TextMatrix(i, j)) Then
                    toplam = toplam + SayiYap(tablo.TextMatrix(i, j))
                    yn = yn + 1
                End If
            Next j
            
            If toplam / yn > 0 And toplam / yn < 100 Then
                
                verix(k) = SayiYap(tablo.TextMatrix(i, 1))
                veriy(k) = toplam / yn
                yn = 0
                toplam = 0
                i = i + 1
                k = k + 1
                DoEvents
            Else
                i = i + 1
            End If
            
        Else
            i = i + 1
        End If
    Loop
    n = k - 1
    If n <= 0 Then Exit Sub
    If veriy(1) < veriy(n) Then
        For i = 1 To n
            veriy(i) = 100 - veriy(i)
        Next i
    End If
    
    For i = 1 To n
        If tip = 1 Then InvitroX(i) = verix(i): InvitroY(i) = veriy(i)
        If tip = 2 Then InvivoX(i) = verix(i): InvivoY(i) = veriy(i)
    Next i
    If tip = 1 Then InvitroN = n
    If tip = 2 Then InvivoN = n
    
End Sub

Public Sub VeriYaz(tablo As VSFlexGrid)
Dim gy(1 To MAXARRAY) As Double
Dim gx(1 To MAXARRAY) As Double
Dim a As Double
Dim b As Double
Dim r As Double
Dim kinetik As Integer
Dim gec As Double
    
    For i = 1 To n
        tablo.TextMatrix(i, 2) = verix(i)
        tablo.TextMatrix(i, 3) = Sqr(verix(i))
        tablo.TextMatrix(i, 4) = 100 - veriy(i)
        tablo.TextMatrix(i, 5) = veriy(i)
        tablo.TextMatrix(i, 6) = 100 - veriy(i)
    Next i
    
    tablo.TextMatrix(n * 3 + 9, 1) = "m"
    tablo.TextMatrix(n * 3 + 10, 1) = "n"
    tablo.TextMatrix(n * 3 + 11, 1) = "r"
    tablo.TextMatrix(n * 3 + 12, 1) = "r²"
    tablo.TextMatrix(n * 3 + 13, 1) = "Total Res"
    tablo.TextMatrix(n * 3 + 14, 1) = "Total Res/(n-2)"
    tablo.TextMatrix(n * 3 + 16, 1) = "Sorted List"
    tablo.TextMatrix(n * 3 + 16, 2) = "m"
    tablo.TextMatrix(n * 3 + 16, 3) = "n"
    tablo.TextMatrix(n * 3 + 16, 4) = "r²"
    tablo.TextMatrix(n * 3 + 16, 5) = "Total Res"
    tablo.Cell(flexcpAlignment, n * 3 + 16, 1, n * 3 + 16, 5) = 4
    tablo.Cell(flexcpFontBold, n * 3 + 16, 1, n * 3 + 16, 5) = True

    
    tablo.Cell(flexcpFontBold, n * 3 + 9, 1, n * 3 + 25, 1) = True
    tablo.Cell(flexcpFontBold, n * 3 + 8, 1, n * 3 + 8, 5) = True
    tablo.Cell(6, n * 3 + 16, 1, n * 3 + 16, 5) = RGB(238, 38, 55)
    
    
    For i = 1 To 9
        tablo.TextMatrix(n + 2, i + 5) = "Estimated Y Value"
        tablo.TextMatrix(n * 2 + 4, i + 5) = "Residuel"
    Next i
    tablo.MergeCells = flexMergeFree
    tablo.MergeRow(n + 2) = True
    tablo.MergeRow(n * 2 + 4) = True
    
    tablo.Cell(flexcpAlignment, n + 2, 1, n + 2, 14) = 4
    tablo.Cell(flexcpAlignment, n * 2 + 4, 1, n * 2 + 4, 14) = 4
    
    tablo.Cell(flexcpFontBold, n + 2, 1, n + 2, 14) = True
    tablo.Cell(flexcpFontBold, n * 2 + 4, 1, n * 2 + 4, 14) = True
    
    tablo.Cell(6, n * 3 + 9, 1, n * 3 + 14, 14) = RGB(238, 238, 255)
    tablo.Cell(6, n * 3 + 8, 1, n * 3 + 8, 14) = RGB(238, 38, 55)
    tablo.Cell(6, n + 2, 6, n + 2, 14) = RGB(238, 38, 55)
    tablo.Cell(6, n * 2 + 4, 6, n * 2 + 4, 14) = RGB(238, 38, 55)
    
    sabitler = 5
    
    For kinetik = 1 To 9
        For i = 1 To n
            gx(i) = verix(i)
            gy(i) = veriy(i)
            gx(i) = KCalculation(gx(i), Kinetics(kinetik).Name, 0)
            gy(i) = KCalculation(gy(i), Kinetics(kinetik).Name, 1)
        Next i
        
        kolon = kinetik + sabitler
        For i = 1 To n
            tablo.TextMatrix(i, kolon) = gy(i)
        Next i
        
        RegressionLin gx(), gy(), n, a, b, r
        
        tablo.TextMatrix(n * 3 + 9, kolon) = b
        tablo.TextMatrix(n * 3 + 10, kolon) = a
        tablo.TextMatrix(n * 3 + 11, kolon) = r
        tablo.TextMatrix(n * 3 + 12, kolon) = r * r
        Sonuc(kinetik).Name = Kinetics(kinetik).Name
        Sonuc(kinetik).a = a
        Sonuc(kinetik).b = b
        Sonuc(kinetik).r = r * r
    
        For i = 1 To n
            
            If kinetik = 1 Or kinetik = 4 Then gec = b * gx(i) Else gec = b * gx(i) + a
            'If kinetik = 3 Then gec = verix(i)
            gec = KCalculation(gec, Kinetics(kinetik).Name, 3)
            'If kinetik = 3 Then gec = gec * b
            
            tablo.TextMatrix(i + n + 2, kolon) = gec
            gec = (veriy(i) - (100 - gec)) ^ 2
            toplam = toplam + gec
            tablo.TextMatrix(i + n * 2 + 4, kolon) = gec
        Next i
        
        tablo.TextMatrix(i + n * 2 + 12, kolon) = toplam
        tablo.TextMatrix(i + n * 2 + 13, kolon) = toplam / (n - 2)
        Sonuc(kinetik).skt = toplam
        toplam = 0
    
    Next kinetik
    
    SonucSirala Sonuc(), "skt"
    For i = 1 To 9
        tablo.TextMatrix(i + n * 3 + 16, 1) = Sonuc(i).Name
        tablo.TextMatrix(i + n * 3 + 16, 2) = Sonuc(i).b
        tablo.TextMatrix(i + n * 3 + 16, 3) = Sonuc(i).a
        tablo.TextMatrix(i + n * 3 + 16, 4) = Sonuc(i).r
        tablo.TextMatrix(i + n * 3 + 16, 5) = Sonuc(i).skt
    Next i
End Sub

Public Sub InvitroInvivoYaz(tablo As VSFlexGrid, tip As Integer)
    Dim SatirEk As Integer
    
    Select Case tip
        Case 1
            SatirEk = 0
        Case 2
            SatirEk = InvitroN + 1
    End Select
    
    For i = 1 To n
        tablo.TextMatrix(i + SatirEk, 2) = verix(i)
        tablo.TextMatrix(i + SatirEk, 3) = Sqr(verix(i))
        tablo.TextMatrix(i + SatirEk, 4) = 100 - veriy(i)
        tablo.TextMatrix(i + SatirEk, 5) = veriy(i)
        tablo.TextMatrix(i + SatirEk, 6) = 100 - veriy(i)
    Next i

    InvitroInvivo tablo, tip

End Sub

Public Sub InvitroInvivo(tablo As VSFlexGrid, tip)
    Dim gy(1 To MAXARRAY) As Double
    Dim gx(1 To MAXARRAY) As Double
    Dim a As Double
    Dim b As Double
    Dim r As Double
    Dim kinetik, SatirEk As Integer
    
    sabitler = 5
    
    For kinetik = 1 To 9
        For i = 1 To n
            gx(i) = verix(i)
            gy(i) = veriy(i)
            gx(i) = KCalculation(gx(i), Kinetics(kinetik).Name, 0)
            gy(i) = KCalculation(gy(i), Kinetics(kinetik).Name, 1)
        Next i
        
        kolon = kinetik + sabitler
        For i = 1 To n
            If tip = 1 Then SatirEk = 0
            If tip = 2 Then SatirEk = InvitroN + 1
            tablo.TextMatrix(i + SatirEk, kolon) = gy(i)
        Next i
        
    Next kinetik

End Sub

Public Sub SonucSirala(Liste() As SonucType, tip As String)
    Dim gec As SonucType
    
    Select Case tip
        Case "skt"
            For i = 1 To UBound(Liste()) - 1
                For j = i + 1 To UBound(Liste())
                    If Liste(i).skt > Liste(j).skt Then
                        gec = Liste(i)
                        Liste(i) = Liste(j)
                        Liste(j) = gec
                    End If
                Next j
            Next i
        
        Case r
        
        Case Else
    End Select

End Sub

Public Sub ZamanEsitle(tip As Integer)
        k = 1
        For i = 1 To InvivoN
            For j = 1 To InvitroN
                If InvitroX(j) = InvivoX(i) Then
                    KorelasyonT(k) = j
                    KorelasyonTInvitro(k) = j
                    KorelasyonTInvivo(k) = i
                    KorelasyonN = KorelasyonN + 1
                    k = k + 1
                End If
            Next j
        Next i

End Sub
