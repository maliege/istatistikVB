Attribute VB_Name = "Kinetikler"
Public Function ZOrder(deger As Double, tip As Integer) As Double

    Select Case tip
        Case 0 'X Normal
            ZOrder = deger
        Case 1 'Y Normal
            ZOrder = 100 - deger
        Case 2 'X Reverse Kinetic
            
        Case 3 'Y Reverse Kinetic
            ZOrder = deger
            
        Case Else
    End Select

End Function

Public Function FOrder(deger As Double, tip As Integer) As Double
    If deger <= 0 Then deger = 0
    Select Case tip
        Case 0 'X Normal
            FOrder = deger
        Case 1 'Y Normal
            If deger <= 0 Then FOrder = 0 Else FOrder = Log(deger)
        Case 2 'X Reverse Kinetic
            
        Case 3 'Y Reverse Kinetic
            FOrder = 100 - Exp(deger)
            
        Case Else
    End Select

End Function

Public Function Higuchi(deger As Double, tip As Integer) As Double

    Select Case tip
        Case 0 'X Normal
            Higuchi = Sqr(deger)
        Case 1 'Y Normal
            Higuchi = 100 - deger
        Case 2 'X Reverse Kinetic
            
        Case 3 'Y Reverse Kinetic
            Higuchi = deger
            
        Case Else
    End Select

End Function

Public Function HixonCrowel(deger As Double, tip As Integer) As Double

    Select Case tip
        Case 0 'X Normal
            HixonCrowel = deger
        Case 1 'Y Normal
            If deger < 0 Then HixonCrowel = 4.64158883361278 Else HixonCrowel = 4.64158883361278 - deger ^ (1 / 3)
        Case 2 'X Reverse Kinetic
            
        Case 3 'Y Reverse Kinetic
            HixonCrowel = 100 - (100 ^ (1 / 3) - deger) ^ 3
            
        Case Else
    End Select

End Function

Public Function RRSBW(deger As Double, tip As Integer) As Double

    Select Case tip
        Case 0 'X Normal
            RRSBW = Log(deger)
        Case 1 'Y Normal
            If deger <= 0 Then RRSBW = 1 Else RRSBW = Log(Log(100 / deger))
        Case 2 'X Reverse Kinetic
            
        Case 3 'Y Reverse Kinetic
            RRSBW = (100 * Exp(Exp(deger)) - 100) / (Exp(Exp(deger)))
            
        Case Else
    End Select

End Function

Public Function Langenbucher(deger As Double, tip As Integer) As Double

    Select Case tip
        Case 0 'X Normal
            Langenbucher = Log(deger * 60)
        Case 1 'Y Normal
            If deger < 0 Then Langenbucher = 1 Else Langenbucher = (1 - (deger / 100) ^ (1 / 3))
        Case 2 'X Reverse Kinetic
            
        Case 3 'Y Reverse Kinetic
            Langenbucher = 100 - (100 * (1 - deger) ^ 3)
            
        Case Else
    End Select

End Function
Public Function MLangenbucher(deger As Double, tip As Integer) As Double

    Select Case tip
        Case 0 'X Normal
            MLangenbucher = Log(deger * 60)
        Case 1 'Y Normal
            MLangenbucher = (1 - deger / 100) ^ (1 / 3)
        Case 2 'X Reverse Kinetic
            
        Case 3 'Y Reverse Kinetic
            MLangenbucher = 100 - (100 * (1 - deger ^ 3))
            
        Case Else
    End Select

End Function

Public Function Hopfenberg(deger As Double, tip As Integer) As Double

    Select Case tip
        Case 0 'X Normal
            Hopfenberg = deger * 60
        Case 1 'Y Normal
            Hopfenberg = (deger / 100) ^ (1 / HopfenbergKatsayisi)
        Case 2 'X Reverse Kinetic
            
        Case 3 'Y Reverse Kinetic
            Hopfenberg = 100 * (1 - deger ^ HopfenbergKatsayisi)
            
        Case Else
    End Select

End Function

Public Function BTa(deger As Double, tip As Integer) As Double

    Select Case tip
        Case 0 'X Normal
            BTa = Log(deger * 60)
        Case 1 'Y Normal
            If deger < 0 Then BTa = Log(1) Else BTa = Log(1 - ((deger) / 100) ^ (1 / 3))
        Case 2 'X Reverse Kinetic
            
        Case 3 'Y Reverse Kinetic
            BTa = 100 - (100 * ((1 - Exp(deger)) ^ 3))
            
        Case Else
    End Select

End Function

Public Function KCalculation(deger As Double, Kinetic As String, tip As Integer)
    Select Case Kinetic
       
        Case "Zero Order"
            KCalculation = ZOrder(deger, tip)
            
        Case "First Order"
            KCalculation = FOrder(deger, tip)
        
        Case "Higuchi"
            KCalculation = Higuchi(deger, tip)
            
        Case "Hixon Crowel"
            KCalculation = HixonCrowel(deger, tip)
        
        Case "RRSBW"
            KCalculation = RRSBW(deger, tip)
        
        Case "Langenbucher"
            KCalculation = Langenbucher(deger, tip)
        
        Case "M. Langenbucher"
            KCalculation = MLangenbucher(deger, tip)
        
        Case "Hopfenberg"
            KCalculation = Hopfenberg(deger, tip)
            
        Case "BTa"
            KCalculation = BTa(deger, tip)
        
        Case Else
    End Select
    
End Function

Sub RegressionLin(x() As Double, y() As Double, n As Integer, a As Double, b As Double, r As Double)
Dim Sx, Sy, Sxy, Sx2, Sy2 As Double

Sx = 0
Sy = 0
Sxy = 0
Sx2 = 0
Sy2 = 0

    Numdata = n + 1 - PmArrayBase
    For i = PmArrayBase To n
        xx = x(i): yy = y(i)
        Sx = Sx + xx
        Sy = Sy + yy
        Sxy = Sxy + xx * yy
        Sx2 = Sx2 + xx * xx
        Sy2 = Sy2 + yy * yy
   Next i
   b = (Numdata * Sxy - Sx * Sy) / (Numdata * Sx2 - Sx * Sx)
   a = (Sy - b * Sx) / Numdata
   temp = (Numdata * Sx2 - Sx * Sx) * (Numdata * Sy2 - Sy * Sy)
   r = (Numdata * Sxy - Sx * Sy) / Sqr(temp)
End Sub
