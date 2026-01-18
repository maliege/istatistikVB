Attribute VB_Name = "Stats"

Function Absdev(Dat(), n, Avg)
      Adev = 0#
      Numdata = n + 1 - PmArrayBase
      For j = PmArrayBase To n
        S = Dat(j) - Avg: Adev = Adev + Abs(S)
      Next j
      Absdev = Adev / Numdata
End Function

Function Average(Dat(), n)
      Av = 0#
       Numdata = n + 1 - PmArrayBase
       For j = PmArrayBase To n
        Av = Av + Dat(j)
      Next j
      Average = Av / Numdata
End Function

Function Binomial(n, K, P)
         Binomial = Binom(n, K) * (P ^ K) * (1# - P) ^ (n - K)
End Function

Function Curtosis(Dat(), n, Avg, Var)
      Curt = 0#
       Numdata = n + 1 - PmArrayBase
       For j = PmArrayBase To n
        S = Dat(j) - Avg: Curt = Curt + S ^ 4
      Next j
      If Var <> 0# Then
        Sdev4 = Var * Var
        Curtosis = Curt / (Numdata * Sdev4) - 3#
      Else
        MsgBox ("Error: Kurtosis Does Not Exist When Variance =0")
      End If
End Function

Function Dnormal(x, Avg, Sig)
    a = 0.5 * ((x - Avg) / Sig) ^ 2
    Dnormal = Exp(-a) / (Sig * Sqr(2# * 3.14159265358979))
End Function

Function Poisson(M, Avg)
        Poisson = Exp(-Avg) * (Avg ^ M) / Fac(M)
End Function

Function Skew(Dat(), n, Avg, Var)
      Skw = 0#
       Numdata = n + 1 - PmArrayBase
       For j = PmArrayBase To n
        S = Dat(j) - Avg: Skw = Skw + S * S * S
      Next j
      If Var <> 0# Then Sdev = Sqr(Var): Skew = Skw / (Numdata * Sdev ^ 3)
End Function

Function Standarddev(Dat(), n As Integer, Avg)
      Standarddev = Sqr(Variance(Dat(), n, Avg))
End Function

Function Variance(Dat(), n, Avg)
      Var = 0#
      Numdata = n + 1 - PmArrayBase
      If Numdata < 2 Then
         Variance = 0
      Else
         For j = PmArrayBase To n
          S = Dat(j) - Avg: Var = Var + S * S
        Next j
        Variance = Var / (Numdata - 1)
      End If
End Function

Sub RegressionExp(x(), y(), n%, a, b, r)
        ReDim Yt(n%)
         For i% = PmArrayBase To n%
          Yt(i%) = Log(y(i%))
        Next
        RegressionLin x(), Yt(), n%, a, b, r
        a = Exp(a)
End Sub

Sub RegressionLin(x() As Double, y() As Double, n As Integer, a As Double, b As Double, r As Double)

   Sx = 0#: sy = 0#: Sxy = 0#: Sx2 = 0#: sy2 = 0#
    Numdata = n + 1 - PmArrayBase
    For i = PmArrayBase To n
        xx = x(i): yy = y(i)
        Sx = Sx + xx
        sy = sy + yy
        Sxy = Sxy + xx * yy
        Sx2 = Sx2 + xx * xx
        sy2 = sy2 + yy * yy
   Next i
   b = (Numdata * Sxy - Sx * sy) / (Numdata * Sx2 - Sx * Sx)
   a = (sy - b * Sx) / Numdata
   Temp = (Numdata * Sx2 - Sx * Sx) * (Numdata * sy2 - sy * sy)
   r = (Numdata * Sxy - Sx * sy) / Sqr(Temp)
End Sub

Sub RegressionLog(x(), y(), n, a, b, r)
     ReDim Xt(n)
         For i = PmArrayBase To n
          Xt(i) = Log(x(i))
        Next
        RegressionLin Xt(), y(), n, a, b, r
End Sub

Sub RegressionPower(x(), y(), n, a, b, r)
ReDim Xt(n), Yt(n)
         For i = PmArrayBase To n
          Xt(i) = Log(x(i))
          Yt(i) = Log(y(i))
        Next i
        RegressionLin Xt(), Yt(), n, a, b, r
        a = Exp(a)
End Sub
