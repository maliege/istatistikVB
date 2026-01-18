Attribute VB_Name = "Regress"
DefDbl A-H, O-Z: DefInt I-N  'Fortran Convention

Sub RegressionLinW(X(), Y(), W(), n, A, B, r)
    '---weighted linear regression. Weights in W().
   Sx = 0#: sy = 0#: Sxy = 0#: Sx2 = 0#: sy2 = 0#: sw = 0#
   Numdata = n + 1 - PMArraybase
   For i = PMArraybase To n
        sw = sw + W(i)
        xx = X(i): yy = Y(i)
        Sx = Sx + W(i) * xx
        sy = sy + W(i) * yy
        Sxy = Sxy + W(i) * xx * yy
        Sx2 = Sx2 + W(i) * xx * xx
        sy2 = sy2 + W(i) * yy * yy
   Next i
   ' mod of 12/9/94
   B = (sw * Sxy - Sx * sy) / (sw * Sx2 - Sx * Sx)
   A = (sy - B * Sx) / sw
    Temp = (sw * Sx2 - Sx * Sx) * (sw * sy2 - sy * sy)
   r = (sw * Sxy - Sx * sy) / Sqr(Temp)

End Sub

'
Sub RegressionQ(X#(), Y#(), n%, A#, B#, c#, r#, ErrorCode%)
    '---Case 1
    '---calculates the regression quadratic ax^2 + bx + c as a least squares
    '---fit of x on y. with regression coefficient r. the arrays x#() and y#()
    '---contain n% points in locations 1 ... n%
    '---notation sxn = sum x^n ; syxn = sum y*x^n
    '--- M#() contains matrix of 3 equations, T#() coefficients, a, b, c.
    If n% < 3 Then
        ErrorCode% = 401 ' too few points
        Exit Sub
    End If
    ReDim M#(3, 3), T#(3)
    For i% = 1 To n%
        Count% = Count% + 1
        xx# = X#(i%): yy# = Y#(i%)
        xx2# = xx# * xx#: xx3# = xx2# * xx#: xx4# = xx3# * xx#
        yx# = xx# * yy#: yx2# = yx# * xx#
        Sx# = Sx# + xx#
        Sx2# = Sx2# + xx2#
        sx3# = sx3# + xx3#
        sx4# = sx4# + xx4#
        sy# = sy# + yy#
        sy2# = sy2# + yy# * yy#
        syx# = syx# + yx#
        syx2# = syx2# + yx2#
    Next i%
    M#(1, 1) = sx4#: M#(1, 2) = sx3#: M#(1, 3) = Sx2#
    M#(2, 1) = sx3#: M#(2, 2) = Sx2#: M#(2, 3) = Sx#
    M#(3, 1) = Sx2#: M#(3, 2) = Sx#: M#(3, 3) = Count%
    T#(1) = syx2#: T#(2) = syx#: T#(3) = sy#
    Call MATSOL(M#(), T#(), 3)
    A# = T#(1): B# = T#(2): c# = T#(3)
    VarY# = (sy2# - sy# * sy# / n%) / (n% - 1)
    For i% = 1 To n%
        xx# = X#(i%): yy# = Y#(i%)
        e# = A# * xx# * xx# + B# * xx# + c# - yy#
        se2# = se2# + e# * e#
    Next i%
    VarE# = se2# / (n% - 1)
    r# = 1 - VarE# / VarY#
Rem    PRINT "Vare = "; Vare#; "Vary = "; Vary#

End Sub

Sub RegressionQLog(X#(), Y#(), W#(), n%, A#, B#, c#, r#, ErrorCode%)
'---Case 4
'---calculates the regression quadratic a*Log(x)^2 + b*Log(x) + c as a weighted
'---weighted least squares fit of log(x) on log(y) & regression coefficient r. the
'---The arrays x#() and y#() contain n% points in locations 1...n%, uses
'---weights 1 (or zero for rejected points). Any point with a negative or
'---zero x or y is rejected. The weights used are returned in w#().
'---This SUB calculates w#() and then CALLs RegressionWQ.
    If n% < 3 Then
        ErrorCode% = 401 ' too few points
        Exit Sub
    End If
    ReDim X1#(n%), Y1#(n%)
    For i% = 1 To n%
        xx# = X#(i%): yy# = Y#(i%)
        If xx# > 0 And yy# > 0 Then
            X1#(i%) = Log(xx#)
            Y1#(i%) = Log(yy#)
            W#(i%) = 1
        Else
            X1#(i%) = 0
            Y1#(i%) = 0
            W#(i%) = 0  'ignore point
            ErrorCode% = 404
        End If
    Next i%
    Call RegressionQW(X1#(), Y1#(), W#(), n%, A#, B#, c#, r#, ErrorCode%)
End Sub

Sub RegressionQLog6(X#(), Y#(), W#(), n%, A#, B#, c#, r#, ErrorCode%)
'---Case 6
'---calculates the regression quadratic a*Log(x)^2 + b*Log(x) + c as a weighted
'---weighted least squares fit of log(x) on y & regression coefficient r. the
'---The arrays x#() and y#() contain n% points in locations 1...n%, uses
'---weights 1 (or zero for rejected points). Any point with a negative or
'---zero x or y is rejected. The weights used are returned in w#().
'---This SUB calculates w#() and then CALLs RegressionWQ.
    If n% < 3 Then
        ErrorCode% = 401 ' too few points
        Exit Sub
    End If
    ReDim X1#(n%)
    For i% = 1 To n%
        xx# = X#(i%): yy# = Y#(i%)
        If xx# > 0 Then
            X1#(i%) = Log(xx#)
            W#(i%) = 1
        Else
            X1#(i%) = 0
            W#(i%) = 0  'ignore point
            ErrorCode% = 404
        End If
    Next i%
    Call RegressionQW(X1#(), Y#(), W#(), n%, A#, B#, c#, r#, ErrorCode%)

End Sub

Sub RegressionQW(X#(), Y#(), W#(), n%, A#, B#, c#, r#, ErrorCode%)
    '---Case 5
    '---calculates the regression quadratic ax^2 + bx + c as a weighted least
    '---squares fit of x on y. with regression coefficient r. the arrays x#()
    '---and y#() contain n% points in locations 1...n%, w#() contains weights.
    '---notation swxn = sum w*x^n ; swyxn = sum w*y*x^n; sw = sum w
    '---wxxn = w*x^n;  wy = w*y; wyxn = w*y*x^n
    '--- M#() contains matrix of 3 equations, T#() coefficients, a, b, c.
    For i% = 1 To n%
        If W#(i%) <> 0 Then
            Count% = Count% + 1
            If Count% > 3 Then
                Exit For
            End If
        End If
    Next i%
    If Count% < 3 Then
        ErrorCode% = 401 'too few points with non zero weights
        Exit Sub
    End If
    ReDim M#(3, 3), T#(3)
    For i% = 1 To n%
        xx# = X#(i%): yy# = Y#(i%): ww# = W#(i%)
        wxx# = ww# * xx#
        wyy# = ww# * yy#
        wyy2# = wyy# * yy#
        wxx2# = wxx# * xx#: wxx3# = wxx2# * xx#: wxx4# = wxx3# * xx#
        wyx# = wxx# * yy#: wyx2# = wyx# * xx#
        sw# = sw# + ww#
        swx# = swx# + wxx#
        swx2# = swx2# + wxx2#
        swx3# = swx3# + wxx3#
        swx4# = swx4# + wxx4#
        swy# = swy# + wyy#
        swy2# = swy2# + wyy2#
        swyx# = swyx# + wyx#
        swyx2# = swyx2# + wyx2#
    Next i%
    M#(1, 1) = swx4#: M#(1, 2) = swx3#: M#(1, 3) = swx2#
    M#(2, 1) = swx3#: M#(2, 2) = swx2#: M#(2, 3) = swx#
    M#(3, 1) = swx2#: M#(3, 2) = swx#: M#(3, 3) = sw#
    T#(1) = swyx2#: T#(2) = swyx#: T#(3) = swy#
    Call MATSOL(M#(), T#(), 3)
    A# = T#(1): B# = T#(2): c# = T#(3)
    VarY# = (swy2# - swy# * swy# / sw#) / (n% - 1)
    For i% = 1 To n%
        xx# = X#(i%): yy# = Y#(i%): ww# = W(i%)
        e# = (A# * xx# * xx# + B# * xx# + c# - yy#)
        swe2# = swe2# + ww# * e# * e#
    Next i%
    VarE# = swe2# / (n% - 1)
    r# = 1 - VarE# / VarY#
Rem    PRINT "Vare = "; Vare#; "Vary = "; Vary#
End Sub

Sub RegressionQWX(X#(), Y#(), W#(), n%, A#, B#, c#, r#, ErrorCode%)
    '---Case 2
    '---calculates the regression quadratic ax^2 + bx + c as a weighted least
    '---squares fit of x on y. with regression coefficient r. the arrays x#()
    '---and y#() contain n% points in locations 1...n%, uses weights 1/x.
    '---the weights used are returned in w#(). Any x which is too small is
    '---given a zero weight. This SUB calculates w#() and uses RegressionWQ.
    If n% < 3 Then
        ErrorCode% = 401 ' too few points
        Exit Sub
    End If
    For i% = 1 To n%
        xx# = X#(i%)
        If xx# = 0 Then
            ErrorCode% = 402  ' infinite weight
            W#(i%) = 0
        Else
            W#(i%) = 1 / xx#
        End If
    Next i%
    For i% = 1 To n%
        sw# = sw# + W(i%)
    Next i%
    For i% = 1 To n%
        If Abs(W#(i%)) > Abs(0.5 * sw#) Then
            W#(i%) = 0
            ErrorCode% = 403 'weight too large, more than 50% of total
        End If
    Next i%
    Call RegressionQW(X#(), Y#(), W#(), n%, A#, B#, c#, r#, ErrorCode%)
End Sub

Sub RegressionQWX2(X#(), Y#(), W#(), n%, A#, B#, c#, r#, ErrorCode%)
    '---Case 3
    '---calculates the regression quadratic ax^2 + bx + c as a weighted least
    '---squares fit of x on y. with regression coefficient r. the arrays x#()
    '---and y#() contain n% points in locations 1...n%, uses weights 1/x^2.
    '---the weights used are returned in w#(). Any x which is too small is
    '---given a zero weight. This SUB calculates w#() and uses RegressionWQ.
    If n% < 3 Then
        ErrorCode% = 401 ' too few points
        Exit Sub
    End If
    For i% = 1 To n%
        xx# = X#(i%)
        If xx# = 0 Then
            ErrorCode% = 402  ' infinite weight
            W#(i%) = 0
        Else
            W#(i%) = 1 / (xx# * xx#)
        End If
    Next i%
    For i% = 1 To n%
        sw# = sw# + W#(i%)
    Next i%
    For i% = 1 To n%
        If Abs(W#(i%)) > Abs(0.5 * sw#) Then
            W#(i%) = 0
            ErrorCode% = 403 'weight too large, more than 50% of total
        End If
    Next i%
    Call RegressionQW(X#(), Y#(), W#(), n%, A#, B#, c#, r#, ErrorCode%)
End Sub

Sub SolveQ(X#(), Y#(), n%, A#, B#, c#, ErrorCode%)
    '---Solves for x() given y() and coefficents a,b,c using the quadratic
    '---equation: y = ax^2 + bx + c
    '---The arrays x#() and y#() contain n% points in locations 1 ... n%
    '---The coefficents a,b,c may have been calculated by RegressionQ or may
    '---be user supplied.

    '---If the ErrorCode is non-zero on return then one or more x#() values
    '---may not have been calculated as they have no corresponding y value
    '---on the given curve.
    ErrorCode% = 0
    For i% = 1 To n%
        det# = B# ^ 2 - (4 * A# * (c# - Y#(i%)))
        If det# < 0 Then
            ErrorCode% = 411
            GoTo SolveQErr
        End If
        X#(i%) = (-B# + Sqr(det#)) / (2 * A#)
SolveQErr:
    Next i%
End Sub

Sub SolveQLog(X#(), Y#(), n%, A#, B#, c#, ErrorCode%)
    '---Solves for x() given y() and coefficents a,b,c using the log-
    '---quadratic equation: y = a log(x)^2 + b log(x) + c
    '---The arrays x#() and y#() contain n% points in locations 1 ... n%
    '---The coefficents a,b,c may have been calculated by RegressionQLog or
    '---may be user supplied.
    
    '---If the ErrorCode is non-zero on return then one or more x#() values
    '---may not have been calculated as they have no corresponding y value
    '---on the given curve.
    ErrorCode% = 0
    For i% = 1 To n%
        det# = B# ^ 2 - (4 * A# * (c# - Y#(i%)))
        If det# < 0 Then
            ErrorCode% = 411
            GoTo SolveQLogErr
        End If
        X#(i%) = Exp((-B# + Sqr(det#)) / (2 * A#))
SolveQLogErr:
    Next i%
End Sub

Sub SolveQLogLog(X#(), Y#(), n%, A#, B#, c#, ErrorCode%)
    '---Solves for x() given y() and coefficents a,b,c using the log-log
    '---quadratic equation: log(y) = a log(x)^2 + b log(x) + c
    '---The arrays x#() and y#() contain n% points in locations 1 ... n%
    '---The coefficents a,b,c may have been calculated by RegressionQLog or
    '---may be user supplied.
    
    '---If the ErrorCode is non-zero on return then one or more x#() values
    '---may not have been calculated as they have no corresponding y value
    '---on the given curve.
    ErrorCode% = 0
    For i% = 1 To n%
        If Y#(i%) <= 0 Then
            ErrorCode% = 412
            GoTo SolveQLogLogErr
        End If
        ly# = Log(Y#(i%))
        det# = B# ^ 2 - (4 * A# * (c# - ly#))
        If det# < 0 Then
            ErrorCode% = 411
            GoTo SolveQLogLogErr
        End If
        X#(i%) = Exp((-B# + Sqr(det#)) / (2 * A#))
SolveQLogLogErr:
    Next i%

End Sub

