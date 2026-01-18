Attribute VB_Name = "mdlGenel"
'
' Locale Constants
'
Public Const LOCALE_SDECIMAL = &HE
Public Const LOCALE_SLONGDATE = &H20
Public Const LOCALE_SSHORTDATE = &H1F
Public Const LOCALE_SCURRENCY = &H14
Public Const LOCALE_STHOUSAND = &HF
Public Const LOCALE_SINTLSYMBOL = &H15
Public Const LOCALE_STIMEFORMAT = &H1003
Public Const LOCALE_SDATE = &H1D

Public Const LOCALE_USER_DEFAULT As Long = &H400

Public Declare Function GetLocaleInfo Lib "KERNEL32" _
    Alias "GetLocaleInfoA" (ByVal lLocale As Long, _
        ByVal lLocaleType As Long, ByVal sLCData As String, _
        ByVal lBufferLength As Long) As Long

Public Declare Function GetSystemDefaultLangID Lib _
    "KERNEL32" () As Integer

Public Declare Function VerLanguageName Lib "KERNEL32" _
    Alias "VerLanguageNameA" (ByVal wLang As Long, _
    ByVal szLang As String, ByVal nSize As Long) As Long

Public Function GetDateFormat() As String
'
' This function will return the Locale date format for the system. Note that the
' returned Year is always formatted to 'YYYY' regardless, to ensure compliance with
' Y2k stuff.
'
    Dim lBuffLen As Long
    Dim sBuffer As String
    Dim lResult As Long
    Dim sDateFormat As String

    On Error GoTo vbErrorHandler

    lBuffLen = 128
    sBuffer = String$(lBuffLen, vbNullChar)

    lResult = GetLocaleInfo(LOCALE_USER_DEFAULT, LOCALE_SSHORTDATE, sBuffer, lBuffLen)

    If lResult > 0 Then
        sDateFormat = Left$(sBuffer, lResult - 1)
'
' Make sure we always have YYYY format for y2k
'
         If InStr(1, sDateFormat, "YYYY", vbTextCompare) = 0 Then
'
' Here I replace a 2 digit year to a 4 digit one
'         Replace sDateFormat, "YY", "YYYY"
'
         End If

        GetDateFormat = sDateFormat
    Else
        GetDateFormat = "DD/MM/YYYY"
    End If
    Exit Function

vbErrorHandler:
    Err.Raise Err.Number, "GetDateFormat", Err.Description
End Function



Public Function GetDecimalSpecifier() As String
'
' This function returns the correct Decimal Specifier for the system Locale
'
    Dim lBuffLen As Long
    Dim sBuffer As String
    Dim sDecimal As String
    Dim lResult As Long

    On Error GoTo vbErrorHandler

    lBuffLen = 128

    sBuffer = String$(lBuffLen, vbNullChar)

    lResult = GetLocaleInfo(LOCALE_USER_DEFAULT, LOCALE_SDECIMAL, sBuffer, lBuffLen)
    sDecimal = Left$(sBuffer, lResult - 1)

    GetDecimalSpecifier = sDecimal

    Exit Function

vbErrorHandler:
    Err.Raise Err.Number, "GetDecimalSpecifier", Err.Description
End Function

Public Function SayiYap(str As String)

    a = InStr(str, ",")
    If a > 0 Then
        SayiYap = CDbl(str)
    Else
        SayiYap = Val(str)
    End If

End Function

Public Sub strToken(str As String, AsilStr As String, TokenStr As String)
        
    k = InStr(1, AsilStr, TokenStr)
    
    If k > 0 Then
        str = Trim(Mid(AsilStr, 1, k - 1))
        
        AsilStr = Trim(Mid(AsilStr, k + 1))
        
        'MsgBox str & " + " & AsilStr
    Else
        If Len(AsilStr) > 0 Then str = AsilStr: AsilStr = ""
    End If
    'MsgBox str


End Sub
Public Sub PrintSelection(fg As VSFlexGrid, Row1&, Col1&, Row2&, Col2&)

    ' save current settings
    Dim hl%, tr&, lc&, rd%
    hl = fg.HighLight: tr = fg.TopRow: lc = fg.LeftCol: rd = fg.Redraw
    fg.HighLight = 0
    fg.Redraw = flexRDNone

    ' hide non-selected rows and columns
    Dim i&
    For i = fg.FixedRows To fg.Rows - 1
        If i < Row1 Or i > Row2 Then fg.RowHidden(i) = True
    Next
    For i = fg.FixedCols To fg.Cols - 1
        If i < Col1 Or i > Col2 Then fg.ColHidden(i) = True
    Next

    ' scroll to top left corner
    fg.TopRow = fg.FixedRows
    fg.LeftCol = fg.FixedCols

    ' print visible area
    fg.PrintGrid , True, 2, 500, 1000

    ' restore control
    fg.RowHidden(-1) = False
    fg.ColHidden(-1) = False
    fg.TopRow = tr: fg.LeftCol = lc: fg.HighLight = hl
    fg.Redraw = rd
End Sub

