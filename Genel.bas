Attribute VB_Name = "Genel"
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

