VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{B074BC93-5A5B-11CE-98BD-0000C0E6B88E}#2.0#0"; "sstabs32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{C0A63B80-4B21-11D3-BD95-D426EF2C7949}#1.0#0"; "Vsflex7L.ocx"
Object = "{008BBE7B-C096-11D0-B4E3-00A0C901D681}#1.0#0"; "teechart.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"

Private Declare Function OSWinHelp% Lib "user32" Alias "WinHelpA" (ByVal hwnd&, ByVal HelpFile$, ByVal wCommand%, dwData As Any)

Private Sub chartComparison_OnClick()
    TeeCommander1.Chart = chartComparison
    chartComparison.Panel.BorderStyle = bsSingle
    chartCorrelation.Panel.BorderStyle = bsNone
    
End Sub

Private Sub chartCorrelation_OnClick()
    TeeCommander1.Chart = chartCorrelation
    chartComparison.Panel.BorderStyle = bsNone
    chartCorrelation.Panel.BorderStyle = bsSingle
End Sub

Private Sub cmbKineticResults_Click()
Dim gx(1 To MAXARRAY) As Double
Dim gy(1 To MAXARRAY) As Double
Dim xdata As Double
Dim ydata As Double
Dim Kinetic As String
Dim KineticNo As Integer
Dim gn As Integer
Dim gys As Double
Dim a As Double
Dim b As Double
Dim r As Double

    TChart3.Series(0).Clear
    TChart3.Series(1).Clear
    i = 1
            
    KineticNo = cmbKineticResults.ListIndex
    
    If KineticNo = 0 Then
        
        HamVerileriAl grdInvitro, gx(), gy(), gn
        For i = 1 To gn
            TChart3.Series(0).AddXY gx(i), gy(i), "", clTeeColor
        Next i
        
        HamVerileriAl grdInvivo, gx(), gy(), gn
        For i = 1 To gn
            TChart3.Series(1).AddXY gx(i), gy(i), "", clTeeColor
        Next i
        
        TChart3.Header.Text(0) = "Dissolution Graphics"
        TChart3.Axis.Bottom.Title.Caption = "Time (Hour)"
        TChart3.Axis.Left.Title.Caption = "Percent"
        TChart3.Series(0).Title = "In vitro"
        TChart3.Series(1).Title = "In vivo"
        TChart3.Legend.Visible = True
        TChart3.Series(1).asLine.Pointer.Visible = True
    Else
        i = 1
        Kinetic = Kinetics(KineticNo).Name
        
        TChart3.Series(0).Title = "Kinetic"
        TChart3.Series(1).Title = "Trend Line"
        TChart3.Legend.Visible = True
        Do While IsNumeric(grdResults.TextMatrix(i, 2))
            If optResults(1) Then xdata = InvitroX(i) Else xdata = InvivoX(i)
            gx(i) = KCalculation(xdata, Kinetic, 0)
            gy(i) = grdResults.TextMatrix(i, KineticNo + 5)
            TChart3.Series(0).AddXY gx(i), gy(i), "", clTeeColor
            i = i + 1
        Loop
        
        gn = i - 1
        RegressionLin gx(), gy(), gn, a, b, r
        
        TChart3.Series(1).asLine.Pointer.Visible = False
        
        For i = 1 To gn
            'TChart3.Series(0).AddXY gx(i), gy(i), "", clTeeColor
            gys = b * gx(i) + a
            TChart3.Series(1).AddXY gx(i), gys, "", clTeeColor
        Next i
        
        
        TChart3.Header.Text(0) = Kinetics(KineticNo).Name & " Graphic"
        TChart3.Axis.Bottom.Title.Caption = Kinetics(KineticNo).KineticFormX
        
        If KineticNo = 8 Then
            TChart3.Axis.Left.Title.Caption = "(y / 100) ^ (1 / " & HopfenbergKatsayisi & ")"
        Else
            TChart3.Axis.Left.Title.Caption = Kinetics(KineticNo).KineticFormY
        End If
        
        'TChart3.Legend.Visible = False
    End If
    
    TChart3.Repaint
        
End Sub




Private Sub cmdPrint_Click(Index As Integer)
Select Case Index
    Case 0
    PrintSelection grdResults, 1, 1, n * 4 + 25, 14
    
    Case 1
    PrintSelection grdSortList, 1, 1, 81, 4
    
    Case 2
    PrintSelection grdResultsTable, 1, 1, 9, 9
    
    Case 3
    sat = KorelasyonN
    PrintSelection grdAplication, 1, 1, sat * 1, 6
    
    Case Else
End Select

End Sub

Private Sub Form_Activate()
    grdInvitro.SetFocus
End Sub

Private Sub Form_Load()
    Me.Left = GetSetting(App.Title, "Settings", "MainLeft", 1000)
    Me.Top = GetSetting(App.Title, "Settings", "MainTop", 1000)
    Me.Width = GetSetting(App.Title, "Settings", "MainWidth", 6500)
    Me.Height = GetSetting(App.Title, "Settings", "MainHeight", 6500)

    TeeCommander3.Chart = TChart3
    
    For i = 1 To grdInvitro.Rows - 1
        grdInvitro.TextMatrix(i, 0) = i
    Next i
    
    For i = 1 To grdInvivo.Rows - 1
        grdInvivo.TextMatrix(i, 0) = i
    Next i


    
    cmbKineticResults.AddItem "Dissolution Graphics"
    For i = 1 To 9
        cmbKineticResults.AddItem Kinetics(i).Name
    Next i
    cmbKineticResults.ListIndex = 0

End Sub

Private Sub Form_Unload(Cancel As Integer)
    Dim i As Integer
    'close all sub forms
    For i = Forms.Count - 1 To 1 Step -1
        Unload Forms(i)
    Next
    If Me.WindowState <> vbMinimized Then
        SaveSetting App.Title, "Settings", "MainLeft", Me.Left
        SaveSetting App.Title, "Settings", "MainTop", Me.Top
        SaveSetting App.Title, "Settings", "MainWidth", Me.Width
        SaveSetting App.Title, "Settings", "MainHeight", Me.Height
    End If
End Sub

Private Sub grdRoutine_AfterEdit(ByVal Row As Long, ByVal Col As Long)
Dim veri1 As Double
Dim veri2 As Double
Dim mcons As Double
Dim ncons As Double

    mcons = SayiYap(Text2.Text)
    ncons = SayiYap(Text3.Text)
    veri1 = 100 - SayiYap(grdRoutine.TextMatrix(Row, 1))
    'MsgBox veri1
    If (veri1 <= 0) Or (veri1 > 99) Then MsgBox "Data must be greater than 0 and less than 100": Exit Sub
    
    
    veri2 = KCalculation(veri1, Text1.Text, 1) * mcons + ncons

    grdRoutine.TextMatrix(Row, 2) = KCalculation(veri2, Text4.Text, 3)
    
End Sub

Private Sub grdSortList_DblClick()
    
    genel = grdSortList.Row

    tablar.Tab = 4
    
End Sub

Private Sub mnuEditDel_Click()
Dim icol, scol, isat, ssat, gec As Long 'icol ilk kolon,scol son kolon,...
If ActiveControl.Name = "grdInvitro" Or ActiveControl.Name = "grdInvivo" Then
    icol = ActiveControl.Col
    scol = ActiveControl.ColSel
    isat = ActiveControl.Row
    ssat = ActiveControl.RowSel
    
    If icol > scol Then gec = icol: icol = scol: scol = gec
    If isat > ssat Then gec = isat: isat = ssat: ssat = gec
    
        'If KeyCode = vbKeyDelete Then
                    
            For i = isat To ssat
                For j = icol To scol
                    ActiveControl.TextMatrix(i, j) = ""
                Next j
            Next i
End If

End Sub

Private Sub mnuHelpAbout_Click()
    frmAbout.Show vbModal, Me
End Sub

Private Sub mnuHelpTurkish_Click()

    Dim nRet As Integer

    'ExecuteLink "http://pharmacy.ege.edu.tr/mali"
    'if there is no helpfile for this project display a message to the user
    'you can set the HelpFile for your application in the
    'Project Properties dialog
    
    '********************************
    If Len(App.HelpFile) = 0 Then
        MsgBox "Unable to display Help Contents. There is no Help associated with this project.", vbInformation, Me.Caption
    Else
        On Error Resume Next
        nRet = OSWinHelp(Me.hwnd, "iic.hlp", 3, 0)
        If Err Then
            MsgBox Err.Description
        End If
    End If
    '******************************
End Sub

Private Sub mnuViewOptions_Click()
    frmOptions.Show vbModal, Me
End Sub

Private Sub mnuViewStatusBar_Click()
    If mnuViewStatusBar.Checked Then
        sbStatusBar.Visible = False
        mnuViewStatusBar.Checked = False
    Else
        sbStatusBar.Visible = True
        mnuViewStatusBar.Checked = True
    End If
End Sub

Private Sub mnuViewToolbar_Click()
    If mnuViewToolbar.Checked Then
        tbToolBar.Visible = False
        mnuViewToolbar.Checked = False
    Else
        tbToolBar.Visible = True
        mnuViewToolbar.Checked = True
    End If
End Sub

Private Sub optResults_Click(Index As Integer)
    grdResults.Clear 1
    
    Select Case Index
        Case 0
            VerileriAl grdInvivo, 2
            
        Case 1
            VerileriAl grdInvitro, 1
            
        Case Else
    End Select
    
    If n <= 3 Then Exit Sub
    VeriYaz grdResults
End Sub

Private Sub tablar_Click(PreviousTab As Integer)
Static FirstIntro As Integer

    Select Case tablar.Tab
        Case 0
            If FirstIntro > 0 Then grdInvitro.SetFocus Else FirstIntro = 1
    
        Case 1
            grdInvivo.SetFocus
            
        Case Else
            TotalCalc
    End Select
        
End Sub

Private Sub tabResults_Click(PreviousTab As Integer)

    Select Case tabResults.Tab
        Case 0
        
        Case 1
            cmbKineticResults_Click
    End Select
    
End Sub

Private Sub tbToolBar_ButtonClick(ByVal Button As ComctlLib.Button)


    Select Case Button.Key


        Case "New"
            mnuFileNew_Click
        Case "Open"
            mnuFileOpen_Click
        Case "Save"
            mnuFileSave_Click
        Case "Print"
            mnuFilePrint_Click
        Case "Cut"
            mnuEditCut_Click
        Case "Copy"
            mnuEditCopy_Click
        Case "Paste"
            mnuEditPaste_Click
        Case "Bold"
            'To Do
            'MsgBox "Bold Code goes here!"
        Case "Italic"
            'To Do
            'MsgBox "Italic Code goes here!"
        Case "Underline"
            'To Do
            'MsgBox "Underline Code goes here!"
        Case "Left"
            'To Do
            'MsgBox "Left Code goes here!"
        Case "Center"
            'To Do
            'MsgBox "Center Code goes here!"
        Case "Right"
            'To Do
            'MsgBox "Right Code goes here!"
        Case "Calculator"
            'To Do
            scientific.Show
    End Select
End Sub

Private Sub mnuHelpContents_Click()
    

    Dim nRet As Integer

    'ExecuteLink "http://pharmacy.ege.edu.tr/mali"
    'if there is no helpfile for this project display a message to the user
    'you can set the HelpFile for your application in the
    'Project Properties dialog
    
    '********************************
    If Len(App.HelpFile) = 0 Then
        MsgBox "Unable to display Help Contents. There is no Help associated with this project.", vbInformation, Me.Caption
    Else
        On Error Resume Next
        nRet = OSWinHelp(Me.hwnd, App.HelpFile, 3, 0)
        If Err Then
            MsgBox Err.Description
        End If
    End If
    '******************************
    
End Sub


Private Sub mnuHelpSearch_Click()
    
    Dim nRet As Integer

    'if there is no helpfile for this project display a message to the user
    'you can set the HelpFile for your application in the
    'Project Properties dialog
    If Len(App.HelpFile) = 0 Then
        MsgBox "Unable to display Help Contents. There is no Help associated with this project.", vbInformation, Me.Caption
    Else
        On Error Resume Next
        nRet = OSWinHelp(Me.hwnd, App.HelpFile, 261, 0)
        If Err Then
            MsgBox Err.Description
        End If
    End If
End Sub

Private Sub mnuViewRefresh_Click()
    'To Do
    'MsgBox "Refresh Code goes here!"
End Sub

Private Sub mnuEditCopy_Click()
    'To Do
    Clipboard.SetText ActiveControl.Clip
End Sub


Private Sub mnuEditCut_Click()
    'To Do
    'MsgBox "Cut Code goes here!"
End Sub

Private Sub mnuEditPaste_Click()
Dim Pano As String
Dim str As String
Dim str2 As String

Dim AktifSat As Long
Dim AktifSut  As Long
Dim Sutun As Long
Dim Satir As Long
Dim Sutun2 As Long
Dim Satir2 As Long


    Pano = Clipboard.GetText()
    If TypeOf ActiveControl Is VSFlexGrid Then
        AktifSat = Screen.ActiveControl.Row
        AktifSut = Screen.ActiveControl.Col
        Do
            strToken str, Pano, vbCr
            
            Satir = Satir + 1
            Do
                strToken str2, str, vbTab
                Sutun2 = Sutun2 + 1
                
            Loop Until str = ""
            If Sutun2 > Sutun Then Sutun = Sutun2
            Sutun2 = 0
        Loop Until Pano = ""

        Satir2 = AktifSat + Satir - 1
        Sutun2 = AktifSut + Sutun - 1
        If Satir2 > Screen.ActiveControl.Rows - 1 Then Satir2 = Screen.ActiveControl.Rows - 1
        If Sutun2 > Screen.ActiveControl.Cols - 1 Then Sutun2 = Screen.ActiveControl.Cols - 1
        
        ActiveControl.Select AktifSat, AktifSut, Satir2, Sutun2
        ActiveControl.Clip = Clipboard.GetText()
    End If

End Sub

Private Sub mnuEditPasteSpecial_Click()
    'To Do
    'MsgBox "Paste Special Code goes here!"
End Sub

Private Sub mnuEditUndo_Click()
    'To Do
    'MsgBox "Undo Code goes here!"
End Sub

Private Sub mnuFileOpen_Click()
Dim sFile As String

    With dlgCommonDialog

        .Filter = "Data Files (*.mae;*.txt)|*.mae;*.txt"
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        sFile = .FileName
    End With
    
    oku sFile
    DosyaAdi = sFile
    fMainForm.Caption = "In vitro - In vivo Kinetic" + " - " + sFile
    
End Sub


Private Sub mnuFileClose_Click()
    'To Do
    'MsgBox "Close Code goes here!"
End Sub

Private Sub mnuFileSave_Click()
If DosyaAdi = "" Then mnuFileSaveAs_Click

kaydet 1
  
End Sub

Private Sub mnuFileSaveAs_Click()

    dlgCommonDialog.Filter = "Data Files (*.mae;*.txt)|*.mae;*.txt"
    dlgCommonDialog.ShowSave

    DosyaAdi = dlgCommonDialog.FileName
    
    If DosyaAdi = "" Then Exit Sub
    kaydet 1

    fMainForm.Caption = "In vitro - In vivo Kinetic" + " - " + DosyaAdi
End Sub


Private Sub mnuFileSaveAll_Click()
    'To Do
    'MsgBox "Save All Code goes here!"
End Sub


Private Sub mnuFileProperties_Click()
    'To Do
    'MsgBox "Properties Code goes here!"
End Sub


Private Sub mnuFilePageSetup_Click()
    dlgCommonDialog.ShowPrinter
End Sub


Private Sub mnuFilePrintPreview_Click()
    'To Do
    'MsgBox "Print Preview Code goes here!"
End Sub


Private Sub mnuFilePrint_Click()
    'To Do
    'MsgBox "Print Code goes here!"
End Sub


Private Sub mnuFileSend_Click()
    'To Do
    'MsgBox "Send Code goes here!"
End Sub


Private Sub mnuFileMRU_Click(Index As Integer)
    'To Do
    'MsgBox "MRU Code goes here!"
End Sub


Private Sub mnuFileExit_Click()
    'unload the form
    Unload Me
End Sub

Private Sub mnuFileNew_Click()
    'To Do
    'MsgBox "New File Code goes here!"
End Sub

Private Sub TotalCalc()
Dim Satir As Integer
Dim SiraliListe(1 To 81) As SonucType
Dim temp As SonucType
Dim a As Double
Dim b As Double
Dim r As Double

Dim gx(1 To MAXARRAY) As Double
Dim gy(1 To MAXARRAY) As Double
Dim xdata As Double
Dim ydata As Double
Dim gn As Integer
Dim gys As Double

Static str1 As String
Static str2 As String
Static sira1 As Integer
Static sira2 As Integer

    If optHopfenberg(0) Then HopfenbergKatsayisi = SayiYap(optHopfenberg(0).Tag)
    If optHopfenberg(1) Then HopfenbergKatsayisi = SayiYap(optHopfenberg(1).Tag)
    If optHopfenberg(2) Then HopfenbergKatsayisi = SayiYap(optHopfenberg(2).Tag)
    If optHopfenberg(3) Then HopfenbergKatsayisi = SayiYap(optHopfenberg(3).Tag)
    If optHopfenberg(4) Then HopfenbergKatsayisi = SayiYap(optHopfenberg(4).Tag)
    
        
    If optResults(0) Then
        grdResults.Clear 1
        VerileriAl grdInvivo, 2
        If n <= 3 Then Exit Sub
        VeriYaz grdResults
    End If
    
    If optResults(1) Then
        grdResults.Clear 1
        VerileriAl grdInvitro, 1
        If n <= 3 Then Exit Sub
        VeriYaz grdResults
    End If
        
'==================================================================================================
        
    VerileriAl grdInvitro, 1
    InvitroInvivoYaz grdInvitroInvivo, 1
    VerileriAl grdInvivo, 2
    InvitroInvivoYaz grdInvitroInvivo, 2
    
    If n <= 3 Then Exit Sub
    KorelasyonN = 0
    
    ZamanEsitle 1
    
    For s = 1 To 9
        For i = 1 To 9
            For j = 1 To KorelasyonN
                Satir = KorelasyonTInvitro(j)
                KorelasyonX(j) = grdInvitroInvivo.TextMatrix(Satir, s + 5)
                Satir = InvitroN + 1 + KorelasyonTInvivo(j)
                KorelasyonY(j) = grdInvitroInvivo.TextMatrix(Satir, i + 5)
            
            Next j
            RegressionLin KorelasyonX(), KorelasyonY(), KorelasyonN, a, b, r
            sonuclar(s, i).a = a
            sonuclar(s, i).b = b
            sonuclar(s, i).r = r * r
            sonuclar(s, i).Name = Kinetics(s).Name & " - " & Kinetics(i).Name
            SiraliListe(9 * (i - 1) + s) = sonuclar(s, i)
        Next i
    Next s
        
'Siralama Modulu
    For i = 1 To 80
        For j = i + 1 To 81
            If SiraliListe(i).r < SiraliListe(j).r Then
                temp = SiraliListe(i)
                SiraliListe(i) = SiraliListe(j)
                SiraliListe(j) = temp
            End If
        Next j
    Next i
        
'Yazdýrma

    For i = 1 To 9
        grdResultsTable.TextMatrix(i, 0) = Kinetics(i).Name
        grdResultsTable.TextMatrix(0, i) = Kinetics(i).Name
        grdResultsTable.Cell(flexcpFontBold, i, i) = True
        For j = 1 To 9
            grdResultsTable.TextMatrix(j, i) = sonuclar(i, j).r
            
            grdSortList.TextMatrix(9 * (j - 1) + i, 0) = 9 * (j - 1) + i
            grdSortList.TextMatrix(9 * (j - 1) + i, 1) = SiraliListe(9 * (j - 1) + i).Name
            grdSortList.TextMatrix(9 * (j - 1) + i, 2) = SiraliListe(9 * (j - 1) + i).b
            grdSortList.TextMatrix(9 * (j - 1) + i, 3) = SiraliListe(9 * (j - 1) + i).a
            grdSortList.TextMatrix(9 * (j - 1) + i, 4) = SiraliListe(9 * (j - 1) + i).r
        Next j
    Next i
    grdSortList.Cell(flexcpFontBold, 5, 1, 1, 4) = True
        
'==============================================================================================
'Aplication
'==============================================================================================

    If genel = 0 Then genel = 1
    str1 = grdSortList.TextMatrix(genel, 1)
    mcons = grdSortList.TextMatrix(genel, 2)
    ncons = grdSortList.TextMatrix(genel, 3)
    yer = InStr(str1, "-")
    str2 = Trim(Left(str1, yer - 1))
    str1 = Trim(Right(str1, Len(str1) - yer))
    
    If ncons = 0 Then Str3 = ""
    If ncons < 0 Then Str3 = "x "
    If ncons > 0 Then Str3 = "x + "
    
    lblApplication(0) = str2 & " - " & str1
    lblApplication(1) = "Regresion Equation = " & Round(mcons, 4) & Str3 & Round(ncons, 4)
    
    
    For i = 1 To 9
        If str1 = Kinetics(i).Name Then sira1 = i: Exit For
    Next i
    
    For i = 1 To 9
        If str2 = Kinetics(i).Name Then sira2 = i: Exit For
    Next i
    Text1.Text = Kinetics(sira2).Name
    Text4.Text = Kinetics(sira1).Name
    Text2.Text = mcons
    Text3.Text = ncons
    Kinetics(8).RKineticForm = "100 * (1 - x ^ " & HopfenbergKatsayisi & ")"
    lblApplication(2) = "Reverse Kinetic = " & Kinetics(sira1).RKineticForm
    
    For i = 1 To KorelasyonN
        grdAplication.TextMatrix(i, 1) = grdInvitroInvivo.TextMatrix(KorelasyonTInvitro(i), 2)
        grdAplication.TextMatrix(i, 2) = grdInvitroInvivo.TextMatrix(KorelasyonTInvitro(i), 6)
        grdAplication.TextMatrix(i, 3) = grdInvitroInvivo.TextMatrix(KorelasyonTInvitro(i), sira2 + 5)
        grdAplication.TextMatrix(i, 4) = grdInvitroInvivo.TextMatrix(KorelasyonTInvitro(i), sira2 + 5) * mcons + ncons
        
        grdAplication.TextMatrix(i, 5) = KCalculation(grdAplication.TextMatrix(i, 4), str1, 3)
        
        grdAplication.TextMatrix(i, 6) = grdInvitroInvivo.TextMatrix(KorelasyonTInvivo(i) + InvitroN + 1, 4)
    Next i
    
'==============================================================================================
'Grafik Modülü
'==============================================================================================
    
    chartComparison.Series(0).Clear
    chartComparison.Series(1).Clear
    'i = 1
    On Error GoTo notg
    
    chartComparison.Series(0).AddXY 0, 0, "", clTeeColor
    chartComparison.Series(1).AddXY 0, 0, "", clTeeColor
    
    For i = 1 To KorelasyonN
    'Do While IsNumeric(grdAplication.TextMatrix(i, 1))
        chartComparison.Series(0).AddXY grdAplication.TextMatrix(i, 1), grdAplication.TextMatrix(i, 5), "", clTeeColor
        chartComparison.Series(1).AddXY grdAplication.TextMatrix(i, 1), grdAplication.TextMatrix(i, 6), "", clTeeColor
    '    i = i + 1
    'Loop
    Next i
    
    
    chartCorrelation.Series(0).Clear
    chartCorrelation.Series(1).Clear
    For i = 1 To KorelasyonN
    On Error GoTo notg
        chartCorrelation.Axis.Bottom.Title.Caption = "In vitro " & Kinetics(sira2).Name & " Kinetic"
        chartCorrelation.Axis.Left.Title.Caption = "In vivo " & Kinetics(sira1).Name & " Kinetic"
        gx(i) = grdInvitroInvivo.TextMatrix(KorelasyonTInvitro(i), sira1 + 5)
        gy(i) = grdInvitroInvivo.TextMatrix(KorelasyonTInvivo(i) + InvitroN + 1, sira2 + 5)
        chartCorrelation.Series(0).AddXY gx(i), gy(i), "", clTeeColor
    Next i
    gn = KorelasyonN
    RegressionLin gx(), gy(), gn, a, b, r
    For i = 1 To KorelasyonN
        chartCorrelation.Series(1).AddXY gx(i), gx(i) * b + a, "", clTeeColor
    Next i
    chartCorrelation.Repaint
    
    
notg:
Exit Sub

hata1:
Msg = "Error # " & str(Err.Number) & " was generated by " & Err.Source & Chr(13) & Err.Description

End Sub

