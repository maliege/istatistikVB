VERSION 5.00
Object = "{008BBE7B-C096-11D0-B4E3-00A0C901D681}#1.0#0"; "TEECHART.OCX"
Begin VB.Form frmCmpGraphics 
   Caption         =   "Compared Graphics"
   ClientHeight    =   7035
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11745
   LinkTopic       =   "Form1"
   ScaleHeight     =   7035
   ScaleWidth      =   11745
   StartUpPosition =   3  'Windows Default
   Begin TeeChart.TChart TChartCG 
      Height          =   6075
      Left            =   120
      OleObjectBlob   =   "frmCmpGraphics.frx":0000
      TabIndex        =   0
      Top             =   840
      Width           =   11475
   End
End
Attribute VB_Name = "frmCmpGraphics"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Click()
    i = 1
    MsgBox frmMain.grdAplication.TextMatrix(i, 1)
    Do While IsNumeric(frmMain.grdAplication.TextMatrix(i, 1))
        TChartCG.Series(0).AddXY frmMain.grdAplication.TextMatrix(i, 1), frmMain.grdAplication.TextMatrix(i, 5), "", clTeeColor
        TChartCG.Series(1).AddXY frmMain.grdAplication.TextMatrix(i, 1), frmMain.grdAplication.TextMatrix(i, 6), "", clTeeColor
        fark = Val(frmMain.grdAplication.TextMatrix(i, 5)) - Val(frmMain.grdAplication.TextMatrix(i, 6))
        TChartCG.Series(2).AddXY frmMain.grdAplication.TextMatrix(i, 1), fark, "", clTeeColor
        i = i + 1
    Loop

End Sub

Private Sub Form_Load()
    i = 1
    'MsgBox frmMain.Command2.Caption
    
'    MsgBox frmMain.tablar.ActiveTab.grdAplication.TextMatrix(i, 1)
    Do While IsNumeric(grdAplication.TextMatrix(i, 1))
        TChartCG.Series(0).AddXY frmMain.grdAplication.TextMatrix(i, 1), frmMain.grdAplication.TextMatrix(i, 5), "", clTeeColor
        TChartCG.Series(1).AddXY frmMain.grdAplication.TextMatrix(i, 1), frmMain.grdAplication.TextMatrix(i, 6), "", clTeeColor
        fark = Val(frmMain.grdAplication.TextMatrix(i, 5)) - Val(frmMain.grdAplication.TextMatrix(i, 6))
        TChartCG.Series(2).AddXY frmMain.grdAplication.TextMatrix(i, 1), fark, "", clTeeColor
        i = i + 1
    Loop

End Sub
