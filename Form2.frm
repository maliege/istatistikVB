VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#2.5#0"; "SS32X25.OCX"
Begin VB.Form Form2 
   Caption         =   "Form2"
   ClientHeight    =   6450
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9435
   LinkTopic       =   "Form2"
   ScaleHeight     =   6450
   ScaleWidth      =   9435
   StartUpPosition =   3  'Windows Default
   Begin TabDlg.SSTab SSTab1 
      Height          =   6255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9255
      _ExtentX        =   16325
      _ExtentY        =   11033
      _Version        =   327680
      TabHeight       =   520
      TabCaption(0)   =   "Tab 0"
      TabPicture(0)   =   "Form2.frx":0000
      Tab(0).ControlCount=   1
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "vaSpread1"
      Tab(0).Control(0).Enabled=   0   'False
      TabCaption(1)   =   "Tab 1"
      Tab(1).ControlCount=   0
      Tab(1).ControlEnabled=   0   'False
      TabCaption(2)   =   "Tab 2"
      Tab(2).ControlCount=   0
      Tab(2).ControlEnabled=   0   'False
      Begin FPSpread.vaSpread vaSpread1 
         Height          =   5295
         Left            =   240
         TabIndex        =   1
         Top             =   720
         Width           =   8655
         _Version        =   131077
         _ExtentX        =   15266
         _ExtentY        =   9340
         _StockProps     =   64
         ColHeaderDisplay=   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   162
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         RowHeaderDisplay=   0
         SpreadDesigner  =   "Form2.frx":001C
         VisibleCols     =   500
         VisibleRows     =   500
      End
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub vaSpread1_Advance(ByVal AdvanceNext As Boolean)

End Sub
