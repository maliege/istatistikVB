VERSION 5.00
Begin VB.Form frmSplash 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4725
   ClientLeft      =   1740
   ClientTop       =   1920
   ClientWidth     =   8970
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4725
   ScaleWidth      =   8970
   ShowInTaskbar   =   0   'False
   Visible         =   0   'False
   Begin VB.Frame fraMainFrame 
      BackColor       =   &H00FFFFFF&
      Height          =   4590
      Left            =   45
      TabIndex        =   0
      Top             =   60
      Width           =   8880
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   162
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Left            =   4020
         MultiLine       =   -1  'True
         TabIndex        =   4
         Text            =   "frmSplash.frx":0000
         Top             =   540
         Width           =   4755
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8,25
            Charset         =   162
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1695
         Left            =   4020
         MultiLine       =   -1  'True
         TabIndex        =   3
         Text            =   "frmSplash.frx":0066
         Top             =   1620
         Width           =   4755
      End
      Begin VB.Image Image1 
         Height          =   3675
         Left            =   120
         Picture         =   "frmSplash.frx":011F
         Top             =   240
         Width           =   3285
      End
      Begin VB.Label lblWarning 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Warning: This computer program is protected by copyright law."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8,25
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Tag             =   "Warning"
         Top             =   4200
         Width           =   6855
      End
      Begin VB.Label lblPlatform 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "Windows 95 - 98"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8,25
            Charset         =   162
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   6300
         TabIndex        =   2
         Tag             =   "Platform"
         Top             =   3840
         Width           =   2475
      End
      Begin VB.Label lblVersion 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "Version 1.0.1 Beta"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   162
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6720
         TabIndex        =   1
         Tag             =   "Version"
         Top             =   3480
         Width           =   2055
      End
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
Dim DosyaYeri As String
    lblVersion.Caption = "Version " & App.Major & "." & App.Minor & "." & App.Revision
    DosyaYeri = App.Path
    If Right(DosyaYeri, 1) <> "\" Then DosyaYeri = DosyaYeri + "\"
    'Flash1.Movie = DosyaYeri + "havan.swf"
    

End Sub



