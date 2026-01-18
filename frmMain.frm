VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{B074BC93-5A5B-11CE-98BD-0000C0E6B88E}#2.0#0"; "sstabs32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{C0A63B80-4B21-11D3-BD95-D426EF2C7949}#1.0#0"; "Vsflex7L.ocx"
Object = "{008BBE7B-C096-11D0-B4E3-00A0C901D681}#1.0#0"; "teechart.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form frmMain 
   AutoRedraw      =   -1  'True
   Caption         =   "In Vitro - In vivo Kinetics"
   ClientHeight    =   7905
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   12240
   LinkTopic       =   "Form1"
   ScaleHeight     =   7905
   ScaleWidth      =   12240
   Begin ComctlLib.Toolbar tbToolBar 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   12240
      _ExtentX        =   21590
      _ExtentY        =   741
      ButtonWidth     =   635
      ButtonHeight    =   582
      Appearance      =   1
      ImageList       =   "imlIcons"
      _Version        =   327682
      BeginProperty Buttons {0713E452-850A-101B-AFC0-4210102A8DA7} 
         NumButtons      =   19
         BeginProperty Button1 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "New"
            Object.ToolTipText     =   "New"
            Object.Tag             =   ""
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Open"
            Object.ToolTipText     =   "Open"
            Object.Tag             =   ""
            ImageIndex      =   3
         EndProperty
         BeginProperty Button3 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Save"
            Object.ToolTipText     =   "Save"
            Object.Tag             =   ""
            ImageIndex      =   4
         EndProperty
         BeginProperty Button4 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button5 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Print"
            Object.ToolTipText     =   "Print"
            Object.Tag             =   ""
            ImageIndex      =   5
         EndProperty
         BeginProperty Button6 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button7 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Cut"
            Object.ToolTipText     =   "Cut"
            Object.Tag             =   ""
            ImageIndex      =   6
         EndProperty
         BeginProperty Button8 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Copy"
            Object.ToolTipText     =   "Copy"
            Object.Tag             =   ""
            ImageIndex      =   7
         EndProperty
         BeginProperty Button9 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Paste"
            Object.ToolTipText     =   "Paste"
            Object.Tag             =   ""
            ImageIndex      =   8
         EndProperty
         BeginProperty Button10 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button11 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Bold"
            Object.ToolTipText     =   "Bold"
            Object.Tag             =   ""
            ImageIndex      =   9
         EndProperty
         BeginProperty Button12 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Italic"
            Object.ToolTipText     =   "Italic"
            Object.Tag             =   ""
            ImageIndex      =   10
         EndProperty
         BeginProperty Button13 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Underline"
            Object.ToolTipText     =   "Underline"
            Object.Tag             =   ""
            ImageIndex      =   11
         EndProperty
         BeginProperty Button14 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button15 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Left"
            Object.ToolTipText     =   "Left Justify"
            Object.Tag             =   ""
            ImageIndex      =   12
            Style           =   2
         EndProperty
         BeginProperty Button16 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Center"
            Object.ToolTipText     =   "Center"
            Object.Tag             =   ""
            ImageIndex      =   13
            Style           =   2
         EndProperty
         BeginProperty Button17 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Right"
            Object.ToolTipText     =   "Right Justify"
            Object.Tag             =   ""
            ImageIndex      =   14
            Style           =   2
         EndProperty
         BeginProperty Button18 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button19 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Calculator"
            Object.Tag             =   ""
            ImageIndex      =   2
         EndProperty
      EndProperty
   End
   Begin SSDesignerWidgetsTabs.SSIndexTab tablar 
      Height          =   7125
      Left            =   0
      TabIndex        =   0
      Top             =   420
      Width           =   12075
      _Version        =   131078
      _ExtentX        =   21299
      _ExtentY        =   12568
      _StockProps     =   13
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   162
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CoverAllowClose =   0   'False
      PageTabEarmark  =   0   'False
      Pages3D         =   -1  'True
      CoverMarginX    =   200
      CoverMarginY    =   200
      RingHoleMargin  =   500
      RingMarginTop   =   100
      RingMarginBottom=   100
      RingSeparator   =   200
      RingSize        =   1000
      RingWidth       =   300
      ActualTTO       =   500
      GutterWidth     =   100
      PageAnimationFrames=   20
      ActiveTabForeColor=   -2147483635
      Tab             =   2
      TabDefault      =   0
      TabVisibleLast  =   5
      TabShape        =   7
      TabsPerRow      =   6
      PageCaptionRotation=   1
      RingCount       =   9
      RingGroups      =   3
      PageTabsPerRow  =   1
      PageAlignmentCaption=   7
      PageAlignmentPicture=   1
      ActivePage3D    =   0
      BeginProperty FontSub {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   162
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty PageFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   162
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty ActiveTabFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   162
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty ActivePageFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   162
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabsNum         =   6
      Tabs(IC).PictureMetaWidth=   0
      Tabs(IC).PictureMetaHeight=   0
      Tabs(IC).Page   =   0
      Tabs(IC).ControlCount=   0
      Tabs(IC).ControlEnabled=   0   'False
      Tabs(IC).Pages(0).PictureMetaWidth=   0
      Tabs(IC).Pages(0).PictureMetaHeight=   0
      Tabs(IC).Pages(0).Tag=   ""
      Tabs(IC).Pages(0).Caption=   "Page 0"
      Tabs(IC).Pages(0).Name=   "page 0"
      Tabs(IC).Pages(0).CtlCount=   0
      Tabs(IC).Pages(0).CtlEnabled=   0   'False
      Tabs(IC).Tag    =   ""
      Tabs(IC).Caption=   ""
      Tabs(IC).Name   =   ""
      Tabs(0).PictureMetaWidth=   0
      Tabs(0).PictureMetaHeight=   0
      Tabs(0).Page    =   0
      Tabs(0).ControlCount=   0
      Tabs(0).ControlEnabled=   0   'False
      Tabs(0).Pages(0).PictureMetaWidth=   0
      Tabs(0).Pages(0).PictureMetaHeight=   0
      Tabs(0).Pages(0).Tag=   ""
      Tabs(0).Pages(0).Caption=   "Page 0"
      Tabs(0).Pages(0).Name=   "page 0"
      Tabs(0).Pages(0).CtlCount=   2
      Tabs(0).Pages(0).CtlEnabled=   0   'False
      Tabs(0).Pages(0).Ctl(0)=   "grdInvitro"
      Tabs(0).Pages(0).Ctl(1)=   "Frame2"
      Tabs(0).Tag     =   ""
      Tabs(0).Caption =   "In vitro (%)"
      Tabs(0).Name    =   "tab 0"
      Tabs(1).PictureMetaWidth=   0
      Tabs(1).PictureMetaHeight=   0
      Tabs(1).Page    =   0
      Tabs(1).ControlCount=   0
      Tabs(1).ControlEnabled=   0   'False
      Tabs(1).Pages(0).PictureMetaWidth=   0
      Tabs(1).Pages(0).PictureMetaHeight=   0
      Tabs(1).Pages(0).Tag=   ""
      Tabs(1).Pages(0).Caption=   "Page 0"
      Tabs(1).Pages(0).Name=   "page 0"
      Tabs(1).Pages(0).CtlCount=   1
      Tabs(1).Pages(0).CtlEnabled=   0   'False
      Tabs(1).Pages(0).Ctl(0)=   "grdInvivo"
      Tabs(1).Tag     =   ""
      Tabs(1).Caption =   "In vivo (%)"
      Tabs(1).Name    =   "tab 1"
      Tabs(2).PictureMetaWidth=   0
      Tabs(2).PictureMetaHeight=   0
      Tabs(2).Page    =   0
      Tabs(2).ControlCount=   0
      Tabs(2).ControlEnabled=   0   'False
      Tabs(2).PageCount=   2
      Tabs(2).Pages(0).PictureMetaWidth=   0
      Tabs(2).Pages(0).PictureMetaHeight=   0
      Tabs(2).Pages(0).Tag=   ""
      Tabs(2).Pages(0).Caption=   "Page 0"
      Tabs(2).Pages(0).Name=   "page 0"
      Tabs(2).Pages(0).CtlCount=   1
      Tabs(2).Pages(0).CtlEnabled=   -1  'True
      Tabs(2).Pages(0).Ctl(0)=   "tabResults"
      Tabs(2).Pages(1).PictureMetaWidth=   0
      Tabs(2).Pages(1).PictureMetaHeight=   0
      Tabs(2).Pages(1).Tag=   ""
      Tabs(2).Pages(1).Caption=   "Page 1"
      Tabs(2).Pages(1).Name=   "page 1"
      Tabs(2).Pages(1).CtlCount=   0
      Tabs(2).Pages(1).CtlEnabled=   0   'False
      Tabs(2).Tag     =   ""
      Tabs(2).Caption =   "Kinetic Results"
      Tabs(2).Name    =   "tab 2"
      Tabs(3).PictureMetaWidth=   0
      Tabs(3).PictureMetaHeight=   0
      Tabs(3).Page    =   0
      Tabs(3).ControlCount=   0
      Tabs(3).ControlEnabled=   0   'False
      Tabs(3).Pages(0).PictureMetaWidth=   0
      Tabs(3).Pages(0).PictureMetaHeight=   0
      Tabs(3).Pages(0).Tag=   ""
      Tabs(3).Pages(0).Caption=   "Page 0"
      Tabs(3).Pages(0).Name=   "page 0"
      Tabs(3).Pages(0).CtlCount=   5
      Tabs(3).Pages(0).CtlEnabled=   0   'False
      Tabs(3).Pages(0).Ctl(0)=   "grdSortList"
      Tabs(3).Pages(0).Ctl(1)=   "grdResultsTable"
      Tabs(3).Pages(0).Ctl(2)=   "grdInvitroInvivo"
      Tabs(3).Pages(0).Ctl(3)=   "cmdPrint(1)"
      Tabs(3).Pages(0).Ctl(4)=   "cmdPrint(2)"
      Tabs(3).Tag     =   ""
      Tabs(3).Caption =   "In vitro - In vivo"
      Tabs(3).Name    =   "tab 3"
      Tabs(4).PictureMetaWidth=   0
      Tabs(4).PictureMetaHeight=   0
      Tabs(4).Page    =   0
      Tabs(4).ControlCount=   0
      Tabs(4).ControlEnabled=   0   'False
      Tabs(4).Pages(0).PictureMetaWidth=   0
      Tabs(4).Pages(0).PictureMetaHeight=   0
      Tabs(4).Pages(0).Tag=   ""
      Tabs(4).Pages(0).Caption=   "Page 0"
      Tabs(4).Pages(0).Name=   "page 0"
      Tabs(4).Pages(0).CtlCount=   17
      Tabs(4).Pages(0).CtlEnabled=   0   'False
      Tabs(4).Pages(0).Ctl(0)=   "Text4"
      Tabs(4).Pages(0).Ctl(1)=   "Text3"
      Tabs(4).Pages(0).Ctl(2)=   "Text2"
      Tabs(4).Pages(0).Ctl(3)=   "Text1"
      Tabs(4).Pages(0).Ctl(4)=   "Picture1(1)"
      Tabs(4).Pages(0).Ctl(5)=   "Picture1(0)"
      Tabs(4).Pages(0).Ctl(6)=   "grdAplication"
      Tabs(4).Pages(0).Ctl(7)=   "grdRoutine"
      Tabs(4).Pages(0).Ctl(8)=   "cmdPrint(3)"
      Tabs(4).Pages(0).Ctl(9)=   "Label9"
      Tabs(4).Pages(0).Ctl(10)=   "Label8"
      Tabs(4).Pages(0).Ctl(11)=   "Label7"
      Tabs(4).Pages(0).Ctl(12)=   "Label6"
      Tabs(4).Pages(0).Ctl(13)=   "Label1"
      Tabs(4).Pages(0).Ctl(14)=   "lblApplication(2)"
      Tabs(4).Pages(0).Ctl(15)=   "lblApplication(1)"
      Tabs(4).Pages(0).Ctl(16)=   "lblApplication(0)"
      Tabs(4).Tag     =   ""
      Tabs(4).Caption =   "Application"
      Tabs(4).Name    =   "tab 4"
      Tabs(5).PictureMetaWidth=   0
      Tabs(5).PictureMetaHeight=   0
      Tabs(5).Page    =   0
      Tabs(5).ControlCount=   0
      Tabs(5).ControlEnabled=   0   'False
      Tabs(5).Pages(0).PictureMetaWidth=   0
      Tabs(5).Pages(0).PictureMetaHeight=   0
      Tabs(5).Pages(0).Tag=   ""
      Tabs(5).Pages(0).Caption=   "Page 0"
      Tabs(5).Pages(0).Name=   "page 0"
      Tabs(5).Pages(0).CtlCount=   3
      Tabs(5).Pages(0).CtlEnabled=   0   'False
      Tabs(5).Pages(0).Ctl(0)=   "chartComparison"
      Tabs(5).Pages(0).Ctl(1)=   "TeeCommander1"
      Tabs(5).Pages(0).Ctl(2)=   "chartCorrelation"
      Tabs(5).Tag     =   ""
      Tabs(5).Caption =   "Graphics"
      Tabs(5).Name    =   "tab 5"
      Templates(0).PictureMetaWidth=   0
      Templates(0).PictureMetaHeight=   0
      Templates(0).Tag=   ""
      Templates(0).Caption=   "Page 0"
      Templates(0).Name=   "page 0"
      Templates(0).CtlCount=   0
      Templates(0).CtlEnabled=   -1  'True
      Templates(1).PictureMetaWidth=   0
      Templates(1).PictureMetaHeight=   0
      Templates(1).Tag=   ""
      Templates(1).Caption=   "Page 1"
      Templates(1).Name=   "page 1"
      Templates(1).CtlCount=   0
      Templates(1).CtlEnabled=   0   'False
      Begin TeeChart.TChart chartCorrelation 
         Height          =   5997
         Left            =   -74878
         OleObjectBlob   =   "frmMain.frx":0000
         TabIndex        =   26
         ToolTipText     =   "Click and Edit"
         Top             =   1006
         Width           =   5891
      End
      Begin TeeChart.TeeCommander TeeCommander1 
         Height          =   487
         Left            =   -74878
         OleObjectBlob   =   "frmMain.frx":0590
         TabIndex        =   18
         Top             =   473
         Width           =   11829
      End
      Begin TeeChart.TChart chartComparison 
         Height          =   5997
         Left            =   -68940
         OleObjectBlob   =   "frmMain.frx":05DD
         TabIndex        =   17
         ToolTipText     =   "Click and Edit"
         Top             =   1006
         Width           =   5891
      End
      Begin VB.TextBox Text4 
         Enabled         =   0   'False
         Height          =   285
         Left            =   -65340
         TabIndex        =   35
         Text            =   "Text4"
         Top             =   1920
         Width           =   2175
      End
      Begin VB.TextBox Text3 
         Height          =   285
         Left            =   -65340
         TabIndex        =   34
         Text            =   "Text3"
         Top             =   2640
         Width           =   2175
      End
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   -65340
         TabIndex        =   33
         Text            =   "Text2"
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox Text1 
         Enabled         =   0   'False
         Height          =   285
         Left            =   -65340
         TabIndex        =   32
         Text            =   "Text1"
         Top             =   1560
         Width           =   2175
      End
      Begin SSDesignerWidgetsTabs.SSIndexTab tabResults 
         Height          =   6465
         Left            =   120
         TabIndex        =   27
         Top             =   360
         Width           =   11835
         _Version        =   131078
         _ExtentX        =   20876
         _ExtentY        =   11404
         _StockProps     =   13
         CoverAllowClose =   0   'False
         CoverMarginX    =   200
         CoverMarginY    =   200
         RingHoleMargin  =   500
         RingMarginTop   =   100
         RingMarginBottom=   100
         RingSeparator   =   200
         RingSize        =   1000
         RingWidth       =   300
         ActualTTO       =   500
         GutterWidth     =   100
         PageAnimationFrames=   20
         Tab             =   1
         TabDefault      =   0
         TabVisibleLast  =   1
         TabOrientation  =   1
         RingCount       =   9
         RingGroups      =   3
         PageTabOrientation=   0
         PageAlignmentCaption=   7
         PageAlignmentPicture=   1
         ActivePage3D    =   1
         ActiveTab3D     =   0
         BeginProperty FontSub {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty PageFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty ActiveTabFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty ActivePageFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabsNum         =   2
         Tabs(IC).PictureMetaWidth=   0
         Tabs(IC).PictureMetaHeight=   0
         Tabs(IC).Page   =   0
         Tabs(IC).ControlCount=   0
         Tabs(IC).ControlEnabled=   0   'False
         Tabs(IC).Pages(0).PictureMetaWidth=   0
         Tabs(IC).Pages(0).PictureMetaHeight=   0
         Tabs(IC).Pages(0).Tag=   ""
         Tabs(IC).Pages(0).Caption=   "Page 0"
         Tabs(IC).Pages(0).Name=   "page 0"
         Tabs(IC).Pages(0).CtlCount=   0
         Tabs(IC).Pages(0).CtlEnabled=   0   'False
         Tabs(IC).Tag    =   ""
         Tabs(IC).Caption=   ""
         Tabs(IC).Name   =   ""
         Tabs(0).PictureMetaWidth=   0
         Tabs(0).PictureMetaHeight=   0
         Tabs(0).Page    =   0
         Tabs(0).ControlCount=   0
         Tabs(0).ControlEnabled=   0   'False
         Tabs(0).Pages(0).PictureMetaWidth=   0
         Tabs(0).Pages(0).PictureMetaHeight=   0
         Tabs(0).Pages(0).Tag=   ""
         Tabs(0).Pages(0).Caption=   "Page 0"
         Tabs(0).Pages(0).Name=   "page 0"
         Tabs(0).Pages(0).CtlCount=   3
         Tabs(0).Pages(0).CtlEnabled=   0   'False
         Tabs(0).Pages(0).Ctl(0)=   "cmdPrint(0)"
         Tabs(0).Pages(0).Ctl(1)=   "Frame1"
         Tabs(0).Pages(0).Ctl(2)=   "grdResults"
         Tabs(0).Tag     =   ""
         Tabs(0).Caption =   "Results"
         Tabs(0).Name    =   "tab 0"
         Tabs(1).PictureMetaWidth=   0
         Tabs(1).PictureMetaHeight=   0
         Tabs(1).Page    =   0
         Tabs(1).ControlCount=   0
         Tabs(1).ControlEnabled=   0   'False
         Tabs(1).Pages(0).PictureMetaWidth=   0
         Tabs(1).Pages(0).PictureMetaHeight=   0
         Tabs(1).Pages(0).Tag=   ""
         Tabs(1).Pages(0).Caption=   "Page 0"
         Tabs(1).Pages(0).Name=   "page 0"
         Tabs(1).Pages(0).CtlCount=   3
         Tabs(1).Pages(0).CtlEnabled=   -1  'True
         Tabs(1).Pages(0).Ctl(0)=   "cmbKineticResults"
         Tabs(1).Pages(0).Ctl(1)=   "TChart3"
         Tabs(1).Pages(0).Ctl(2)=   "TeeCommander3"
         Tabs(1).Tag     =   ""
         Tabs(1).Caption =   "Graphics"
         Tabs(1).Name    =   "tab 1"
         Templates(0).PictureMetaWidth=   0
         Templates(0).PictureMetaHeight=   0
         Templates(0).Tag=   ""
         Templates(0).Caption=   "Page 0"
         Templates(0).Name=   "page 0"
         Templates(0).CtlCount=   0
         Templates(0).CtlEnabled=   -1  'True
         Templates(1).PictureMetaWidth=   0
         Templates(1).PictureMetaHeight=   0
         Templates(1).Tag=   ""
         Templates(1).Caption=   "Page 1"
         Templates(1).Name=   "page 1"
         Templates(1).CtlCount=   0
         Templates(1).CtlEnabled=   0   'False
         Begin TeeChart.TeeCommander TeeCommander3 
            Height          =   480
            Left            =   120
            OleObjectBlob   =   "frmMain.frx":0BCD
            TabIndex        =   31
            Top             =   120
            Width           =   11535
         End
         Begin TeeChart.TChart TChart3 
            Height          =   5295
            Left            =   120
            OleObjectBlob   =   "frmMain.frx":0C19
            TabIndex        =   40
            Top             =   660
            Width           =   9375
         End
         Begin VB.Frame Frame1 
            Caption         =   "Choose Results"
            Height          =   1125
            Left            =   -65460
            TabIndex        =   42
            Tag             =   "InVitro"
            Top             =   120
            Width           =   2160
            Begin VB.OptionButton optResults 
               Caption         =   "In Vivo"
               Height          =   369
               Index           =   0
               Left            =   120
               Style           =   1  'Graphical
               TabIndex        =   44
               Tag             =   "InVivo"
               Top             =   660
               Width           =   1913
            End
            Begin VB.OptionButton optResults 
               Caption         =   "In Vitro"
               Height          =   369
               Index           =   1
               Left            =   120
               Style           =   1  'Graphical
               TabIndex        =   43
               Tag             =   "InVitro"
               Top             =   240
               Value           =   -1  'True
               Width           =   1913
            End
         End
         Begin VB.ComboBox cmbKineticResults 
            Height          =   315
            Left            =   9600
            Style           =   2  'Dropdown List
            TabIndex        =   41
            Top             =   720
            Width           =   2040
         End
         Begin VSFlex7LCtl.VSFlexGrid grdResults 
            Height          =   5940
            Left            =   -74940
            TabIndex        =   28
            Top             =   180
            Width           =   9435
            _cx             =   16642
            _cy             =   10477
            _ConvInfo       =   1
            Appearance      =   0
            BorderStyle     =   1
            Enabled         =   -1  'True
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8,25
               Charset         =   162
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MousePointer    =   0
            BackColor       =   -2147483643
            ForeColor       =   -2147483640
            BackColorFixed  =   -2147483633
            ForeColorFixed  =   -2147483630
            BackColorSel    =   -2147483635
            ForeColorSel    =   -2147483634
            BackColorBkg    =   -2147483636
            BackColorAlternate=   14934997
            GridColor       =   -2147483633
            GridColorFixed  =   -2147483632
            TreeColor       =   -2147483632
            FloodColor      =   192
            SheetBorder     =   -2147483642
            FocusRect       =   4
            HighLight       =   1
            AllowSelection  =   -1  'True
            AllowBigSelection=   -1  'True
            AllowUserResizing=   4
            SelectionMode   =   0
            GridLines       =   1
            GridLinesFixed  =   2
            GridLineWidth   =   1
            Rows            =   500
            Cols            =   15
            FixedRows       =   1
            FixedCols       =   1
            RowHeightMin    =   0
            RowHeightMax    =   0
            ColWidthMin     =   0
            ColWidthMax     =   0
            ExtendLastCol   =   0   'False
            FormatString    =   $"frmMain.frx":1732
            ScrollTrack     =   0   'False
            ScrollBars      =   3
            ScrollTips      =   0   'False
            MergeCells      =   0
            MergeCompare    =   0
            AutoResize      =   -1  'True
            AutoSizeMode    =   0
            AutoSearch      =   0
            AutoSearchDelay =   2
            MultiTotals     =   -1  'True
            SubtotalPosition=   1
            OutlineBar      =   0
            OutlineCol      =   1
            Ellipsis        =   1
            ExplorerBar     =   0
            PicturesOver    =   0   'False
            FillStyle       =   0
            RightToLeft     =   0   'False
            PictureType     =   0
            TabBehavior     =   0
            OwnerDraw       =   0
            Editable        =   0
            ShowComboButton =   -1  'True
            WordWrap        =   0   'False
            TextStyle       =   0
            TextStyleFixed  =   0
            OleDragMode     =   0
            OleDropMode     =   0
            ComboSearch     =   3
            AutoSizeMouse   =   -1  'True
            FrozenRows      =   0
            FrozenCols      =   0
            AllowUserFreezing=   0
            BackColorFrozen =   0
            ForeColorFrozen =   0
            WallPaperAlignment=   4
         End
      End
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   487
         Index           =   1
         Left            =   -71634
         Picture         =   "frmMain.frx":1973
         ScaleHeight     =   480
         ScaleWidth      =   510
         TabIndex        =   24
         Top             =   651
         Width           =   503
      End
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   487
         Index           =   0
         Left            =   -70320
         Picture         =   "frmMain.frx":1DB5
         ScaleHeight     =   480
         ScaleWidth      =   510
         TabIndex        =   23
         Top             =   660
         Width           =   503
      End
      Begin VB.Frame Frame2 
         Caption         =   "Hopfenberg Constants"
         Height          =   2086
         Left            =   -65208
         TabIndex        =   9
         Top             =   360
         Width           =   2097
         Begin VB.OptionButton optHopfenberg 
            Caption         =   "Triangle - (4)"
            Height          =   310
            Index           =   4
            Left            =   183
            TabIndex        =   14
            Tag             =   "4"
            Top             =   1660
            Width           =   1531
         End
         Begin VB.OptionButton optHopfenberg 
            Caption         =   "Half-Sphere - (1.5)"
            Height          =   310
            Index           =   3
            Left            =   183
            TabIndex        =   13
            Tag             =   "1.5"
            Top             =   1303
            Width           =   1890
         End
         Begin VB.OptionButton optHopfenberg 
            Caption         =   "Sphere - (3)"
            Height          =   310
            Index           =   2
            Left            =   183
            TabIndex        =   12
            Tag             =   "3"
            Top             =   946
            Width           =   1531
         End
         Begin VB.OptionButton optHopfenberg 
            Caption         =   "Cylinder - (2)"
            Height          =   310
            Index           =   1
            Left            =   183
            TabIndex        =   11
            Tag             =   "2"
            Top             =   592
            Width           =   1531
         End
         Begin VB.OptionButton optHopfenberg 
            Caption         =   "Slap - (1)"
            Height          =   310
            Index           =   0
            Left            =   183
            TabIndex        =   10
            Tag             =   "1"
            Top             =   237
            Value           =   -1  'True
            Width           =   1531
         End
      End
      Begin VSFlex7LCtl.VSFlexGrid grdInvitro 
         DragIcon        =   "frmMain.frx":21F7
         Height          =   6647
         Left            =   -74878
         TabIndex        =   3
         Top             =   357
         Width           =   9624
         _cx             =   16976
         _cy             =   11725
         _ConvInfo       =   1
         Appearance      =   0
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   -2147483635
         ForeColorSel    =   -2147483634
         BackColorBkg    =   -2147483636
         BackColorAlternate=   13690862
         GridColor       =   -2147483633
         GridColorFixed  =   -2147483632
         TreeColor       =   -2147483632
         FloodColor      =   192
         SheetBorder     =   -2147483642
         FocusRect       =   1
         HighLight       =   1
         AllowSelection  =   -1  'True
         AllowBigSelection=   -1  'True
         AllowUserResizing=   4
         SelectionMode   =   0
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   100
         Cols            =   10
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmMain.frx":3841
         ScrollTrack     =   0   'False
         ScrollBars      =   3
         ScrollTips      =   0   'False
         MergeCells      =   2
         MergeCompare    =   2
         AutoResize      =   -1  'True
         AutoSizeMode    =   0
         AutoSearch      =   0
         AutoSearchDelay =   2
         MultiTotals     =   -1  'True
         SubtotalPosition=   1
         OutlineBar      =   0
         OutlineCol      =   0
         Ellipsis        =   1
         ExplorerBar     =   0
         PicturesOver    =   0   'False
         FillStyle       =   0
         RightToLeft     =   0   'False
         PictureType     =   0
         TabBehavior     =   0
         OwnerDraw       =   0
         Editable        =   2
         ShowComboButton =   -1  'True
         WordWrap        =   0   'False
         TextStyle       =   0
         TextStyleFixed  =   0
         OleDragMode     =   0
         OleDropMode     =   0
         ComboSearch     =   3
         AutoSizeMouse   =   -1  'True
         FrozenRows      =   0
         FrozenCols      =   0
         AllowUserFreezing=   1
         BackColorFrozen =   0
         ForeColorFrozen =   0
         WallPaperAlignment=   9
      End
      Begin VSFlex7LCtl.VSFlexGrid grdInvivo 
         Height          =   6647
         Left            =   -74878
         TabIndex        =   8
         Top             =   357
         Width           =   9503
         _cx             =   16762
         _cy             =   11725
         _ConvInfo       =   1
         Appearance      =   0
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   -2147483635
         ForeColorSel    =   -2147483634
         BackColorBkg    =   -2147483636
         BackColorAlternate=   13690862
         GridColor       =   -2147483633
         GridColorFixed  =   -2147483632
         TreeColor       =   -2147483632
         FloodColor      =   192
         SheetBorder     =   -2147483642
         FocusRect       =   1
         HighLight       =   1
         AllowSelection  =   -1  'True
         AllowBigSelection=   -1  'True
         AllowUserResizing=   3
         SelectionMode   =   0
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   100
         Cols            =   10
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmMain.frx":394E
         ScrollTrack     =   0   'False
         ScrollBars      =   3
         ScrollTips      =   0   'False
         MergeCells      =   2
         MergeCompare    =   2
         AutoResize      =   -1  'True
         AutoSizeMode    =   0
         AutoSearch      =   0
         AutoSearchDelay =   2
         MultiTotals     =   -1  'True
         SubtotalPosition=   1
         OutlineBar      =   0
         OutlineCol      =   0
         Ellipsis        =   1
         ExplorerBar     =   0
         PicturesOver    =   0   'False
         FillStyle       =   0
         RightToLeft     =   0   'False
         PictureType     =   0
         TabBehavior     =   0
         OwnerDraw       =   0
         Editable        =   2
         ShowComboButton =   -1  'True
         WordWrap        =   0   'False
         TextStyle       =   0
         TextStyleFixed  =   0
         OleDragMode     =   0
         OleDropMode     =   0
         ComboSearch     =   3
         AutoSizeMouse   =   -1  'True
         FrozenRows      =   0
         FrozenCols      =   0
         AllowUserFreezing=   1
         BackColorFrozen =   0
         ForeColorFrozen =   0
         WallPaperAlignment=   9
      End
      Begin VSFlex7LCtl.VSFlexGrid grdSortList 
         Height          =   3870
         Left            =   -69720
         TabIndex        =   15
         ToolTipText     =   "Double Click"
         Top             =   420
         Width           =   6000
         _cx             =   10583
         _cy             =   6826
         _ConvInfo       =   1
         Appearance      =   0
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8,25
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   -2147483635
         ForeColorSel    =   -2147483634
         BackColorBkg    =   -2147483636
         BackColorAlternate=   14934997
         GridColor       =   -2147483633
         GridColorFixed  =   -2147483632
         TreeColor       =   -2147483632
         FloodColor      =   192
         SheetBorder     =   -2147483642
         FocusRect       =   4
         HighLight       =   1
         AllowSelection  =   -1  'True
         AllowBigSelection=   -1  'True
         AllowUserResizing=   4
         SelectionMode   =   0
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   85
         Cols            =   5
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmMain.frx":3A5B
         ScrollTrack     =   0   'False
         ScrollBars      =   3
         ScrollTips      =   0   'False
         MergeCells      =   0
         MergeCompare    =   0
         AutoResize      =   -1  'True
         AutoSizeMode    =   0
         AutoSearch      =   0
         AutoSearchDelay =   2
         MultiTotals     =   -1  'True
         SubtotalPosition=   1
         OutlineBar      =   0
         OutlineCol      =   1
         Ellipsis        =   1
         ExplorerBar     =   0
         PicturesOver    =   0   'False
         FillStyle       =   0
         RightToLeft     =   0   'False
         PictureType     =   0
         TabBehavior     =   0
         OwnerDraw       =   0
         Editable        =   0
         ShowComboButton =   0   'False
         WordWrap        =   0   'False
         TextStyle       =   0
         TextStyleFixed  =   0
         OleDragMode     =   0
         OleDropMode     =   0
         ComboSearch     =   0
         AutoSizeMouse   =   -1  'True
         FrozenRows      =   0
         FrozenCols      =   0
         AllowUserFreezing=   0
         BackColorFrozen =   0
         ForeColorFrozen =   0
         WallPaperAlignment=   4
      End
      Begin VSFlex7LCtl.VSFlexGrid grdResultsTable 
         Height          =   2640
         Left            =   -74880
         TabIndex        =   16
         Top             =   4320
         Width           =   10620
         _cx             =   18732
         _cy             =   4657
         _ConvInfo       =   1
         Appearance      =   0
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8,25
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   -2147483635
         ForeColorSel    =   -2147483634
         BackColorBkg    =   -2147483636
         BackColorAlternate=   14934997
         GridColor       =   -2147483633
         GridColorFixed  =   -2147483632
         TreeColor       =   -2147483632
         FloodColor      =   192
         SheetBorder     =   -2147483642
         FocusRect       =   4
         HighLight       =   1
         AllowSelection  =   -1  'True
         AllowBigSelection=   -1  'True
         AllowUserResizing=   4
         SelectionMode   =   0
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   10
         Cols            =   10
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmMain.frx":3B09
         ScrollTrack     =   0   'False
         ScrollBars      =   3
         ScrollTips      =   0   'False
         MergeCells      =   0
         MergeCompare    =   0
         AutoResize      =   -1  'True
         AutoSizeMode    =   0
         AutoSearch      =   0
         AutoSearchDelay =   2
         MultiTotals     =   -1  'True
         SubtotalPosition=   1
         OutlineBar      =   0
         OutlineCol      =   1
         Ellipsis        =   1
         ExplorerBar     =   0
         PicturesOver    =   0   'False
         FillStyle       =   0
         RightToLeft     =   0   'False
         PictureType     =   0
         TabBehavior     =   0
         OwnerDraw       =   0
         Editable        =   0
         ShowComboButton =   0   'False
         WordWrap        =   0   'False
         TextStyle       =   0
         TextStyleFixed  =   0
         OleDragMode     =   0
         OleDropMode     =   0
         ComboSearch     =   0
         AutoSizeMouse   =   -1  'True
         FrozenRows      =   0
         FrozenCols      =   0
         AllowUserFreezing=   0
         BackColorFrozen =   0
         ForeColorFrozen =   0
         WallPaperAlignment=   4
      End
      Begin VSFlex7LCtl.VSFlexGrid grdAplication 
         Height          =   5640
         Left            =   -74880
         TabIndex        =   19
         Top             =   1185
         Width           =   7560
         _cx             =   13335
         _cy             =   9948
         _ConvInfo       =   1
         Appearance      =   0
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8,25
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   -2147483635
         ForeColorSel    =   -2147483634
         BackColorBkg    =   -2147483636
         BackColorAlternate=   14934997
         GridColor       =   -2147483633
         GridColorFixed  =   -2147483632
         TreeColor       =   -2147483632
         FloodColor      =   192
         SheetBorder     =   -2147483642
         FocusRect       =   4
         HighLight       =   1
         AllowSelection  =   -1  'True
         AllowBigSelection=   -1  'True
         AllowUserResizing=   4
         SelectionMode   =   0
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   100
         Cols            =   7
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmMain.frx":3C3D
         ScrollTrack     =   0   'False
         ScrollBars      =   3
         ScrollTips      =   0   'False
         MergeCells      =   0
         MergeCompare    =   0
         AutoResize      =   -1  'True
         AutoSizeMode    =   0
         AutoSearch      =   0
         AutoSearchDelay =   2
         MultiTotals     =   -1  'True
         SubtotalPosition=   1
         OutlineBar      =   0
         OutlineCol      =   1
         Ellipsis        =   1
         ExplorerBar     =   0
         PicturesOver    =   0   'False
         FillStyle       =   0
         RightToLeft     =   0   'False
         PictureType     =   0
         TabBehavior     =   0
         OwnerDraw       =   0
         Editable        =   0
         ShowComboButton =   0   'False
         WordWrap        =   -1  'True
         TextStyle       =   0
         TextStyleFixed  =   0
         OleDragMode     =   0
         OleDropMode     =   0
         ComboSearch     =   0
         AutoSizeMouse   =   -1  'True
         FrozenRows      =   0
         FrozenCols      =   0
         AllowUserFreezing=   0
         BackColorFrozen =   0
         ForeColorFrozen =   0
         WallPaperAlignment=   4
      End
      Begin VSFlex7LCtl.VSFlexGrid grdInvitroInvivo 
         Height          =   3870
         Left            =   -74880
         TabIndex        =   25
         Top             =   420
         Width           =   5115
         _cx             =   9022
         _cy             =   6826
         _ConvInfo       =   1
         Appearance      =   0
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8,25
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   -2147483635
         ForeColorSel    =   -2147483634
         BackColorBkg    =   -2147483636
         BackColorAlternate=   14934997
         GridColor       =   -2147483633
         GridColorFixed  =   -2147483632
         TreeColor       =   -2147483632
         FloodColor      =   192
         SheetBorder     =   -2147483642
         FocusRect       =   4
         HighLight       =   1
         AllowSelection  =   -1  'True
         AllowBigSelection=   -1  'True
         AllowUserResizing=   4
         SelectionMode   =   0
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   100
         Cols            =   15
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmMain.frx":3D77
         ScrollTrack     =   0   'False
         ScrollBars      =   3
         ScrollTips      =   0   'False
         MergeCells      =   0
         MergeCompare    =   0
         AutoResize      =   -1  'True
         AutoSizeMode    =   0
         AutoSearch      =   0
         AutoSearchDelay =   2
         MultiTotals     =   -1  'True
         SubtotalPosition=   1
         OutlineBar      =   0
         OutlineCol      =   1
         Ellipsis        =   1
         ExplorerBar     =   0
         PicturesOver    =   0   'False
         FillStyle       =   0
         RightToLeft     =   0   'False
         PictureType     =   0
         TabBehavior     =   0
         OwnerDraw       =   0
         Editable        =   0
         ShowComboButton =   -1  'True
         WordWrap        =   0   'False
         TextStyle       =   0
         TextStyleFixed  =   0
         OleDragMode     =   0
         OleDropMode     =   0
         ComboSearch     =   3
         AutoSizeMouse   =   -1  'True
         FrozenRows      =   0
         FrozenCols      =   0
         AllowUserFreezing=   0
         BackColorFrozen =   0
         ForeColorFrozen =   0
         WallPaperAlignment=   4
      End
      Begin VSFlex7LCtl.VSFlexGrid grdRoutine 
         Height          =   3855
         Left            =   -66555
         TabIndex        =   29
         ToolTipText     =   "Input data to Invitro (%) for your routines"
         Top             =   2970
         Width           =   3420
         _cx             =   6032
         _cy             =   6800
         _ConvInfo       =   1
         Appearance      =   0
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8,25
            Charset         =   162
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   -2147483635
         ForeColorSel    =   -2147483634
         BackColorBkg    =   -2147483636
         BackColorAlternate=   14934997
         GridColor       =   -2147483633
         GridColorFixed  =   -2147483632
         TreeColor       =   -2147483632
         FloodColor      =   192
         SheetBorder     =   -2147483642
         FocusRect       =   4
         HighLight       =   1
         AllowSelection  =   -1  'True
         AllowBigSelection=   -1  'True
         AllowUserResizing=   4
         SelectionMode   =   0
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   100
         Cols            =   3
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   -1  'True
         FormatString    =   $"frmMain.frx":3FBB
         ScrollTrack     =   0   'False
         ScrollBars      =   3
         ScrollTips      =   0   'False
         MergeCells      =   0
         MergeCompare    =   0
         AutoResize      =   -1  'True
         AutoSizeMode    =   0
         AutoSearch      =   0
         AutoSearchDelay =   2
         MultiTotals     =   -1  'True
         SubtotalPosition=   1
         OutlineBar      =   0
         OutlineCol      =   1
         Ellipsis        =   1
         ExplorerBar     =   0
         PicturesOver    =   0   'False
         FillStyle       =   0
         RightToLeft     =   0   'False
         PictureType     =   0
         TabBehavior     =   0
         OwnerDraw       =   0
         Editable        =   2
         ShowComboButton =   0   'False
         WordWrap        =   -1  'True
         TextStyle       =   0
         TextStyleFixed  =   0
         OleDragMode     =   0
         OleDropMode     =   0
         ComboSearch     =   0
         AutoSizeMouse   =   -1  'True
         FrozenRows      =   0
         FrozenCols      =   0
         AllowUserFreezing=   0
         BackColorFrozen =   0
         ForeColorFrozen =   0
         WallPaperAlignment=   4
      End
      Begin VB.Label Label9 
         Caption         =   "n"
         Height          =   255
         Left            =   -66540
         TabIndex        =   39
         Top             =   2640
         Width           =   1695
      End
      Begin VB.Label Label8 
         Caption         =   "m"
         Height          =   255
         Left            =   -66540
         TabIndex        =   38
         Top             =   2280
         Width           =   1695
      End
      Begin VB.Label Label7 
         Caption         =   "In Vitro Kinetic"
         Height          =   255
         Left            =   -66540
         TabIndex        =   37
         Top             =   1560
         Width           =   1695
      End
      Begin VB.Label Label6 
         Caption         =   "In Vivo Kinetic"
         Height          =   255
         Left            =   -66540
         TabIndex        =   36
         Top             =   1920
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Routine"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   162
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -66540
         TabIndex        =   30
         Top             =   1125
         Width           =   1725
      End
      Begin VB.Label lblApplication 
         Caption         =   "Label1"
         Height          =   315
         Index           =   2
         Left            =   -69735
         TabIndex        =   22
         Top             =   660
         Width           =   6240
      End
      Begin VB.Label lblApplication 
         Alignment       =   1  'Right Justify
         Caption         =   "Label1"
         Height          =   310
         Index           =   1
         Left            =   -74817
         TabIndex        =   21
         Top             =   710
         Width           =   3259
      End
      Begin VB.Label lblApplication 
         Caption         =   "Label1"
         Height          =   310
         Index           =   0
         Left            =   -74817
         TabIndex        =   20
         Top             =   413
         Width           =   5094
      End
      Begin VB.Label Label5 
         Caption         =   "Label5"
         Height          =   667
         Left            =   -73652
         TabIndex        =   7
         Top             =   710
         Width           =   2586
      End
      Begin VB.Label Label4 
         Caption         =   "Label4"
         Height          =   369
         Left            =   -73408
         TabIndex        =   6
         Top             =   829
         Width           =   1730
      End
      Begin VB.Label Label3 
         Caption         =   "Label3"
         Height          =   727
         Left            =   -73530
         TabIndex        =   5
         Top             =   770
         Width           =   1854
      End
      Begin VB.Label Label2 
         Caption         =   "Label2"
         Height          =   428
         Left            =   -73714
         TabIndex        =   4
         Top             =   651
         Width           =   1054
      End
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   2
      Top             =   7650
      Width           =   12240
      _ExtentX        =   21590
      _ExtentY        =   450
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   7
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   2
            Object.Width           =   3175
            MinWidth        =   3175
            Text            =   "In vivo - In vitro Kinetics"
            TextSave        =   "In vivo - In vitro Kinetics"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   5292
            MinWidth        =   5292
            Text            =   "http://pharmacy.ege.edu.tr/mali"
            TextSave        =   "http://pharmacy.ege.edu.tr/mali"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   6
            Alignment       =   2
            TextSave        =   "19.06.2003"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel4 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   5
            Alignment       =   2
            TextSave        =   "16:13"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel5 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   1
            Enabled         =   0   'False
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "CAPS"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel6 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   2
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "NUM"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel7 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   3
            Enabled         =   0   'False
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "INS"
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog dlgCommonDialog 
      Left            =   3120
      Top             =   1200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin ComctlLib.ImageList imlIcons 
      Left            =   1560
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   14
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":53C5
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":5717
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":59A9
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":5CFB
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":604D
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":639F
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":66F1
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":6A43
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":6D95
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":70E7
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":7439
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":778B
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":7ADD
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmMain.frx":7E2F
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFileNew 
         Caption         =   "&New"
         Shortcut        =   ^N
      End
      Begin VB.Menu mnuFileOpen 
         Caption         =   "&Open"
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuFileClose 
         Caption         =   "&Close"
      End
      Begin VB.Menu mnuFileBar1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileSave 
         Caption         =   "&Save"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuFileSaveAs 
         Caption         =   "Save &As..."
      End
      Begin VB.Menu mnuFileSaveAll 
         Caption         =   "Save A&ll"
      End
      Begin VB.Menu mnuFileBar2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileProperties 
         Caption         =   "Propert&ies"
      End
      Begin VB.Menu mnuFileBar3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFilePageSetup 
         Caption         =   "Page Set&up..."
      End
      Begin VB.Menu mnuFilePrintPreview 
         Caption         =   "Print Pre&view"
      End
      Begin VB.Menu mnuFilePrint 
         Caption         =   "&Print..."
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuFileBar4 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileSend 
         Caption         =   "Sen&d..."
      End
      Begin VB.Menu mnuFileBar5 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileMRU 
         Caption         =   ""
         Index           =   0
         Visible         =   0   'False
      End
      Begin VB.Menu mnuFileMRU 
         Caption         =   ""
         Index           =   1
         Visible         =   0   'False
      End
      Begin VB.Menu mnuFileMRU 
         Caption         =   ""
         Index           =   2
         Visible         =   0   'False
      End
      Begin VB.Menu mnuFileMRU 
         Caption         =   ""
         Index           =   3
         Visible         =   0   'False
      End
      Begin VB.Menu mnuFileBar6 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "&Edit"
      Begin VB.Menu mnuEditUndo 
         Caption         =   "&Undo"
         Shortcut        =   ^Z
      End
      Begin VB.Menu mnuEditBar1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEditCut 
         Caption         =   "Cu&t"
         Shortcut        =   ^X
      End
      Begin VB.Menu mnuEditCopy 
         Caption         =   "&Copy"
         Shortcut        =   ^C
      End
      Begin VB.Menu mnuEditPaste 
         Caption         =   "&Paste"
         Shortcut        =   ^V
      End
      Begin VB.Menu mnuEditDel 
         Caption         =   "&Delete"
         Shortcut        =   {DEL}
      End
      Begin VB.Menu mnuEditPasteSpecial 
         Caption         =   "Paste &Special..."
      End
   End
   Begin VB.Menu mnuView 
      Caption         =   "&View"
      Begin VB.Menu mnuViewToolbar 
         Caption         =   "&Toolbar"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuViewStatusBar 
         Caption         =   "Status &Bar"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuViewBar2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuViewRefresh 
         Caption         =   "&Refresh"
      End
      Begin VB.Menu mnuViewOptions 
         Caption         =   "&Options..."
      End
      Begin VB.Menu mnuViewBrowser 
         Caption         =   "&Web Browser"
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu mnuHelpContents 
         Caption         =   "&Contents"
         Shortcut        =   {F1}
      End
      Begin VB.Menu mnuHelpSearch 
         Caption         =   "&Search For Help On..."
         Shortcut        =   ^{F1}
      End
      Begin VB.Menu mnuHelpBar1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuHelpTurkish 
         Caption         =   "Turkce (Turkish)"
      End
      Begin VB.Menu mnuHelpAbout 
         Caption         =   "&About istatistik..."
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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

