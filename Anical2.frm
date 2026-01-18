VERSION 5.00
Begin VB.Form scientific 
   AutoRedraw      =   -1  'True
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Calculator"
   ClientHeight    =   4350
   ClientLeft      =   870
   ClientTop       =   1380
   ClientWidth     =   6135
   FontTransparent =   0   'False
   ForeColor       =   &H00000000&
   Icon            =   "Anical2.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4350
   ScaleWidth      =   6135
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00000000&
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   120
      TabIndex        =   59
      Top             =   120
      Visible         =   0   'False
      Width           =   3045
   End
   Begin VB.Frame Frame1 
      Caption         =   "SCIENTIFIC"
      Height          =   3735
      Left            =   90
      TabIndex        =   0
      Top             =   540
      Width           =   4215
      Begin VB.CommandButton Command8 
         Caption         =   "View"
         Height          =   375
         Index           =   1
         Left            =   2460
         TabIndex        =   57
         Top             =   1080
         Width           =   510
      End
      Begin VB.CommandButton Command2 
         Caption         =   "xPOy"
         Height          =   375
         Index           =   8
         Left            =   120
         TabIndex        =   56
         Top             =   2760
         Width           =   510
      End
      Begin VB.CommandButton Command2 
         Caption         =   "npr"
         Height          =   375
         Index           =   7
         Left            =   720
         TabIndex        =   55
         Top             =   2760
         Width           =   510
      End
      Begin VB.CommandButton Command2 
         Caption         =   "ncr"
         Height          =   375
         Index           =   5
         Left            =   1320
         TabIndex        =   54
         Top             =   2760
         Width           =   510
      End
      Begin VB.CommandButton Command14 
         Caption         =   "±"
         Height          =   375
         Left            =   3540
         TabIndex        =   53
         TabStop         =   0   'False
         Top             =   3180
         Width           =   510
      End
      Begin VB.CommandButton Command13 
         Caption         =   "EXIT"
         Height          =   375
         Left            =   3540
         TabIndex        =   52
         Top             =   240
         Width           =   510
      End
      Begin VB.CommandButton Command5 
         Caption         =   "atan"
         Height          =   375
         Index           =   5
         Left            =   1320
         TabIndex        =   51
         Top             =   1500
         Width           =   510
      End
      Begin VB.CommandButton Command11 
         Caption         =   "Back"
         Height          =   375
         Left            =   1920
         TabIndex        =   50
         Top             =   660
         Width           =   510
      End
      Begin VB.CommandButton Command5 
         Caption         =   "acos"
         Height          =   375
         Index           =   4
         Left            =   720
         TabIndex        =   49
         Top             =   1500
         Width           =   510
      End
      Begin VB.CommandButton Command5 
         Caption         =   "asin"
         Height          =   375
         Index           =   3
         Left            =   120
         TabIndex        =   48
         Top             =   1500
         Width           =   510
      End
      Begin VB.CommandButton Command9 
         Caption         =   "e"
         Height          =   375
         Index           =   2
         Left            =   1320
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   3180
         Width           =   510
      End
      Begin VB.CommandButton Command9 
         Caption         =   "pi"
         Height          =   375
         Index           =   1
         Left            =   720
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   3180
         Width           =   510
      End
      Begin VB.CommandButton Command9 
         Caption         =   "Rnd"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   3180
         Width           =   510
      End
      Begin VB.CommandButton Command2 
         Caption         =   "%"
         Height          =   375
         Index           =   6
         Left            =   720
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   660
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "00"
         Height          =   375
         Index           =   11
         Left            =   2460
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   2760
         Width           =   510
      End
      Begin VB.CommandButton Command10 
         Caption         =   "e(x]"
         Height          =   375
         Index           =   2
         Left            =   120
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   1920
         Width           =   510
      End
      Begin VB.CommandButton Command10 
         Caption         =   "log"
         Height          =   375
         Index           =   1
         Left            =   1320
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   1920
         Width           =   510
      End
      Begin VB.CommandButton Command10 
         Caption         =   "ln"
         Height          =   375
         Index           =   0
         Left            =   720
         TabIndex        =   40
         Top             =   1920
         Width           =   510
      End
      Begin VB.CommandButton Command6 
         Caption         =   "X ³"
         Height          =   375
         Index           =   8
         Left            =   720
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   2340
         Width           =   510
      End
      Begin VB.CommandButton Command8 
         Caption         =   "copy"
         Height          =   375
         Index           =   3
         Left            =   1920
         TabIndex        =   38
         Top             =   1080
         Width           =   510
      End
      Begin VB.CommandButton Command8 
         Caption         =   "del"
         Height          =   375
         Index           =   2
         Left            =   3000
         TabIndex        =   37
         Top             =   1080
         Width           =   510
      End
      Begin VB.CommandButton Command8 
         Caption         =   "push"
         Height          =   375
         Index           =   0
         Left            =   3540
         TabIndex        =   36
         Top             =   1080
         Width           =   510
      End
      Begin VB.CommandButton Command7 
         Caption         =   "MC"
         Height          =   375
         Index           =   5
         Left            =   2460
         TabIndex        =   35
         Top             =   240
         Width           =   510
      End
      Begin VB.CommandButton Command7 
         Caption         =   "MR"
         Height          =   375
         Index           =   4
         Left            =   3000
         TabIndex        =   34
         Top             =   240
         Width           =   510
      End
      Begin VB.CommandButton Command7 
         Caption         =   "M /"
         Height          =   375
         Index           =   3
         Left            =   1920
         TabIndex        =   29
         Top             =   240
         Width           =   510
      End
      Begin VB.CommandButton Command7 
         Caption         =   "M *"
         Height          =   375
         Index           =   2
         Left            =   1320
         TabIndex        =   28
         Top             =   240
         Width           =   510
      End
      Begin VB.CommandButton Command7 
         Caption         =   "M -"
         Height          =   375
         Index           =   1
         Left            =   720
         TabIndex        =   27
         Top             =   240
         Width           =   510
      End
      Begin VB.CommandButton Command7 
         Caption         =   "M +"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   510
      End
      Begin VB.CommandButton Command6 
         Caption         =   "n !"
         Height          =   375
         Index           =   4
         Left            =   120
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   660
         Width           =   510
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Sq[x]"
         Height          =   375
         Index           =   2
         Left            =   1320
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   2340
         Width           =   510
      End
      Begin VB.CommandButton Command6 
         Caption         =   "X ²"
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   2340
         Width           =   510
      End
      Begin VB.CommandButton Command6 
         Caption         =   "1/ X"
         Height          =   375
         Index           =   0
         Left            =   1320
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   660
         Width           =   510
      End
      Begin VB.CommandButton Command5 
         Caption         =   "tan"
         Height          =   375
         Index           =   2
         Left            =   1320
         TabIndex        =   21
         Top             =   1080
         Width           =   510
      End
      Begin VB.CommandButton Command5 
         Caption         =   "cos"
         Height          =   375
         Index           =   1
         Left            =   720
         TabIndex        =   20
         Top             =   1080
         Width           =   510
      End
      Begin VB.CommandButton Command5 
         Caption         =   "sin"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   19
         Top             =   1080
         Width           =   510
      End
      Begin VB.CommandButton Command4 
         Caption         =   "AC"
         Height          =   375
         Index           =   0
         Left            =   3000
         TabIndex        =   18
         Top             =   660
         Width           =   510
      End
      Begin VB.CommandButton Command3 
         Caption         =   "C"
         Height          =   375
         Index           =   0
         Left            =   2460
         TabIndex        =   17
         Top             =   660
         Width           =   510
      End
      Begin VB.CommandButton Command2 
         Caption         =   "="
         Default         =   -1  'True
         Height          =   375
         Index           =   4
         Left            =   1920
         TabIndex        =   1
         Top             =   3180
         Width           =   1605
      End
      Begin VB.CommandButton Command2 
         Caption         =   "x"
         Height          =   375
         Index           =   3
         Left            =   3540
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   2340
         Width           =   510
      End
      Begin VB.CommandButton Command2 
         Caption         =   "/"
         Height          =   375
         Index           =   2
         Left            =   3540
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1920
         Width           =   510
      End
      Begin VB.CommandButton Command2 
         Caption         =   "-"
         Height          =   375
         Index           =   1
         Left            =   3540
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   2760
         Width           =   510
      End
      Begin VB.CommandButton Command2 
         Caption         =   "+"
         Height          =   375
         Index           =   0
         Left            =   3540
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1500
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "."
         Height          =   375
         Index           =   10
         Left            =   3000
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   2760
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "9"
         Height          =   375
         Index           =   9
         Left            =   3000
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   2340
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "8"
         Height          =   375
         Index           =   8
         Left            =   2460
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   2340
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "7"
         Height          =   375
         Index           =   7
         Left            =   1920
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   2340
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "6"
         Height          =   375
         Index           =   6
         Left            =   3000
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1920
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "5"
         Height          =   375
         Index           =   5
         Left            =   2460
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1920
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "4"
         Height          =   375
         Index           =   4
         Left            =   1920
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1920
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "3"
         Height          =   375
         Index           =   3
         Left            =   3000
         MaskColor       =   &H00C0E0FF&
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1500
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "2"
         Height          =   375
         Index           =   2
         Left            =   2460
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1500
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "1"
         Height          =   375
         Index           =   1
         Left            =   1920
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1500
         Width           =   510
      End
      Begin VB.CommandButton Command1 
         Caption         =   "0"
         Height          =   375
         Index           =   0
         Left            =   1920
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   2760
         Width           =   510
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "angle"
      Height          =   495
      Left            =   3960
      TabIndex        =   30
      Top             =   0
      Width           =   2055
      Begin VB.OptionButton Option2 
         Caption         =   "deg"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   31
         Top             =   180
         Value           =   -1  'True
         Width           =   615
      End
      Begin VB.OptionButton Option2 
         Caption         =   "grd"
         Height          =   255
         Index           =   2
         Left            =   1320
         TabIndex        =   33
         Top             =   180
         Width           =   645
      End
      Begin VB.OptionButton Option2 
         Caption         =   "rad"
         Height          =   255
         Index           =   1
         Left            =   720
         TabIndex        =   32
         Top             =   180
         Width           =   615
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Kinetics"
      Height          =   3735
      Left            =   4320
      TabIndex        =   61
      Top             =   540
      Width           =   1695
      Begin VB.CheckBox chkReleased 
         Caption         =   "Released"
         Height          =   255
         Left            =   120
         TabIndex        =   72
         Top             =   240
         Width           =   1515
      End
      Begin VB.CheckBox chkReverse 
         Caption         =   "Reverse"
         Height          =   255
         Left            =   120
         TabIndex        =   71
         Top             =   540
         Width           =   1515
      End
      Begin VB.CommandButton cmdKinetik 
         Caption         =   "BTa"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   70
         Tag             =   "BTa"
         Top             =   3240
         Width           =   1440
      End
      Begin VB.CommandButton cmdKinetik 
         Caption         =   "Hopfenberg"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   69
         Tag             =   "Hopfenberg"
         Top             =   2940
         Width           =   1440
      End
      Begin VB.CommandButton cmdKinetik 
         BackColor       =   &H00FFC0C0&
         Caption         =   "M. Langenbucher"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   68
         Tag             =   "M. Langenbucher"
         Top             =   2640
         Width           =   1440
      End
      Begin VB.CommandButton cmdKinetik 
         Caption         =   "Langenbucher"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   67
         Tag             =   "Langenbucher"
         Top             =   2340
         Width           =   1440
      End
      Begin VB.CommandButton cmdKinetik 
         Caption         =   "RRSWB"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   66
         Tag             =   "RRSWB"
         Top             =   2040
         Width           =   1440
      End
      Begin VB.CommandButton cmdKinetik 
         Caption         =   "Hixon-Crowel"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   65
         Tag             =   "Hixon Crowel"
         Top             =   1740
         Width           =   1440
      End
      Begin VB.CommandButton cmdKinetik 
         Caption         =   "Higuchi"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   64
         Tag             =   "Higuchi"
         Top             =   1440
         Width           =   1440
      End
      Begin VB.CommandButton cmdKinetik 
         Caption         =   "First Order"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   63
         Tag             =   "First Order"
         Top             =   1140
         Width           =   1440
      End
      Begin VB.CommandButton cmdKinetik 
         Caption         =   "Zero Order"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   62
         Tag             =   "Zero Order"
         Top             =   840
         Width           =   1440
      End
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   162
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   405
      Left            =   120
      TabIndex        =   60
      Top             =   120
      Width           =   3795
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      ForeColor       =   &H0000FF00&
      Height          =   195
      Left            =   4350
      TabIndex        =   58
      Top             =   150
      Width           =   165
   End
   Begin VB.Menu edit 
      Caption         =   "&Edit"
      Begin VB.Menu ecut 
         Caption         =   "&Cut"
         Shortcut        =   ^X
      End
      Begin VB.Menu ecopy 
         Caption         =   "C&opy"
         Shortcut        =   ^C
      End
      Begin VB.Menu epaste 
         Caption         =   "&Paste"
         Shortcut        =   ^V
      End
      Begin VB.Menu sep2 
         Caption         =   "-"
      End
      Begin VB.Menu eselectall 
         Caption         =   "Select &All"
         Shortcut        =   ^A
      End
      Begin VB.Menu sep3 
         Caption         =   "-"
      End
      Begin VB.Menu eexit 
         Caption         =   "&Exit"
      End
   End
End
Attribute VB_Name = "scientific"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim que(25) As Double
Public qt As Integer
Public qh As Integer
Public qv As Integer
Public ang As Double

Public memo As Double
Dim dflag As Integer
Dim i As Integer
Dim opnre As Integer
Dim prev As Double
Dim oflag As Integer
Dim ind As Integer

Private Sub cmdKinetik_Click(Index As Integer)
Dim deger As Double
Dim KineticName As String
Dim tip As Integer
On Error GoTo hata1:
    deger = SayiYap(Text1.Text)
    
    
    KineticName = cmdKinetik(Index).Tag
    
    If chkReverse Then
        deger = KCalculation(deger, KineticName, 3)
        If Not (chkReleased) Then deger = 100 - deger
    Else
        If chkReleased Then deger = 100 - deger
        deger = KCalculation(deger, KineticName, 1)
    End If
    
    deger = KCalculation(deger, KineticName, tip)
    Text1.Text = deger

hata1:
Exit Sub
    
End Sub

Private Sub Command1_Click(Index As Integer)
    If ind = 4 Then
        prev = 0
        Text1.Text = " "
        ind = 0
    End If
    opnre = 0  ' conform operand
    If oflag = 0 Then   ' if previous operator clear text
        Text1.Text = " "
    End If
    oflag = 1
    If Command1(Index).Caption <> "." Then
           If Text1.Text <> " 0" Then
                Text1.Text = Text1.Text & Command1(Index).Caption
            Else
                Text1.Text = " " & Command1(Index).Caption
            End If
    Else
            If dflag = 0 Then
                Text1.Text = Text1.Text & "."
                dflag = 1
            Else
                MsgBox ("ILLEGAL SAIRAM")
            End If
     End If
     Command2(4).SetFocus

End Sub

Private Sub Command10_Click(Index As Integer)
    If Index = 2 Then
        If Val(Text1.Text) < 700 Then
            Text1.Text = str(Exp(Val(Text1.Text)))
        Else
            MsgBox (" OVERFLOW. VALUE TOO BIG ")
        End If
    ElseIf Index = 0 Then
        If Val(Text1.Text) > 0 Then
            Text1.Text = str(Log(Val(Text1.Text)))
        Else
            MsgBox (" ILLEGAL.  LOG  NON  POSITIVE ")
        End If
    ElseIf Index = 1 Then
         If Val(Text1.Text) > 0 Then
            Text1.Text = str((Log(Val(Text1.Text)) / Log(10)))
         Else
            MsgBox (" ILLEGAL. LOG  NON  POSITIVE ")
         End If
    
    End If
    Command2(4).SetFocus
End Sub

Private Sub Command11_Click()
    If (Text1.Text <> "") Then
        Text1.Text = Mid(Text1.Text, 1, Len(Text1.Text) - 1)
    End If
End Sub

Private Sub Command13_Click()
        Unload Me
End Sub

Private Sub Command14_Click()
            Text1.Text = str(Val(Text1.Text) * -1)
End Sub
Function qnext(p As Integer) As Integer
       On Error Resume Next
       qnext = (p + 1) Mod qt
End Function

Function power(x As Double, y As Long) As Double
        Dim i As Double
        i = 1
        If (y > 0) Then
            While y > 0
                y = y - 1
                i = i * x
            Wend
            power = i
        ElseIf (y = 0) Then
            power = 1
        Else
            MsgBox ("ILLEGAL. POWER LESTHAN 0.")
        End If
End Function
Function fact(num As Long) As Long
    If (num < 0 Or num = 0) Then
        MsgBox ("ILLEGAL  NEAGETIVE  FACTORIAL")
        fact = num
    Else
        If (num > 12) Then
            MsgBox ("VALUE TOO LARGE")
            fact = num
        Else
            re = 1
            While (num > 0)
                re = re * num
                num = num - 1
            Wend
            fact = re
        End If
    End If
        
End Function
Private Sub Command2_Click(Index As Integer)
        Dim n As Long
        Dim r As Long
        If opnre = 0 Or Index = 4 Then
            If ind = 0 Then
                 prev = prev + Val(Text1.Text)
            ElseIf ind = 1 Then
                 prev = prev - Val(Text1.Text)
            ElseIf ind = 6 Then
                prev = prev Mod Val(Text1.Text)
            ElseIf ind = 7 Then
                r = Fix(Val(Text1.Text))
                n = Fix(Val(prev))
                If ((n > r Or n = r) And n > 0 And (r > 0 Or r = 0)) Then
                    prev = fact(n) / (fact(n - r))
                Else
                    MsgBox ("ILLEGAL  ENTRIES  of  N ,R ")
                End If

            ElseIf ind = 5 Then
                r = Fix(Val(Text1.Text))
                n = Fix(Val(prev))
                If ((n > r Or n = r) And n > 0 And (r > 0 Or r = 0)) Then
                    prev = fact(n) / (fact(n - r) * fact(r))
                Else
                    MsgBox ("ILLEGAL  ENTRIES  of  N ,R ")
                End If
            ElseIf ind = 8 Then
                If (Text1.Text = "" Or prev = 0) Then
                    MsgBox ("ILLEGAL.  INVALIED ENTRIES")
                Else
                        prev = (power(prev, Fix(Val(Text1.Text))))
                         
                End If
           
            ElseIf ind = 2 Then
                 If Val(Text1.Text) <> 0 Then
                     prev = prev / Val(Text1.Text)
                  Else
                      MsgBox (" ILLEGAL  DIVIDE  0 ")
                  End If
            ElseIf ind = 3 Then
                 prev = prev * Val(Text1.Text)
            End If
            Text1.Text = str(prev)
            oflag = 0   ' operator or operand
        End If
        opnre = 1  ' multiple operators flag
        ind = Index
        dflag = 0
End Sub

Private Sub Command3_Click(Index As Integer)
        Text1.Text = " 0"
End Sub

Private Sub Command4_Click(Index As Integer)
    memo = 0
    dflag = 0
    prev = 0
    oflag = 0
    ind = 0
    opnre = 0
    qh = 0
    qt = 0
    Clipboard.Clear
    Text1.Text = " 0"
End Sub

Private Sub Command5_Click(Index As Integer)
        Select Case Index
            Case 0
                Text1.Text = str(Sin(ang * Val(Text1.Text)))
            Case 1
                Text1.Text = str(Cos(ang * Val(Text1.Text)))
            Case 2
                If (Cos(Val(Text1.Text))) <> 0 Then
                    Text1.Text = str(Sin(ang * Val(Text1.Text)) / Cos(ang * Val(Text1.Text)))
                Else
                    MsgBox ("ILLEGAL.  DIVIDE  BY  ZERO ")
                End If
            Case 5
                Text1.Text = str((Atn(Val(Text1.Text))) / ang)
            End Select
End Sub

Private Sub Command6_Click(Index As Integer)
    Dim re As Long
    Dim temp As Long
    
    temp = Val(scientific.Text1.Text)
    Select Case Index
    Case 2
    '   temp = Val(Text1.Text)
        If temp > 0 Or temp = 0 Then
            scientific.Text1.Text = str(Sqr(Val(Text1.Text)))
        Else
            MsgBox (" ILLEGAL  ATTEMPTING  NEGETIVE  ROOT")
        End If
    
    Case 0
        temp = Val(Text1.Text)
        If temp <> 0 Then
            scientific.Text1.Text = str(1 / temp)
        Else
             MsgBox (" ILLEGAL  DIVIDE  0 ")
        End If
    Case 1
        If Abs(Val(Text1.Text)) < 46300 Then
            scientific.Text1.Text = str((temp * temp))
        Else
            MsgBox (" ILLEGAL  DIVIDE  0 ")
        End If
    Case 8
        If Abs(Val(Text1.Text)) < 1290 Then
            scientific.Text1.Text = str(temp * temp * temp)
        Else
            MsgBox ("OVERFLOW. VALUE TOO LARGE ")
        End If
    Case 4
            Text1.Text = str(fact(Val(Text1.Text)))
    End Select
            
                
                    
End Sub

Private Sub Command7_Click(Index As Integer)
      Select Case Index
            Case 0
                 memo = memo + Val(Text1.Text)
            Case 1
                 memo = memo - Val(Text1.Text)
            Case 2
                 memo = memo * Val(Text1.Text)
            Case 3
                If Val(Text1.Text) <> 0 Then
                     memo = memo / Val(Text1.Text)
                Else
                    MsgBox ("ILLEGAL. DIVIDE 0 ERROR ")
                End If
            Case 4
                Text1.Text = str(memo)
                prev = Val(Text1.Text)
            Case 5
                memo = 0
        End Select
End Sub

Private Sub Command8_Click(Index As Integer)
        Select Case Index
            Case 0
                que(qt) = Val(Text1.Text)
                qt = qt + 1
            Case 1
                qv = qnext(qv)
                Label1.Caption = str(que(qv))
'                qv = qnext(qv)
            Case 2
                On Error GoTo anil
                que(qv) = que(qt - 1)
                Label1.Caption = str(que(qv))
                qt = qt - 1
                
            Case 3
                Text1.Text = Label1.Caption
        End Select
anil:
     
End Sub

Private Sub Command9_Click(Index As Integer)
    Select Case Index
        Case 0
            Text1.Text = str(Rnd)
        Case 1
            Text1.Text = 3.141592654
        Case 2
            Text1.Text = 2.718281828
        Case 3
            Text1.Text = 9.86
        Case 4
            Text1.Text = 6.625
    End Select
        opnre = 0
'        If oflag = 0 Then
'             Text1.Text = " "
'        End If
        oflag = 1
End Sub


'Private Sub Command4_Click()
'    dflag = 0
'    prev = 0
'    oflag = 0
'    ind = 0
'    opnre = 0
'    Text1.Text = " 0"

'End Sub

'Private Sub Command5_Click()
'    Unload Me
'    End
'End Sub

Private Sub ecopy_Click()
        Clipboard.Clear
        Clipboard.SetText Text1.SelText
    
End Sub

Private Sub ecut_Click()
        Clipboard.Clear
        Clipboard.SetText Text1.SelText
        Text1.SelText = ""
       
End Sub

Private Sub eexit_Click()
        Unload Me
       
End Sub

Private Sub epaste_Click()
               Text1.Text = ""
               Text1.SelText = Clipboard.GetText()
End Sub

Private Sub eselectall_Click()
        Clipboard.Clear
        Clipboard.SetText Text1.Text
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
      
   If KeyAscii = Asc(".") Then
        i = 10
         Command1_Click (i)
         'Beep
   ElseIf KeyAscii = Asc("0") Then
        i = 0
         Command1_Click (i)
         'Beep
   ElseIf KeyAscii = Asc("1") Then
        i = 1
          Command1_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("2") Then
        i = 2
          Command1_Click (i)
        'Beep
   ElseIf KeyAscii = Asc("3") Then
        i = 3
          Command1_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("4") Then
        i = 4
          Command1_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("5") Then
        i = 5
          Command1_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("6") Then
        i = 6
          Command1_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("7") Then
        i = 7
          Command1_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("8") Then
        i = 8
          Command1_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("9") Then
        i = 9
          Command1_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("0") Then
        i = 0
          Command1_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("+") Then
        i = 0
          Command2_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("+") Then
        i = 0
          Command2_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("-") Then
        i = 1
          Command2_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("/") Then
        i = 2
          Command2_Click (i)
          'Beep
 
   ElseIf KeyAscii = Asc("*") Then
        i = 3
          Command2_Click (i)
          'Beep
   ElseIf KeyAscii = Asc("=") Or KeyAscii = 13 Then
        i = 4
          Command2_Click (i)
          Beep
   ElseIf KeyAscii = Asc("c") Or KeyAscii = Asc("C") Then
        dflag = 0
        prev = 0
        oflag = 0
        ind = 0
        opnre = 0
        Text1.Text = " 0"
        'Beep
        'Beep
   ElseIf KeyAscii = Asc("d") Or KeyAscii = Asc("D") Then
        Text1.Text = " 0"
        'Beep
   End If
End Sub

Private Sub Form_Load()
    'scientific.Width = 6540
    'scientific.Height = 4735
    memo = 0
    dflag = 0
    prev = 0
    oflag = 0
    ind = 0
    opnre = 0
    qh = 0
    qt = 0
    Clipboard.Clear
    Option2(0).Value = True
    ang = 3.14 / 180
End Sub

Private Sub Option2_Click(Index As Integer)
        Select Case Index
            Case 0
                ang = 3.141592654 / 180
            Case 1
                ang = 1
            Case 2
                ang = 3.141592654 / 200
            End Select
End Sub

Private Sub Text1_Change()
Label2.Caption = Text1.Text

End Sub



             
