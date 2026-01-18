VERSION 5.00
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Begin VB.Form Form1 
   BackColor       =   &H00C0C0FF&
   Caption         =   "RSSI Based Attendance System"
   ClientHeight    =   9030
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   23205
   LinkTopic       =   "Form1"
   ScaleHeight     =   9030
   ScaleWidth      =   23205
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text17 
      Height          =   8175
      Left            =   14880
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   28
      Top             =   720
      Width           =   1455
   End
   Begin VB.TextBox Text16 
      Height          =   8175
      Left            =   16440
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   26
      Top             =   720
      Width           =   6615
   End
   Begin VB.TextBox Text15 
      Height          =   8175
      Left            =   13200
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   24
      Top             =   720
      Width           =   1455
   End
   Begin VB.TextBox Text14 
      Height          =   8175
      Left            =   11520
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   22
      Top             =   720
      Width           =   1455
   End
   Begin VB.TextBox Text3 
      Height          =   8175
      Left            =   9600
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   20
      Top             =   720
      Width           =   1695
   End
   Begin VB.TextBox Text13 
      Height          =   285
      Left            =   5400
      TabIndex        =   19
      Text            =   "Text3"
      Top             =   1440
      Width           =   1575
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   5400
      TabIndex        =   18
      Text            =   "Text3"
      Top             =   960
      Width           =   1575
   End
   Begin VB.TextBox Text12 
      Height          =   375
      Left            =   6480
      TabIndex        =   16
      Text            =   "Text6"
      Top             =   2400
      Width           =   1575
   End
   Begin VB.TextBox Text11 
      Height          =   375
      Left            =   8400
      TabIndex        =   14
      Text            =   "Text11"
      Top             =   2400
      Width           =   375
   End
   Begin VB.TextBox Text7 
      Height          =   375
      Left            =   6720
      TabIndex        =   13
      Text            =   "40"
      Top             =   3000
      Width           =   1095
   End
   Begin VB.TextBox Text10 
      Height          =   375
      Left            =   5520
      TabIndex        =   12
      Text            =   "40"
      Top             =   3000
      Width           =   1095
   End
   Begin VB.CommandButton Command8 
      Caption         =   "Clear"
      Height          =   375
      Left            =   7920
      TabIndex        =   11
      Top             =   360
      Width           =   855
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00000000&
      FillColor       =   &H0000FF00&
      ForeColor       =   &H0000FF00&
      Height          =   5175
      Left            =   240
      ScaleHeight     =   5115
      ScaleWidth      =   9195
      TabIndex        =   10
      Top             =   3720
      Width           =   9255
   End
   Begin VB.TextBox Text6 
      Height          =   375
      Left            =   4080
      TabIndex        =   9
      Text            =   "Text6"
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Timer Timer4 
      Interval        =   100
      Left            =   3120
      Top             =   3000
   End
   Begin VB.CommandButton Command7 
      Caption         =   "START"
      Height          =   375
      Left            =   7200
      TabIndex        =   7
      Top             =   0
      Width           =   1575
   End
   Begin VB.TextBox Text9 
      Height          =   375
      Left            =   5640
      TabIndex        =   6
      Text            =   "2"
      Top             =   0
      Width           =   1575
   End
   Begin VB.TextBox Text8 
      Height          =   855
      Left            =   14520
      TabIndex        =   4
      Text            =   "Text8"
      Top             =   10320
      Width           =   855
   End
   Begin VB.TextBox Text5 
      Height          =   615
      Left            =   14400
      TabIndex        =   3
      Text            =   "Text5"
      Top             =   10080
      Width           =   1575
   End
   Begin VB.TextBox Text4 
      Height          =   615
      Left            =   14640
      TabIndex        =   2
      Text            =   "Text4"
      Top             =   9840
      Width           =   1455
   End
   Begin VB.Timer Timer3 
      Interval        =   1
      Left            =   360
      Top             =   360
   End
   Begin VB.Timer Timer2 
      Interval        =   10000
      Left            =   720
      Top             =   0
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Jog Mode"
      Height          =   735
      Left            =   10800
      TabIndex        =   1
      Top             =   10800
      Width           =   1815
   End
   Begin VB.TextBox Text1 
      Height          =   525
      Left            =   4080
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   1680
      Width           =   4335
   End
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   120
      Top             =   3000
   End
   Begin MSCommLib.MSComm MSComm1 
      Left            =   3360
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   0   'False
      NullDiscard     =   -1  'True
      OutBufferSize   =   1
   End
   Begin VB.Label Label9 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Date"
      Height          =   255
      Left            =   14880
      TabIndex        =   29
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label6 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Log"
      Height          =   255
      Left            =   16440
      TabIndex        =   27
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label5 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Out Time"
      Height          =   255
      Left            =   13200
      TabIndex        =   25
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C0C0FF&
      Caption         =   "In-Time"
      Height          =   255
      Left            =   11520
      TabIndex        =   23
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Name"
      Height          =   255
      Left            =   9600
      TabIndex        =   21
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label8 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Distance"
      Height          =   255
      Left            =   5520
      TabIndex        =   17
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Label Label7 
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   1200
      TabIndex        =   15
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0C0FF&
      Caption         =   "RSSI"
      Height          =   255
      Left            =   3480
      TabIndex        =   8
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Label Label2 
      BackColor       =   &H00C0C0FF&
      Caption         =   "COMM PORT"
      Height          =   375
      Left            =   4200
      TabIndex        =   5
      Top             =   120
      Width           =   1815
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim i, j, flag As Integer
Dim k As Long
Dim B As String
Dim a As String
Dim x, y, x1 As Integer
Dim a1, b1, c1, a2, b2, c2, d1, d2, e1, e2 As Integer
Dim fr As Integer

Private Sub Command1_Click()
MSComm1.Output = "B"
B = "B"
End Sub

Private Sub Command10_Click()
MSComm1.Output = "H"
End Sub

Private Sub Command11_Click()
MSComm1.Output = "I"
End Sub

Private Sub Command2_Click()
MSComm1.Output = "A"
B = "A"
End Sub

Private Sub Command3_Click()
MSComm1.Output = "C"
B = "C"
End Sub

Private Sub Command4_Click()
MSComm1.Output = "D"
B = "D"
End Sub

Private Sub Command5_Click()
MSComm1.Output = "E"
B = "E"
End Sub

Private Sub Command7_Click()
MSComm1.CommPort = Val(Text9)
MSComm1.PortOpen = True


End Sub

Private Sub Command8_Click()
Picture1.Cls
End Sub

Private Sub Command9_Click()
MSComm1.Output = "G"
End Sub

Private Sub Form_Load()
'MSComm1.PortOpen = True
Picture1.Scale (-200, 200)-(200, -200)
End Sub

Private Sub Timer1_Timer()
On Error Resume Next
Text11 = B
a = MSComm1.Input
Text1 = a
For i = 1 To 30


If Mid$(a, i, 1) = "Q" Then
    Text3.Text = "Vibration"
End If
If Mid$(a, i, 1) = "q" Then
    Text3.Text = ""
End If

If Mid$(a, i, 1) = "Z" Then
    Text2.Text = "Detection"
End If
If Mid$(a, i, 1) = "z" Then
    Text2.Text = ""
End If


If Val(Text6.Text) < Val(Text10.Text) Then

If Mid$(a, i, 3) = "ID:" Then
    Text13.Text = Mid$(a, i + 3, 5)
    If Text13.Text = "14532" Then
        If fr = 0 Then
            fr = 1
            Text3.Text = "Ganesh"
            Text14.Text = Str(Time)
            Text17.Text = Str(Date)
        End If
        If fr = 2 Then
            fr = 3
            Text3.Text = "Ganesh"
            Text15.Text = Str(Time)
            Text16 = Text16.Text + "Name:" + Text3 + "_In_time:" + Text14 + "_Out_time:" + Text15 + "_Date:" + Text17 + vbCrLf
        End If
    
    End If
    
End If
End If

If Mid$(a, i, 1) = "-" Then
    Text6.Text = Mid$(a, i + 1, 2)
 End If


Text12 = (Abs(Val(Text6)) - 20) / 1.23


Picture1.Circle (0, 0), Abs(Val(Text6)), vbGreen

Next i

End Sub

Private Sub Timer2_Timer()
On Error Resume Next

If fr = 1 Then
    fr = 2
End If


End Sub

