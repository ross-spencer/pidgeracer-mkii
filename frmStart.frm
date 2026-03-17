VERSION 5.00
Begin VB.Form frmStart 
   BackColor       =   &H00800000&
   Caption         =   "Welcome to PidgeRacer MKII: Click to Start;"
   ClientHeight    =   3975
   ClientLeft      =   3150
   ClientTop       =   3720
   ClientWidth     =   9045
   Icon            =   "frmStart.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3975
   ScaleWidth      =   9045
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
      BorderStyle     =   0  'None
      FillColor       =   &H00000080&
      ForeColor       =   &H00000080&
      Height          =   2040
      Left            =   165
      Picture         =   "frmStart.frx":030A
      ScaleHeight     =   2040
      ScaleWidth      =   8730
      TabIndex        =   0
      Top             =   1020
      Width           =   8730
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "PidgeRacer  MkII"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   2460
         TabIndex        =   1
         Top             =   615
         Width           =   3990
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "PidgeRacer  MkII"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF8080&
         Height          =   765
         Left            =   2385
         TabIndex        =   2
         Top             =   630
         Width           =   3990
      End
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1905
      Left            =   3090
      Picture         =   "frmStart.frx":4E27
      ScaleHeight     =   1905
      ScaleWidth      =   3630
      TabIndex        =   5
      Top             =   1080
      Visible         =   0   'False
      Width           =   3630
   End
   Begin VB.Label lblSpeak 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0C0C0&
      Height          =   390
      Left            =   60
      TabIndex        =   6
      Top             =   1230
      Visible         =   0   'False
      Width           =   3060
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      Caption         =   "Created by Ross Spencer; aka The Fatboy, email the_fatboy@fatboy.co.uk"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   435
      Left            =   1920
      TabIndex        =   4
      Top             =   3510
      Width           =   5250
   End
   Begin VB.Label Label3 
      BackColor       =   &H00800000&
      Caption         =   "Pigeon Racer MKII: Your Bet; your Future: Think about it:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   180
      TabIndex        =   3
      Top             =   450
      Width           =   5850
   End
End
Attribute VB_Name = "frmStart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
Randomize

End Sub

Private Sub Label1_Click()
'
PigeonRacing_MKI.Show
frmStart.Hide
'
End Sub

Private Sub Label2_Click()
'
PigeonRacing_MKI.Show
frmStart.Hide
'
End Sub

Private Sub Label4_DblClick()
If Picture1.Visible = True Then
Picture1.Visible = False
Picture2.Visible = True
frmStart.BackColor = &H0&
Label4.BackColor = &H0&
Label3.BackColor = &H0&
Label4.ForeColor = &HC0C0C0
Label3.ForeColor = &HC0C0C0
lblSpeak.Visible = True
Else
Picture2.Visible = False
Picture1.Visible = True
frmStart.BackColor = &H800000
Label4.BackColor = &H800000
Label3.BackColor = &H800000
Label4.ForeColor = &HFFFF&
Label3.ForeColor = &HFFFF&
lblSpeak.Visible = False
End If

End Sub

Private Sub Picture1_Click()
'
PigeonRacing_MKI.Show
frmStart.Hide
'
End Sub

Private Sub Picture2_Click()
'
'PigeonRacing_MKI.Show
'frmStart.Hide
'
End Sub

Private Sub Picture2_DblClick()
lblSpeak.Caption = "Mmm yes, bet on Pigeon" & " " & (Int(Rnd * 4) + 1) & ";         Munster, Munster; Yes!"
End Sub
