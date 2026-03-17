VERSION 5.00
Begin VB.Form PigeonRacing_MKI 
   BackColor       =   &H00800000&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pigeon Racing, your bet; your future: Think about it:"
   ClientHeight    =   6765
   ClientLeft      =   2940
   ClientTop       =   2190
   ClientWidth     =   9480
   Icon            =   "Pidgey_Form1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6765
   ScaleWidth      =   9480
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox picBomb 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   3480
      Picture         =   "Pidgey_Form1.frx":030A
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   50
      Top             =   2040
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Timer tmrLoad 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   8910
      Top             =   645
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   630
      Index           =   4
      Left            =   8370
      Picture         =   "Pidgey_Form1.frx":0614
      ScaleHeight     =   600
      ScaleWidth      =   480
      TabIndex        =   48
      Top             =   4905
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   630
      Index           =   3
      Left            =   7665
      Picture         =   "Pidgey_Form1.frx":091E
      ScaleHeight     =   600
      ScaleWidth      =   510
      TabIndex        =   47
      Top             =   4920
      Width           =   540
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   630
      Index           =   2
      Left            =   6945
      Picture         =   "Pidgey_Form1.frx":0C28
      ScaleHeight     =   600
      ScaleWidth      =   510
      TabIndex        =   46
      Top             =   4905
      Width           =   540
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   630
      Index           =   1
      Left            =   6225
      Picture         =   "Pidgey_Form1.frx":0F32
      ScaleHeight     =   600
      ScaleWidth      =   525
      TabIndex        =   45
      Top             =   4905
      Width           =   555
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   630
      Index           =   0
      Left            =   5535
      Picture         =   "Pidgey_Form1.frx":123C
      ScaleHeight     =   600
      ScaleWidth      =   540
      TabIndex        =   44
      Top             =   4920
      Width           =   570
   End
   Begin VB.CommandButton cmdNew 
      Caption         =   "New Pigeon Race...."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   5475
      TabIndex        =   41
      Top             =   5745
      Visible         =   0   'False
      Width           =   3570
   End
   Begin VB.CommandButton cmdCalculate 
      Caption         =   "Calculate your WIn/Loss"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   5505
      TabIndex        =   39
      Top             =   4620
      Visible         =   0   'False
      Width           =   3480
   End
   Begin VB.CommandButton cmdMakebid 
      Caption         =   "Make the bet"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   6690
      TabIndex        =   37
      Top             =   2760
      Width           =   2205
   End
   Begin VB.OptionButton optPidgeon1 
      BackColor       =   &H00800000&
      Caption         =   "Pigeon 5"
      ForeColor       =   &H0000FFFF&
      Height          =   330
      Index           =   4
      Left            =   7785
      TabIndex        =   34
      Top             =   1965
      Width           =   1050
   End
   Begin VB.OptionButton optPidgeon1 
      BackColor       =   &H00800000&
      Caption         =   "Pigeon 4"
      ForeColor       =   &H0000FFFF&
      Height          =   330
      Index           =   3
      Left            =   7785
      TabIndex        =   33
      Top             =   1590
      Width           =   1050
   End
   Begin VB.OptionButton optPidgeon1 
      BackColor       =   &H00800000&
      Caption         =   "Pigeon 3"
      ForeColor       =   &H0000FFFF&
      Height          =   330
      Index           =   2
      Left            =   7785
      TabIndex        =   32
      Top             =   1230
      Width           =   1050
   End
   Begin VB.OptionButton optPidgeon1 
      BackColor       =   &H00800000&
      Caption         =   "Pigeon 2"
      ForeColor       =   &H0000FFFF&
      Height          =   330
      Index           =   1
      Left            =   7770
      TabIndex        =   31
      Top             =   885
      Width           =   1050
   End
   Begin VB.OptionButton optPidgeon1 
      BackColor       =   &H00800000&
      Caption         =   "Pigeon 1"
      ForeColor       =   &H0000FFFF&
      Height          =   330
      Index           =   0
      Left            =   7770
      TabIndex        =   30
      Top             =   525
      Width           =   1050
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   405
      Index           =   3
      Left            =   3900
      Picture         =   "Pidgey_Form1.frx":1546
      ScaleHeight     =   405
      ScaleWidth      =   510
      TabIndex        =   29
      Top             =   6105
      Width           =   510
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   405
      Index           =   2
      Left            =   4110
      Picture         =   "Pidgey_Form1.frx":1850
      ScaleHeight     =   405
      ScaleWidth      =   510
      TabIndex        =   27
      Top             =   1590
      Width           =   510
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   405
      Index           =   1
      Left            =   3690
      Picture         =   "Pidgey_Form1.frx":1B5A
      ScaleHeight     =   405
      ScaleWidth      =   510
      TabIndex        =   26
      Top             =   4455
      Width           =   510
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   405
      Index           =   0
      Left            =   435
      Picture         =   "Pidgey_Form1.frx":1E64
      ScaleHeight     =   405
      ScaleWidth      =   510
      TabIndex        =   25
      Top             =   2145
      Width           =   510
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      FillColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   510
      Index           =   5
      Left            =   3060
      Picture         =   "Pidgey_Form1.frx":216E
      ScaleHeight     =   510
      ScaleWidth      =   540
      TabIndex        =   24
      Top             =   1635
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      FillColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   510
      Index           =   4
      Left            =   1830
      Picture         =   "Pidgey_Form1.frx":2478
      ScaleHeight     =   510
      ScaleWidth      =   540
      TabIndex        =   23
      Top             =   3615
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      FillColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   510
      Index           =   3
      Left            =   4320
      Picture         =   "Pidgey_Form1.frx":2782
      ScaleHeight     =   510
      ScaleWidth      =   540
      TabIndex        =   22
      Top             =   3105
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      FillColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   510
      Index           =   2
      Left            =   525
      Picture         =   "Pidgey_Form1.frx":2A8C
      ScaleHeight     =   510
      ScaleWidth      =   540
      TabIndex        =   21
      Top             =   4845
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      FillColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   510
      Index           =   1
      Left            =   2220
      Picture         =   "Pidgey_Form1.frx":2D96
      ScaleHeight     =   510
      ScaleWidth      =   540
      TabIndex        =   20
      Top             =   2250
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      FillColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   510
      Index           =   0
      Left            =   735
      Picture         =   "Pidgey_Form1.frx":30A0
      ScaleHeight     =   510
      ScaleWidth      =   540
      TabIndex        =   19
      Top             =   870
      Width           =   540
   End
   Begin VB.CommandButton cmdBid 
      Caption         =   "O.K."
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   7080
      TabIndex        =   18
      Top             =   3405
      Width           =   615
   End
   Begin VB.TextBox txtBidding 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      Height          =   240
      Left            =   5955
      TabIndex        =   16
      Text            =   "1000"
      Top             =   3435
      Width           =   900
   End
   Begin VB.CommandButton cmdClear 
      Caption         =   "Clear Vals"
      Height          =   375
      Left            =   2805
      TabIndex        =   15
      Top             =   6855
      Width           =   1935
   End
   Begin VB.CommandButton cmdStop 
      Caption         =   "Stop"
      Height          =   375
      Left            =   255
      TabIndex        =   8
      Top             =   6900
      Width           =   1935
   End
   Begin VB.CommandButton cmdStart 
      Caption         =   "Start Race"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6690
      TabIndex        =   7
      Top             =   3960
      Width           =   2190
   End
   Begin VB.PictureBox Picture10 
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      Height          =   495
      Index           =   4
      Left            =   4440
      Picture         =   "Pidgey_Form1.frx":33AA
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   6
      Top             =   6000
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.PictureBox Picture10 
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      Height          =   495
      Index           =   3
      Left            =   3480
      Picture         =   "Pidgey_Form1.frx":36B4
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   5
      Top             =   6000
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.PictureBox Picture10 
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      Height          =   495
      Index           =   2
      Left            =   2445
      Picture         =   "Pidgey_Form1.frx":39BE
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   4
      Top             =   6015
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.PictureBox Picture10 
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      DrawStyle       =   5  'Transparent
      Height          =   495
      Index           =   1
      Left            =   1320
      Picture         =   "Pidgey_Form1.frx":3CC8
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   3
      Top             =   6000
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Timer tmrPidgeonMove 
      Left            =   8895
      Top             =   105
   End
   Begin VB.PictureBox Picture10 
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      Height          =   495
      Index           =   0
      Left            =   360
      Picture         =   "Pidgey_Form1.frx":3FD2
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   2
      Top             =   6000
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton cmdOdds 
      Caption         =   "Calculate Odds"
      Height          =   255
      Left            =   5550
      TabIndex        =   1
      Top             =   2325
      Width           =   2175
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      FillColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   510
      Index           =   6
      Left            =   2970
      Picture         =   "Pidgey_Form1.frx":42DC
      ScaleHeight     =   510
      ScaleWidth      =   540
      TabIndex        =   28
      Top             =   180
      Width           =   540
   End
   Begin VB.Label Label2 
      BackColor       =   &H00800000&
      Caption         =   "End"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   8865
      TabIndex        =   49
      Top             =   6405
      Width           =   540
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00800000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Height          =   1005
      Left            =   5355
      Top             =   4755
      Width           =   3735
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "PidgeRacer MKII "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Left            =   6210
      TabIndex        =   42
      Top             =   5820
      Width           =   3165
   End
   Begin VB.Label lblWinLose 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      Caption         =   "You have won £1000000 pounds your new balance is £1000000"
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
      Height          =   555
      Left            =   5520
      TabIndex        =   40
      Top             =   5115
      Visible         =   0   'False
      Width           =   3465
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Label4"
      Height          =   285
      Left            =   2265
      TabIndex        =   38
      Top             =   7695
      Width           =   930
   End
   Begin VB.Label Label3 
      BackColor       =   &H00800000&
      Caption         =   "Choose your Pigeon please:"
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
      Height          =   270
      Left            =   5520
      TabIndex        =   36
      Top             =   180
      Width           =   3000
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Label1"
      Height          =   270
      Left            =   1875
      TabIndex        =   35
      Top             =   7290
      Width           =   1185
   End
   Begin VB.Line lneEnd 
      BorderColor     =   &H80000005&
      BorderWidth     =   3
      Visible         =   0   'False
      X1              =   240
      X2              =   5160
      Y1              =   360
      Y2              =   360
   End
   Begin VB.Label lblBid 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00800000&
      Caption         =   "Bid: £"
      Enabled         =   0   'False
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
      Height          =   375
      Left            =   5235
      TabIndex        =   17
      Top             =   3420
      Width           =   690
   End
   Begin VB.Label lblYouhave 
      BackStyle       =   0  'Transparent
      Caption         =   "You Have:"
      Enabled         =   0   'False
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
      Height          =   255
      Left            =   7965
      TabIndex        =   14
      Top             =   3240
      Width           =   1005
   End
   Begin VB.Label lblBreadbin 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label1"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   7860
      TabIndex        =   13
      Top             =   3480
      Width           =   1020
   End
   Begin VB.Label lblOdds1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label1"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   5550
      TabIndex        =   12
      Top             =   1980
      Width           =   2175
   End
   Begin VB.Label lblOdds1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label1"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   5550
      TabIndex        =   11
      Top             =   1620
      Width           =   2175
   End
   Begin VB.Label lblOdds1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label1"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   5550
      TabIndex        =   10
      Top             =   1260
      Width           =   2175
   End
   Begin VB.Label lblOdds1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label1"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   5550
      TabIndex        =   9
      Top             =   900
      Width           =   2175
   End
   Begin VB.Line lneStart 
      BorderColor     =   &H80000009&
      BorderWidth     =   3
      X1              =   240
      X2              =   5160
      Y1              =   5880
      Y2              =   5880
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000002&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Height          =   6495
      Left            =   240
      Top             =   120
      Width           =   4935
   End
   Begin VB.Label lblOdds1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label1"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   5550
      TabIndex        =   0
      Top             =   540
      Width           =   2175
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "PidgeRacer MkII"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   450
      Left            =   6240
      TabIndex        =   43
      Top             =   5805
      Width           =   3135
   End
End
Attribute VB_Name = "PigeonRacing_MKI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim iCount As Integer
Dim iOdds(4) As Integer
Dim iToo(4) As Integer
Dim iChosenodds As Integer
Dim iChosenToo As Integer
Dim iBreadbin As Long
Dim sBid As String
Dim iBid As Currency
Dim iWin As Long
Dim sWinLose As String
Dim iPidgey As Integer
Dim i As Integer
Dim Y As Integer
Dim iTmp1(4) As Integer
Dim itmp2(4) As Integer
Dim iArray(9) As Integer
Dim sTrue As String
Dim sCommentary As String
Dim bBomb As Byte



Private Sub Command1_Click()
'
bBomb = (Rnd * 5)
Label5.Width = Len(bBomb) * 100
Label5.Caption = bBomb

End Sub

Private Sub cmdBid_Click()
'
iBid = Val(txtBidding.Text)
    If iBid <= -1 Then
    MsgBox "Oi twat u can't enter that amount"
    Exit Sub
    End If
If iBid > iBreadbin Then
nul = MsgBox("You do not have that much money", vbOKOnly + vbCritical, "Thought you could outsmart me???")
iBid = 0
txtBidding.Text = 0
Else
Label1.Caption = iBid
cmdMakebid.Enabled = False
cmdStart.Enabled = True
iWin = ((iBid / iChosenToo) * iChosenodds)
Label4.Caption = "£" & iWin
End If

'



End Sub

Private Sub cmdCalculate_Click()
'
lblWinLose.Visible = True
'
If sWinLose = "Loss" Then
iBreadbin = (iBreadbin - iBid)
lblWinLose.Caption = "You have lost" & " " & "£" & iBid & " :Your new balance is" & " " & "£" & iBreadbin
cmdCalculate.Visible = False
Else: iBreadbin = (iBreadbin + iWin)
lblWinLose.Caption = "You have won" & " " & "£" & iWin & " :Your new balance is" & " " & "£" & iBreadbin
cmdCalculate.Visible = False
End If
'
cmdNew.Visible = True
lblBreadbin = "£" & iBreadbin
lblBreadbin.Width = Len("£" & iBreadbin) * 150
'
End Sub

Private Sub cmdClear_Click()
'
For i = 0 To 4
Picture10(i).Top = 6000
Next i
'
lneStart.Visible = True
cmdStart.Enabled = True
'
End Sub

Private Sub cmdMakebid_Click()
'
'
For i = 0 To 4
If optPidgeon1(i).Value = True Then
sTrue = "true"
iPidgey = ((i) + 1)
iChosenodds = iOdds(i)
iChosenToo = iToo(i)
End If
Next i
'
If sTrue = "true" Then
'
'
lblBid.Enabled = True
txtBidding.Enabled = True: cmdBid.Enabled = True
lblYouhave.Enabled = True: lblBreadbin.Enabled = True
'
For i = 0 To 4
optPidgeon1(i).Enabled = False
Next i
'
Else: nul = MsgBox("Choose your pidgeon please", vbOKOnly + vbExclamation, "Choose your Bird!")
Exit Sub
End If

End Sub

Private Sub cmdNew_Click()
'
For i = 0 To 4
optPidgeon1(i).Enabled = True
Next i
'
cmdMakebid.Enabled = True
'
sTrue = ""
'
For i = 0 To 4
Picture10(i).Top = 6000
Picture10(i).Visible = True
Next i
'
lneStart.Visible = True
cmdStart.Enabled = True
'
lblWinLose.Caption = ""
lblWinLose.Visible = False
'
lneEnd.Visible = False
sWinLose = ""
'
For i = 0 To 4
    iOdds(i) = Int(Rnd * 29) + 2
    iToo(i) = Int(Rnd * 5) + 1
    lblOdds1(i) = iOdds(i) & "/" & iToo(i)
Next i
'
ipidey = 0
cmdNew.Visible = False
'
For X = 0 To 4
Picture3(X).Visible = True
Next X
'
picBomb.Visible = False
Shape2.Visible = True
Label7.Visible = True
Label6.Visible = True
'
cmdStart.Enabled = False
'
End Sub

Private Sub cmdOdds_Click()
'
For i = 0 To 4
    iOdds(i) = Int(Rnd * 29) + 2
    iToo(i) = Int(Rnd * 5) + 1
    lblOdds1(i) = iOdds(i) & "/" & iToo(i)
Next i
'
End Sub

Private Sub Timer1_Timer()


End Sub

Private Sub cmdStart_Click()
'
tmrPidgeonMove.Interval = 1
lneStart.Visible = False
'
lblBid.Enabled = False
txtBidding.Enabled = False: cmdBid.Enabled = False
lblYouhave.Enabled = False: lblBreadbin.Enabled = False
'
'tmrPidgeonMove.Interval = 1
'lneStart.Visible = False
'
'Else: nul = MsgBox("Choose your pidgeon please", vbOKOnly + vbExclamation, "Choose your Bird!")
'Exit Sub
'End If
'Next x
'
'
bBomb = (Rnd * 4)
'
'
End Sub

Private Sub cmdStop_Click()
tmrPidgeonMove.Interval = 0
lneEnd.Visible = True

End Sub

Private Sub Form_Load()
Randomize
iBreadbin = 1000
lblBreadbin = "£" & iBreadbin
'
'iArray(0) = 1: iArray(1) = 2: iArray(2) = 3: iArray(3) = 4
'iArray(4) = 5: iArray(5) = 6: iArray(9) = 10
'iArray(6) = 7: iArray(7) = 8: iArray(8) = 9
'
'
For i = 0 To 4
    iOdds(i) = Int(Rnd * 29) + 2
    iToo(i) = Int(Rnd * 5) + 1
    lblOdds1(i) = iOdds(i) & "/" & iToo(i)
Next i
'
cmdOdds.Enabled = False
'
tmrLoad.Enabled = True
'
iCount = 5
'
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Label2.BackColor = &H800000
Label2.ForeColor = &HFFFF&
End Sub

Private Sub Label2_Click()
End
End Sub

Private Sub Label2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Label2.BackColor = &HFFFF&
Label2.ForeColor = &H800000
End Sub

Private Sub tmrLoad_Timer()
'
'Do Until iCount = 0
'
iCount = iCount - 1
'
For i = 0 To 4
If iCount < 0 Then
Exit Sub
Else
If Picture10(i) = Picture10(iCount) Then
Picture10(i).Visible = True
nul = MsgBox("Pigeon" & " " & (iCount + 1) & " " & "ready", vbOKOnly + vbExclamation, "Ready to race:")
If Picture10(i) = Picture10(0) Then
nul = MsgBox("All Pigeons Ready you may now Start: ", vbOKOnly + vbInformation, "Begin the Pigeon Race! ")
tmrLoad.Enabled = False
End If
End If
End If
Next i
'
'Loop
'
End Sub

Private Sub tmrPidgeonMove_Timer()
'
For i = 0 To 4
Picture10(i).Top = (Picture10(i).Top - (100 * Rnd) - iOdds(i) + (iOdds(i) * Rnd) / iToo(i))
If Picture10(i).Top <= 1635 Then
lneEnd.Visible = True
If Picture10(i).Top <= 240 Then
tmrPidgeonMove.Interval = 0
nul = MsgBox("Pigeon" & " " & ((i) + 1) & " " & "wins", vbOKOnly + vbExclamation, "Pidgeon" & " " & ((i) + 1) & " " & "wins")
picBomb.Visible = False
cmdStart.Enabled = False
'
If iPidgey = ((i) + 1) Then
sWinLose = "Win"
Else: sWinLose = "Loss"
End If
'
cmdCalculate.Caption = "Calculate your" & " " & sWinLose
cmdCalculate.Visible = True
'
For X = 0 To 4
Picture3(X).Visible = False
Next X
'
Shape2.Visible = False
Label7.Visible = False
Label6.Visible = False
'
End If
End If
Next i
'........................................................
'
'
If Picture10(bBomb) = Picture10(bBomb) And Picture10(bBomb).Top <= 2160 Then
Picture10(bBomb).Top = Picture10(bBomb).Top + 0
Picture10(bBomb).Left = Picture10(bBomb).Left + 0
picBomb.Top = 2160
picBomb.Left = Picture10(bBomb).Left
picBomb.Visible = True
Picture10(bBomb).Visible = False
Picture10(bBomb).Top = 6000
End If
'

'........................................................
'
For X = 0 To 6
Picture1(X).Top = Picture1(X).Top + 100
If Picture1(X).Top >= 6105 Then
Picture1(X).Top = 330
End If
Next X
'
For X = 0 To 3
Picture2(X).Top = Picture2(X).Top + 100
If Picture2(X).Top >= 6105 Then
Picture2(X).Top = 330
End If
Next X
'
'
End Sub
