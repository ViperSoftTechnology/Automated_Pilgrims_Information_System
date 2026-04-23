VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "Mscomctl.ocx"
Begin VB.MDIForm MDIFrmAccount 
   BackColor       =   &H00FF8080&
   Caption         =   "AUTOMATED PILGRIMS INFORMATION SYSTEM (APIS)"
   ClientHeight    =   5145
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   12075
   Icon            =   "MDIFrmAccount.frx":0000
   LinkTopic       =   "MDIForm1"
   WindowState     =   2  'Maximized
   Begin VB.Timer Timer3 
      Interval        =   200
      Left            =   14760
      Top             =   1080
   End
   Begin VB.Timer Timer1 
      Interval        =   1500
      Left            =   11040
      Top             =   1200
   End
   Begin VB.PictureBox picSideBar 
      Align           =   3  'Align Left
      BackColor       =   &H0000C000&
      Height          =   3930
      Left            =   0
      ScaleHeight     =   3870
      ScaleWidth      =   4365
      TabIndex        =   1
      Top             =   840
      Width           =   4425
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   495
         Index           =   1
         Left            =   120
         Picture         =   "MDIFrmAccount.frx":0442
         Stretch         =   -1  'True
         Top             =   2280
         Width           =   735
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   3
         X1              =   0
         X2              =   4440
         Y1              =   4200
         Y2              =   4200
      End
      Begin VB.Line Line11 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   3
         X1              =   0
         X2              =   4440
         Y1              =   960
         Y2              =   960
      End
      Begin VB.Shape Shape2 
         BorderColor     =   &H000080FF&
         BorderWidth     =   2
         Height          =   3375
         Left            =   0
         Shape           =   4  'Rounded Rectangle
         Top             =   4320
         Width           =   4335
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   480
         Index           =   3
         Left            =   120
         Picture         =   "MDIFrmAccount.frx":1E6A
         Stretch         =   -1  'True
         Top             =   1440
         Width           =   765
      End
      Begin VB.Label lblStatus 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1440
         TabIndex        =   8
         Top             =   600
         Width           =   2895
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Status :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   360
         TabIndex        =   7
         Top             =   600
         Width           =   975
      End
      Begin VB.Label lblUser 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1440
         TabIndex        =   6
         Top             =   120
         Width           =   2895
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Welcome :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   120
         Width           =   1215
      End
      Begin VB.Label lblDeposit 
         BackStyle       =   0  'Transparent
         Caption         =   "PAYMENT DETAILS"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   960
         MouseIcon       =   "MDIFrmAccount.frx":3988
         MousePointer    =   99  'Custom
         TabIndex        =   4
         ToolTipText     =   "Make All Deposits/Payments Right Here!!"
         Top             =   2400
         Width           =   3255
      End
      Begin VB.Label lblAccount 
         BackStyle       =   0  'Transparent
         Caption         =   "PILGRIMS INFORMATION"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   960
         MouseIcon       =   "MDIFrmAccount.frx":3C92
         MousePointer    =   99  'Custom
         TabIndex        =   3
         ToolTipText     =   "Enter All Pilgrims Information Right Here!!"
         Top             =   1560
         Width           =   3255
      End
      Begin VB.Image imgCards 
         Height          =   3135
         Left            =   240
         Stretch         =   -1  'True
         Top             =   4440
         Width           =   3855
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   3
         X1              =   0
         X2              =   4560
         Y1              =   7800
         Y2              =   7800
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   3
         X1              =   0
         X2              =   4440
         Y1              =   3240
         Y2              =   3240
      End
      Begin VB.Label Label2 
         BackColor       =   &H00400000&
         Height          =   855
         Left            =   0
         TabIndex        =   2
         Top             =   0
         Width           =   4455
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12075
      _ExtentX        =   21299
      _ExtentY        =   1482
      ButtonWidth     =   2196
      ButtonHeight    =   1429
      Style           =   1
      ImageList       =   "i32x32"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   15
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Exit"
            Object.ToolTipText     =   "Exit Appplication"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Switch Users"
            Object.ToolTipText     =   "Switch To Different User"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Edit"
            Object.ToolTipText     =   "Edit Entries"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Reports"
            Object.ToolTipText     =   "Create Individual Reports"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Tools"
            Object.ToolTipText     =   "Tools"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Help"
            Object.ToolTipText     =   "Help Centre"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
      EndProperty
      BorderStyle     =   1
      MousePointer    =   99
      MouseIcon       =   "MDIFrmAccount.frx":3F9C
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   9480
      Top             =   1200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList i32x32 
      Left            =   7800
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   32
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":42B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":4F90
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":552A
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":5AC4
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":605E
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":65F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":6B92
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":6BF0
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":718A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":7724
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":7CBE
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":7D1C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":7D7A
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":7DD8
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":7E36
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":83D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":90AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":9D84
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":AA5E
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":B738
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":C412
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":D0EC
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":DDC6
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":EAA0
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":F77A
            Key             =   ""
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":10454
            Key             =   ""
         EndProperty
         BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":1112E
            Key             =   ""
         EndProperty
         BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":11E08
            Key             =   ""
         EndProperty
         BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":12AE2
            Key             =   ""
         EndProperty
         BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":137BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":14496
            Key             =   ""
         EndProperty
         BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":15170
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   4770
      Width           =   12075
      _ExtentX        =   21299
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   7
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   1
            Alignment       =   1
            Enabled         =   0   'False
            TextSave        =   "CAPS"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   2
            Alignment       =   1
            Enabled         =   0   'False
            TextSave        =   "NUM"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   2
            Object.Width           =   13229
            MinWidth        =   13229
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            TextSave        =   "3:04 PM"
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            TextSave        =   "5/17/2014"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox Picture1 
      Align           =   4  'Align Right
      BackColor       =   &H000080FF&
      Height          =   3930
      Left            =   -2730
      ScaleHeight     =   3870
      ScaleMode       =   0  'User
      ScaleWidth      =   3405.393
      TabIndex        =   10
      Top             =   840
      Width           =   14805
      Begin VB.Timer Timer5 
         Interval        =   100
         Left            =   1440
         Top             =   360
      End
      Begin VB.Label lblTitle 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "HABIB ENTERPRISE LTD. AGENCY FOR HAJJ AND UMRA AFILIATED TO AL-BALAD"
         BeginProperty Font 
            Name            =   "Century"
            Size            =   39.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   3015
         Left            =   480
         TabIndex        =   11
         Top             =   3000
         Width           =   13935
      End
   End
   Begin VB.Menu MnuFile 
      Caption         =   "&File"
      Begin VB.Menu MnuExit 
         Caption         =   "Exit"
         Shortcut        =   ^X
      End
   End
   Begin VB.Menu MnuSwitch 
      Caption         =   "&Log Off"
   End
   Begin VB.Menu MnuEdit 
      Caption         =   "&Edit"
      Begin VB.Menu MnuAccDatabase 
         Caption         =   "Delete All Pilgrims Information"
      End
      Begin VB.Menu MnuDeptDatabase 
         Caption         =   "Delete All Deposits/Payments Records"
      End
      Begin VB.Menu MnuEditApp 
         Caption         =   "EDIT TOTAL AMOUNT PAYABLE"
      End
   End
   Begin VB.Menu MnuReports 
      Caption         =   "Reports"
      Begin VB.Menu MnuCusAcc 
         Caption         =   "Full Payment (Pilgrims For The Year)"
      End
      Begin VB.Menu MnuCusAccGenRpt 
         Caption         =   "Part Payment"
      End
      Begin VB.Menu MnuCusDep 
         Caption         =   "Pilgrims Deposits"
         Begin VB.Menu MnuDepIndCustRpt 
            Caption         =   "Individual Pilgrims' Deposits"
         End
         Begin VB.Menu mnuCusDepGenRpt 
            Caption         =   "General Deposits"
         End
      End
   End
   Begin VB.Menu MnuTools 
      Caption         =   "&Tools"
      Begin VB.Menu MnuBackup 
         Caption         =   "Backup Database"
      End
      Begin VB.Menu MnuRestore 
         Caption         =   "Restore Database"
      End
      Begin VB.Menu MnuChange 
         Caption         =   "Change User Name And  Password"
      End
      Begin VB.Menu MnuCreate 
         Caption         =   "Create User"
      End
      Begin VB.Menu MnuDelete 
         Caption         =   "Delete User"
      End
   End
   Begin VB.Menu MnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu MnuAboutProgrammer 
         Caption         =   "About The Programmer"
      End
   End
End
Attribute VB_Name = "MDIFrmAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Countertitle As Integer
Dim Title As String
Dim titledance As String
Dim Counter2 As Integer
Dim Num As Integer
Private Declare Function PlaySound Lib "winmm.dll" Alias "PlaySoundA" (ByVal lpszName As String, ByVal hModule As Long, ByVal dwFlags As Long) As Long

Private Sub lblAccount_Click()
    On Error Resume Next
    Dim Sound As Long
    Sound = PlaySound(App.Path & "\click.wav", 0, 0)
    
    Load FrmAccount
    FrmAccount.Show 1
    
End Sub

Private Sub lblAccount_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    lblAccount.ForeColor = vbWhite
    lblAccount.FontUnderline = True
End Sub

Private Sub lblDeposit_Click()
    On Error Resume Next
    Dim Sound As Long
    Sound = PlaySound(App.Path & "\click.wav", 0, 0)
    
    Load FrmDeposit
    FrmDeposit.Show 1
    
End Sub

Private Sub lblDeposit_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    lblDeposit.ForeColor = vbWhite
    lblDeposit.FontUnderline = True
End Sub

Private Sub MDIForm_Load()
    On Error Resume Next
    Counter1 = 0
    Counter2 = 0
    
    DataEnvironment1.Connection1.Open "PROVIDER = Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\KIM.mdb;Jet OLEDB:Database Password=shadowwalker4316"
    
    StatusBar1.Panels(5).Text = "HABIB ENTERPRISE LTD. AGENCY FOR HAJJ AND UMRA, AFILIATED TO AL-BALAD, Simply The Best!!!.           Travel With Us!                                                  "
    Title = "HABIB ENTERPRISE LTD. AGENCY FOR HAJJ AND UMRA AFILIATED TO AL-BALAD"
End Sub

Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    On Error Resume Next
    Dim query As String
    query = "ARE YOU SURE YOU WANT TO END THIS APPLICATION ?"
    If MsgBox(query, vbQuestion + vbYesNoCancel + vbDefaultButton2, "QUERY") = vbYes Then
    End
    Else: Cancel = True
    End If
End Sub

Private Sub MnuAboutProgrammer_Click()
    On Error Resume Next
    frmAboutProgrammer.Show 1
End Sub

Private Sub MnuAccDatabase_Click()
    On Error Resume Next
    Dim fso As New FileSystemObject
    Dim Pic As String
    Dim ant As String
    
    ant = "You Are About To Delete All Pilgrims Information Entered So Far. Do You Wish To Continue ?"
        If MsgBox(ant, vbInformation + vbYesNoCancel + vbDefaultButton2, "INFORMATION") = vbYes Then
            
            With AccRec
            .MoveFirst
                Do
                    Pic = App.Path & "\Pictures\" & !Picture
                    fso.DeleteFile Pic, True
                    .Delete
                    .MoveNext
                Loop Until (.EOF = True)
            End With
            
            Set fso = Nothing
            MsgBox "All Records Deleted Successfully.Click On The ADD NEW Button In Order To Add New Records !!!", vbInformation, "All Records Deleted"
                
        End If
End Sub

Private Sub MnuBackup_Click()
    On Error Resume Next
    Dim fso As New FileSystemObject
    Dim a, b As String
    With CommonDialog1
        .DialogTitle = "BACKUP"
        .Filter = "Microsoft Database Files |*.mdb"
        .Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
        .CancelError = True
        .ShowSave
        If Err Then
        Exit Sub
        Else
        b = .FileName
        a = App.Path & "\KIM.mdb"
        fso.CopyFile a, b, True
        Set fso = Nothing
        
        MsgBox "YOUR DATABASE HAS BEEN SUCCESSFULLY BACKED-UP", vbInformation + vbOKOnly, "BACKUP SUCCESSFUL"
        End If
    End With
End Sub

Private Sub MnuChange_Click()
    On Error Resume Next
    FrmChange.Show vbModal
End Sub

Private Sub MnuCreate_Click()
    On Error Resume Next
    FrmCreate.Show vbModal
End Sub

Private Sub MnuCusAcc_Click()
    On Error Resume Next
    frmPilgrimsReport.Show 1
End Sub

Private Sub MnuCusAccGenRpt_Click()
    On Error Resume Next
    AccRec.Filter = ""
    AccRec.Filter = "Payment_Status = 'PART PAYMENT'"
    DataEnvironment1.rsCmdPartPayment.Filter = "Payment_Status = 'PART PAYMENT'"
    
    RptPartPayment.Refresh
    RptPartPayment.Show 1
    
    MDIFrmAccount.StatusBar1.Panels(4).Text = "PART PAYMENT"
End Sub

Private Sub mnuCusDepGenRpt_Click()
    On Error Resume Next
    frmDepGenReport.Show 1
End Sub

Private Sub MnuDelete_Click()
    On Error Resume Next
    FrmDelete.Show vbModal
End Sub

Private Sub MnuDepIndCustRpt_Click()
    On Error Resume Next
    frmIndDeptReport.Show 1
End Sub

Private Sub MnuDeptDatabase_Click()
    On Error Resume Next
    Dim ant As String
    ant = "You Are About To Delete All Deposits/Payments Entered So Far. Do You Wish To Continue ?"
    If MsgBox(ant, vbInformation + vbYesNoCancel + vbDefaultButton2, "INFORMATION") = vbYes Then
        Cnn.Execute "Delete * From Deposit"
        MsgBox "All Records Deleted Successfully.Click On The ADD NEW Button In Order To Deposit Money!!!", vbInformation, "All Records Deleted"
    End If
End Sub

Private Sub MnuEditApp_Click()
    On Error Resume Next
    frmEdit.Show 1
End Sub

Private Sub MnuExit_Click()
    On Error Resume Next
    Call MDIForm_QueryUnload(1, 1)
End Sub

Private Sub MnuRestore_Click()
    On Error Resume Next
    Dim fso As New FileSystemObject
    Dim a, b As String
    With CommonDialog1
        .DialogTitle = "RESTORE DATABASE"
        .Filter = "Microsoft Database Files |*.mdb"
        .Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
        .CancelError = True
        .ShowOpen
        If Err Then
        Exit Sub
        Else
        a = App.Path & "\KIM.mdb"
        b = .FileName
        fso.CopyFile b, a, True
        Set fso = Nothing
        
        MsgBox "YOUR DATABASE HAS BEEN SUCCESSFULLY RESTORED FROM BACKUP. RESTART THE PROGRAM TO EFFECT CHANGES!!!", vbInformation + vbOKOnly, "RESTORED SUCCESSFULLY"
        End If
    End With
End Sub

Private Sub MnuSwitch_Click()
    On Error Resume Next
    
    If MsgBox("Are You Sure You Want To Log-off?", vbQuestion + vbYesNo, "Log-Off") = vbYes Then
        
       ' MDIMenu.lblLogoutDate.Caption = Date
        'MDIMenu.lblLogOutTime.Caption = Time
        
        'db.Execute "update LogFile set logout_time = '" & MDIMenu.lblLogOutTime.Caption & "', logout_date = '" & MDIMenu.lblLogoutDate.Caption & "' where user_name = '" & MDIMenu.StatusBar1.Panels(7).Text & "' And logout_time is null And logout_date is null"
        
        Me.Hide
        frmLogin.txtPassword.Text = ""
        frmLogin.Show
    End If
End Sub




Private Sub picSideBar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    
    lblAccount.ForeColor = vbBlack
    lblDeposit.ForeColor = vbBlack
    
    lblAccount.FontUnderline = False
    lblDeposit.FontUnderline = False
End Sub

Private Sub Timer1_Timer()
    On Error Resume Next
    Billboard
End Sub

Private Sub Timer3_Timer()
    On Error Resume Next
    StatusBar1.Panels(5).Text = Right(StatusBar1.Panels(5).Text, Len(StatusBar1.Panels(5).Text) - 1) & Left(StatusBar1.Panels(5).Text, 1)
End Sub

Private Sub Timer5_Timer()
    On Error Resume Next
    If lblTitle.ForeColor = &H8000000F Then
        lblTitle.ForeColor = &HFF00&
    ElseIf lblTitle.ForeColor = &HFF00& Then
        lblTitle.ForeColor = &H0&
    Else
        lblTitle.ForeColor = &H8000000F
    End If

    titledance = Left(Title, Countertitle)
    lblTitle.Caption = titledance
    Countertitle = Countertitle + 1
    If Countertitle >= Len(Title) + 3 Then
        Countertitle = 1
        titledance = ""
    End If
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    On Error Resume Next
    Select Case Button.Index
    
    Case 3: PopupMenu MnuFile, , Button.Left, (Button.Top + Button.Height)
    Case 7: PopupMenu MnuEdit, , Button.Left, (Button.Top + Button.Height)
    Case 9: PopupMenu MnuReports, , Button.Left, (Button.Top + Button.Height)
    Case 11: PopupMenu MnuTools, , Button.Left, (Button.Top + Button.Height)
    Case 13: PopupMenu MnuHelp, , Button.Left, (Button.Top + Button.Height)
    
    Case 5: Call MnuSwitch_Click
                         
    End Select
End Sub
