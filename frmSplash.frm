VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "Mscomctl.ocx"
Begin VB.Form frmSplash 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3060
   ClientLeft      =   255
   ClientTop       =   1410
   ClientWidth     =   7890
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmSplash.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3060
   ScaleWidth      =   7890
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H000080FF&
      Height          =   2835
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7665
      Begin VB.Timer Timer2 
         Interval        =   100
         Left            =   7080
         Top             =   1920
      End
      Begin MSComctlLib.ProgressBar ProgressBar1 
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   2400
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   450
         _Version        =   393216
         Appearance      =   1
         Scrolling       =   1
      End
      Begin VB.Timer Timer1 
         Interval        =   50
         Left            =   7080
         Top             =   1200
      End
      Begin VB.Label lblPercentage 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Lucida Fax"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004000&
         Height          =   255
         Left            =   7080
         TabIndex        =   5
         Top             =   2400
         Width           =   495
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "HABIB ENTERPRISE LTD. AGENCY FOR HAJJ AND UMRA"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   735
         Left            =   1680
         TabIndex        =   4
         Top             =   1320
         Width           =   5655
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Loading Program .............."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   2160
         Width           =   2415
      End
      Begin VB.Image imgLogo 
         Height          =   1065
         Left            =   120
         Picture         =   "frmSplash.frx":000C
         Stretch         =   -1  'True
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label lblTitle 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AUTOMATED PILGRIMS INFORMATION SYSTEM (APIS)"
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   930
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   7440
         WordWrap        =   -1  'True
      End
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim Countertitle As Integer
Dim Title As String
Dim titledance As String

Private Sub Form_Load()
    Title = "AUTOMATED PILGRIMS INFORMATION SYSTEM (APIS)"
End Sub

Private Sub Timer1_Timer()
    On Error Resume Next
    Static Pack As Integer
    
    If Pack <= 100 Then
        ProgressBar1.Value = Pack
        lblPercentage.Caption = Pack & "%"
        Pack = Pack + 1
        If Pack = 50 Then
            Label1.Caption = "Initializing Setup........"
        End If
    Else
        Unload Me
        frmLogin.Show
    End If
End Sub

Private Sub Timer2_Timer()
    On Error Resume Next
    titledance = Left(Title, Countertitle)
    lblTitle.Caption = titledance
    Countertitle = Countertitle + 1
    Label6.Visible = True
    If Countertitle >= Len(Title) + 3 Then
        Countertitle = 1
        titledance = ""
        Label6.Visible = False
    End If
End Sub
