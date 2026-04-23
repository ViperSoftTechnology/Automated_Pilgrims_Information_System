VERSION 5.00
Begin VB.Form FrmCreate 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "CREATE USER ACCOUNTS"
   ClientHeight    =   2895
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   Icon            =   "FrmChangeUser.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2895
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H0080C0FF&
      Height          =   2535
      Left            =   0
      TabIndex        =   5
      Top             =   360
      Width           =   4695
      Begin VB.ComboBox cboPrivillege 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2280
         MouseIcon       =   "FrmChangeUser.frx":0442
         MousePointer    =   99  'Custom
         TabIndex        =   10
         Top             =   1440
         Width           =   2055
      End
      Begin VB.CommandButton cmdCreate 
         BackColor       =   &H00008000&
         Caption         =   "CREATE"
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
         Left            =   1320
         MouseIcon       =   "FrmChangeUser.frx":074C
         MousePointer    =   99  'Custom
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   2040
         Width           =   2055
      End
      Begin VB.TextBox txtConfirm 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   2280
         PasswordChar    =   "*"
         TabIndex        =   2
         Top             =   1080
         Width           =   2055
      End
      Begin VB.TextBox txtPassword 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   2280
         PasswordChar    =   "*"
         TabIndex        =   1
         Top             =   720
         Width           =   2055
      End
      Begin VB.TextBox TxtName 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   2280
         TabIndex        =   0
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "PRIVILLAGES :"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   960
         TabIndex        =   11
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "CONFIRM PASSWORD :"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   1080
         Width           =   1935
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "ENTER PASSWORD :"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   480
         TabIndex        =   7
         Top             =   720
         Width           =   1695
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "ENTER USER NAME :"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   480
         TabIndex        =   6
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.Image Image3 
      Height          =   450
      Left            =   0
      Picture         =   "FrmChangeUser.frx":0A56
      Stretch         =   -1  'True
      Top             =   0
      Width           =   600
   End
   Begin VB.Label LblPassword 
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   1095
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      Caption         =   "CREATE USERS "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   4695
   End
End
Attribute VB_Name = "FrmCreate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cboPrivillege_Click()
    On Error Resume Next
    If cboPrivillege.Text <> "" And TxtName.Text <> "" Then
    cmdCreate.Enabled = True
    Else
    cboPrivillege.Text = ""
    cmdCreate.Enabled = False
    End If
End Sub

Private Sub cboPrivillege_DropDown()
    On Error Resume Next
    cboPrivillege.Clear
    cboPrivillege.AddItem "ADMINISTRATOR"
    cboPrivillege.AddItem "GENERAL USER"
End Sub

Private Sub cboPrivillege_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub CmdCreate_Click()
    On Error Resume Next
    If txtPassword.Text = txtConfirm.Text Then
    LoginRec.Update
    MsgBox "User created Successfully", vbInformation + vbOKOnly, "SUCCESSFUL"
    Unload Me
    Else
    MsgBox "Password Mismatch. Please Try Again !", vbInformation + vbOKOnly, "TYPE MISMATCH"
    txtPassword.Text = ""
    txtConfirm.Text = ""
    txtPassword.SetFocus
    End If
End Sub

Private Sub Form_Load()
    On Error Resume Next
    Connect
    
    Set txtPassword.DataSource = LoginRec
    txtPassword.DataField = "password"
    
    Set TxtName.DataSource = LoginRec
    TxtName.DataField = "user_name"
    
    Set cboPrivillege.DataSource = LoginRec
    cboPrivillege.DataField = "privillege"
    
    cmdCreate.Enabled = False
    
    LoginRec.AddNew
End Sub

Private Sub Form_Unload(Cancel As Integer)
    LoginRec.CancelBatch
End Sub

Private Sub txtConfirm_LostFocus()
    TxtName.SetFocus
End Sub
