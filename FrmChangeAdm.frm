VERSION 5.00
Begin VB.Form FrmChange 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "CHANGE USER ACCOUNT"
   ClientHeight    =   3855
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   Icon            =   "FrmChangeAdm.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3855
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H0080C0FF&
      Height          =   3375
      Left            =   0
      TabIndex        =   4
      Top             =   480
      Width           =   4695
      Begin VB.ComboBox cboUser 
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
         Left            =   2520
         MouseIcon       =   "FrmChangeAdm.frx":0442
         MousePointer    =   99  'Custom
         TabIndex        =   15
         Top             =   360
         Width           =   1935
      End
      Begin VB.TextBox txtName 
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
         Left            =   2520
         TabIndex        =   0
         Top             =   720
         Width           =   1935
      End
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
         Left            =   2520
         MouseIcon       =   "FrmChangeAdm.frx":074C
         MousePointer    =   99  'Custom
         TabIndex        =   11
         Top             =   2160
         Width           =   1935
      End
      Begin VB.TextBox TxtNew 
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
         Left            =   2520
         PasswordChar    =   "*"
         TabIndex        =   2
         Top             =   1440
         Width           =   1935
      End
      Begin VB.CommandButton CmdChange 
         BackColor       =   &H00008000&
         Caption         =   "SAVE CHANGES"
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
         Left            =   1200
         MouseIcon       =   "FrmChangeAdm.frx":0A56
         MousePointer    =   99  'Custom
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   2760
         Width           =   2055
      End
      Begin VB.TextBox TxtRetype 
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
         Left            =   2520
         PasswordChar    =   "*"
         TabIndex        =   3
         Top             =   1800
         Width           =   1935
      End
      Begin VB.TextBox txtOld 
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
         Left            =   2520
         PasswordChar    =   "*"
         TabIndex        =   1
         Top             =   1080
         Width           =   1935
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "SELECT USER :"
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
         Left            =   1080
         TabIndex        =   16
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label6 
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
         Left            =   720
         TabIndex        =   13
         Top             =   720
         Width           =   1695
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
         Left            =   1200
         TabIndex        =   12
         Top             =   2160
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "RETYPE NEW PASSWORD :"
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
         Left            =   120
         TabIndex        =   10
         Top             =   1800
         Width           =   2295
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "ENTER NEW PASSWORD :"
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
         TabIndex        =   9
         Top             =   1440
         Width           =   2175
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "ENTER OLD PASSWORD :"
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
         Left            =   360
         TabIndex        =   8
         Top             =   1080
         Width           =   2055
      End
   End
   Begin VB.Image Image3 
      Height          =   450
      Left            =   0
      Picture         =   "FrmChangeAdm.frx":0D60
      Stretch         =   -1  'True
      Top             =   120
      Width           =   600
   End
   Begin VB.Label lblName 
      Height          =   255
      Left            =   2520
      TabIndex        =   14
      Top             =   4200
      Width           =   1575
   End
   Begin VB.Label LblPassword 
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   4200
      Width           =   1455
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00808080&
      Caption         =   "CHANGE USER NAME / PASSWORD"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   4695
   End
End
Attribute VB_Name = "FrmChange"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cboPrivillege_Click()
    On Error Resume Next
    If cboPrivillege.Text = "" Then
    MsgBox "Select User Privillege In order to Continue", vbInformation + vbOKOnly, "PRIVILLEGES"
    Else
    CmdChange.Enabled = True
    End If
End Sub

Private Sub cboPrivillege_DropDown()
    cboPrivillege.Clear
    cboPrivillege.AddItem "ADMINISTRATOR"
    cboPrivillege.AddItem "GENERAL USER"
End Sub

Private Sub cboPrivillege_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboUser_Click()
    On Error Resume Next
    If cboUser.Text <> "" Then
    With LoginRec
    .MoveFirst
    .Find "[user_name]='" & cboUser.Text & "'"
    End With
    TxtName.Enabled = True
    txtOld.Enabled = True
    TxtNew.Enabled = True
    TxtRetype.Enabled = True
    cboPrivillege.Enabled = True
    txtOld.SetFocus
    Else
    MsgBox "Select User Name In order To Continue", vbInformation + vbOKOnly, "NO NAME"
    End If
    
    If lblName.Caption = "ADMINISTRATOR" Then
    TxtName.Enabled = False
    cboPrivillege.Enabled = False
    Else
    TxtName.Enabled = True
    cboPrivillege.Enabled = True
    End If
End Sub

Private Sub cboUser_DropDown()
    On Error Resume Next
    LoginRec.MoveFirst
    cboUser.Clear
    Do
    cboUser.AddItem LoginRec.Fields(0).Value
    LoginRec.MoveNext
    Loop Until (LoginRec.EOF = True)
End Sub

Private Sub cboUser_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub CmdChange_Click()
    On Error Resume Next
    If TxtNew.Text <> TxtRetype.Text Then
    MsgBox "NEW PASSWORD DOESN'T MATCH WITH RETYPED PASSWORD. MAKE SURE THEY ARE THE SAME!", vbCritical + vbRetryCancel, "TYPE MISMATCH"
    TxtNew.Text = ""
    TxtRetype.Text = ""
    TxtNew.SetFocus
    Else
    LoginRec.Update
    
    MsgBox "Password Created Successfully.", vbInformation + vbOKOnly, "SUCCESSFUL"
    Unload Me
    End If
End Sub

Private Sub Form_Load()
    On Error Resume Next
    Connect
    
    Set TxtName.DataSource = LoginRec
    TxtName.DataField = "user_name"
    
    Set lblName.DataSource = LoginRec
    lblName.DataField = "user_name"
    
    Set lblPassword.DataSource = LoginRec
    lblPassword.DataField = "password"
    
    Set TxtRetype.DataSource = LoginRec
    TxtRetype.DataField = "password"
    
    Set cboPrivillege.DataSource = LoginRec
    cboPrivillege.DataField = "privillege"
    
    TxtName.Enabled = False
    txtOld.Enabled = False
    CmdChange.Enabled = False
    TxtNew.Enabled = False
    TxtRetype.Enabled = False
    cboPrivillege.Enabled = False
End Sub

Private Sub TxtNew_GotFocus()
    CmdChange.Enabled = True
End Sub

Private Sub TxtOld_LostFocus()
    On Error Resume Next
    If Not (txtOld.Text = lblPassword.Caption) Then
    MsgBox "PASSWORD DOESN'T MATCH WITH OLD ONE, PLEASE TRY AGAIN!", vbCritical + vbOKOnly, "TYPE MISMATCH"
    CmdChange.Enabled = False
    txtOld.Text = ""
    txtOld.SetFocus
    End If
End Sub

