VERSION 5.00
Begin VB.Form frmLogin 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "LOGIN"
   ClientHeight    =   1695
   ClientLeft      =   2835
   ClientTop       =   3480
   ClientWidth     =   5295
   Icon            =   "frmLogin.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1001.463
   ScaleMode       =   0  'User
   ScaleWidth      =   4971.719
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Interval        =   10
      Left            =   4800
      Top             =   1200
   End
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
      Left            =   2400
      MouseIcon       =   "frmLogin.frx":0442
      MousePointer    =   99  'Custom
      TabIndex        =   8
      Top             =   120
      Width           =   2295
   End
   Begin VB.CommandButton cmdOK 
      BackColor       =   &H00008000&
      Caption         =   "&OK"
      Default         =   -1  'True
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
      Left            =   1560
      MouseIcon       =   "frmLogin.frx":074C
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1200
      Width           =   1140
   End
   Begin VB.CommandButton cmdCancel 
      BackColor       =   &H00008000&
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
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
      Left            =   3120
      MouseIcon       =   "frmLogin.frx":0A56
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1200
      Width           =   1140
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
      Height          =   345
      IMEMode         =   3  'DISABLE
      Left            =   2400
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   600
      Width           =   2685
   End
   Begin VB.Label lblCaps 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   615
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   1335
   End
   Begin VB.Image Image2 
      Height          =   480
      Left            =   120
      Picture         =   "frmLogin.frx":0D60
      Top             =   240
      Width           =   480
   End
   Begin VB.Label lblPrivillege 
      Height          =   255
      Left            =   1320
      TabIndex        =   7
      Top             =   2640
      Width           =   1335
   End
   Begin VB.Label lblPassword 
      Height          =   255
      Left            =   2280
      TabIndex        =   6
      Top             =   2040
      Width           =   1335
   End
   Begin VB.Label lblName 
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   2040
      Width           =   1335
   End
   Begin VB.Label lblLabels 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "USER NAME :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   270
      Index           =   0
      Left            =   960
      TabIndex        =   1
      Top             =   120
      Width           =   1305
   End
   Begin VB.Label lblLabels 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "PASSWORD :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   270
      Index           =   1
      Left            =   960
      TabIndex        =   2
      Top             =   600
      Width           =   1320
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public LoginSucceeded As Boolean
Public Counter As Integer
Public Num As Integer
Private Declare Function GetKeyState Lib "user32" (ByVal nvirtkey As Long) As Integer

Private Sub cboUser_Click()
    On Error Resume Next
    If cboUser.Text <> "" Then
    With LoginRec
    .MoveFirst
    .Find "[user_name]='" & cboUser.Text & "'"
    End With
    txtPassword.SetFocus
    Else
    MsgBox "Select User Name In order To Continue", vbInformation + vbOKOnly, "NO NAME"
    txtPassword.Text = ""
    txtPassword.SetFocus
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

Private Sub cmdCancel_Click()
    'set the global var to false
    'to denote a failed login
    LoginSucceeded = False
    Me.Hide
    End
End Sub

Private Sub cmdOK_Click()
    On Error Resume Next
    
    If (lblPrivillege.Caption = "ADMINISTRATOR") And (cboUser.Text <> "") Then
    GoTo unlimited
    ElseIf (lblPrivillege.Caption = "GENERAL USER") And (cboUser.Text <> "") Then
    GoTo limited
    Else
    MsgBox "Select User Name In Order To Continue", vbInformation, "NO NAME"
    txtPassword.Text = ""
    txtPassword.SetFocus
    Exit Sub
    End If
unlimited:
     'check for correct password
    If (txtPassword.Text = lblPassword.Caption) Then
        'place code to here to pass the
        'success to the calling sub
        'setting a global var is the easiest
        LoginSucceeded = True
        Me.Hide
        Load MDIFrmAccount
        MDIFrmAccount.Show
        
        MDIFrmAccount.MnuTools.Visible = True
        MDIFrmAccount.MnuEdit.Visible = True
        MDIFrmAccount.Toolbar1.Buttons(7).Visible = True
        MDIFrmAccount.Toolbar1.Buttons(11).Visible = True
        
        FrmAccount.cmdedit.Visible = True
        FrmAccount.CmdDelete.Visible = True
        
        MDIFrmAccount.lblUser.Caption = cboUser.Text
        MDIFrmAccount.lblStatus.Caption = "ADMINISTRATOR"
        Exit Sub
    Else
        Counter = Num - 1
        If Counter <> 0 Then
            MsgBox "Invalid Password," & " You have " & Counter & " Attempt(s) To Enter A Valid Password. Please Try Again !", vbInformation, "LOGIN ERROR"
            txtPassword.Text = ""
            txtPassword.SetFocus
            Num = Num - 1
            
        Else
            MsgBox "Sorry, You Are Not An Authorized User. Contact Your Administrator !!!", vbCritical + vbOKOnly, "UNAUTHORIZED USER"
            End
        End If
        
        Exit Sub
    End If
limited:
     'check for correct password
    If (txtPassword.Text = lblPassword.Caption) Then
        'place code to here to pass the
        'success to the calling sub
        'setting a global var is the easiest
        LoginSucceeded = True
        Me.Hide
        Load MDIFrmAccount
        MDIFrmAccount.Show
        
        MDIFrmAccount.MnuTools.Visible = False
        MDIFrmAccount.MnuEdit.Visible = False
        MDIFrmAccount.Toolbar1.Buttons(7).Visible = False
        MDIFrmAccount.Toolbar1.Buttons(11).Visible = False
        
        FrmAccount.cmdedit.Visible = False
        FrmAccount.CmdDelete.Visible = False
        
        MDIFrmAccount.lblUser.Caption = cboUser.Text
        MDIFrmAccount.lblStatus.Caption = "GENERAL USER"
    Else
        Counter = Num - 1
        If Counter <> 0 Then
            MsgBox "Invalid Password," & " You have " & Counter & " Attempt(s) To Enter A Valid Password. Please Try Again !", vbInformation, "LOGIN ERROR"
            txtPassword.Text = ""
            txtPassword.SetFocus
            Num = Num - 1
        
        Else
            MsgBox "Sorry, You Are Not An Authorized User. Contact Your Administrator !!!", vbCritical + vbOKOnly, "UNAUTHORIZED USER"
            End
        End If
    End If
   
End Sub



Private Sub Form_Load()
    On Error Resume Next
    Dim CapsState As Long
    Connect
    Num = 3
    
    Set lblName.DataSource = LoginRec
    lblName.DataField = "user_name"
    
    Set lblPassword.DataSource = LoginRec
    lblPassword.DataField = "password"
    
    Set lblPrivillege.DataSource = LoginRec
    lblPrivillege.DataField = "privillege"
    
    txtPassword.Text = ""
    
    CapsState = GetKeyState(vbKeyCapital)
    
    If CapsState = 1 Then
        MsgBox "CAPS Lock is ON", vbInformation + vbOKOnly, "CAPS LOCK"
    End If
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    On Error Resume Next
    Cancel = True
    UnloadMode = True
End Sub

Private Sub Timer1_Timer()
    On Error Resume Next
    Dim CapsState As Long
    CapsState = GetKeyState(vbKeyCapital)
    
    If CapsState = 1 Then
        lblCaps.Caption = "CAPS Lock is ON"
    Else
        lblCaps.Caption = ""
    End If
End Sub
