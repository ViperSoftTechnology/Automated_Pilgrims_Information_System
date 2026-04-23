VERSION 5.00
Begin VB.Form FrmDelete 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "DELETE USER ACCOUNT"
   ClientHeight    =   2295
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4575
   Icon            =   "FrmDelete.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2295
   ScaleWidth      =   4575
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H0080C0FF&
      Height          =   1815
      Left            =   0
      TabIndex        =   0
      Top             =   480
      Width           =   4575
      Begin VB.CommandButton cmdDelete 
         BackColor       =   &H00008000&
         Caption         =   "DELETE"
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
         MouseIcon       =   "FrmDelete.frx":0442
         MousePointer    =   99  'Custom
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1200
         Width           =   1815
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
         Left            =   960
         MouseIcon       =   "FrmDelete.frx":074C
         MousePointer    =   99  'Custom
         TabIndex        =   2
         Top             =   600
         Width           =   2655
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "SELECT USER"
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
         Left            =   1680
         TabIndex        =   4
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Image Image3 
      Height          =   450
      Left            =   0
      Picture         =   "FrmDelete.frx":0A56
      Stretch         =   -1  'True
      Top             =   0
      Width           =   600
   End
   Begin VB.Label lblName 
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   2640
      Width           =   1455
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      Caption         =   "DELETE USER ACCOUNT"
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
      TabIndex        =   1
      Top             =   0
      Width           =   4575
   End
End
Attribute VB_Name = "FrmDelete"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cboUser_Click()
    On Error Resume Next
    If cboUser.Text <> "" Then
        With LoginRec
            .MoveFirst
            .Find "[user_name]='" & cboUser.Text & "'"
        End With
        CmdDelete.Enabled = True
    Else
        MsgBox "Select User Name In order To Continue", vbInformation + vbOKOnly, "NO NAME"
        CmdDelete.Enabled = False
        Exit Sub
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

Private Sub CmdDelete_Click()
    Dim query As String
    query = "Are You sure You Want To delete This User ?"
    If cboUser.Text <> "" Then
        If lblName.Caption <> "ADMINISTRATOR" Then
        
            If MsgBox(query, vbQuestion + vbYesNoCancel, "CONFIRM") = vbYes Then
                LoginRec.Delete
                LoginRec.Update
                MsgBox "User Deleted Successfully", vbInformation + vbOKOnly, "SUCCESSFUL"
                cboUser.Text = ""
            Else
                Exit Sub
            End If
            
        Else
            MsgBox "This User Is An In-Built User Account And Can't Be Deleted !!", vbInformation + vbOKOnly, "RESTRICTION"
            Exit Sub
        End If
    Else
        MsgBox "Select The User Name You Want To Delete !!!", vbInformation + vbOKOnly, "EMPTY FIELD"
        Exit Sub
    End If
End Sub

Private Sub Form_Load()
    On Error Resume Next
    Connect
    
    Set lblName.DataSource = LoginRec
    lblName.DataField = "user_name"
    
    CmdDelete.Enabled = False
End Sub
