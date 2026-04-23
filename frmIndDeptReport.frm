VERSION 5.00
Begin VB.Form frmIndDeptReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "INDIVIDUAL PILGRIMS' DEPOSITS"
   ClientHeight    =   3330
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   5160
   Icon            =   "frmIndDeptReport.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3330
   ScaleWidth      =   5160
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame6 
      BackColor       =   &H00004080&
      Caption         =   "Search By"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1815
      Left            =   0
      TabIndex        =   3
      Top             =   720
      Width           =   5175
      Begin VB.TextBox txtSearch 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         IMEMode         =   3  'DISABLE
         Left            =   2160
         TabIndex        =   0
         Top             =   240
         Width           =   2895
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ID Number :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   180
         TabIndex        =   8
         Top             =   840
         Width           =   1095
      End
      Begin VB.Label lblID 
         BackColor       =   &H8000000A&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1440
         TabIndex        =   7
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Full Name :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   120
         TabIndex        =   6
         Top             =   1200
         Width           =   1155
      End
      Begin VB.Label lblName 
         BackColor       =   &H8000000A&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1440
         TabIndex        =   5
         Top             =   1200
         Width           =   3615
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Full Name/ID Number :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   1965
      End
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00808080&
      Caption         =   "Preview"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1800
      MouseIcon       =   "frmIndDeptReport.frx":0442
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2760
      Width           =   1575
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000007&
      Height          =   855
      Left            =   0
      Top             =   2520
      Width           =   5175
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Individual Pilgrims' Deposits"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   495
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   4935
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000009&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000004&
      Height          =   735
      Left            =   0
      Top             =   0
      Width           =   5415
   End
End
Attribute VB_Name = "frmIndDeptReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdPreview_Click()
    On Error Resume Next
    If lblName.Caption = "" Then
        MsgBox "Full Name Field Can't Be Empty. Search By Full Name/ID Number For Processing. Thank You", vbInformation + vbOKOnly, "EMPTY FIELD"
        txtSearch.SetFocus
        Exit Sub
    Else
        DepRec.Filter = ""
        DepRec.Filter = "Id_Number = '" & Me.lblID.Caption & "' And Full_Name = '" & Me.lblName.Caption & "'"
        DataEnvironment1.rsCmdDeposit.Filter = "Id_Number = '" & Me.lblID.Caption & "' And Full_Name = '" & Me.lblName.Caption & "'"
        
        RptDeposit.Sections("section4").Controls("lblTo").Visible = False
        RptDeposit.Sections("section4").Controls("lblFrom").Visible = False
        RptDeposit.Sections("section4").Controls("Label2").Visible = False
        RptDeposit.Sections("section4").Controls("Label4").Visible = False
        
        RptDeposit.Refresh
        RptDeposit.Show 1
    End If
    MDIFrmAccount.StatusBar1.Panels(4).Text = "INDIVIDUAL PILGRIMS' DEPOSITS"
End Sub

Private Sub Form_Load()
    On Error Resume Next
    Connect
    
End Sub

Private Sub txtSearch_Change()
    On Error Resume Next
    If Me.txtSearch.Text = "" Then
            Connect
    Else
                
            DepRec.Filter = "Full_Name LIKE '" & LCase(Me.txtSearch.Text) & "*' Or Id_Number LIKE '" & LCase(Me.txtSearch.Text) & "*'"
                        
            If DepRec.EOF = True Then
                lblName.Caption = ""
                lblID.Caption = ""
            Else
                lblID.Caption = DepRec!Id_Number
                lblName.Caption = DepRec!Full_Name
            End If
    End If
End Sub
