VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "EDIT TOTAL AMOUNT AND DEAD LINE"
   ClientHeight    =   2655
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6300
   Icon            =   "frmEdit.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2655
   ScaleWidth      =   6300
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00400000&
      Caption         =   "DEAD LINE FOR PAYMENT"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   855
      Left            =   120
      TabIndex        =   4
      Top             =   1440
      Width           =   3975
      Begin MSComCtl2.DTPicker DTPicker2 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "d MMMM, yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   3
         EndProperty
         Height          =   345
         Left            =   3480
         TabIndex        =   6
         Top             =   360
         Width           =   255
         _ExtentX        =   450
         _ExtentY        =   609
         _Version        =   393216
         MousePointer    =   99
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "frmEdit.frx":0442
         CalendarBackColor=   49152
         CalendarTitleForeColor=   255
         Format          =   105250817
         CurrentDate     =   40731
      End
      Begin VB.Label lblDate 
         BackColor       =   &H8000000A&
         BorderStyle     =   1  'Fixed Single
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd MMMM, yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   3
         EndProperty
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
         Left            =   1440
         TabIndex        =   7
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "DEAD LINE :"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame Frame37 
      BackColor       =   &H00400000&
      Caption         =   "TOTAL AMOUNT PAYABLE"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   855
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   3975
      Begin VB.TextBox txtMinBalance 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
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
         Left            =   1680
         TabIndex        =   2
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT (GH¢) :"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.CommandButton CmdSave 
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   4680
      MouseIcon       =   "frmEdit.frx":075C
      MousePointer    =   99  'Custom
      Picture         =   "frmEdit.frx":0A66
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   960
      Width           =   1095
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00400000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      Height          =   1215
      Left            =   4440
      Shape           =   4  'Rounded Rectangle
      Top             =   720
      Width           =   1575
   End
   Begin VB.Image Image3 
      Height          =   5700
      Left            =   0
      Picture         =   "frmEdit.frx":10D0
      Stretch         =   -1  'True
      Top             =   -2760
      Width           =   6600
   End
End
Attribute VB_Name = "frmEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdSave_Click()
    On Error Resume Next
    If txtMinBalance.Text <> "" Then
        If lblDate.Caption <> "" Then
            MinBalRec.Save
            MsgBox "Records saved Successfully", vbInformation + vbOKOnly, "SAVED"
            txtMinBalance.Text = Format(txtMinBalance.Text, "#,###0.00")
            lblDate.Caption = Format(lblDate.Caption, "dd-mmm-yyyy")
        Else
            MsgBox "Dead Line Field Can't Be Empty. Select Date To Continue!", vbOKOnly + vbInformation, "Empty Field"
            Exit Sub
        End If
    Else
        MsgBox "Amount Field Can't Be Empty. Enter Amount To Continue!", vbOKOnly + vbInformation, "Empty Field"
        txtMinBalance.SetFocus
    End If
End Sub

Private Sub DTPicker2_Change()
    On Error Resume Next
    lblDate.Caption = DTPicker2.Value
End Sub

Private Sub Form_Load()
    On Error Resume Next
    Connect
    TotalAmount
    txtMinBalance.Text = Format(txtMinBalance.Text, "#,###0.00")
    lblDate.Caption = Format(lblDate.Caption, "dd-mmm-yyyy")
    DTPicker2.Value = Date
End Sub

Private Sub lblDate_Change()
    On Error Resume Next
    lblDate.Caption = Format(lblDate.Caption, "dd-mmm-yyyy")
End Sub
