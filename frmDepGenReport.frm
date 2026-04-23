VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDepGenReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "GENERAL DEPOSITS"
   ClientHeight    =   2520
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4785
   Icon            =   "frmDepGenReport.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2520
   ScaleWidth      =   4785
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00004080&
      Caption         =   "Select Date Range:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      TabIndex        =   1
      Top             =   720
      Width           =   4815
      Begin MSComCtl2.DTPicker dtfrom 
         Height          =   345
         Left            =   240
         TabIndex        =   2
         Top             =   480
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   609
         _Version        =   393216
         MousePointer    =   99
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "frmDepGenReport.frx":0442
         CalendarBackColor=   -2147483634
         CalendarTitleBackColor=   -2147483634
         CalendarTrailingForeColor=   8421504
         CustomFormat    =   "dd-MMM-yyyy"
         Format          =   7733251
         CurrentDate     =   38065
      End
      Begin MSComCtl2.DTPicker DTto 
         Height          =   345
         Left            =   2760
         TabIndex        =   3
         Top             =   480
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   609
         _Version        =   393216
         MousePointer    =   99
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "frmDepGenReport.frx":075C
         CalendarBackColor=   -2147483634
         CalendarTitleBackColor=   -2147483634
         CalendarTrailingForeColor=   8421504
         CustomFormat    =   "dd-MMM-yyyy"
         Format          =   7733251
         CurrentDate     =   38065
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Date From:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Date To:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   255
         Left            =   2520
         TabIndex        =   4
         Top             =   240
         Width           =   2055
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
      Left            =   1560
      MouseIcon       =   "frmDepGenReport.frx":0A76
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1920
      Width           =   1575
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000007&
      Height          =   975
      Left            =   -960
      Top             =   1680
      Width           =   5775
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "General Deposits"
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
      TabIndex        =   6
      Top             =   120
      Width           =   4575
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000009&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000004&
      Height          =   735
      Left            =   0
      Top             =   0
      Width           =   4815
   End
End
Attribute VB_Name = "frmDepGenReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub dtfrom_Change()
    On Error Resume Next
    If DTto.Value < Me.dtfrom.Value Then
        MsgBox "Beginning date value cannot be a future date. Adjust accordingly.", vbOKOnly + vbExclamation, "DATE ERROR"
        dtfrom.Value = Date
        DTto.Value = dtfrom.Value
        DTto.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Form_Load()
    On Error Resume Next
    Connect
    dtfrom.Value = Date
    DTto.Value = Date
End Sub

Private Sub DTto_Change()
    On Error Resume Next
    If DTto.Value < Me.dtfrom.Value Then
        MsgBox "Ending date value cannot be less than Beginning date value. Adjust accordingly.", vbOKOnly + vbExclamation, "DATE ERROR"
        DTto.Value = Date
        DTto.Value = dtfrom.Value
        DTto.SetFocus
        Exit Sub
    ElseIf DTto.Value > Date Then
        MsgBox "Ending date value cannot be a future date. Adjust accordingly.", vbOKOnly + vbExclamation, "DATE ERROR"
        DTto.Value = Date
        Exit Sub
    End If
End Sub

Private Sub cmdPreview_Click()
    On Error Resume Next
    DepRec.Filter = ""
    DepRec.Filter = "Date_Of_Payment >= '" & dtfrom.Value & "' and Date_Of_Payment <= '" & DTto.Value & "'"
    DataEnvironment1.rsCmdDeposit.Filter = "Date_Of_Payment >= '" & dtfrom.Value & "' and Date_Of_Payment <= '" & DTto.Value & "'"
    
    RptDeposit.Sections("section4").Controls("lblTo").Visible = True
    RptDeposit.Sections("section4").Controls("lblFrom").Visible = True
    RptDeposit.Sections("section4").Controls("Label2").Visible = True
    RptDeposit.Sections("section4").Controls("Label4").Visible = True
        
    RptDeposit.Sections("section4").Controls("lblTo").Caption = Format(DTto.Value, "dd-mmm-yyyy")
    RptDeposit.Sections("section4").Controls("lblFrom").Caption = Format(dtfrom.Value, "dd-mmm-yyyy")
    
    RptDeposit.Refresh
    RptDeposit.Show 1
    
    MDIFrmAccount.StatusBar1.Panels(4).Text = "GENERAL DEPOSITS"
End Sub
