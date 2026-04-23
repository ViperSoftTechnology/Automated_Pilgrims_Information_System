VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmDeposit 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "PILGRIMS' DEPOSIT/PAYMENT FORM"
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12990
   Icon            =   "FrmDeposit.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   12990
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00400000&
      Caption         =   "NAVIGATE"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   1335
      Left            =   0
      TabIndex        =   33
      Top             =   4920
      Width           =   4935
      Begin VB.CommandButton CmdLast 
         Caption         =   "&Last >>"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   1320
         MouseIcon       =   "FrmDeposit.frx":0442
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":074C
         Style           =   1  'Graphical
         TabIndex        =   37
         ToolTipText     =   "Move To Last Record"
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CmdPrevious 
         Caption         =   "< &Previous"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   3720
         MouseIcon       =   "FrmDeposit.frx":0CEB
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":0FF5
         Style           =   1  'Graphical
         TabIndex        =   36
         ToolTipText     =   "Move To Previous Record"
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CmdNext 
         Caption         =   "&Next >"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   2520
         MouseIcon       =   "FrmDeposit.frx":157C
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":1886
         Style           =   1  'Graphical
         TabIndex        =   35
         ToolTipText     =   "Move To Next Record"
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CmdFirst 
         Caption         =   "<< &First"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         MouseIcon       =   "FrmDeposit.frx":1E03
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":210D
         Style           =   1  'Graphical
         TabIndex        =   34
         ToolTipText     =   "Move To First Record"
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00400000&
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
      ForeColor       =   &H000080FF&
      Height          =   615
      Left            =   0
      TabIndex        =   24
      Top             =   960
      Width           =   6015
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
         TabIndex        =   25
         Top             =   240
         Width           =   3735
      End
      Begin VB.Label Label5 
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
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   1965
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00400000&
      Caption         =   "UPDATE"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   1335
      Left            =   10440
      TabIndex        =   9
      Top             =   4920
      Width           =   2535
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
         Height          =   855
         Left            =   1320
         MouseIcon       =   "FrmDeposit.frx":26A1
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":29AB
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CmdAdd 
         Caption         =   "&Add New"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         MouseIcon       =   "FrmDeposit.frx":3015
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":331F
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Make A Deposit "
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00400000&
      Caption         =   "PAYMENT DETAILS"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   3135
      Left            =   0
      TabIndex        =   4
      Top             =   1560
      Width           =   12975
      Begin VB.TextBox txtReceiptNumber 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   3960
         ScrollBars      =   1  'Horizontal
         TabIndex        =   28
         Top             =   1560
         Width           =   2295
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00400000&
         Caption         =   "MODE OF DEPOSIT"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   1095
         Left            =   10800
         TabIndex        =   19
         Top             =   1800
         Width           =   2055
         Begin VB.OptionButton OptCheque 
            BackColor       =   &H00400000&
            Caption         =   "CHEQUE"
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
            Height          =   195
            Left            =   120
            MouseIcon       =   "FrmDeposit.frx":3989
            MousePointer    =   99  'Custom
            TabIndex        =   21
            Top             =   720
            Width           =   1095
         End
         Begin VB.OptionButton OptCash 
            BackColor       =   &H00400000&
            Caption         =   "CASH"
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
            Height          =   195
            Left            =   120
            MouseIcon       =   "FrmDeposit.frx":3C93
            MousePointer    =   99  'Custom
            TabIndex        =   20
            Top             =   360
            Width           =   1455
         End
      End
      Begin VB.TextBox txtChequeNumber 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   7320
         TabIndex        =   3
         Top             =   2520
         Width           =   3255
      End
      Begin VB.TextBox txtPaidInBy 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   4800
         ScrollBars      =   1  'Horizontal
         TabIndex        =   2
         Top             =   2520
         Width           =   2295
      End
      Begin VB.TextBox txtDescription 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   700
         Left            =   1560
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   2160
         Width           =   3015
      End
      Begin VB.TextBox TxtAmount 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   1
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
         Height          =   350
         Left            =   10920
         TabIndex        =   0
         Top             =   720
         Width           =   1695
      End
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
         TabIndex        =   27
         Top             =   720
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
         MouseIcon       =   "FrmDeposit.frx":3F9D
         CalendarBackColor=   49152
         CalendarTitleForeColor=   255
         Format          =   7340033
         CurrentDate     =   40731
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "TIME OF PAYMENT"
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
         Left            =   1800
         TabIndex        =   32
         Top             =   1320
         Width           =   1815
      End
      Begin VB.Label lblTime 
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
         Left            =   1800
         TabIndex        =   31
         Top             =   1560
         Width           =   1935
      End
      Begin VB.Label lblAccNumber 
         BackColor       =   &H8000000A&
         BorderStyle     =   1  'Fixed Single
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
         Left            =   9120
         TabIndex        =   30
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "RECEIPT NUMBER"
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
         Left            =   3960
         TabIndex        =   29
         Top             =   1320
         Width           =   1935
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "CHEQUE NUMBER"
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
         Left            =   7320
         TabIndex        =   18
         Top             =   2280
         Width           =   2535
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "PAID-IN BY "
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
         Left            =   4800
         TabIndex        =   17
         Top             =   2280
         Width           =   2175
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "REMARKS :"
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
         Left            =   120
         TabIndex        =   16
         Top             =   2160
         Width           =   1335
      End
      Begin VB.Label lblAccName 
         BackColor       =   &H8000000A&
         BorderStyle     =   1  'Fixed Single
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
         Left            =   3960
         TabIndex        =   15
         Top             =   720
         Width           =   4935
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "PAYEE NAME"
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
         Left            =   3960
         TabIndex        =   14
         Top             =   480
         Width           =   2055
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
         Left            =   1800
         TabIndex        =   12
         Top             =   720
         Width           =   1695
      End
      Begin VB.Label lblTransId 
         BackColor       =   &H8000000A&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   240
         TabIndex        =   11
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "PAYMENT ID"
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
         TabIndex        =   8
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT (GH¢)"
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
         Left            =   10920
         TabIndex        =   7
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "DATE OF PAYMENT"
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
         Left            =   1800
         TabIndex        =   6
         Top             =   480
         Width           =   1935
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "ID NUMBER"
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
         Left            =   9120
         TabIndex        =   5
         Top             =   480
         Width           =   1695
      End
   End
   Begin VB.Line Line1 
      BorderStyle     =   2  'Dash
      X1              =   0
      X2              =   12960
      Y1              =   4800
      Y2              =   4800
   End
   Begin VB.Image Image1 
      Height          =   855
      Index           =   0
      Left            =   0
      Picture         =   "FrmDeposit.frx":42B7
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "PILGRIMS' DEPOSIT/PAYMENT FORM"
      BeginProperty Font 
         Name            =   "Georgia"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2760
      TabIndex        =   23
      Top             =   240
      Width           =   7215
   End
   Begin VB.Image Image2 
      Height          =   900
      Left            =   0
      Picture         =   "FrmDeposit.frx":5CDF
      Stretch         =   -1  'True
      Top             =   0
      Width           =   13080
   End
   Begin VB.Label lblMode 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   6840
      TabIndex        =   22
      Top             =   8040
      Width           =   975
   End
   Begin VB.Image Image3 
      Height          =   6060
      Left            =   0
      Picture         =   "FrmDeposit.frx":6C7C
      Stretch         =   -1  'True
      Top             =   840
      Width           =   13080
   End
End
Attribute VB_Name = "FrmDeposit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdAdd_Click()
    On Error Resume Next
    If CmdAdd.Caption = "&Add New" Then
        DepositClear
        DepTransId
        txtSearch.SetFocus
        CmdAdd.Caption = "&Cancel"
        CmdAdd.ToolTipText = "Cancel Deposit"
        DepositConEnable
        lblDate.Caption = Date
        lblTime.Caption = Time
        CmdFirst.Enabled = False
        CmdLast.Enabled = False
        CmdNext.Enabled = False
        CmdPrevious.Enabled = False
        
    Else
        DepositClear
        DepositDisplay
        CmdAdd.Caption = "&Add New"
        CmdAdd.ToolTipText = "Make Deposit"
        DepositConDisable
        CmdFirst.Enabled = True
        CmdLast.Enabled = True
        CmdNext.Enabled = True
        CmdPrevious.Enabled = True
        
        OptCash.Value = False
        OptCheque.Value = False
        If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                
        End If
    End If
End Sub

Private Sub CmdFirst_Click()
    On Error GoTo dem
    DepRec.MoveFirst
    DepositDisplay
dem:
    Exit Sub
End Sub

Private Sub CmdLast_Click()
    On Error GoTo dem
    DepRec.MoveLast
    DepositDisplay
dem:
    Exit Sub
End Sub

Private Sub CmdNext_Click()
    On Error GoTo dem
    With DepRec
        .MoveNext
        DepositDisplay
        If .EOF Then
            .MoveLast
            DepositDisplay
            MsgBox "End Of File ,No Records Available", vbInformation, "END OF RECORDS"
        End If
    End With
dem:
    Exit Sub
End Sub

Private Sub CmdPrevious_Click()
    On Error GoTo dem
    With DepRec
        .MovePrevious
        DepositDisplay
        If .BOF Then
            .MoveFirst
            DepositDisplay
            MsgBox "Begining Of File ,No Records Available", vbInformation, "BEGINING OF RECORDS"
        End If
    End With
dem:
    Exit Sub
End Sub

Private Sub CmdSave_Click()
    On Error Resume Next
    If CmdAdd.Caption = "&Cancel" Then
        If Not ((lblAccNumber.Caption = "") Or (TxtAmount.Text = "")) Then
            If lblMode.Caption = "" Then
                MsgBox "Select Mode of Deposit In Order to continue !!", vbInformation + vbOKOnly, "INFORMATION"
                Exit Sub
            ElseIf lblMode.Caption = "CHEQUE" And txtChequeNumber.Text = "" Then
                MsgBox "Enter The Cheque Number in Order To Continue !!!", vbInformation + vbOKOnly, "CHEQUE NUMBER REQUIRED"
                txtChequeNumber.SetFocus
                Exit Sub
            Else
                With NamesRec
                    !Current_Balance = !Current_Balance + Val(TxtAmount.Text)
                    .Update
                End With
                
                Dim CurBal As ADODB.Recordset
                Set CurBal = New ADODB.Recordset
                CurBal.Open "Select Current_Balance from Customers where Id_Number = '" & lblAccNumber.Caption & "'", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
                
                With NamesRec
                    If CurBal.Fields(0).Value = MinBalRec!Amount Then
                        !Payment_Status = "FULL PAYMENT"
                        If lblDate.Caption <= MinBalRec!Dead_Line Then
                            !Year_Of_Pilgrimage = Format(Date, "yyyy")
                        Else
                            !Year_Of_Pilgrimage = Format(Date, "yyyy") + 1
                        End If
                        !Remaining_Balance = Val(MinBalRec!Amount) - Val(CurBal.Fields(0).Value)
                        .Update
                    Else
                        !Payment_Status = "PART PAYMENT"
                        !Remaining_Balance = Val(MinBalRec!Amount) - Val(CurBal.Fields(0).Value)
                        .Update
                    End If
                End With
                
                Call DepositSave
                MsgBox "Records Successfully Saved", vbInformation + vbOKOnly, "SAVED"
                CmdAdd.Caption = "&Add New"
                Call DepositDisplay
                Call DepositConDisable
                CmdFirst.Enabled = True
                CmdLast.Enabled = True
                CmdNext.Enabled = True
                CmdPrevious.Enabled = True
                OptCash.Value = False
                OptCheque.Value = False
                TxtAmount.Text = Format(TxtAmount.Text, "#,###0.00")
                CurBal.Close
                Set CurBal = Nothing
            End If
        Else
            MsgBox "Empty Fields Detected. Please Enter Data For Processing !!!", vbInformation + vbOKOnly, "EMPTY FIELDS"
        End If
    End If
End Sub

Private Sub DTPicker2_Change()
    On Error Resume Next
    
    If DTPicker2.Value > Now Then
        MsgBox "Date Of Deposit cannot be a future Date. Adjust accordingly.", vbOKOnly + vbExclamation, "DATE ERROR"
        DTPicker2.Value = Date
        Exit Sub
    Else
        lblDate.Caption = DTPicker2.Value
    End If
End Sub

Private Sub Form_Load()
    On Error Resume Next
    Connect
    Call DepositDisplay
    Call DepositConDisable
    
    MDIFrmAccount.StatusBar1.Panels(4).Text = "PILGRIMS' DEPOSIT/PAYMENT FORM"
    TxtAmount.Text = Format(TxtAmount.Text, "#,###0.00")
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    MDIFrmAccount.StatusBar1.Panels(4).Text = ""
End Sub

Private Sub txtAccName_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = vbKeySpace) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub lblDate_Change()
    On Error Resume Next
    lblDate.Caption = Format(lblDate.Caption, "dd-mmm-yyyy")
End Sub

Private Sub lblMode_Click()
    On Error Resume Next
    If CmdAdd.Caption = "&Deposit" Then
        If lblMode.Caption = "CASH" Then
            OptCash.Value = True
        ElseIf lblMode.Caption = "CHEQUE" Then
            OptCheque.Value = True
        End If
    End If
End Sub

Private Sub OptCash_Click()
    If OptCash.Value = True Then
        lblMode.Caption = "CASH"
        txtChequeNumber.Enabled = False
    End If
End Sub

Private Sub OptCheque_Click()
    If OptCheque.Value = True Then
        lblMode.Caption = "CHEQUE"
        txtChequeNumber.Enabled = True
    End If
End Sub

Private Sub TxtAmount_Change()
    On Error Resume Next
    Dim Amt As Double
    Amt = Val(TxtAmount.Text) + NamesRec!Current_Balance
    
    If CmdAdd.Caption = "&Cancel" Then
        If Amt > MinBalRec!Amount Then
            MsgBox "The Amount You Have Entered Will Make Your Total Deposit Of GH¢" & Amt & " Exceed The Total Amount of GH¢" & MinBalRec!Amount & " Payable as Hajj Fees", vbInformation + vbOKOnly, "OVERCAST"
            TxtAmount.Text = ""
            TxtAmount.SetFocus
        End If
    End If
End Sub

Private Sub txtChequeNumber_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtChequeNumber_LostFocus()
    TxtAmount.SetFocus
End Sub

Private Sub txtAmount_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = 46) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtDescription_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtPaidInBy_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtSearch_Change()
    On Error Resume Next
    If CmdAdd.Caption = "&Cancel" Then
    
        If txtSearch.Text = "" Then
            Connect
        End If
            With NamesRec
                .Filter = "Full_Name LIKE '" & LCase(Me.txtSearch.Text) & "*' Or Id_Number LIKE '" & LCase(Me.txtSearch.Text) & "*'"
                If .EOF Then
                    lblAccName.Caption = ""
                    lblAccNumber.Caption = ""
                Else
                    lblAccName.Caption = .Fields("Full_Name").Value
                    lblAccNumber.Caption = .Fields("Id_Number").Value
                End If
            End With
        
        Exit Sub

    Else
            
        If Me.txtSearch.Text = "" Then
            Call Form_Load
        End If
                
            DepRec.Filter = "Full_Name LIKE '" & LCase(Me.txtSearch.Text) & "*' Or Id_Number LIKE '" & LCase(Me.txtSearch.Text) & "*'"
                        
            If DepRec.EOF = True Then
                Call DepositClear
            Else
                Call DepositClear
                Call DepositDisplay
            End If
    End If
End Sub
