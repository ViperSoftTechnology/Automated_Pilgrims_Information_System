VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmAccount 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "PILGRIMS' INFORMATION FORM"
   ClientHeight    =   7905
   ClientLeft      =   180
   ClientTop       =   300
   ClientWidth     =   12030
   Icon            =   "FrmAccount.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7905
   ScaleWidth      =   12030
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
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
      TabIndex        =   36
      Top             =   6480
      Width           =   4935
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
         MouseIcon       =   "FrmAccount.frx":0442
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":074C
         Style           =   1  'Graphical
         TabIndex        =   40
         ToolTipText     =   "Move To First Record"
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
         MouseIcon       =   "FrmAccount.frx":0CE0
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":0FEA
         Style           =   1  'Graphical
         TabIndex        =   39
         ToolTipText     =   "Move To Next Record"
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
         MouseIcon       =   "FrmAccount.frx":1567
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":1871
         Style           =   1  'Graphical
         TabIndex        =   38
         ToolTipText     =   "Move To Previous Record"
         Top             =   360
         Width           =   1095
      End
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
         MouseIcon       =   "FrmAccount.frx":1DF8
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":2102
         Style           =   1  'Graphical
         TabIndex        =   37
         ToolTipText     =   "Move To Last Record"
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
      TabIndex        =   27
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
         TabIndex        =   28
         Top             =   240
         Width           =   3735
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
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   120
         TabIndex        =   29
         Top             =   240
         Width           =   1965
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   11520
      Top             =   240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00400000&
      Caption         =   "PILGRIMS' INFORMATION"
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
      Height          =   4695
      Left            =   0
      TabIndex        =   10
      Top             =   1560
      Width           =   12015
      Begin VB.TextBox txtHouseAddress 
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
         Left            =   1920
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   4080
         Width           =   7095
      End
      Begin VB.TextBox txtFullName 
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
         Left            =   1920
         TabIndex        =   1
         Top             =   960
         Width           =   7095
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00400000&
         Caption         =   "PILGRIM'S PICTURE"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   2895
         Left            =   9480
         TabIndex        =   23
         Top             =   360
         Width           =   2055
         Begin VB.CommandButton CmdLoad 
            Caption         =   "Upload Picture"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MouseIcon       =   "FrmAccount.frx":26A1
            MousePointer    =   99  'Custom
            TabIndex        =   25
            ToolTipText     =   "Load Account Holder's Picture"
            Top             =   1920
            Width           =   1815
         End
         Begin VB.CommandButton cmdDelPic 
            Caption         =   "Delete Picture"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            MouseIcon       =   "FrmAccount.frx":29AB
            MousePointer    =   99  'Custom
            TabIndex        =   24
            ToolTipText     =   "Delete Student's Picture"
            Top             =   2400
            Width           =   1575
         End
         Begin VB.Image ImgPicture 
            BorderStyle     =   1  'Fixed Single
            Height          =   1455
            Left            =   120
            Stretch         =   -1  'True
            Top             =   360
            Width           =   1815
         End
      End
      Begin VB.ComboBox CboGender 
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
         Left            =   1920
         MouseIcon       =   "FrmAccount.frx":2CB5
         MousePointer    =   99  'Custom
         TabIndex        =   2
         Top             =   1440
         Width           =   1335
      End
      Begin VB.TextBox TxtPostalAddress 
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
         Left            =   1920
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Top             =   3600
         Width           =   7095
      End
      Begin VB.TextBox TxtPhone 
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
         Left            =   1920
         TabIndex        =   4
         Top             =   3120
         Width           =   5055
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
         Left            =   8760
         TabIndex        =   30
         Top             =   480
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
         MouseIcon       =   "FrmAccount.frx":2FBF
         CalendarBackColor=   49152
         CalendarTitleForeColor=   255
         Format          =   95223809
         CurrentDate     =   40731
      End
      Begin VB.Label lblRemBal 
         BackColor       =   &H8000000A&
         BorderStyle     =   1  'Fixed Single
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "#,##0.00"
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
         ForeColor       =   &H000000FF&
         Height          =   345
         Left            =   6960
         TabIndex        =   42
         Top             =   1920
         Width           =   2055
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "REMAINING BALANCE (GH¢) :"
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
         Left            =   4200
         TabIndex        =   41
         Top             =   1920
         Width           =   2655
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "YEAR OF PILGRIMAGE :"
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
         Left            =   5400
         TabIndex        =   35
         Top             =   2400
         Width           =   2175
      End
      Begin VB.Label lblYear 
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
         Left            =   7680
         TabIndex        =   34
         Top             =   2400
         Width           =   1335
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "PAYMENT STATUS :"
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
         TabIndex        =   33
         Top             =   2400
         Width           =   1695
      End
      Begin VB.Label lblStatus 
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
         Left            =   1920
         TabIndex        =   32
         Top             =   2400
         Width           =   2655
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "HOUSE ADDRESS :"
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
         TabIndex        =   31
         Top             =   4080
         Width           =   1695
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "FULL NAME :"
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
         Left            =   360
         TabIndex        =   20
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label LblIDNumber 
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
         Left            =   1920
         TabIndex        =   0
         Top             =   480
         Width           =   2175
      End
      Begin VB.Label LblDate 
         BackColor       =   &H8000000A&
         BorderStyle     =   1  'Fixed Single
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "d MMMM, yyyy"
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
         Left            =   6960
         TabIndex        =   18
         Top             =   480
         Width           =   1815
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "DATE :"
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
         Left            =   5640
         TabIndex        =   16
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "GENDER :"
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
         Left            =   840
         TabIndex        =   15
         Top             =   1440
         Width           =   975
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ADDRESS :"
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
         Left            =   480
         TabIndex        =   14
         Top             =   3600
         Width           =   1335
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL AMOUNT (GH¢) :"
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
         Left            =   4560
         TabIndex        =   13
         Top             =   1440
         Width           =   2295
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "PHONE NUMBER :"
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
         TabIndex        =   12
         Top             =   3120
         Width           =   1575
      End
      Begin VB.Label LblBalance 
         BackColor       =   &H8000000A&
         BorderStyle     =   1  'Fixed Single
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "#,##0.00"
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
         Height          =   345
         Left            =   6960
         TabIndex        =   3
         Top             =   1440
         Width           =   2055
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ID NUMBER :"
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
         TabIndex        =   11
         Top             =   480
         Width           =   1575
      End
   End
   Begin VB.Frame Frame1 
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
      Left            =   7080
      TabIndex        =   7
      Top             =   6480
      Width           =   4935
      Begin VB.CommandButton cmdedit 
         Caption         =   "&Edit"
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
         MouseIcon       =   "FrmAccount.frx":32D9
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":35E3
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CmdSave 
         Caption         =   "&Save"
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
         MouseIcon       =   "FrmAccount.frx":4225
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":452F
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CmdDelete 
         Caption         =   "&Delete"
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
         MouseIcon       =   "FrmAccount.frx":4B99
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":4EA3
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Delete Selected Row's Records"
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CmdAdd 
         Caption         =   "&Add New"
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
         MouseIcon       =   "FrmAccount.frx":5423
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":572D
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Add New Record"
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Image Image4 
      Height          =   855
      Left            =   0
      Picture         =   "FrmAccount.frx":5D97
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "PILGRIMS' INFORMATION FORM"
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
      Left            =   2880
      TabIndex        =   22
      Top             =   240
      Width           =   6135
   End
   Begin VB.Image Image2 
      Height          =   900
      Left            =   0
      Picture         =   "FrmAccount.frx":78B5
      Stretch         =   -1  'True
      Top             =   0
      Width           =   12720
   End
   Begin VB.Label lblSign 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   7920
      TabIndex        =   19
      Top             =   9480
      Width           =   1575
   End
   Begin VB.Label LblImg 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   5880
      TabIndex        =   17
      Top             =   9480
      Width           =   1575
   End
   Begin VB.Line Line1 
      BorderStyle     =   2  'Dash
      X1              =   0
      X2              =   12000
      Y1              =   6360
      Y2              =   6360
   End
   Begin VB.Image Image3 
      Height          =   7620
      Left            =   0
      Picture         =   "FrmAccount.frx":8852
      Stretch         =   -1  'True
      Top             =   840
      Width           =   12720
   End
End
Attribute VB_Name = "FrmAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim Qs, Qs1 As New ADODB.Recordset

Private Sub CboGender_DropDown()
    On Error Resume Next
    CboGender.Clear
    CboGender.AddItem "MALE"
    CboGender.AddItem "FEMALE"
End Sub

Private Sub CboGender_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    KeyAscii = 0
End Sub

Private Sub CmdAdd_Click()
    On Error Resume Next
    
    If CmdAdd.Caption = "&Add New" Then
        AccountClear
        AutoNum
        txtFullName.SetFocus
        CmdAdd.Caption = "&Cancel"
        ImgPicture.Picture = LoadPicture("")
        lblDate.Caption = Date
        AccountConEnable
        
        CmdAdd.ToolTipText = "Cancel New Entry"
        CmdFirst.Enabled = False
        CmdLast.Enabled = False
        CmdNext.Enabled = False
        CmdPrevious.Enabled = False
        cmdedit.Enabled = False
        CmdDelete.Enabled = False
        If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
            cmdDelPic.Enabled = False
        End If
    Else
        AccountClear
        ImgPicture.Picture = LoadPicture("")
        AccountDisplay
        AccountConDisable
        CmdAdd.Caption = "&Add New"
        CmdAdd.ToolTipText = "Add New Record"
        
        CmdFirst.Enabled = True
        CmdLast.Enabled = True
        CmdNext.Enabled = True
        CmdPrevious.Enabled = True
        cmdedit.Enabled = True
        CmdDelete.Enabled = True
        
            If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                cmdedit.Enabled = False
                CmdDelete.Enabled = False
            End If
            
    End If

End Sub

Private Sub CmdDelete_Click()
    On Error Resume Next
    Dim fso As New FileSystemObject
    Dim query, Pic As String
    
    Pic = App.Path & "\Pictures\" & AccRec!Picture
    
    query = "ARE YOU SURE YOU WANT TO DELETE THIS PILGRIM'S INFORMATION?"
    If AccRec.EOF Then
        MsgBox "No More Records To Delete,Add New Records", vbInformation + vbOKOnly, "NO MORE RECORDS"
        Exit Sub
    ElseIf MsgBox(query, vbQuestion + vbYesNoCancel + vbDefaultButton2, "DELETE?") = vbYes Then
        AccRec.Delete
        Cnn.Execute "Delete * From Deposit Where Id_Number = '" & LblIDNumber.Caption & "'"
        fso.DeleteFile Pic, True
        Set fso = Nothing
        MsgBox "Pilgrim's Information Deleted Successfully", vbInformation + vbOKOnly, "DELETED"
        If AccRec.RecordCount = 0 Then
            AccountClear
        End If
        AccRec.MoveFirst
        AccountDisplay
    End If
End Sub

Private Sub cmdDelPic_Click()
    On Error Resume Next
    If cmdDelPic.Caption = "Delete Picture" Then
        ImgPicture.Picture = LoadPicture("")
        cmdDelPic.Caption = "Cancel"
        cmdDelPic.ToolTipText = "Cancel Delete"
    Else
        ImgPicture.Picture = LoadPicture(App.Path & "\Pictures\" & AccRec!Picture)
        cmdDelPic.Caption = "Delete Picture"
        cmdDelPic.ToolTipText = "Delete Pilgrim's Picture"
    End If
End Sub

Private Sub cmdedit_Click()
    On Error Resume Next
    If cmdedit.Caption = "&Edit" Then
        
        txtFullName.SetFocus
        cmdedit.Caption = "Cancel"
            
        Call AccountConEnable
        CmdFirst.Enabled = False
        CmdLast.Enabled = False
        CmdNext.Enabled = False
        CmdPrevious.Enabled = False
        CmdAdd.Enabled = False
        CmdDelete.Enabled = False
        If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
            cmdDelPic.Enabled = False
        End If
    Else
        AccountDisplay
        
        cmdedit.Caption = "&Edit"
        Call AccountConDisable
        CmdFirst.Enabled = True
        CmdLast.Enabled = True
        CmdNext.Enabled = True
        CmdPrevious.Enabled = True
        CmdAdd.Enabled = True
        CmdDelete.Enabled = True
        
    End If
    
End Sub

Private Sub CmdFirst_Click()
    On Error GoTo dem
    AccRec.MoveFirst
    AccountDisplay
dem:
    Exit Sub
End Sub

Private Sub CmdLast_Click()
    On Error GoTo dem
    AccRec.MoveLast
    AccountDisplay
dem:
    Exit Sub
End Sub

Private Sub CmdLoad_Click()
    On Error Resume Next
    With CommonDialog1
        .Filter = "Picture Files |*.bmp;*.wmf;*.jpg;*.gif;*.dat;*.pcx;*.psd;*.png"
        .CancelError = True
        .ShowOpen
            If Err Then
                Exit Sub
            Else
                ImgPicture.Picture = LoadPicture(.FileTitle)
            End If
    End With
End Sub

Private Sub CmdNext_Click()
    On Error GoTo dem
    With AccRec
        .MoveNext
        AccountDisplay
        If .EOF Then
            .MoveLast
            AccountDisplay
            MsgBox "End Of File ,No Records Available", vbInformation, "END OF RECORDS"
        End If
    End With
dem:
    Exit Sub
End Sub

Private Sub CmdPrevious_Click()
    On Error GoTo dem
    With AccRec
        .MovePrevious
        AccountDisplay
        If .BOF Then
            .MoveFirst
            AccountDisplay
            MsgBox "Begining Of File ,No Records Available", vbInformation, "BEGINING OF RECORDS"
        End If
    End With
dem:
    Exit Sub
End Sub

Private Sub CmdSave_Click()
    On Error Resume Next
        If CmdAdd.Caption = "&Cancel" Then
            Call AccountSave
            
            Cnn.Execute "Update Customers Set Picture = '" & CommonDialog1.FileTitle & "' Where Id_Number = '" & LblIDNumber.Caption & "'"
            
            MsgBox "Information Successfully Saved", vbInformation, "Record Saved"
            
            Call AccountConDisable
            CmdFirst.Enabled = True
            CmdLast.Enabled = True
            CmdNext.Enabled = True
            CmdPrevious.Enabled = True
            cmdedit.Enabled = True
            CmdDelete.Enabled = True
            
            CmdAdd.Caption = "&Add New"
            
            CommonDialog1.FileTitle = ""
            Exit Sub
        ElseIf cmdedit.Caption = "Cancel" Then
            Call AccountUpdate
            
            If CommonDialog1.FileTitle <> "" Then
                Cnn.Execute "Update Customers Set Picture = '" & CommonDialog1.FileTitle & "' Where Id_Number = '" & LblIDNumber.Caption & "'"
            End If
            
            MsgBox "Information Successfully Edited", vbInformation, "Record Edited"
            
            If cmdDelPic.Caption = "Cancel" Then
                Dim fso As New FileSystemObject
                Dim Old As String
                
                Old = App.Path & "\Pictures\" & AccRec!Picture
                fso.DeleteFile Old, True
                
                Cnn.Execute "Update Customers Set Picture = '' Where Id_Number = '" & LblIDNumber.Caption & "'"
                AccRec.Requery
                
                AccRec!Picture = ""
                AccRec.Update
                
                Set fso = Nothing
                cmdDelPic.Caption = "Delete Picture"
                ImgPicture.Picture = LoadPicture(App.Path & "\Pictures\NoPicture.jpg")
            End If
            
            Call AccountConDisable
            CmdFirst.Enabled = True
            CmdLast.Enabled = True
            CmdNext.Enabled = True
            CmdPrevious.Enabled = True
            CmdAdd.Enabled = True
            CmdDelete.Enabled = True
            CommonDialog1.FileTitle = ""
            
            cmdedit.Caption = "&Edit"
            
        End If
End Sub

Private Sub AutoNum()
On Error Resume Next
' **Generate Autonumber** '
  Set Qs = New ADODB.Recordset
  Set Qs1 = New ADODB.Recordset
    Qs.Open "select Max(ID_Number) from Customers", Cnn, 3, 2
    Qs1.Open "select * from Customers", Cnn, 3, 2
    With Qs
        If Qs1.RecordCount = 0 Then
            LblIDNumber.Caption = "HE001"
        Else
            If Mid(.Fields(0).Value, 3) >= 99 Then
                LblIDNumber.Caption = "HE" & Mid(.Fields(0).Value, 3) + 1
            ElseIf Mid(.Fields(0).Value, 3) >= 9 Then
                LblIDNumber.Caption = "HE0" & Mid(.Fields(0).Value, 3) + 1
            Else
                LblIDNumber.Caption = "HE00" & Mid(.Fields(0).Value, 3) + 1
            End If
        End If
        
        Qs.Close
        Set Qs = Nothing
        Qs1.Close
        Set Qs1 = Nothing
    End With
        
End Sub

Private Sub DTPicker2_Change()
    On Error Resume Next
    
    If DTPicker2.Value > Date Then
        MsgBox "Date Enrolled cannot be a future Date. Adjust accordingly.", vbOKOnly + vbExclamation, "DATE ERROR"
        DTPicker2.Value = Date
        Exit Sub
    Else
        lblDate.Caption = DTPicker2.Value
    End If
End Sub

Private Sub Form_Activate()
    On Error Resume Next
    Connect
    AccountDisplay
    AccountConDisable
    
    MDIFrmAccount.StatusBar1.Panels(4).Text = "PILGRIMS INFORMATION"
End Sub

Private Sub Form_Load()
    On Error Resume Next
    Connect
    AccountDisplay
    AccountConDisable
    
    MDIFrmAccount.StatusBar1.Panels(4).Text = "PILGRIMS INFORMATION"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    
    MDIFrmAccount.StatusBar1.Panels(4).Text = ""
End Sub

Private Sub LblBalance_Change()
    On Error Resume Next
    LblBalance.Caption = Format(LblBalance.Caption, "#,###0.00")
End Sub

Private Sub lblDate_Change()
    On Error Resume Next
    lblDate.Caption = Format(lblDate.Caption, "dd-mmm-yyyy")
End Sub

Private Sub lblRemBal_Change()
    On Error Resume Next
    lblRemBal.Caption = Format(lblRemBal.Caption, "#,###0.00")
End Sub

Private Sub lblStatus_Change()
    On Error Resume Next
    If lblStatus.Caption = "N/A" Then
        lblStatus.ForeColor = &HFF&
    ElseIf lblStatus.Caption = "PART PAYMENT" Then
        lblStatus.ForeColor = &HFFFF&
    Else
        lblStatus.ForeColor = &H8000&
    End If
End Sub

Private Sub lblYear_Change()
    On Error Resume Next
    If lblYear.Caption = "N/A" Then
        lblYear.ForeColor = &HFF&
    Else
        lblYear.ForeColor = &H8000&
    End If
End Sub

Private Sub txtHouseAddress_LostFocus()
    On Error Resume Next
    txtFullName.SetFocus
End Sub

Private Sub txtSearch_Change()
    On Error Resume Next
    
    If Me.txtSearch.Text = "" Then
        Connect
        AccountDisplay
    End If
        AccRec.Filter = "Full_Name LIKE '" & LCase(Me.txtSearch.Text) & "*' Or ID_Number LIKE '" & LCase(Me.txtSearch.Text) & "*'"
        If AccRec.EOF Then
            Call AccountClear
            ImgPicture.Picture = LoadPicture("")
        Else
            Call AccountClear
            Call AccountDisplay
        End If
            
End Sub
