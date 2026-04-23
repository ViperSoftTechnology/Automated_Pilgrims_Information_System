VERSION 5.00
Begin VB.Form frmPilgrimsReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "PILGRIMS REPORT"
   ClientHeight    =   2475
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4800
   Icon            =   "frmIndCusReport.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2475
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Left            =   1440
      MouseIcon       =   "frmIndCusReport.frx":0442
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1920
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00004080&
      Caption         =   "Select/Enter Year Of Pilgrimage"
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
      TabIndex        =   0
      Top             =   720
      Width           =   4815
      Begin VB.ComboBox CboYear 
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
         MouseIcon       =   "frmIndCusReport.frx":074C
         MousePointer    =   99  'Custom
         TabIndex        =   3
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Year of Pilgrimage:"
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
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000007&
      Height          =   975
      Left            =   -480
      Top             =   1680
      Width           =   5295
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Full Payment (Pilgrims For The Year)"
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
Attribute VB_Name = "frmPilgrimsReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CboYear_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub cmdPreview_Click()
    On Error Resume Next
    Dim M As ADODB.Recordset
    Dim F As ADODB.Recordset
    Dim T As ADODB.Recordset
    
    Set M = New ADODB.Recordset
    Set F = New ADODB.Recordset
    Set T = New ADODB.Recordset
    
    If CboYear.Text = "" Then
        MsgBox "Select/Enter Year Of Pilgrimage For Processing. Thank You", vbInformation + vbOKOnly, "EMPTY FIELD"
        CboYear.SetFocus
        Exit Sub
    Else
        AccRec.Filter = ""
        AccRec.Filter = "Year_Of_Pilgrimage = '" & Me.CboYear.Text & "'"
        DataEnvironment1.rsCmdPilgrims.Filter = "Year_Of_Pilgrimage = '" & Me.CboYear.Text & "'"
        
        M.Open "select count(Gender) from Customers where Gender = 'MALE' And Payment_Status = 'FULL PAYMENT'", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
        F.Open "select count(Gender) from Customers where Gender = 'FEMALE' And Payment_Status = 'FULL PAYMENT'", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
        T.Open "select count(Id_Number) from Customers where Payment_Status = 'FULL PAYMENT'", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
        
        RptPilgrims.Sections("section5").Controls("lblMales").Caption = M.Fields(0).Value
        RptPilgrims.Sections("section5").Controls("lblFemales").Caption = F.Fields(0).Value
        RptPilgrims.Sections("section5").Controls("lblTotal").Caption = T.Fields(0).Value
        
        
        RptPilgrims.Refresh
        RptPilgrims.Show 1
        
        M.Close
        F.Close
        T.Close
        Set M = Nothing
        Set F = Nothing
        Set T = Nothing
    End If
    MDIFrmAccount.StatusBar1.Panels(4).Text = "FULL PAYMENT (PILGRIMS FOR THE YEAR)"
End Sub

Private Sub Form_Load()
    On Error Resume Next
    Connect
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "select Distinct(Year_Of_Pilgrimage) from Customers where Year_Of_Pilgrimage <> 'N/A'", Cnn, 3, 2
    Do Until rs.EOF
        CboYear.AddItem rs!Year_Of_Pilgrimage
        rs.MoveNext
    Loop
    
    rs.Close
    Set rs = Nothing
End Sub
