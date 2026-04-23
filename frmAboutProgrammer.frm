VERSION 5.00
Begin VB.Form frmAboutProgrammer 
   BackColor       =   &H00004000&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ABOUT THE PROGRAMMER"
   ClientHeight    =   2775
   ClientLeft      =   2340
   ClientTop       =   1935
   ClientWidth     =   7350
   ClipControls    =   0   'False
   Icon            =   "frmAboutProgrammer.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1915.354
   ScaleMode       =   0  'User
   ScaleWidth      =   6902.03
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "FB: Facebook.com/ViperSoft Technology"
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
      Left            =   3840
      TabIndex        =   6
      Top             =   2040
      Width           =   3375
   End
   Begin VB.Line Line2 
      BorderWidth     =   2
      X1              =   3493.272
      X2              =   6873.858
      Y1              =   1076.74
      Y2              =   1076.74
   End
   Begin VB.Line Line3 
      BorderWidth     =   2
      X1              =   0
      X2              =   3493.272
      Y1              =   1076.74
      Y2              =   1076.74
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   3493.272
      X2              =   3493.272
      Y1              =   0
      Y2              =   1905.001
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "E-mail: vipersofttechnology@gmail.com"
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
      Left            =   3840
      TabIndex        =   4
      Top             =   1680
      Width           =   3375
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   $"frmAboutProgrammer.frx":0442
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   4080
      TabIndex        =   3
      Top             =   120
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   $"frmAboutProgrammer.frx":04D4
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   120
      TabIndex        =   2
      Top             =   1680
      Width           =   3735
   End
   Begin VB.Image Image3 
      Height          =   975
      Left            =   360
      Picture         =   "frmAboutProgrammer.frx":0570
      Stretch         =   -1  'True
      Top             =   120
      Width           =   3015
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Technology at its Best!!!"
      BeginProperty Font 
         Name            =   "Lucida Bright"
         Size            =   9.75
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   1200
      Width           =   3375
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Website: www.iconceptsgh.com/vipersoft"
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
      Left            =   3840
      TabIndex        =   0
      Top             =   2400
      Width           =   3375
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2775
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   7335
   End
End
Attribute VB_Name = "frmAboutProgrammer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Timer1_Timer()
    On Error Resume Next
    
    If lblV.Visible = False Then
    lblV.Visible = True
    ElseIf lblE.Visible = False Then
    lblE.Visible = True
    ElseIf lblN.Visible = False Then
    lblN.Visible = True
    ElseIf lblO.Visible = False Then
    lblO.Visible = True
    ElseIf lblM.Visible = False Then
    lblM.Visible = True
    ElseIf lblD.Visible = False Then
    lblD.Visible = True
    ElseIf lblE2.Visible = False Then
    lblE2.Visible = True
    ElseIf lblV2.Visible = False Then
    lblV2.Visible = True
    ElseIf lblI.Visible = False Then
    lblI.Visible = True
    ElseIf lblP.Visible = False Then
    lblP.Visible = True
    ElseIf lblE3.Visible = False Then
    lblE3.Visible = True
    ElseIf lblR.Visible = False Then
    lblR.Visible = True
    Else
    lblV.Visible = False
    lblE.Visible = False
    lblN.Visible = False
    lblO.Visible = False
    lblM.Visible = False
    lblD.Visible = False
    lblE2.Visible = False
    lblV2.Visible = False
    lblI.Visible = False
    lblP.Visible = False
    lblE3.Visible = False
    lblR.Visible = False
    End If
End Sub
