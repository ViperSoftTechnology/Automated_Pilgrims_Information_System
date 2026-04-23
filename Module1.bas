Attribute VB_Name = "Module1"
Option Explicit
Public Counter1 As Integer
Public Cnn As New ADODB.Connection
Public AccRec As ADODB.Recordset
Public DepRec As ADODB.Recordset
Public LoginRec As New ADODB.Recordset
Public MinBalRec As ADODB.Recordset
Public NamesRec As ADODB.Recordset

Sub Main()
    On Error Resume Next
    frmSplash.Show 1
End Sub

Sub Connect()
    On Error Resume Next
    
    Set Cnn = New ADODB.Connection
    Set AccRec = New ADODB.Recordset
    Set DepRec = New ADODB.Recordset
    Set LoginRec = New ADODB.Recordset
    Set MinBalRec = New ADODB.Recordset
    Set NamesRec = New ADODB.Recordset
    
    With Cnn
        .CursorLocation = adUseClient
        .Mode = adModeReadWrite
        .Open "PROVIDER = Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\KIM.mdb;Jet OLEDB:Database Password=shadowwalker4316"
    End With
    
    
    AccRec.Open "select * from customers", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    DepRec.Open "select * from deposit", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    LoginRec.Open "select * from login", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    MinBalRec.Open "select * from Amount_Payable", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    NamesRec.Open "select * from customers where Payment_Status <> 'FULL PAYMENT'", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
End Sub

Sub AccountSave()
    On Error Resume Next
    Dim fso As New FileSystemObject
    Dim Pic, Des As String
    
    Pic = FrmAccount.CommonDialog1.FileTitle
    Des = App.Path & "\Pictures\"
    
    fso.CopyFile Pic, Des, True
    Set fso = Nothing
    
    With AccRec
        .AddNew
        !Id_Number = FrmAccount.LblIDNumber.Caption
        !Full_Name = FrmAccount.txtFullName.Text
        !Phone_Number = FrmAccount.TxtPhone.Text
        !House_Address = FrmAccount.txtHouseAddress.Text
        !Postal_Address = FrmAccount.TxtPostalAddress.Text
        !Gender = FrmAccount.CboGender.Text
        !Date_Enrolled = FrmAccount.lblDate.Caption
        !Picture = FrmAccount.CommonDialog1.FileTitle
        !Payment_Status = "N/A"
        !Year_Of_Pilgrimage = "N/A"
        .Update
    End With
End Sub

Sub DepositSave()
    On Error Resume Next
    With DepRec
        .AddNew
        !Payment_Id = FrmDeposit.lblTransId.Caption
        !Id_Number = FrmDeposit.lblAccNumber.Caption
        !Remarks = FrmDeposit.txtDescription.Text
        !Paid_In_by = FrmDeposit.txtPaidInBy.Text
        !Cheque_Number = FrmDeposit.txtChequeNumber.Text
        !Mode_Of_Deposit = FrmDeposit.lblMode.Caption
        !Full_Name = FrmDeposit.lblAccName.Caption
        !Date_of_Payment = FrmDeposit.lblDate.Caption
        !Time_of_Payment = FrmDeposit.lblTime.Caption
        !Amount = FrmDeposit.TxtAmount.Text
        !Receipt_Number = FrmDeposit.txtReceiptNumber.Text
        .Update
    End With
End Sub

Sub DepositClear()
    On Error Resume Next
        FrmDeposit.lblTransId.Caption = ""
        FrmDeposit.lblAccNumber.Caption = ""
        FrmDeposit.txtDescription.Text = ""
        FrmDeposit.txtPaidInBy.Text = ""
        FrmDeposit.txtChequeNumber.Text = ""
        FrmDeposit.lblMode.Caption = ""
        FrmDeposit.lblAccName.Caption = ""
        FrmDeposit.TxtAmount.Text = ""
        FrmDeposit.txtReceiptNumber.Text = ""
End Sub

Sub DepositDisplay()
    On Error Resume Next
    With DepRec
        FrmDeposit.lblTransId.Caption = !Payment_Id
        FrmDeposit.lblAccNumber.Caption = !Id_Number
        FrmDeposit.txtDescription.Text = !Remarks
        FrmDeposit.txtPaidInBy.Text = !Paid_In_by
        FrmDeposit.txtChequeNumber.Text = !Cheque_Number
        FrmDeposit.lblMode.Caption = !Mode_Of_Deposit
        FrmDeposit.lblAccName.Caption = !Full_Name
        FrmDeposit.lblDate.Caption = !Date_of_Payment
        FrmDeposit.lblTime.Caption = !Time_of_Payment
        FrmDeposit.TxtAmount.Text = !Amount
        FrmDeposit.txtReceiptNumber.Text = !Receipt_Number
    End With
End Sub

Sub DepositConEnable()
    On Error Resume Next
        FrmDeposit.txtDescription.Locked = False
        FrmDeposit.txtPaidInBy.Locked = False
        FrmDeposit.txtChequeNumber.Locked = False
        FrmDeposit.TxtAmount.Locked = False
        FrmDeposit.txtReceiptNumber.Locked = False
        FrmDeposit.DTPicker2.Enabled = True
End Sub

Sub DepositConDisable()
    On Error Resume Next
        FrmDeposit.txtDescription.Locked = True
        FrmDeposit.txtPaidInBy.Locked = True
        FrmDeposit.txtChequeNumber.Locked = True
        FrmDeposit.TxtAmount.Locked = True
        FrmDeposit.txtReceiptNumber.Locked = True
        FrmDeposit.DTPicker2.Enabled = False
End Sub

Sub AccountUpdate()
    On Error Resume Next
    Dim fso As New FileSystemObject
    Dim Pic, Des As String
    Dim Old As String
    
    Pic = FrmAccount.CommonDialog1.FileTitle
    Des = App.Path & "\Pictures\"
    Old = App.Path & "\Pictures\" & AccRec!Picture
    
    If FrmAccount.CommonDialog1.FileTitle <> "" Then
        fso.DeleteFile Old, True
        fso.CopyFile Pic, Des, True
        Set fso = Nothing
    End If
    
    With AccRec
        !Id_Number = FrmAccount.LblIDNumber.Caption
        !Full_Name = FrmAccount.txtFullName.Text
        !Phone_Number = FrmAccount.TxtPhone.Text
        !House_Address = FrmAccount.txtHouseAddress.Text
        !Postal_Address = FrmAccount.TxtPostalAddress.Text
        !Gender = FrmAccount.CboGender.Text
        !Date_Enrolled = FrmAccount.lblDate.Caption
        If FrmAccount.CommonDialog1.FileTitle <> "" Then
            !Picture = FrmAccount.CommonDialog1.FileTitle
        End If
        .Update
    End With
End Sub

Sub AccountDisplay()
    On Error Resume Next
    With AccRec
        FrmAccount.LblIDNumber.Caption = !Id_Number
        FrmAccount.txtFullName.Text = !Full_Name
        FrmAccount.TxtPhone.Text = !Phone_Number
        FrmAccount.txtHouseAddress.Text = !House_Address
        FrmAccount.TxtPostalAddress.Text = !Postal_Address
        FrmAccount.CboGender.Text = !Gender
        FrmAccount.lblDate.Caption = !Date_Enrolled
        FrmAccount.LblBalance.Caption = !Current_Balance
        FrmAccount.lblStatus.Caption = !Payment_Status
        FrmAccount.lblYear.Caption = !Year_Of_Pilgrimage
        FrmAccount.lblRemBal.Caption = !Remaining_Balance
        If !Picture <> "" Then
            FrmAccount.ImgPicture.Picture = LoadPicture(App.Path & "\Pictures\" & !Picture)
        Else
            FrmAccount.ImgPicture.Picture = LoadPicture(App.Path & "\Pictures\NoPicture.jpg")
        End If
    End With
End Sub

Sub AccountClear()
    On Error Resume Next
        FrmAccount.LblIDNumber.Caption = ""
        FrmAccount.txtFullName.Text = ""
        FrmAccount.TxtPhone.Text = ""
        FrmAccount.txtHouseAddress.Text = ""
        FrmAccount.TxtPostalAddress.Text = ""
        FrmAccount.CboGender.Text = ""
        FrmAccount.lblDate.Caption = ""
        FrmAccount.LblBalance.Caption = ""
        FrmAccount.lblStatus.Caption = ""
        FrmAccount.lblYear.Caption = ""
        FrmAccount.lblRemBal.Caption = ""
End Sub

Sub AccountConEnable()
    On Error Resume Next
        FrmAccount.txtFullName.Locked = False
        FrmAccount.TxtPhone.Locked = False
        FrmAccount.DTPicker2.Enabled = True
        FrmAccount.txtHouseAddress.Locked = False
        FrmAccount.TxtPostalAddress.Locked = False
        FrmAccount.CboGender.Locked = False
        FrmAccount.CmdLoad.Enabled = True
        FrmAccount.cmdDelPic.Enabled = True
End Sub

Sub AccountConDisable()
    On Error Resume Next
        FrmAccount.txtFullName.Locked = True
        FrmAccount.TxtPhone.Locked = True
        FrmAccount.DTPicker2.Enabled = False
        FrmAccount.txtHouseAddress.Locked = True
        FrmAccount.TxtPostalAddress.Locked = True
        FrmAccount.CboGender.Locked = True
        FrmAccount.CmdLoad.Enabled = False
        FrmAccount.cmdDelPic.Enabled = False
End Sub

Sub DepTransId()
    If DepRec.RecordCount = 0 Then
        FrmDeposit.lblTransId.Caption = "TRANS1"
    Else
        FrmDeposit.lblTransId.Caption = "TRANS" & DepRec.RecordCount + 1
    End If
End Sub

Sub TotalAmount()
    Set frmEdit.txtMinBalance.DataSource = MinBalRec
    frmEdit.txtMinBalance.DataField = "Amount"
    
    Set frmEdit.lblDate.DataSource = MinBalRec
    frmEdit.lblDate.DataField = "Dead_Line"
End Sub

Sub Billboard()
    MDIFrmAccount.Timer1.Enabled = True
    
    Counter1 = Counter1 + 1
    If Counter1 = 1 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img0.jpg")
    ElseIf Counter1 = 3 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img1.jpg")
    ElseIf Counter1 = 5 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img2.jpg")
    ElseIf Counter1 = 7 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img3.jpg")
    ElseIf Counter1 = 9 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img4.jpg")
    ElseIf Counter1 = 11 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img5.jpg")
    ElseIf Counter1 = 13 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img6.jpg")
    ElseIf Counter1 = 15 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img7.jpg")
    ElseIf Counter1 = 17 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img8.jpg")
    ElseIf Counter1 = 19 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img9.jpg")
    ElseIf Counter1 = 21 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img10.jpg")
    ElseIf Counter1 = 23 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img11.jpg")
    ElseIf Counter1 = 25 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img12.jpg")
    ElseIf Counter1 = 27 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img13.jpg")
    ElseIf Counter1 = 29 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img14.jpg")
    ElseIf Counter1 = 31 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img15.jpg")
    ElseIf Counter1 = 33 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img16.jpg")
    ElseIf Counter1 = 35 Then
        Counter1 = 0
    End If
End Sub
