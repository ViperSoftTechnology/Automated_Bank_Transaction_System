Attribute VB_Name = "Module1"
Option Explicit
Public Counter1 As Integer
Public Cnn As ADODB.Connection
Public AccRec As ADODB.Recordset
Public DepRec As ADODB.Recordset
Public WithRec As ADODB.Recordset
Public LoginRec As ADODB.Recordset
Public Loan90DaysRec As ADODB.Recordset
Public Loan6MonthsRec As ADODB.Recordset
Public Loan1YearRec As ADODB.Recordset
Public Loan2YearsRec As ADODB.Recordset
Public Loan3YearsRec As ADODB.Recordset
Public Fixed90DaysRec As ADODB.Recordset
Public Fixed6MonthsRec As ADODB.Recordset
Public Fixed1YearRec As ADODB.Recordset
Public Fixed2YearsRec As ADODB.Recordset
Public Fixed3YearsRec As ADODB.Recordset
Public CurAccChargesRec As ADODB.Recordset
Public SavAccInterestRec As ADODB.Recordset
Public OverTimeChargesRec As ADODB.Recordset
Public ImmatureChargesRec As ADODB.Recordset
Public LoanPaymentRec As ADODB.Recordset
Public FixedDepWithRec As ADODB.Recordset
Public LoanRec As ADODB.Recordset
Public FixedDepositRec As ADODB.Recordset
Public MinBalRec As ADODB.Recordset
Public MaxLoanRec As ADODB.Recordset
Public MaxAccRec As ADODB.Recordset
Public MaxFixedRec As ADODB.Recordset

Sub Main()
    'detects if application is already open
    If App.PrevInstance = True Then
        MsgBox "The Application Is Already Open !!!", vbOKOnly + vbInformation, "AUTOMATED BANK TRANSACTION SYSTEM"
        End
    End If
    frmSplash.Show
End Sub


Sub Connect()
    On Error Resume Next
    
    Set Cnn = New ADODB.Connection
    Set AccRec = New ADODB.Recordset
    Set DepRec = New ADODB.Recordset
    Set WithRec = New ADODB.Recordset
    Set LoginRec = New ADODB.Recordset
    Set Loan90DaysRec = New ADODB.Recordset
    Set Loan6MonthsRec = New ADODB.Recordset
    Set Loan1YearRec = New ADODB.Recordset
    Set Loan2YearsRec = New ADODB.Recordset
    Set Loan3YearsRec = New ADODB.Recordset
    Set Fixed90DaysRec = New ADODB.Recordset
    Set Fixed6MonthsRec = New ADODB.Recordset
    Set Fixed1YearRec = New ADODB.Recordset
    Set Fixed2YearsRec = New ADODB.Recordset
    Set Fixed3YearsRec = New ADODB.Recordset
    Set CurAccChargesRec = New ADODB.Recordset
    Set SavAccInterestRec = New ADODB.Recordset
    Set OverTimeChargesRec = New ADODB.Recordset
    Set ImmatureChargesRec = New ADODB.Recordset
    Set LoanPaymentRec = New ADODB.Recordset
    Set FixedDepWithRec = New ADODB.Recordset
    Set LoanRec = New ADODB.Recordset
    Set FixedDepositRec = New ADODB.Recordset
    Set MinBalRec = New ADODB.Recordset
    Set MaxAccRec = New ADODB.Recordset
    Set MaxLoanRec = New ADODB.Recordset
    Set MaxFixedRec = New ADODB.Recordset
    
    With Cnn
    .CursorLocation = adUseClient
    .Provider = "Microsoft.Jet.OLEDB.4.0"
    .Mode = adModeReadWrite
    .Open App.Path & "\KIM.mdb"
    End With
    
    
    AccRec.Open "select * from customers", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    DepRec.Open "select * from deposit", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    WithRec.Open "select * from withdrawal", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    LoginRec.Open "select * from login", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    Loan90DaysRec.Open "select * from loan_90days", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    Loan6MonthsRec.Open "select * from loan_6months", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    Loan1YearRec.Open "select * from loan_1year", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    Loan2YearsRec.Open "select * from loan_2years", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    Loan3YearsRec.Open "select * from loan_3years", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    Fixed90DaysRec.Open "select * from fixed_90days", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    Fixed6MonthsRec.Open "select * from fixed_6months", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    Fixed1YearRec.Open "select * from fixed_1year", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    Fixed2YearsRec.Open "select * from fixed_2years", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    Fixed3YearsRec.Open "select * from fixed_3years", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    CurAccChargesRec.Open "select * from current_account_charges", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    SavAccInterestRec.Open "select * from savings_account_interest", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    OverTimeChargesRec.Open "select * from overtime_charges_on_loan", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    ImmatureChargesRec.Open "select * from immature_withdrawal_charges", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    LoanPaymentRec.Open "select * from loan_payment", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    FixedDepWithRec.Open "select * from fixed_deposit_withdrawal", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    LoanRec.Open "select * from loan", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    FixedDepositRec.Open "select * from fixed_deposit", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    MaxAccRec.Open "select max(account_no) from customers", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    MaxLoanRec.Open "select max(loan_number) from loan", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    MaxFixedRec.Open "select max(fixed_deposit_number) from fixed_deposit", Cnn, adOpenDynamic, adLockOptimistic, adCmdText
    
    
End Sub

Sub DepTransId()
    FrmDeposit.lblTransId.Caption = "TRANS" & DepRec.RecordCount
End Sub

Sub WithTransId()
    FrmWithdrawal.lblTransId.Caption = "TRANS" & WithRec.RecordCount
End Sub

Sub CusAccNumber()
    If AccRec.RecordCount = 1 Then
        FrmAccount.LblAccNo.Caption = "10090700" & AccRec.RecordCount
    Else
        FrmAccount.LblAccNo.Caption = (MaxAccRec.Fields(0).Value) + 1
    End If
End Sub

Sub LoanNum()
    If LoanRec.RecordCount = 1 Then
        frmLoan.lblLoanNum.Caption = "LN10090700" & LoanRec.RecordCount
    Else
        frmLoan.lblLoanNum.Caption = "LN" & Right(MaxLoanRec.Fields(0).Value, 9) + 1
    End If
End Sub

Sub FDNum()
    If FixedDepositRec.RecordCount = 1 Then
        frmFixedDeposit.lblFixDepNum.Caption = "FD10090700" & FixedDepositRec.RecordCount
    Else
        frmFixedDeposit.lblFixDepNum.Caption = "FD" & Right(MaxFixedRec.Fields(0).Value, 9) + 1
    End If
End Sub

Sub Loan90Days()
    Set frmEdit.txtLoan90Amount1.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Amount1.DataField = "amount1"
    
    Set frmEdit.txtLoan90Amount2.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Amount2.DataField = "amount2"
    
    Set frmEdit.txtLoan90Amount3.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Amount3.DataField = "amount3"
    
    Set frmEdit.txtLoan90Amount4.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Amount4.DataField = "amount4"
    
    Set frmEdit.txtLoan90Amount5.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Amount5.DataField = "amount5"
    
    Set frmEdit.txtLoan90Amount6.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Amount6.DataField = "amount6"
    
    Set frmEdit.txtLoan90Rate1.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Rate1.DataField = "rate1"
    
    Set frmEdit.txtLoan90Rate2.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Rate2.DataField = "rate2"
    
    Set frmEdit.txtLoan90Rate3.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Rate3.DataField = "rate3"
    
    Set frmEdit.txtLoan90Rate4.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Rate4.DataField = "rate4"
    
    Set frmEdit.txtLoan90Rate5.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Rate5.DataField = "rate5"
    
    Set frmEdit.txtLoan90Rate6.DataSource = Loan90DaysRec
    frmEdit.txtLoan90Rate6.DataField = "rate6"
    
End Sub

Sub Loan6Months()
    Set frmEdit.txtLoan6Amount1.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Amount1.DataField = "amount1"
    
    Set frmEdit.txtLoan6Amount2.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Amount2.DataField = "amount2"
    
    Set frmEdit.txtLoan6Amount3.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Amount3.DataField = "amount3"
    
    Set frmEdit.txtLoan6Amount4.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Amount4.DataField = "amount4"
    
    Set frmEdit.txtLoan6Amount5.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Amount5.DataField = "amount5"
    
    Set frmEdit.txtLoan6Amount6.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Amount6.DataField = "amount6"
    
    Set frmEdit.txtLoan6Rate1.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Rate1.DataField = "rate1"
    
    Set frmEdit.txtLoan6Rate2.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Rate2.DataField = "rate2"
    
    Set frmEdit.txtLoan6Rate3.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Rate3.DataField = "rate3"
    
    Set frmEdit.txtLoan6Rate4.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Rate4.DataField = "rate4"
    
    Set frmEdit.txtLoan6Rate5.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Rate5.DataField = "rate5"
    
    Set frmEdit.txtLoan6Rate6.DataSource = Loan6MonthsRec
    frmEdit.txtLoan6Rate6.DataField = "rate6"

End Sub

Sub Loan1Year()
    Set frmEdit.txtLoan1Amount1.DataSource = Loan1YearRec
    frmEdit.txtLoan1Amount1.DataField = "amount1"
    
    Set frmEdit.txtLoan1Amount2.DataSource = Loan1YearRec
    frmEdit.txtLoan1Amount2.DataField = "amount2"
    
    Set frmEdit.txtLoan1Amount3.DataSource = Loan1YearRec
    frmEdit.txtLoan1Amount3.DataField = "amount3"
    
    Set frmEdit.txtLoan1Amount4.DataSource = Loan1YearRec
    frmEdit.txtLoan1Amount4.DataField = "amount4"
    
    Set frmEdit.txtLoan1Amount5.DataSource = Loan1YearRec
    frmEdit.txtLoan1Amount5.DataField = "amount5"
    
    Set frmEdit.txtLoan1Amount6.DataSource = Loan1YearRec
    frmEdit.txtLoan1Amount6.DataField = "amount6"
    
    Set frmEdit.txtLoan1Rate1.DataSource = Loan1YearRec
    frmEdit.txtLoan1Rate1.DataField = "rate1"
    
    Set frmEdit.txtLoan1Rate2.DataSource = Loan1YearRec
    frmEdit.txtLoan1Rate2.DataField = "rate2"
    
    Set frmEdit.txtLoan1Rate3.DataSource = Loan1YearRec
    frmEdit.txtLoan1Rate3.DataField = "rate3"
    
    Set frmEdit.txtLoan1Rate4.DataSource = Loan1YearRec
    frmEdit.txtLoan1Rate4.DataField = "rate4"
    
    Set frmEdit.txtLoan1Rate5.DataSource = Loan1YearRec
    frmEdit.txtLoan1Rate5.DataField = "rate5"
    
    Set frmEdit.txtLoan1Rate6.DataSource = Loan1YearRec
    frmEdit.txtLoan1Rate6.DataField = "rate6"

End Sub

Sub Loan2Years()
    Set frmEdit.txtLoan2Amount1.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Amount1.DataField = "amount1"
    
    Set frmEdit.txtLoan2Amount2.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Amount2.DataField = "amount2"
    
    Set frmEdit.txtLoan2Amount3.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Amount3.DataField = "amount3"
    
    Set frmEdit.txtLoan2Amount4.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Amount4.DataField = "amount4"
    
    Set frmEdit.txtLoan2Amount5.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Amount5.DataField = "amount5"
    
    Set frmEdit.txtLoan2Amount6.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Amount6.DataField = "amount6"
    
    Set frmEdit.txtLoan2Rate1.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Rate1.DataField = "rate1"
    
    Set frmEdit.txtLoan2Rate2.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Rate2.DataField = "rate2"
    
    Set frmEdit.txtLoan2Rate3.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Rate3.DataField = "rate3"
    
    Set frmEdit.txtLoan2Rate4.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Rate4.DataField = "rate4"
    
    Set frmEdit.txtLoan2Rate5.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Rate5.DataField = "rate5"
    
    Set frmEdit.txtLoan2Rate6.DataSource = Loan2YearsRec
    frmEdit.txtLoan2Rate6.DataField = "rate6"

End Sub

Sub Loan3Years()
    Set frmEdit.txtLoan3YearsAmount1.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsAmount1.DataField = "amount1"
    
    Set frmEdit.txtLoan3YearsAmount2.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsAmount2.DataField = "amount2"
    
    Set frmEdit.txtLoan3YearsAmount3.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsAmount3.DataField = "amount3"
    
    Set frmEdit.txtLoan3YearsAmount4.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsAmount4.DataField = "amount4"
    
    Set frmEdit.txtLoan3YearsAmount5.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsAmount5.DataField = "amount5"
    
    Set frmEdit.txtLoan3YearsAmount6.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsAmount6.DataField = "amount6"
    
    Set frmEdit.txtLoan3YearsRate1.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsRate1.DataField = "rate1"
    
    Set frmEdit.txtLoan3YearsRate2.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsRate2.DataField = "rate2"
    
    Set frmEdit.txtLoan3YearsRate3.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsRate3.DataField = "rate3"
    
    Set frmEdit.txtLoan3YearsRate4.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsRate4.DataField = "rate4"
    
    Set frmEdit.txtLoan3YearsRate5.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsRate5.DataField = "rate5"
    
    Set frmEdit.txtLoan3YearsRate6.DataSource = Loan3YearsRec
    frmEdit.txtLoan3YearsRate6.DataField = "rate6"
    
End Sub

Sub Fixed90Days()
    Set frmEdit.txtFixed90Amount1.DataSource = Loan90DaysRec
    frmEdit.txtFixed90Amount1.DataField = "amount1"
    
    Set frmEdit.txtFixed90Amount2.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Amount2.DataField = "amount2"
    
    Set frmEdit.txtFixed90Amount3.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Amount3.DataField = "amount3"
    
    Set frmEdit.txtFixed90Amount4.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Amount4.DataField = "amount4"
    
    Set frmEdit.txtFixed90Amount5.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Amount5.DataField = "amount5"
    
    Set frmEdit.txtFixed90Amount6.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Amount6.DataField = "amount6"
    
    Set frmEdit.txtFixed90Rate1.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Rate1.DataField = "rate1"
    
    Set frmEdit.txtFixed90Rate2.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Rate2.DataField = "rate2"
    
    Set frmEdit.txtFixed90Rate3.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Rate3.DataField = "rate3"
    
    Set frmEdit.txtFixed90Rate4.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Rate4.DataField = "rate4"
    
    Set frmEdit.txtFixed90Rate5.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Rate5.DataField = "rate5"
    
    Set frmEdit.txtFixed90Rate6.DataSource = Fixed90DaysRec
    frmEdit.txtFixed90Rate6.DataField = "rate6"
End Sub

Sub Fixed6Months()
    Set frmEdit.txtFixed6Amount1.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Amount1.DataField = "amount1"
    
    Set frmEdit.txtFixed6Amount2.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Amount2.DataField = "amount2"
    
    Set frmEdit.txtFixed6Amount3.DataSource = Loan6MonthsRec
    frmEdit.txtFixed6Amount3.DataField = "amount3"
    
    Set frmEdit.txtFixed6Amount4.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Amount4.DataField = "amount4"
    
    Set frmEdit.txtFixed6Amount5.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Amount5.DataField = "amount5"
    
    Set frmEdit.txtFixed6Amount6.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Amount6.DataField = "amount6"
    
    Set frmEdit.txtFixed6Rate1.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Rate1.DataField = "rate1"
    
    Set frmEdit.txtFixed6Rate2.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Rate2.DataField = "rate2"
    
    Set frmEdit.txtFixed6Rate3.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Rate3.DataField = "rate3"
    
    Set frmEdit.txtFixed6Rate4.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Rate4.DataField = "rate4"
    
    Set frmEdit.txtFixed6Rate5.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Rate5.DataField = "rate5"
    
    Set frmEdit.txtFixed6Rate6.DataSource = Fixed6MonthsRec
    frmEdit.txtFixed6Rate6.DataField = "rate6"

End Sub

Sub Fixed1Year()
    Set frmEdit.txtFixed1Amount1.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Amount1.DataField = "amount1"
    
    Set frmEdit.txtFixed1Amount2.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Amount2.DataField = "amount2"
    
    Set frmEdit.txtFixed1Amount3.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Amount3.DataField = "amount3"
    
    Set frmEdit.txtFixed1Amount4.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Amount4.DataField = "amount4"
    
    Set frmEdit.txtFixed1Amount5.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Amount5.DataField = "amount5"
    
    Set frmEdit.txtFixed1Amount6.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Amount6.DataField = "amount6"
    
    Set frmEdit.txtFixed1Rate1.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Rate1.DataField = "rate1"
    
    Set frmEdit.txtFixed1Rate2.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Rate2.DataField = "rate2"
    
    Set frmEdit.txtFixed1Rate3.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Rate3.DataField = "rate3"
    
    Set frmEdit.txtFixed1Rate4.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Rate4.DataField = "rate4"
    
    Set frmEdit.txtFixed1Rate5.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Rate5.DataField = "rate5"
    
    Set frmEdit.txtFixed1Rate6.DataSource = Fixed1YearRec
    frmEdit.txtFixed1Rate6.DataField = "rate6"

End Sub

Sub Fixed2Years()
    Set frmEdit.txtFixed2Amount1.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Amount1.DataField = "amount1"
    
    Set frmEdit.txtFixed2Amount2.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Amount2.DataField = "amount2"
    
    Set frmEdit.txtFixed2Amount3.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Amount3.DataField = "amount3"
    
    Set frmEdit.txtFixed2Amount4.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Amount4.DataField = "amount4"
    
    Set frmEdit.txtFixed2Amount5.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Amount5.DataField = "amount5"
    
    Set frmEdit.txtFixed2Amount6.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Amount6.DataField = "amount6"
    
    Set frmEdit.txtFixed2Rate1.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Rate1.DataField = "rate1"
    
    Set frmEdit.txtFixed2Rate2.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Rate2.DataField = "rate2"
    
    Set frmEdit.txtFixed2Rate3.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Rate3.DataField = "rate3"
    
    Set frmEdit.txtFixed2Rate4.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Rate4.DataField = "rate4"
    
    Set frmEdit.txtFixed2Rate5.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Rate5.DataField = "rate5"
    
    Set frmEdit.txtFixed2Rate6.DataSource = Fixed2YearsRec
    frmEdit.txtFixed2Rate6.DataField = "rate6"

End Sub

Sub Fixed3Years()
    Set frmEdit.txtFixed3YearsAmount1.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsAmount1.DataField = "amount1"
    
    Set frmEdit.txtFixed3YearsAmount2.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsAmount2.DataField = "amount2"
    
    Set frmEdit.txtFixed3YearsAmount3.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsAmount3.DataField = "amount3"
    
    Set frmEdit.txtFixed3YearsAmount4.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsAmount4.DataField = "amount4"
    
    Set frmEdit.txtFixed3YearsAmount5.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsAmount5.DataField = "amount5"
    
    Set frmEdit.txtFixed3YearsAmount6.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsAmount6.DataField = "amount6"
    
    Set frmEdit.txtFixed3YearsRate1.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsRate1.DataField = "rate1"
    
    Set frmEdit.txtFixed3YearsRate2.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsRate2.DataField = "rate2"
    
    Set frmEdit.txtFixed3YearsRate3.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsRate3.DataField = "rate3"
    
    Set frmEdit.txtFixed3YearsRate4.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsRate4.DataField = "rate4"
    
    Set frmEdit.txtFixed3YearsRate5.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsRate5.DataField = "rate5"
    
    Set frmEdit.txtFixed3YearsRate6.DataSource = Fixed3YearsRec
    frmEdit.txtFixed3YearsRate6.DataField = "rate6"
End Sub

Sub Immature()
    Set frmEdit.txtImmatureWithCharges.DataSource = ImmatureChargesRec
    frmEdit.txtImmatureWithCharges.DataField = "rate"
End Sub

Sub OverTime()
    Set frmEdit.txtLoanOvertimeCharges.DataSource = OverTimeChargesRec
    frmEdit.txtLoanOvertimeCharges.DataField = "rate"
End Sub

Sub CurrentAccCharges()
    Set frmEdit.txtCurrentCharges.DataSource = CurAccChargesRec
    frmEdit.txtCurrentCharges.DataField = "bank_charges"
End Sub

Sub SavingsAccInterest()
    Set frmEdit.txtSavingsInt.DataSource = SavAccInterestRec
    frmEdit.txtSavingsInt.DataField = "amount"
End Sub

Sub MinBalance()
    Set frmEdit.txtMinBalance.DataSource = MinBalRec
    frmEdit.txtMinBalance.DataField = "Amount"
End Sub

Sub Billboard()
    MDIFrmAccount.Timer1.Enabled = True
    
    Counter1 = Counter1 + 1
    If Counter1 = 1 Then
        MDIFrmAccount.Frame1.Caption = "FIXED DEPOSIT ACCOUNT"
        
        Set MDIFrmAccount.A1.DataSource = Fixed90DaysRec
        MDIFrmAccount.A1.DataField = "amount1"
        
        Set MDIFrmAccount.A2.DataSource = Fixed90DaysRec
        MDIFrmAccount.A2.DataField = "amount2"
        
        Set MDIFrmAccount.A3.DataSource = Fixed90DaysRec
        MDIFrmAccount.A3.DataField = "amount3"
        
        Set MDIFrmAccount.A4.DataSource = Fixed90DaysRec
        MDIFrmAccount.A4.DataField = "amount4"
        
        Set MDIFrmAccount.A5.DataSource = Fixed90DaysRec
        MDIFrmAccount.A5.DataField = "amount5"
        
        Set MDIFrmAccount.A6.DataSource = Fixed90DaysRec
        MDIFrmAccount.A6.DataField = "amount6"
        
        
        Set MDIFrmAccount.R1.DataSource = Fixed90DaysRec
        MDIFrmAccount.R1.DataField = "rate1"
        
        Set MDIFrmAccount.R2.DataSource = Fixed90DaysRec
        MDIFrmAccount.R2.DataField = "rate2"
        
        Set MDIFrmAccount.R3.DataSource = Fixed90DaysRec
        MDIFrmAccount.R3.DataField = "rate3"
        
        Set MDIFrmAccount.R4.DataSource = Fixed90DaysRec
        MDIFrmAccount.R4.DataField = "rate4"
        
        Set MDIFrmAccount.R5.DataSource = Fixed90DaysRec
        MDIFrmAccount.R5.DataField = "rate5"
        
        Set MDIFrmAccount.R6.DataSource = Fixed90DaysRec
        MDIFrmAccount.R6.DataField = "rate6"
        
        MDIFrmAccount.TP1.Caption = "90 DAYS"
        MDIFrmAccount.TP2.Caption = "90 DAYS"
        MDIFrmAccount.TP3.Caption = "90 DAYS"
        MDIFrmAccount.TP4.Caption = "90 DAYS"
        MDIFrmAccount.TP5.Caption = "90 DAYS"
        MDIFrmAccount.TP6.Caption = "90 DAYS"
        
        MDIFrmAccount.Timer4.Enabled = True
    ElseIf Counter1 = 4 Then
        
        Set MDIFrmAccount.A1.DataSource = Fixed6MonthsRec
        MDIFrmAccount.A1.DataField = "amount1"
        
        Set MDIFrmAccount.A2.DataSource = Fixed6MonthsRec
        MDIFrmAccount.A2.DataField = "amount2"
        
        Set MDIFrmAccount.A3.DataSource = Fixed6MonthsRec
        MDIFrmAccount.A3.DataField = "amount3"
        
        Set MDIFrmAccount.A4.DataSource = Fixed6MonthsRec
        MDIFrmAccount.A4.DataField = "amount4"
        
        Set MDIFrmAccount.A5.DataSource = Fixed6MonthsRec
        MDIFrmAccount.A5.DataField = "amount5"
        
        Set MDIFrmAccount.A6.DataSource = Fixed6MonthsRec
        MDIFrmAccount.A6.DataField = "amount6"
        
        
        Set MDIFrmAccount.R1.DataSource = Fixed6MonthsRec
        MDIFrmAccount.R1.DataField = "rate1"
        
        Set MDIFrmAccount.R2.DataSource = Fixed6MonthsRec
        MDIFrmAccount.R2.DataField = "rate2"
        
        Set MDIFrmAccount.R3.DataSource = Fixed6MonthsRec
        MDIFrmAccount.R3.DataField = "rate3"
        
        Set MDIFrmAccount.R4.DataSource = Fixed6MonthsRec
        MDIFrmAccount.R4.DataField = "rate4"
        
        Set MDIFrmAccount.R5.DataSource = Fixed6MonthsRec
        MDIFrmAccount.R5.DataField = "rate5"
        
        Set MDIFrmAccount.R6.DataSource = Fixed6MonthsRec
        MDIFrmAccount.R6.DataField = "rate6"
        
        MDIFrmAccount.TP1.Caption = "6 MONTHS"
        MDIFrmAccount.TP2.Caption = "6 MONTHS"
        MDIFrmAccount.TP3.Caption = "6 MONTHS"
        MDIFrmAccount.TP4.Caption = "6 MONTHS"
        MDIFrmAccount.TP5.Caption = "6 MONTHS"
        MDIFrmAccount.TP6.Caption = "6 MONTHS"
        
        MDIFrmAccount.Timer4.Enabled = True
    ElseIf Counter1 = 8 Then
        
        Set MDIFrmAccount.A1.DataSource = Fixed1YearRec
        MDIFrmAccount.A1.DataField = "amount1"
        
        Set MDIFrmAccount.A2.DataSource = Fixed1YearRec
        MDIFrmAccount.A2.DataField = "amount2"
        
        Set MDIFrmAccount.A3.DataSource = Fixed1YearRec
        MDIFrmAccount.A3.DataField = "amount3"
        
        Set MDIFrmAccount.A4.DataSource = Fixed1YearRec
        MDIFrmAccount.A4.DataField = "amount4"
        
        Set MDIFrmAccount.A5.DataSource = Fixed1YearRec
        MDIFrmAccount.A5.DataField = "amount5"
        
        Set MDIFrmAccount.A6.DataSource = Fixed1YearRec
        MDIFrmAccount.A6.DataField = "amount6"
        
        
        Set MDIFrmAccount.R1.DataSource = Fixed1YearRec
        MDIFrmAccount.R1.DataField = "rate1"
        
        Set MDIFrmAccount.R2.DataSource = Fixed1YearRec
        MDIFrmAccount.R2.DataField = "rate2"
        
        Set MDIFrmAccount.R3.DataSource = Fixed1YearRec
        MDIFrmAccount.R3.DataField = "rate3"
        
        Set MDIFrmAccount.R4.DataSource = Fixed1YearRec
        MDIFrmAccount.R4.DataField = "rate4"
        
        Set MDIFrmAccount.R5.DataSource = Fixed1YearRec
        MDIFrmAccount.R5.DataField = "rate5"
        
        Set MDIFrmAccount.R6.DataSource = Fixed1YearRec
        MDIFrmAccount.R6.DataField = "rate6"
        
        MDIFrmAccount.TP1.Caption = "1 YEAR"
        MDIFrmAccount.TP2.Caption = "1 YEAR"
        MDIFrmAccount.TP3.Caption = "1 YEAR"
        MDIFrmAccount.TP4.Caption = "1 YEAR"
        MDIFrmAccount.TP5.Caption = "1 YEAR"
        MDIFrmAccount.TP6.Caption = "1 YEAR"
        
        MDIFrmAccount.Timer4.Enabled = True
    ElseIf Counter1 = 12 Then
        Set MDIFrmAccount.A1.DataSource = Fixed2YearsRec
        MDIFrmAccount.A1.DataField = "amount1"
        
        Set MDIFrmAccount.A2.DataSource = Fixed2YearsRec
        MDIFrmAccount.A2.DataField = "amount2"
        
        Set MDIFrmAccount.A3.DataSource = Fixed2YearsRec
        MDIFrmAccount.A3.DataField = "amount3"
        
        Set MDIFrmAccount.A4.DataSource = Fixed2YearsRec
        MDIFrmAccount.A4.DataField = "amount4"
        
        Set MDIFrmAccount.A5.DataSource = Fixed2YearsRec
        MDIFrmAccount.A5.DataField = "amount5"
        
        Set MDIFrmAccount.A6.DataSource = Fixed2YearsRec
        MDIFrmAccount.A6.DataField = "amount6"
        
        
        Set MDIFrmAccount.R1.DataSource = Fixed2YearsRec
        MDIFrmAccount.R1.DataField = "rate1"
        
        Set MDIFrmAccount.R2.DataSource = Fixed2YearsRec
        MDIFrmAccount.R2.DataField = "rate2"
        
        Set MDIFrmAccount.R3.DataSource = Fixed2YearsRec
        MDIFrmAccount.R3.DataField = "rate3"
        
        Set MDIFrmAccount.R4.DataSource = Fixed2YearsRec
        MDIFrmAccount.R4.DataField = "rate4"
        
        Set MDIFrmAccount.R5.DataSource = Fixed2YearsRec
        MDIFrmAccount.R5.DataField = "rate5"
        
        Set MDIFrmAccount.R6.DataSource = Fixed2YearsRec
        MDIFrmAccount.R6.DataField = "rate6"
        
        MDIFrmAccount.TP1.Caption = "2 YEARS"
        MDIFrmAccount.TP2.Caption = "2 YEARS"
        MDIFrmAccount.TP3.Caption = "2 YEARS"
        MDIFrmAccount.TP4.Caption = "2 YEARS"
        MDIFrmAccount.TP5.Caption = "2 YEARS"
        MDIFrmAccount.TP6.Caption = "2 YEARS"
        
        MDIFrmAccount.Timer4.Enabled = True
    ElseIf Counter1 = 16 Then
        Set MDIFrmAccount.A1.DataSource = Fixed3YearsRec
        MDIFrmAccount.A1.DataField = "amount1"
        
        Set MDIFrmAccount.A2.DataSource = Fixed3YearsRec
        MDIFrmAccount.A2.DataField = "amount2"
        
        Set MDIFrmAccount.A3.DataSource = Fixed3YearsRec
        MDIFrmAccount.A3.DataField = "amount3"
        
        Set MDIFrmAccount.A4.DataSource = Fixed3YearsRec
        MDIFrmAccount.A4.DataField = "amount4"
        
        Set MDIFrmAccount.A5.DataSource = Fixed3YearsRec
        MDIFrmAccount.A5.DataField = "amount5"
        
        Set MDIFrmAccount.A6.DataSource = Fixed3YearsRec
        MDIFrmAccount.A6.DataField = "amount6"
        
        
        Set MDIFrmAccount.R1.DataSource = Fixed3YearsRec
        MDIFrmAccount.R1.DataField = "rate1"
        
        Set MDIFrmAccount.R2.DataSource = Fixed3YearsRec
        MDIFrmAccount.R2.DataField = "rate2"
        
        Set MDIFrmAccount.R3.DataSource = Fixed3YearsRec
        MDIFrmAccount.R3.DataField = "rate3"
        
        Set MDIFrmAccount.R4.DataSource = Fixed3YearsRec
        MDIFrmAccount.R4.DataField = "rate4"
        
        Set MDIFrmAccount.R5.DataSource = Fixed3YearsRec
        MDIFrmAccount.R5.DataField = "rate5"
        
        Set MDIFrmAccount.R6.DataSource = Fixed3YearsRec
        MDIFrmAccount.R6.DataField = "rate6"
        
        MDIFrmAccount.TP1.Caption = "3 YEARS"
        MDIFrmAccount.TP2.Caption = "3 YEARS"
        MDIFrmAccount.TP3.Caption = "3 YEARS"
        MDIFrmAccount.TP4.Caption = "3 YEARS"
        MDIFrmAccount.TP5.Caption = "3 YEARS"
        MDIFrmAccount.TP6.Caption = "3 YEARS"
        
        MDIFrmAccount.Timer4.Enabled = True
    ElseIf Counter1 = 20 Then
        MDIFrmAccount.Frame1.Caption = "LOAN FACILITY"
        
        Set MDIFrmAccount.A1.DataSource = Loan90DaysRec
        MDIFrmAccount.A1.DataField = "amount1"
        
        Set MDIFrmAccount.A2.DataSource = Loan90DaysRec
        MDIFrmAccount.A2.DataField = "amount2"
        
        Set MDIFrmAccount.A3.DataSource = Loan90DaysRec
        MDIFrmAccount.A3.DataField = "amount3"
        
        Set MDIFrmAccount.A4.DataSource = Loan90DaysRec
        MDIFrmAccount.A4.DataField = "amount4"
        
        Set MDIFrmAccount.A5.DataSource = Loan90DaysRec
        MDIFrmAccount.A5.DataField = "amount5"
        
        Set MDIFrmAccount.A6.DataSource = Loan90DaysRec
        MDIFrmAccount.A6.DataField = "amount6"
        
        
        Set MDIFrmAccount.R1.DataSource = Loan90DaysRec
        MDIFrmAccount.R1.DataField = "rate1"
        
        Set MDIFrmAccount.R2.DataSource = Loan90DaysRec
        MDIFrmAccount.R2.DataField = "rate2"
        
        Set MDIFrmAccount.R3.DataSource = Loan90DaysRec
        MDIFrmAccount.R3.DataField = "rate3"
        
        Set MDIFrmAccount.R4.DataSource = Loan90DaysRec
        MDIFrmAccount.R4.DataField = "rate4"
        
        Set MDIFrmAccount.R5.DataSource = Loan90DaysRec
        MDIFrmAccount.R5.DataField = "rate5"
        
        Set MDIFrmAccount.R6.DataSource = Loan90DaysRec
        MDIFrmAccount.R6.DataField = "rate6"
        
        MDIFrmAccount.TP1.Caption = "90 DAYS"
        MDIFrmAccount.TP2.Caption = "90 DAYS"
        MDIFrmAccount.TP3.Caption = "90 DAYS"
        MDIFrmAccount.TP4.Caption = "90 DAYS"
        MDIFrmAccount.TP5.Caption = "90 DAYS"
        MDIFrmAccount.TP6.Caption = "90 DAYS"
        
        MDIFrmAccount.Timer4.Enabled = True
    ElseIf Counter1 = 24 Then
        Set MDIFrmAccount.A1.DataSource = Loan6MonthsRec
        MDIFrmAccount.A1.DataField = "amount1"
        
        Set MDIFrmAccount.A2.DataSource = Loan6MonthsRec
        MDIFrmAccount.A2.DataField = "amount2"
        
        Set MDIFrmAccount.A3.DataSource = Loan6MonthsRec
        MDIFrmAccount.A3.DataField = "amount3"
        
        Set MDIFrmAccount.A4.DataSource = Loan6MonthsRec
        MDIFrmAccount.A4.DataField = "amount4"
        
        Set MDIFrmAccount.A5.DataSource = Loan6MonthsRec
        MDIFrmAccount.A5.DataField = "amount5"
        
        Set MDIFrmAccount.A6.DataSource = Loan6MonthsRec
        MDIFrmAccount.A6.DataField = "amount6"
        
        
        Set MDIFrmAccount.R1.DataSource = Loan6MonthsRec
        MDIFrmAccount.R1.DataField = "rate1"
        
        Set MDIFrmAccount.R2.DataSource = Loan6MonthsRec
        MDIFrmAccount.R2.DataField = "rate2"
        
        Set MDIFrmAccount.R3.DataSource = Loan6MonthsRec
        MDIFrmAccount.R3.DataField = "rate3"
        
        Set MDIFrmAccount.R4.DataSource = Loan6MonthsRec
        MDIFrmAccount.R4.DataField = "rate4"
        
        Set MDIFrmAccount.R5.DataSource = Loan6MonthsRec
        MDIFrmAccount.R5.DataField = "rate5"
        
        Set MDIFrmAccount.R6.DataSource = Loan6MonthsRec
        MDIFrmAccount.R6.DataField = "rate6"
        
        MDIFrmAccount.TP1.Caption = "6 MONTHS"
        MDIFrmAccount.TP2.Caption = "6 MONTHS"
        MDIFrmAccount.TP3.Caption = "6 MONTHS"
        MDIFrmAccount.TP4.Caption = "6 MONTHS"
        MDIFrmAccount.TP5.Caption = "6 MONTHS"
        MDIFrmAccount.TP6.Caption = "6 MONTHS"
        
        MDIFrmAccount.Timer4.Enabled = True
    ElseIf Counter1 = 28 Then
        Set MDIFrmAccount.A1.DataSource = Loan1YearRec
        MDIFrmAccount.A1.DataField = "amount1"
        
        Set MDIFrmAccount.A2.DataSource = Loan1YearRec
        MDIFrmAccount.A2.DataField = "amount2"
        
        Set MDIFrmAccount.A3.DataSource = Loan1YearRec
        MDIFrmAccount.A3.DataField = "amount3"
        
        Set MDIFrmAccount.A4.DataSource = Loan1YearRec
        MDIFrmAccount.A4.DataField = "amount4"
        
        Set MDIFrmAccount.A5.DataSource = Loan1YearRec
        MDIFrmAccount.A5.DataField = "amount5"
        
        Set MDIFrmAccount.A6.DataSource = Loan1YearRec
        MDIFrmAccount.A6.DataField = "amount6"
        
        
        Set MDIFrmAccount.R1.DataSource = Loan1YearRec
        MDIFrmAccount.R1.DataField = "rate1"
        
        Set MDIFrmAccount.R2.DataSource = Loan1YearRec
        MDIFrmAccount.R2.DataField = "rate2"
        
        Set MDIFrmAccount.R3.DataSource = Loan1YearRec
        MDIFrmAccount.R3.DataField = "rate3"
        
        Set MDIFrmAccount.R4.DataSource = Loan1YearRec
        MDIFrmAccount.R4.DataField = "rate4"
        
        Set MDIFrmAccount.R5.DataSource = Loan1YearRec
        MDIFrmAccount.R5.DataField = "rate5"
        
        Set MDIFrmAccount.R6.DataSource = Loan1YearRec
        MDIFrmAccount.R6.DataField = "rate6"
        
        MDIFrmAccount.TP1.Caption = "1 YEAR"
        MDIFrmAccount.TP2.Caption = "1 YEAR"
        MDIFrmAccount.TP3.Caption = "1 YEAR"
        MDIFrmAccount.TP4.Caption = "1 YEAR"
        MDIFrmAccount.TP5.Caption = "1 YEAR"
        MDIFrmAccount.TP6.Caption = "1 YEAR"
        
        MDIFrmAccount.Timer4.Enabled = True
    ElseIf Counter1 = 32 Then
        Set MDIFrmAccount.A1.DataSource = Loan2YearsRec
        MDIFrmAccount.A1.DataField = "amount1"
        
        Set MDIFrmAccount.A2.DataSource = Loan2YearsRec
        MDIFrmAccount.A2.DataField = "amount2"
        
        Set MDIFrmAccount.A3.DataSource = Loan2YearsRec
        MDIFrmAccount.A3.DataField = "amount3"
        
        Set MDIFrmAccount.A4.DataSource = Loan2YearsRec
        MDIFrmAccount.A4.DataField = "amount4"
        
        Set MDIFrmAccount.A5.DataSource = Loan2YearsRec
        MDIFrmAccount.A5.DataField = "amount5"
        
        Set MDIFrmAccount.A6.DataSource = Loan2YearsRec
        MDIFrmAccount.A6.DataField = "amount6"
        
        
        Set MDIFrmAccount.R1.DataSource = Loan2YearsRec
        MDIFrmAccount.R1.DataField = "rate1"
        
        Set MDIFrmAccount.R2.DataSource = Loan2YearsRec
        MDIFrmAccount.R2.DataField = "rate2"
        
        Set MDIFrmAccount.R3.DataSource = Loan2YearsRec
        MDIFrmAccount.R3.DataField = "rate3"
        
        Set MDIFrmAccount.R4.DataSource = Loan2YearsRec
        MDIFrmAccount.R4.DataField = "rate4"
        
        Set MDIFrmAccount.R5.DataSource = Loan2YearsRec
        MDIFrmAccount.R5.DataField = "rate5"
        
        Set MDIFrmAccount.R6.DataSource = Loan2YearsRec
        MDIFrmAccount.R6.DataField = "rate6"
        
        MDIFrmAccount.TP1.Caption = "2 YEARS"
        MDIFrmAccount.TP2.Caption = "2 YEARS"
        MDIFrmAccount.TP3.Caption = "2 YEARS"
        MDIFrmAccount.TP4.Caption = "2 YEARS"
        MDIFrmAccount.TP5.Caption = "2 YEARS"
        MDIFrmAccount.TP6.Caption = "2 YEARS"
        
        MDIFrmAccount.Timer4.Enabled = True
    ElseIf Counter1 = 36 Then
        Set MDIFrmAccount.A1.DataSource = Loan3YearsRec
        MDIFrmAccount.A1.DataField = "amount1"
        
        Set MDIFrmAccount.A2.DataSource = Loan3YearsRec
        MDIFrmAccount.A2.DataField = "amount2"
        
        Set MDIFrmAccount.A3.DataSource = Loan3YearsRec
        MDIFrmAccount.A3.DataField = "amount3"
        
        Set MDIFrmAccount.A4.DataSource = Loan3YearsRec
        MDIFrmAccount.A4.DataField = "amount4"
        
        Set MDIFrmAccount.A5.DataSource = Loan3YearsRec
        MDIFrmAccount.A5.DataField = "amount5"
        
        Set MDIFrmAccount.A6.DataSource = Loan3YearsRec
        MDIFrmAccount.A6.DataField = "amount6"
        
        
        Set MDIFrmAccount.R1.DataSource = Loan3YearsRec
        MDIFrmAccount.R1.DataField = "rate1"
        
        Set MDIFrmAccount.R2.DataSource = Loan3YearsRec
        MDIFrmAccount.R2.DataField = "rate2"
        
        Set MDIFrmAccount.R3.DataSource = Loan3YearsRec
        MDIFrmAccount.R3.DataField = "rate3"
        
        Set MDIFrmAccount.R4.DataSource = Loan3YearsRec
        MDIFrmAccount.R4.DataField = "rate4"
        
        Set MDIFrmAccount.R5.DataSource = Loan3YearsRec
        MDIFrmAccount.R5.DataField = "rate5"
        
        Set MDIFrmAccount.R6.DataSource = Loan3YearsRec
        MDIFrmAccount.R6.DataField = "rate6"
        
        MDIFrmAccount.TP1.Caption = "3 YEARS"
        MDIFrmAccount.TP2.Caption = "3 YEARS"
        MDIFrmAccount.TP3.Caption = "3 YEARS"
        MDIFrmAccount.TP4.Caption = "3 YEARS"
        MDIFrmAccount.TP5.Caption = "3 YEARS"
        MDIFrmAccount.TP6.Caption = "3 YEARS"
        
        MDIFrmAccount.Timer4.Enabled = True
    ElseIf Counter1 = 40 Then
        MDIFrmAccount.Frame1.Visible = False
        MDIFrmAccount.imgCards.Visible = True
        MDIFrmAccount.Shape2.Visible = True
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img0.jpg")
    ElseIf Counter1 = 42 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img1.jpg")
    ElseIf Counter1 = 44 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img2.jpg")
    ElseIf Counter1 = 46 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img3.jpg")
    ElseIf Counter1 = 48 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img4.jpg")
    ElseIf Counter1 = 50 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img5.jpg")
    ElseIf Counter1 = 52 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img6.jpg")
    ElseIf Counter1 = 54 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img7.jpg")
    ElseIf Counter1 = 56 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img8.jpg")
    ElseIf Counter1 = 58 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img9.jpg")
    ElseIf Counter1 = 60 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img10.jpg")
    ElseIf Counter1 = 62 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img11.jpg")
    ElseIf Counter1 = 64 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img12.jpg")
    ElseIf Counter1 = 66 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img13.jpg")
    ElseIf Counter1 = 68 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img14.jpg")
    ElseIf Counter1 = 70 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img15.jpg")
    ElseIf Counter1 = 72 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img16.jpg")
    ElseIf Counter1 = 74 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img17.jpg")
    ElseIf Counter1 = 76 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img18.jpg")
    ElseIf Counter1 = 78 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img19.jpg")
    ElseIf Counter1 = 80 Then
        MDIFrmAccount.imgCards = LoadPicture(App.Path & "\Bill board\img20.jpg")
    ElseIf Counter1 = 82 Then
        Counter1 = 0
        MDIFrmAccount.imgCards.Visible = False
        MDIFrmAccount.Shape2.Visible = False
        MDIFrmAccount.Frame1.Visible = True
    End If
End Sub
