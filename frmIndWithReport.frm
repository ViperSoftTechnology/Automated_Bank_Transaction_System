VERSION 5.00
Begin VB.Form frmIndWithReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "CUSTOMERS WITHDRAWALS REPORT"
   ClientHeight    =   2520
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   5055
   Icon            =   "frmIndWithReport.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   2520
   ScaleWidth      =   5055
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H000080FF&
      Caption         =   "Enter Customer's Account No."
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
      Width           =   5055
      Begin VB.TextBox txtAccNum 
         Height          =   350
         Left            =   1320
         TabIndex        =   2
         Top             =   360
         Width           =   2175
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
      MouseIcon       =   "frmIndWithReport.frx":0442
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1920
      Width           =   1575
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H000080FF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000007&
      Height          =   975
      Left            =   -840
      Top             =   1680
      Width           =   5895
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Individual Customer Withdrawals Report"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   4815
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000009&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000004&
      Height          =   735
      Left            =   0
      Top             =   0
      Width           =   5055
   End
End
Attribute VB_Name = "frmIndWithReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdPreview_Click()
    On Error Resume Next
    
    If txtAccNum.Text = "" Then
        MsgBox "Enter An Account Number For Processing. Thank You", vbInformation + vbOKOnly, "EMPTY FIELD"
        txtAccNum.SetFocus
        Exit Sub
    Else
    
        With AccRec
            .MoveFirst
            .Find "account_no ='" & txtAccNum.Text & "'"
                If .EOF Then
                    MsgBox "Account Number Does Not Exist !!. Enter a Valid Account Number", vbInformation + vbOKOnly, "TYPE MISMATCH"
                    txtAccNum.Text = ""
                    txtAccNum.SetFocus
                    Exit Sub
                End If
    
    
                    WithRec.Filter = ""
                    WithRec.Filter = "account_no = '" & Me.txtAccNum.Text & "'"
                    DataEnvironment1.rsCmdWithdrawal.Filter = "account_no = '" & Me.txtAccNum.Text & "'"
                    RptWithdrawal.Refresh
                    RptWithdrawal.Show
        End With
    End If
    MDIFrmAccount.StatusBar1.Panels(4).Text = "ACCOUNT NUMBER " & Me.txtAccNum.Text & " WITHDRAWALS REPORT"
End Sub

Private Sub Form_Load()
    Connect
End Sub

Private Sub Form_Unload(Cancel As Integer)

    MDIFrmAccount.MnuCusAccGenRpt.Enabled = True
    MDIFrmAccount.MnuCusAccIndRpt.Enabled = True
    MDIFrmAccount.mnuCusDepGenRpt.Enabled = True
    MDIFrmAccount.MnuCusDepIndRpt.Enabled = True
    MDIFrmAccount.MnuCusWithGenRpt.Enabled = True
    MDIFrmAccount.MnuCusWithIndRpt.Enabled = True
    MDIFrmAccount.MnuFDIndividualRpt.Enabled = True
    MDIFrmAccount.MnuFDGeneralRpt.Enabled = True
    MDIFrmAccount.MnuFDWithRpt.Enabled = True
    MDIFrmAccount.MnuLoanAppRpt.Enabled = True
    MDIFrmAccount.MnuPaidLoansRpt.Enabled = True
    MDIFrmAccount.MnuDefaultersRpt.Enabled = True

End Sub

Private Sub txtAccNum_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = 46) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub
