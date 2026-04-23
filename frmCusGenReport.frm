VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmCusGenReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "CUSTOMERS GENERAL REPORT"
   ClientHeight    =   3120
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4800
   Icon            =   "frmCusGenReport.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3120
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame2 
      BackColor       =   &H000080FF&
      Caption         =   "Select Account Type:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   360
      TabIndex        =   7
      Top             =   1800
      Width           =   3975
      Begin VB.OptionButton OptSavings 
         BackColor       =   &H000080FF&
         Caption         =   "SAVINGS "
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2280
         TabIndex        =   9
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton OptCurrent 
         BackColor       =   &H000080FF&
         Caption         =   "CURRENT"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   8
         Top             =   240
         Width           =   1455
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
      MouseIcon       =   "frmCusGenReport.frx":0442
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2640
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H000080FF&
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
      TabIndex        =   0
      Top             =   720
      Width           =   4815
      Begin MSComCtl2.DTPicker dtfrom 
         Height          =   345
         Left            =   240
         TabIndex        =   1
         Top             =   480
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   609
         _Version        =   393216
         CalendarBackColor=   -2147483634
         CalendarTitleBackColor=   -2147483634
         CalendarTrailingForeColor=   8421504
         Format          =   102891521
         CurrentDate     =   38065
      End
      Begin MSComCtl2.DTPicker DTto 
         Height          =   345
         Left            =   2760
         TabIndex        =   2
         Top             =   480
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   609
         _Version        =   393216
         CalendarBackColor=   -2147483634
         CalendarTitleBackColor=   -2147483634
         CalendarTrailingForeColor=   8421504
         Format          =   102891521
         CurrentDate     =   38065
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
         Left            =   0
         TabIndex        =   3
         Top             =   240
         Width           =   2055
      End
   End
   Begin VB.Label lblType 
      Height          =   255
      Left            =   480
      TabIndex        =   10
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Customers Accounts General Report"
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
      TabIndex        =   6
      Top             =   120
      Width           =   4575
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H000080FF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000007&
      Height          =   1455
      Left            =   0
      Top             =   1680
      Width           =   4815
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
Attribute VB_Name = "frmCusGenReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdPreview_Click()
    On Error Resume Next
    AccRec.Filter = ""
    AccRec.Filter = "date_of_creation >= '" & dtfrom.Value & "' and date_of_creation <= '" & DTto.Value & "'"
    AccRec.Filter = " account_type = '" & lblType.Caption & "'"
    DataEnvironment1.rsCmdCustomers.Filter = "date_of_creation >= '" & dtfrom.Value & "' and date_of_creation <= '" & DTto.Value & "'"
    DataEnvironment1.rsCmdCustomers.Filter = "account_type = '" & lblType.Caption & "'"
    RptCustomers.Refresh
    RptCustomers.Show
    
    MDIFrmAccount.StatusBar1.Panels(4).Text = "CUSTOMERS BANK ACCOUNT INFORMATION REPORT"
End Sub

Private Sub dtfrom_Change()
    On Error Resume Next
    If DTto.Value < Me.dtfrom.Value Then
        MsgBox "Beginning date value cannot be a future date. Adjust accordingly.", vbOKOnly + vbExclamation, "AUTOMATED RECEIPT SYSTEM"
        dtfrom.Value = Date
        DTto.Value = dtfrom.Value
        DTto.SetFocus
        Exit Sub
    End If
End Sub

Private Sub DTto_Change()
    On Error Resume Next
    If DTto.Value < Me.dtfrom.Value Then
        MsgBox "Ending date value cannot be less than Beginning date value. Adjust accordingly.", vbOKOnly + vbExclamation, "AUTOMATED RECEIPT SYSTEM"
        DTto.Value = Date
        DTto.Value = dtfrom.Value
        DTto.SetFocus
        Exit Sub
    ElseIf DTto.Value > Date Then
        MsgBox "Ending date value cannot be a future date. Adjust accordingly.", vbOKOnly + vbExclamation, "AUTOMATED RECEIPT SYSTEM"
        DTto.Value = Date
        Exit Sub
    End If
End Sub

Private Sub Form_Load()
    Connect
    dtfrom.Value = Date
    DTto.Value = Date
    cmdPreview.Enabled = False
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

Private Sub OptCurrent_Click()
    If OptCurrent.Value = True Then
        lblType.Caption = "CURRENT"
        cmdPreview.Enabled = True
    End If
End Sub

Private Sub OptSavings_Click()
    If OptSavings.Value = True Then
        lblType.Caption = "SAVINGS"
        cmdPreview.Enabled = True
    End If
End Sub
