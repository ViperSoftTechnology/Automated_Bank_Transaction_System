VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmDeposit 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "DEPOSIT"
   ClientHeight    =   7200
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12990
   Icon            =   "FrmDeposit.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   12990
   Begin VB.Frame Frame4 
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
      ForeColor       =   &H00C00000&
      Height          =   1095
      Left            =   10080
      TabIndex        =   17
      Top             =   6120
      Width           =   2895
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
         Left            =   1560
         MouseIcon       =   "FrmDeposit.frx":0442
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":074C
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton CmdAdd 
         Caption         =   "&Deposit"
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
         Left            =   240
         MouseIcon       =   "FrmDeposit.frx":0DB6
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":10C0
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Make A Deposit "
         Top             =   240
         Width           =   1095
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   1815
      Left            =   240
      TabIndex        =   10
      ToolTipText     =   "Database Records For All Deposit Transactions"
      Top             =   3960
      Width           =   12495
      _ExtentX        =   22040
      _ExtentY        =   3201
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   19
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame3 
      Caption         =   "DETAILS"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   2415
      Left            =   0
      TabIndex        =   6
      Top             =   1080
      Width           =   12975
      Begin VB.CommandButton cmdConfirm 
         Caption         =   "CONFIRM"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   11760
         MouseIcon       =   "FrmDeposit.frx":172A
         MousePointer    =   99  'Custom
         TabIndex        =   37
         Top             =   720
         Width           =   975
      End
      Begin VB.Frame Frame5 
         Caption         =   "MODE"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   1095
         Left            =   10800
         TabIndex        =   32
         Top             =   1200
         Width           =   2055
         Begin VB.OptionButton OptCheque 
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
            ForeColor       =   &H00404040&
            Height          =   195
            Left            =   120
            MouseIcon       =   "FrmDeposit.frx":1A34
            MousePointer    =   99  'Custom
            TabIndex        =   34
            Top             =   720
            Width           =   1095
         End
         Begin VB.OptionButton OptCash 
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
            ForeColor       =   &H00404040&
            Height          =   195
            Left            =   120
            MouseIcon       =   "FrmDeposit.frx":1D3E
            MousePointer    =   99  'Custom
            TabIndex        =   33
            Top             =   360
            Width           =   1815
         End
      End
      Begin VB.TextBox txtChequeNumber 
         Height          =   350
         Left            =   7320
         TabIndex        =   4
         Top             =   1800
         Width           =   3255
      End
      Begin VB.TextBox txtPaidInBy 
         Height          =   350
         Left            =   4800
         ScrollBars      =   1  'Horizontal
         TabIndex        =   3
         Top             =   1800
         Width           =   2295
      End
      Begin VB.TextBox txtDescription 
         Height          =   700
         Left            =   1560
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         Top             =   1440
         Width           =   3015
      End
      Begin VB.TextBox TxtAmount 
         Alignment       =   2  'Center
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   1
         EndProperty
         Height          =   350
         Left            =   9840
         TabIndex        =   1
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox TxtDeptAccNo 
         Alignment       =   2  'Center
         Height          =   350
         Left            =   7680
         TabIndex        =   0
         Top             =   720
         Width           =   1935
      End
      Begin VB.Label Label12 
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
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   7320
         TabIndex        =   31
         Top             =   1560
         Width           =   2535
      End
      Begin VB.Label Label11 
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
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   4800
         TabIndex        =   30
         Top             =   1560
         Width           =   2175
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         Caption         =   "DESCRIPTION :"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label lblAccName 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Height          =   350
         Left            =   5160
         TabIndex        =   28
         Top             =   720
         Width           =   2295
      End
      Begin VB.Label Label9 
         Caption         =   "ACCOUNT NAME"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   5160
         TabIndex        =   26
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         Caption         =   "TIME"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   3960
         TabIndex        =   25
         Top             =   480
         Width           =   855
      End
      Begin VB.Label lblTime 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Height          =   350
         Left            =   3840
         TabIndex        =   24
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label lblDate 
         Alignment       =   2  'Center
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
         Height          =   350
         Left            =   1800
         TabIndex        =   22
         Top             =   720
         Width           =   1815
      End
      Begin VB.Label lblTransId 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Height          =   350
         Left            =   240
         TabIndex        =   21
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label7 
         Caption         =   "TRANSACTION ID"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label4 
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
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   9840
         TabIndex        =   9
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Caption         =   "DATE "
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   2160
         TabIndex        =   8
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "ACCOUNT NUMBER"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   7680
         TabIndex        =   7
         Top             =   480
         Width           =   1695
      End
   End
   Begin VB.Frame Frame2 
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
      ForeColor       =   &H00C00000&
      Height          =   1095
      Left            =   0
      TabIndex        =   5
      Top             =   6120
      Width           =   5535
      Begin VB.CommandButton CmdPrevious 
         Caption         =   "<&Previous"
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
         Left            =   4200
         MouseIcon       =   "FrmDeposit.frx":2048
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":2352
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Move To Previous Record"
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton CmdNext 
         Caption         =   "&Next>"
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
         Left            =   2880
         MouseIcon       =   "FrmDeposit.frx":28D9
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":2BE3
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Move To Next Record"
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton CmdLast 
         Caption         =   "&Last>>"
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
         Left            =   1560
         MouseIcon       =   "FrmDeposit.frx":3160
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":346A
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Move To Last Record"
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton CmdFirst 
         Caption         =   "<<&First"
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
         Left            =   240
         MouseIcon       =   "FrmDeposit.frx":3A09
         MousePointer    =   99  'Custom
         Picture         =   "FrmDeposit.frx":3D13
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Move To First Record"
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Image Image1 
      Height          =   855
      Index           =   0
      Left            =   0
      Picture         =   "FrmDeposit.frx":42A7
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1335
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "CUSTOMERS  DEPOSIT  FORM"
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
      Left            =   5400
      TabIndex        =   36
      Top             =   240
      Width           =   5295
   End
   Begin VB.Image Image2 
      Height          =   900
      Left            =   1320
      Picture         =   "FrmDeposit.frx":5CCF
      Stretch         =   -1  'True
      Top             =   0
      Width           =   11760
   End
   Begin VB.Label lblMode 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   6840
      TabIndex        =   35
      Top             =   8040
      Width           =   975
   End
   Begin VB.Label lblName 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   5160
      TabIndex        =   27
      Top             =   8040
      Width           =   975
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H8000000F&
      BackStyle       =   1  'Opaque
      Height          =   2295
      Left            =   0
      Shape           =   4  'Rounded Rectangle
      Top             =   3720
      Width           =   12975
   End
   Begin VB.Label LblUpdate 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   3840
      TabIndex        =   20
      Top             =   8040
      Width           =   855
   End
   Begin VB.Label LblAccBalance 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   2520
      TabIndex        =   19
      Top             =   8040
      Width           =   855
   End
   Begin VB.Label Label6 
      Caption         =   "DEPOSIT DATABASE"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   3840
      Width           =   2055
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   12960
      Y1              =   3600
      Y2              =   3600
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
    If CmdAdd.Caption = "&Deposit" Then
    
        DepRec.AddNew
        TxtDeptAccNo.SetFocus
        CmdAdd.Caption = "&Cancel Deposit"
        CmdAdd.ToolTipText = "Cancel Deposit"
        
        TxtDeptAccNo.Locked = False
        txtAmount.Locked = False
        txtChequeNumber.Locked = False
        txtDescription.Locked = False
        txtPaidInBy.Locked = False
        OptCash.Enabled = True
        OptCheque.Enabled = True
        txtChequeNumber.Enabled = False
        
        CmdFirst.Enabled = False
        CmdLast.Enabled = False
        CmdNext.Enabled = False
        CmdPrevious.Enabled = False
        CmdSave.Enabled = False
        cmdConfirm.Enabled = True
    Else
        DepRec.CancelBatch
        CmdAdd.Caption = "&Deposit"
        CmdAdd.ToolTipText = "Make A Deposit"
        
        CmdFirst.Enabled = True
        CmdLast.Enabled = True
        CmdNext.Enabled = True
        CmdPrevious.Enabled = True
        CmdSave.Enabled = False
        cmdConfirm.Enabled = False
        
        OptCash.Value = False
        OptCheque.Value = False
        txtChequeNumber.Enabled = True
        
            If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                TxtDeptAccNo.Locked = True
                txtAmount.Locked = True
                txtChequeNumber.Locked = True
                txtDescription.Locked = True
                txtPaidInBy.Locked = True
                OptCash.Enabled = False
                OptCheque.Enabled = False
            End If
        DepRec.MoveLast
    End If
    
End Sub

Private Sub cmdConfirm_Click()
    On Error Resume Next
    If Not ((TxtDeptAccNo.Text = "") Or (txtAmount.Text = "") Or (txtPaidInBy.Text = "")) Then
             If lblMode.Caption = "" Then
                MsgBox "Select Mode of Deposit In Order to continue !!", vbInformation + vbOKOnly, "INFORMATION"
                Exit Sub
             ElseIf lblMode.Caption = "CHEQUE" And txtChequeNumber.Text = "" Then
                MsgBox "Enter The Cheque Number in Order To Continue !!!", vbInformation + vbOKOnly, "CHEQUE NUMBER REQUIRED"
                txtChequeNumber.SetFocus
                Exit Sub
             Else
             
                 With AccRec
                    .MoveFirst
                    .Find "[account_no]='" & Me.TxtDeptAccNo.Text & "'"
                        If .EOF Then
                            MsgBox "Account Number Does Not Exist !!. Enter a Valid Account Number", vbInformation + vbOKOnly, "TYPE MISMATCH"
                            CmdSave.Enabled = False
                            Exit Sub
                        End If
                        lblAccName.Caption = lblName.Caption
                End With
                CmdSave.Enabled = True
            End If
            
    Else
        MsgBox "Empty Fields Detected. Please Enter Data For Processing !!!", vbInformation + vbOKOnly, "EMPTY FIELDS"
    End If
End Sub

Private Sub CmdFirst_Click()
    On Error GoTo dem
    DepRec.MoveFirst
dem:
    Exit Sub
End Sub

Private Sub CmdLast_Click()
    On Error GoTo dem
    DepRec.MoveLast
dem:
    Exit Sub
End Sub

Private Sub CmdNext_Click()
    On Error GoTo dem
    With DepRec
    .MoveNext
    If .EOF Then
    .MoveLast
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
    If .BOF Then
    .MoveFirst
    MsgBox "Begining Of File ,No Records Available", vbInformation, "BEGINING OF RECORDS"
    End If
    End With
dem:
    Exit Sub
End Sub


Private Sub CmdSave_Click()
    On Error Resume Next
    Dim Deposit, a, b As Double
    a = Val(Me.txtAmount.Text)
    b = Val(Me.lblAccBalance.Caption)
    
        Deposit = a + b
        Me.LblUpdate.Caption = Deposit
        AccRec.Update
        
            If lblTransId.Caption = "" Then
                DepTransId
            End If
        LblDate.Caption = Date
        lblTime.Caption = Time
        
        With AccRec
        .MoveFirst
        .Find "[account_no]='" & Me.TxtDeptAccNo.Text & "'"
        If .EOF Then
        MsgBox "Account Number Does Not Exist !!. Enter a Valid Account Number", vbInformation + vbOKOnly, "TYPE MISMATCH"
        End If
        End With
        DepRec.MoveLast
    With Cnn
    .Execute "insert into deposit values ('" & lblTransId.Caption & "','" & lblAccName.Caption & "','" & _
    TxtDeptAccNo.Text & "','" & txtAmount.Text & "','" & txtDescription.Text & "','" & txtPaidInBy.Text & "','" & txtChequeNumber.Text & "','" & lblMode.Caption & "','" & LblDate.Caption & "','" & lblTime.Caption & "')"
    MsgBox "Records Saved Successfully", vbInformation + vbOKOnly, "SAVED"
    CmdAdd.Caption = "&Deposit"
    End With
    
    CmdSave.Enabled = False
    CmdFirst.Enabled = True
    CmdLast.Enabled = True
    CmdNext.Enabled = True
    CmdPrevious.Enabled = True
    cmdConfirm.Enabled = False
    
    OptCash.Value = False
    OptCheque.Value = False
    
    If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
    TxtDeptAccNo.Locked = True
    txtAmount.Locked = True
    txtChequeNumber.Locked = True
    txtDescription.Locked = True
    txtPaidInBy.Locked = True
    OptCash.Enabled = False
    OptCheque.Enabled = False
    
    End If
    
End Sub



Private Sub Form_Load()
    On Error Resume Next
    Connect
    
    Set lblTransId.DataSource = DepRec
    lblTransId.DataField = "transaction_id"
    
    Set TxtDeptAccNo.DataSource = DepRec
    TxtDeptAccNo.DataField = "account_no"
    
    Set txtDescription.DataSource = DepRec
    txtDescription.DataField = "description"
    
    Set txtPaidInBy.DataSource = DepRec
    txtPaidInBy.DataField = "paid_in_by"
    
    Set txtChequeNumber.DataSource = DepRec
    txtChequeNumber.DataField = "cheque_number"
    
    Set lblMode.DataSource = DepRec
    lblMode.DataField = "mode_of_deposit"
    
    Set lblAccName.DataSource = DepRec
    lblAccName.DataField = "account_name"
    
    Set LblDate.DataSource = DepRec
    LblDate.DataField = "date_of_transaction"
    
    Set lblTime.DataSource = DepRec
    lblTime.DataField = "time_of_transaction"
    
    Set txtAmount.DataSource = DepRec
    txtAmount.DataField = "amount(GH¢)"
    
    Set Me.lblAccBalance.DataSource = AccRec
    Me.lblAccBalance.DataField = "account_balance"
    
    Set Me.LblUpdate.DataSource = AccRec
    Me.LblUpdate.DataField = "account_balance"
    
    Set lblName.DataSource = AccRec
    lblName.DataField = "account_name"
    
    Set Me.DataGrid1.DataSource = DepRec
    
    CmdSave.Enabled = False
    cmdConfirm.Enabled = False
    MDIFrmAccount.StatusBar1.Panels(4).Text = "CUSTOMERS DEPOSIT FORM"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    MDIFrmAccount.MnuAccDatabase.Enabled = False
    MDIFrmAccount.MnuDeptDatabase.Enabled = False
    MDIFrmAccount.MnuWithDatabase.Enabled = False
    MDIFrmAccount.MnuLoanAppDatabase.Enabled = False
    MDIFrmAccount.MnuPaymentDatabase.Enabled = False
    MDIFrmAccount.MnuFDDatabase.Enabled = False
    MDIFrmAccount.MnuFDWithDatabase.Enabled = False
    
    MDIFrmAccount.MnuCustomers.Enabled = False
    MDIFrmAccount.MnuDept.Enabled = False
    MDIFrmAccount.MnuWith.Enabled = False
    MDIFrmAccount.MnuFindLoanApp.Enabled = False
    MDIFrmAccount.MnuFindLoanPayment.Enabled = False
    MDIFrmAccount.MnuFindFD.Enabled = False
    MDIFrmAccount.MnuFindFDWith.Enabled = False
    
    MDIFrmAccount.MnuCustAccSort.Enabled = False
    MDIFrmAccount.MnuCustDeptSort.Enabled = False
    MDIFrmAccount.MnuCustWithSort.Enabled = False
    MDIFrmAccount.MnuLoanApp.Enabled = False
    MDIFrmAccount.MnuLoanPayment.Enabled = False
    MDIFrmAccount.MnuFixedDeposit.Enabled = False
    MDIFrmAccount.MnuFDWith.Enabled = False
    
    DepRec.CancelBatch
    MDIFrmAccount.StatusBar1.Panels(4).Text = ""
End Sub

Private Sub txtAccName_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = vbKeySpace) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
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

Private Sub txtChequeNumber_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtChequeNumber_LostFocus()
    TxtDeptAccNo.SetFocus
End Sub

Private Sub TxtDeptAccNo_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtAmount_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = 46) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtDescription_Change()
    txtDescription.Text = UCase(txtDescription.Text)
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
