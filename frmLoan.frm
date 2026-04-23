VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmLoan 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "LOAN "
   ClientHeight    =   9225
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14040
   Icon            =   "frmLoan.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9225
   ScaleWidth      =   14040
   ShowInTaskbar   =   0   'False
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   12840
      Top             =   240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   8415
      Left            =   0
      TabIndex        =   8
      Top             =   840
      Width           =   14055
      _ExtentX        =   24791
      _ExtentY        =   14843
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "LOAN APPLICATION FORM"
      TabPicture(0)   =   "frmLoan.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame7"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame10"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame8"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Frame3"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frame1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).ControlCount=   6
      TabCaption(1)   =   "LOAN PAYMENT INFORMATION"
      TabPicture(1)   =   "frmLoan.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Line1"
      Tab(1).Control(1)=   "Shape1"
      Tab(1).Control(2)=   "DataGrid1"
      Tab(1).Control(3)=   "Frame11"
      Tab(1).Control(4)=   "Frame12"
      Tab(1).Control(5)=   "Frame13"
      Tab(1).ControlCount=   6
      Begin VB.Frame Frame13 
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
         Left            =   -65160
         TabIndex        =   73
         Top             =   2160
         Width           =   2895
         Begin VB.CommandButton cmdPay 
            Caption         =   "&Pay Loan"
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
            MouseIcon       =   "frmLoan.frx":047A
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":0784
            Style           =   1  'Graphical
            TabIndex        =   75
            ToolTipText     =   "Pay For Loan Taken"
            Top             =   240
            Width           =   1095
         End
         Begin VB.CommandButton cmdPaySave 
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
            MouseIcon       =   "frmLoan.frx":0DEE
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":10F8
            Style           =   1  'Graphical
            TabIndex        =   74
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame12 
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
         Left            =   -66600
         TabIndex        =   68
         Top             =   3240
         Width           =   5535
         Begin VB.CommandButton cmdPayFirst 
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
            MouseIcon       =   "frmLoan.frx":1762
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":1A6C
            Style           =   1  'Graphical
            TabIndex        =   72
            ToolTipText     =   "Move To First Record"
            Top             =   240
            Width           =   1095
         End
         Begin VB.CommandButton cmdPayNext 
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
            MouseIcon       =   "frmLoan.frx":2000
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":230A
            Style           =   1  'Graphical
            TabIndex        =   71
            ToolTipText     =   "Move To Next Record"
            Top             =   240
            Width           =   1095
         End
         Begin VB.CommandButton cmdPayPrevious 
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
            MouseIcon       =   "frmLoan.frx":2887
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":2B91
            Style           =   1  'Graphical
            TabIndex        =   70
            ToolTipText     =   "Move To Previous Record"
            Top             =   240
            Width           =   1095
         End
         Begin VB.CommandButton cmdPayLast 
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
            MouseIcon       =   "frmLoan.frx":3118
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":3422
            Style           =   1  'Graphical
            TabIndex        =   69
            ToolTipText     =   "Move To Last Record"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame11 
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
         Height          =   3615
         Left            =   -74760
         TabIndex        =   67
         Top             =   720
         Width           =   8055
         Begin VB.CommandButton cmdPayConfirm 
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
            Left            =   4800
            MouseIcon       =   "frmLoan.frx":39C1
            MousePointer    =   99  'Custom
            TabIndex        =   89
            Top             =   360
            Width           =   975
         End
         Begin VB.TextBox txtPayLoanNum 
            Height          =   350
            Left            =   2040
            TabIndex        =   88
            Top             =   360
            Width           =   2655
         End
         Begin VB.Frame Frame14 
            Caption         =   "OVERTIME CHARGES"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   1095
            Left            =   4440
            TabIndex        =   76
            Top             =   1560
            Width           =   3495
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               Caption         =   "RATE (%) :"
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
               Height          =   240
               Left            =   2400
               TabIndex        =   80
               Top             =   360
               Width           =   825
            End
            Begin VB.Label lblChargeAmount 
               BorderStyle     =   1  'Fixed Single
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "0.00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   1
               EndProperty
               Height          =   345
               Left            =   120
               TabIndex        =   79
               Top             =   600
               Width           =   1815
            End
            Begin VB.Label lblChargeRate 
               Alignment       =   2  'Center
               BorderStyle     =   1  'Fixed Single
               Height          =   345
               Left            =   2400
               TabIndex        =   78
               Top             =   600
               Width           =   975
            End
            Begin VB.Label Label29 
               AutoSize        =   -1  'True
               Caption         =   "AMOUNT (GH¢) :"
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
               Height          =   240
               Left            =   120
               TabIndex        =   77
               Top             =   360
               Width           =   1290
            End
         End
         Begin VB.Label Label27 
            Caption         =   "AMOUNT PAID (GH¢) :"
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
            TabIndex        =   97
            Top             =   3000
            Width           =   1815
         End
         Begin VB.Label lblAmountPaid 
            BorderStyle     =   1  'Fixed Single
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   1
            EndProperty
            Height          =   345
            Left            =   2040
            TabIndex        =   96
            Top             =   3000
            Width           =   2295
         End
         Begin VB.Label lblInterestAmount 
            BorderStyle     =   1  'Fixed Single
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   1
            EndProperty
            Height          =   345
            Left            =   2040
            TabIndex        =   95
            Top             =   1800
            Width           =   1695
         End
         Begin VB.Label Label35 
            Caption         =   "AMOUNT DUE (GH¢) :"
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
            TabIndex        =   94
            Top             =   2280
            Width           =   1695
         End
         Begin VB.Label lblAmountDue 
            BorderStyle     =   1  'Fixed Single
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   1
            EndProperty
            Height          =   345
            Left            =   2040
            TabIndex        =   93
            Top             =   2280
            Width           =   2295
         End
         Begin VB.Label Label33 
            AutoSize        =   -1  'True
            Caption         =   "TIME :"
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
            Height          =   240
            Left            =   6000
            TabIndex        =   92
            Top             =   3120
            Width           =   495
         End
         Begin VB.Label Label32 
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
            ForeColor       =   &H00404040&
            Height          =   255
            Left            =   5040
            TabIndex        =   91
            Top             =   2760
            Width           =   615
         End
         Begin VB.Label Label31 
            Caption         =   "INTEREST (GH¢) :"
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
            Left            =   480
            TabIndex        =   90
            Top             =   1800
            Width           =   1455
         End
         Begin VB.Label lblPayCustName 
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   2040
            TabIndex        =   87
            Top             =   840
            Width           =   3975
         End
         Begin VB.Label lblPayLoanAmount 
            BorderStyle     =   1  'Fixed Single
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   1
            EndProperty
            Height          =   345
            Left            =   2040
            TabIndex        =   86
            Top             =   1320
            Width           =   2295
         End
         Begin VB.Label lblPayTime 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   6600
            TabIndex        =   85
            Top             =   3120
            Width           =   1335
         End
         Begin VB.Label lblPayDate 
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
            Height          =   345
            Left            =   5760
            TabIndex        =   84
            Top             =   2760
            Width           =   2175
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            Caption         =   "CUSTOMER NAME :"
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
            Height          =   240
            Left            =   360
            TabIndex        =   83
            Top             =   840
            Width           =   1545
         End
         Begin VB.Label Label24 
            Caption         =   "LOAN AMOUNT (GH¢) :"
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
            TabIndex        =   82
            Top             =   1320
            Width           =   1815
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            Caption         =   "LOAN NUMBER :"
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
            Height          =   240
            Left            =   600
            TabIndex        =   81
            Top             =   360
            Width           =   1320
         End
      End
      Begin VB.Frame Frame1 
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
         Left            =   10560
         TabIndex        =   64
         Top             =   7200
         Width           =   3375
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
            Left            =   1920
            MouseIcon       =   "frmLoan.frx":3CCB
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":3FD5
            Style           =   1  'Graphical
            TabIndex        =   66
            Top             =   240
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
            Height          =   735
            Left            =   360
            MouseIcon       =   "frmLoan.frx":463F
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":4949
            Style           =   1  'Graphical
            TabIndex        =   65
            ToolTipText     =   "Apply For Loan"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame3 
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
         Left            =   120
         TabIndex        =   59
         Top             =   7200
         Width           =   5535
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
            MouseIcon       =   "frmLoan.frx":4FB3
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":52BD
            Style           =   1  'Graphical
            TabIndex        =   63
            ToolTipText     =   "Move To Last Record"
            Top             =   240
            Width           =   1095
         End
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
            MouseIcon       =   "frmLoan.frx":585C
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":5B66
            Style           =   1  'Graphical
            TabIndex        =   62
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
            MouseIcon       =   "frmLoan.frx":60ED
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":63F7
            Style           =   1  'Graphical
            TabIndex        =   61
            ToolTipText     =   "Move To Next Record"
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
            MouseIcon       =   "frmLoan.frx":6974
            MousePointer    =   99  'Custom
            Picture         =   "frmLoan.frx":6C7E
            Style           =   1  'Graphical
            TabIndex        =   60
            ToolTipText     =   "Move To First Record"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "TIME PERIOD"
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
         Height          =   2175
         Left            =   120
         TabIndex        =   53
         Top             =   4920
         Width           =   1935
         Begin VB.OptionButton Opt90Days 
            Caption         =   "90 DAYS"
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
            MouseIcon       =   "frmLoan.frx":7212
            MousePointer    =   99  'Custom
            TabIndex        =   58
            Top             =   360
            Width           =   1575
         End
         Begin VB.OptionButton Opt6Months 
            Caption         =   "6 MONTHS"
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
            MouseIcon       =   "frmLoan.frx":751C
            MousePointer    =   99  'Custom
            TabIndex        =   57
            Top             =   720
            Width           =   1575
         End
         Begin VB.OptionButton Opt1year 
            Caption         =   "1 YEAR"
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
            MouseIcon       =   "frmLoan.frx":7826
            MousePointer    =   99  'Custom
            TabIndex        =   56
            Top             =   1080
            Width           =   1695
         End
         Begin VB.OptionButton Opt2Years 
            Caption         =   "2 YEARS"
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
            MouseIcon       =   "frmLoan.frx":7B30
            MousePointer    =   99  'Custom
            TabIndex        =   55
            Top             =   1440
            Width           =   1455
         End
         Begin VB.OptionButton Opt3Years 
            Caption         =   "3 YEARS"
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
            MouseIcon       =   "frmLoan.frx":7E3A
            MousePointer    =   99  'Custom
            TabIndex        =   54
            Top             =   1800
            Width           =   1695
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "ACCOUNT DESCRIPTION"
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
         Height          =   2175
         Left            =   2160
         TabIndex        =   45
         Top             =   4920
         Width           =   3255
         Begin VB.TextBox txtName3 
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
            Left            =   840
            TabIndex        =   49
            Top             =   1680
            Width           =   2295
         End
         Begin VB.TextBox txtName2 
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
            Left            =   840
            TabIndex        =   48
            Top             =   1200
            Width           =   2295
         End
         Begin VB.TextBox txtName1 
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
            Left            =   840
            TabIndex        =   47
            Top             =   720
            Width           =   2295
         End
         Begin VB.CheckBox ChkJoint 
            Caption         =   "Joint"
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
            MouseIcon       =   "frmLoan.frx":8144
            MousePointer    =   99  'Custom
            TabIndex        =   46
            Top             =   360
            Width           =   1335
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Name 3"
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
            Height          =   240
            Left            =   120
            TabIndex        =   52
            Top             =   1680
            Width           =   570
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Name 2"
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
            Height          =   240
            Left            =   120
            TabIndex        =   51
            Top             =   1200
            Width           =   570
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Name 1"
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
            Height          =   240
            Left            =   120
            TabIndex        =   50
            Top             =   720
            Width           =   570
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "GUARANTER DETAILS"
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
         Height          =   2295
         Left            =   5520
         TabIndex        =   34
         Top             =   4800
         Width           =   8415
         Begin VB.Frame Frame6 
            Caption         =   "SIGNATURE"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   1455
            Left            =   6480
            TabIndex        =   37
            Top             =   240
            Width           =   1815
            Begin VB.Image Image4 
               BorderStyle     =   1  'Fixed Single
               Height          =   855
               Left            =   120
               Stretch         =   -1  'True
               Top             =   360
               Width           =   1575
            End
         End
         Begin VB.TextBox txtGuarAccNum 
            Height          =   350
            Left            =   2040
            TabIndex        =   36
            Top             =   840
            Width           =   2655
         End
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
            Left            =   4800
            MouseIcon       =   "frmLoan.frx":844E
            MousePointer    =   99  'Custom
            TabIndex        =   35
            Top             =   840
            Width           =   975
         End
         Begin VB.Label lblGuarSex 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   6240
            TabIndex        =   105
            Top             =   1800
            Width           =   1335
         End
         Begin VB.Label Label26 
            Alignment       =   2  'Center
            Caption         =   "SEX :"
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
            Left            =   5640
            TabIndex        =   100
            Top             =   1800
            Width           =   495
         End
         Begin VB.Label Label2 
            Caption         =   "ACCOUNT NUMBER :"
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
            TabIndex        =   44
            Top             =   840
            Width           =   1695
         End
         Begin VB.Label Label13 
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
            ForeColor       =   &H00404040&
            Height          =   255
            Left            =   480
            TabIndex        =   43
            Top             =   1320
            Width           =   1455
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "GUARANTER'S NAME :"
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
            Height          =   240
            Left            =   120
            TabIndex        =   42
            Top             =   360
            Width           =   1785
         End
         Begin VB.Label Label6 
            Caption         =   "ACCOUNT BALANCE (GH¢) :"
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
            TabIndex        =   41
            Top             =   1800
            Width           =   2295
         End
         Begin VB.Label lblGuarName 
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   2040
            TabIndex        =   40
            Top             =   360
            Width           =   4095
         End
         Begin VB.Label lblAccBalance 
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
            Height          =   345
            Left            =   2520
            TabIndex        =   39
            Top             =   1800
            Width           =   2655
         End
         Begin VB.Label lblPhoneNum 
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   2040
            TabIndex        =   38
            Top             =   1320
            Width           =   2415
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "CUSTOMER DETAILS"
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
         Height          =   3975
         Left            =   120
         TabIndex        =   9
         Top             =   600
         Width           =   13815
         Begin VB.Frame Frame4 
            Caption         =   "CUSTOMER'S PICTURE"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   2535
            Left            =   9840
            TabIndex        =   16
            Top             =   240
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
               MouseIcon       =   "frmLoan.frx":8758
               MousePointer    =   99  'Custom
               TabIndex        =   17
               ToolTipText     =   "Load Account Holder's Picture"
               Top             =   1920
               Width           =   1815
            End
            Begin VB.Image Image1 
               BorderStyle     =   1  'Fixed Single
               Height          =   1455
               Left            =   120
               Stretch         =   -1  'True
               Top             =   360
               Width           =   1815
            End
         End
         Begin VB.Frame Frame5 
            Caption         =   "SIGNATURE"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   1935
            Left            =   11880
            TabIndex        =   14
            Top             =   840
            Width           =   1815
            Begin VB.CommandButton cmdSign 
               Caption         =   "Upload Signature"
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
               MouseIcon       =   "frmLoan.frx":8A62
               MousePointer    =   99  'Custom
               TabIndex        =   15
               Top             =   1320
               Width           =   1575
            End
            Begin VB.Image Image3 
               BorderStyle     =   1  'Fixed Single
               Height          =   855
               Left            =   120
               Stretch         =   -1  'True
               Top             =   360
               Width           =   1575
            End
         End
         Begin VB.TextBox txtPhoneNum 
            Height          =   350
            Left            =   2040
            TabIndex        =   2
            Top             =   1800
            Width           =   2415
         End
         Begin VB.TextBox txtLoanAmount 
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
            Left            =   2040
            TabIndex        =   3
            Top             =   2280
            Width           =   2415
         End
         Begin VB.TextBox txtCustName 
            Height          =   350
            Left            =   2040
            TabIndex        =   0
            Top             =   840
            Width           =   4215
         End
         Begin VB.Frame Frame9 
            Caption         =   "COLATERAL SECURITY"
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
            Left            =   4560
            TabIndex        =   11
            Top             =   2760
            Width           =   9135
            Begin VB.TextBox txtItemName 
               Height          =   585
               Left            =   1560
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   5
               Top             =   360
               Width           =   3375
            End
            Begin VB.TextBox txtValue 
               Height          =   350
               Left            =   6720
               TabIndex        =   6
               Top             =   360
               Width           =   2295
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "NAME OF ITEM :"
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
               Height          =   240
               Left            =   240
               TabIndex        =   13
               Top             =   360
               Width           =   1275
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "VALUE (GH¢) :"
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
               Height          =   240
               Left            =   5520
               TabIndex        =   12
               Top             =   360
               Width           =   1140
            End
         End
         Begin VB.TextBox TxtAddress 
            Height          =   350
            Left            =   2040
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   1
            Top             =   1320
            Width           =   3495
         End
         Begin VB.TextBox txtValidId 
            Height          =   350
            Left            =   6600
            TabIndex        =   4
            Top             =   1800
            Width           =   3015
         End
         Begin VB.ComboBox CboSex 
            Height          =   315
            Left            =   7920
            MouseIcon       =   "frmLoan.frx":8D6C
            MousePointer    =   99  'Custom
            TabIndex        =   10
            Top             =   840
            Width           =   1335
         End
         Begin MSComCtl2.DTPicker DTPicker1 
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
            Left            =   7320
            TabIndex        =   18
            Top             =   1320
            Width           =   1935
            _ExtentX        =   3413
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
            MouseIcon       =   "frmLoan.frx":9076
            CalendarBackColor=   49152
            CalendarTitleForeColor=   255
            Format          =   100532225
            CurrentDate     =   40731
         End
         Begin VB.Label lblTimePeriod 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   1440
            TabIndex        =   112
            Top             =   3360
            Width           =   1455
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            Caption         =   "TIME PERIOD :"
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
            Height          =   240
            Left            =   120
            TabIndex        =   111
            Top             =   3360
            Width           =   1170
         End
         Begin VB.Label Label28 
            Caption         =   "INTEREST RATE (%) :"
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
            TabIndex        =   99
            Top             =   2760
            Width           =   1695
         End
         Begin VB.Label lblInterestRate 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   2040
            TabIndex        =   98
            Top             =   2760
            Width           =   855
         End
         Begin VB.Label Label10 
            Caption         =   "DATE OF RETURN :"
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
            Left            =   5520
            TabIndex        =   33
            Top             =   360
            Width           =   1575
         End
         Begin VB.Label Label9 
            Caption         =   "LOAN AMOUNT (GH¢) :"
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
            TabIndex        =   32
            Top             =   2280
            Width           =   1815
         End
         Begin VB.Label Label7 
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
            ForeColor       =   &H00404040&
            Height          =   255
            Left            =   480
            TabIndex        =   31
            Top             =   1800
            Width           =   1455
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "LOAN NUMBER :"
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
            Height          =   240
            Left            =   600
            TabIndex        =   30
            Top             =   360
            Width           =   1320
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "CUSTOMER NAME :"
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
            Height          =   240
            Left            =   360
            TabIndex        =   29
            Top             =   840
            Width           =   1545
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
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
            ForeColor       =   &H00404040&
            Height          =   240
            Left            =   960
            TabIndex        =   28
            Top             =   1320
            Width           =   915
         End
         Begin VB.Label lblLoanNum 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   2040
            TabIndex        =   27
            Top             =   360
            Width           =   2655
         End
         Begin VB.Label lblDateOfReturn 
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
            Height          =   345
            Left            =   7200
            TabIndex        =   26
            Top             =   360
            Width           =   2295
         End
         Begin VB.Label Label16 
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
            ForeColor       =   &H00404040&
            Height          =   255
            Left            =   4920
            TabIndex        =   25
            Top             =   2280
            Width           =   615
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "TIME :"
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
            Height          =   240
            Left            =   7800
            TabIndex        =   24
            Top             =   2280
            Width           =   495
         End
         Begin VB.Label lblTime 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   8400
            TabIndex        =   23
            Top             =   2280
            Width           =   1215
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            Caption         =   "VALID ID NUMBER :"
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
            TabIndex        =   22
            Top             =   1800
            Width           =   1695
         End
         Begin VB.Label Label20 
            Alignment       =   2  'Center
            Caption         =   "SEX :"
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
            TabIndex        =   21
            Top             =   840
            Width           =   495
         End
         Begin VB.Label LblDate 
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
            Height          =   345
            Left            =   5520
            TabIndex        =   20
            Top             =   2280
            Width           =   2055
         End
         Begin VB.Label Label21 
            Caption         =   "DOB :"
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
            Index           =   0
            Left            =   6720
            TabIndex        =   19
            Top             =   1320
            Width           =   495
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   2895
         Left            =   -74760
         TabIndex        =   104
         ToolTipText     =   "Database Records For All Loan Payments"
         Top             =   5040
         Width           =   13575
         _ExtentX        =   23945
         _ExtentY        =   5106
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
      Begin VB.Shape Shape1 
         Height          =   3375
         Left            =   -74880
         Shape           =   4  'Rounded Rectangle
         Top             =   4800
         Width           =   13815
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   -75000
         X2              =   -60960
         Y1              =   4560
         Y2              =   4560
      End
   End
   Begin VB.Label lblPayOvertimeRate 
      Height          =   255
      Left            =   7920
      TabIndex        =   113
      Top             =   9600
      Width           =   615
   End
   Begin VB.Label lblCustName 
      Height          =   255
      Left            =   9240
      TabIndex        =   110
      Top             =   9720
      Width           =   495
   End
   Begin VB.Label lblSignature 
      Height          =   255
      Left            =   13080
      TabIndex        =   109
      Top             =   9600
      Width           =   735
   End
   Begin VB.Label lblCustSex 
      Height          =   255
      Left            =   12120
      TabIndex        =   108
      Top             =   9720
      Width           =   615
   End
   Begin VB.Label lblCustBalance 
      Height          =   255
      Left            =   11160
      TabIndex        =   107
      Top             =   9720
      Width           =   615
   End
   Begin VB.Label lblCustPhone 
      Height          =   255
      Left            =   10080
      TabIndex        =   106
      Top             =   9720
      Width           =   735
   End
   Begin VB.Label lblGuarSign 
      Height          =   255
      Left            =   3840
      TabIndex        =   103
      Top             =   9600
      Width           =   1455
   End
   Begin VB.Label lblCustSign 
      Height          =   255
      Left            =   2040
      TabIndex        =   102
      Top             =   9600
      Width           =   1335
   End
   Begin VB.Label lblCustPic 
      Height          =   255
      Left            =   240
      TabIndex        =   101
      Top             =   9600
      Width           =   1335
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "LOAN APPLICATION FORM"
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
      Left            =   5880
      TabIndex        =   7
      Top             =   240
      Width           =   4695
   End
   Begin VB.Image Image5 
      Height          =   855
      Left            =   0
      Picture         =   "frmLoan.frx":9390
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1335
   End
   Begin VB.Image Image2 
      Height          =   900
      Left            =   1320
      Picture         =   "frmLoan.frx":9C84
      Stretch         =   -1  'True
      Top             =   0
      Width           =   12840
   End
End
Attribute VB_Name = "frmLoan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

End Sub

Private Sub cboGuarSex_DropDown()
    On Error Resume Next
    
    cboGuarSex.Clear
    cboGuarSex.AddItem "MALE"
    cboGuarSex.AddItem "FEMALE"
End Sub

Private Sub CboSex_DropDown()
    On Error Resume Next
    
    CboSex.Clear
    CboSex.AddItem "MALE"
    CboSex.AddItem "FEMALE"
End Sub

Private Sub CboSex_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub ChkJoint_Click()
    On Error Resume Next
    If ChkJoint.Value = 1 Then
        txtName1.Enabled = True
        txtName2.Enabled = True
        txtName3.Enabled = True
    Else
        txtName1.Enabled = False
        txtName2.Enabled = False
        txtName3.Enabled = False
    End If
End Sub

Private Sub CmdAdd_Click()
    On Error Resume Next
    
    If CmdAdd.Caption = "&Add New" Then
        
        LoanRec.AddNew
        
        txtCustName.SetFocus
        CmdAdd.Caption = "&Cancel Session"
        Image1.Picture = LoadPicture("")
        Image3.Picture = LoadPicture("")
        Image4.Picture = LoadPicture("")
        CmdAdd.ToolTipText = "Cancel Loan Application Session"
        
        
        CmdLoad.Enabled = True
        cmdSign.Enabled = True
        CmdSave.Enabled = True
                
        txtCustName.Locked = False
        TxtAddress.Locked = False
        TxtPhoneNum.Locked = False
        txtGuarAccNum.Locked = False
        txtItemName.Locked = False
        txtValue.Locked = False
        DTPicker1.Enabled = True
        CboSex.Locked = False
        txtValidId.Locked = False
        txtLoanAmount.Locked = False
        
        CmdFirst.Enabled = False
        CmdLast.Enabled = False
        CmdNext.Enabled = False
        CmdPrevious.Enabled = False
        ChkJoint.Enabled = 1
        cmdConfirm.Enabled = True
        
        Opt90Days.Enabled = True
        Opt6months.Enabled = True
        Opt1Year.Enabled = True
        Opt2Years.Enabled = True
        Opt3Years.Enabled = True
    
    Else
        LoanRec.CancelBatch
        CmdAdd.Caption = "&Add New"
        CmdAdd.ToolTipText = "Apply For Loan"
        
            If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                CmdLoad.Enabled = False
                cmdSign.Enabled = False
                CmdSave.Enabled = False
                
                txtCustName.Locked = True
                TxtAddress.Locked = True
                TxtPhoneNum.Locked = True
                txtGuarAccNum.Locked = True
                txtItemName.Locked = True
                txtValue.Locked = True
                DTPicker1.Enabled = False
                CboSex.Locked = True
                txtValidId.Locked = True
                txtLoanAmount.Locked = True
            End If
        
        CmdFirst.Enabled = True
        CmdLast.Enabled = True
        CmdNext.Enabled = True
        CmdPrevious.Enabled = True
        ChkJoint.Value = 0
        ChkJoint.Enabled = False
        cmdConfirm.Enabled = False
        
        Opt90Days.Enabled = False
        Opt6months.Enabled = False
        Opt1Year.Enabled = False
        Opt2Years.Enabled = False
        Opt3Years.Enabled = False
        
        LoanRec.MoveLast
        
        Image1.Picture = LoadPicture(lblCustPic.Caption)
        Image3.Picture = LoadPicture(lblCustSign.Caption)
        Image4.Picture = LoadPicture(lblGuarSign.Caption)
    
    End If

End Sub

Private Sub cmdConfirm_Click()
    On Error Resume Next
    If txtGuarAccNum.Text <> "" Then
    
        With AccRec
            .MoveFirst
            .Find "[account_no]='" & Me.txtGuarAccNum.Text & "'"
                If .EOF Then
                    MsgBox "Account Number Does Not Exist !!. Enter a Valid Account Number", vbInformation + vbOKOnly, "TYPE MISMATCH"
                    Exit Sub
                End If
            lblGuarName.Caption = lblCustName.Caption
            lblPhoneNum.Caption = lblCustPhone.Caption
            lblAccBalance.Caption = lblCustBalance.Caption
            lblGuarSex.Caption = lblCustSex.Caption
            lblGuarSign.Caption = lblSignature.Caption
            Image4.Picture = LoadPicture(lblSignature.Caption)
        End With
        
    Else
        MsgBox "Enter a Valid Account Number In Order To Continue", vbInformation + vbOKOnly, "EMPTY FIELD"
        Exit Sub
    End If
End Sub

Private Sub CmdFirst_Click()
    On Error GoTo dem
    LoanRec.MoveFirst
    Image1.Picture = LoadPicture(lblCustPic.Caption)
    Image3.Picture = LoadPicture(lblCustSign.Caption)
    Image4.Picture = LoadPicture(lblGuarSign.Caption)
dem:
    Exit Sub
End Sub

Private Sub CmdLast_Click()
    On Error GoTo dem
    LoanRec.MoveLast
    Image1.Picture = LoadPicture(lblCustPic.Caption)
    Image3.Picture = LoadPicture(lblCustSign.Caption)
    Image4.Picture = LoadPicture(lblGuarSign.Caption)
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
                Image1.Picture = LoadPicture(CommonDialog1.FileName)
                lblCustPic.Caption = CommonDialog1.FileName
            End If
    End With
End Sub

Private Sub CmdNext_Click()
    On Error GoTo dem
    With LoanRec
    .MoveNext
    Image1.Picture = LoadPicture(lblCustPic.Caption)
    Image3.Picture = LoadPicture(lblCustSign.Caption)
    Image4.Picture = LoadPicture(lblGuarSign.Caption)
    If .EOF Then
    .MoveLast
    Image1.Picture = LoadPicture(lblCustPic.Caption)
    Image3.Picture = LoadPicture(lblCustSign.Caption)
    Image4.Picture = LoadPicture(lblGuarSign.Caption)
    MsgBox "End Of File ,No Records Available", vbInformation, "END OF RECORDS"
    End If
    End With
dem:
    Exit Sub
End Sub

Private Sub cmdPay_Click()
    On Error Resume Next
    
    If cmdPay.Caption = "&Pay Loan" Then
    
        LoanPaymentRec.AddNew
        
        txtPayLoanNum.SetFocus
        cmdPay.Caption = "&Cancel Session"
        cmdPay.ToolTipText = "Cancel Loan Payment Session"
        
        txtPayLoanNum.Locked = False
        cmdPayFirst.Enabled = False
        cmdPayLast.Enabled = False
        cmdPayNext.Enabled = False
        cmdPayPrevious.Enabled = False
        cmdPayConfirm.Enabled = True
    
    Else
        LoanPaymentRec.CancelBatch
        cmdPay.Caption = "&Pay Loan"
        cmdPay.ToolTipText = "Pay For Loan Taken"
        
        
            If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                txtPayLoanNum.Locked = True
            End If
        
        cmdPayFirst.Enabled = True
        cmdPayLast.Enabled = True
        cmdPayNext.Enabled = True
        cmdPayPrevious.Enabled = True
        cmdPayConfirm.Enabled = False
        cmdPaySave.Enabled = False
        
        LoanPaymentRec.MoveLast
    End If
End Sub

Private Sub cmdPayConfirm_Click()
    On Error Resume Next
    Dim Amount, Rate, OverTimeRate, OverTimeAmount, Interest As Double
    Dim DateOfReturn As Date
    
    If txtPayLoanNum.Text <> "" Then
    
        With LoanRec
            .MoveFirst
            .Find "[loan_number]='" & Me.txtPayLoanNum.Text & "'"
                If .EOF Then
                    MsgBox "Loan Number Does Not Exist !!. Enter a Valid Loan Number", vbInformation + vbOKOnly, "TYPE MISMATCH"
                    txtPayLoanNum.SetFocus
                    Exit Sub
                End If
                
                cmdPaySave.Enabled = True
                DateOfReturn = lblDateOfReturn.Caption
                Amount = Val(txtLoanAmount.Text)
                Rate = Val(lblInterestRate.Caption)
                OverTimeRate = Val(lblPayOvertimeRate.Caption)
                
                lblPayCustName.Caption = txtCustName.Text
                lblPayLoanAmount.Caption = txtLoanAmount.Text
                Interest = (Rate / 100) * Amount
                
                    If Date > DateOfReturn Then
                        OverTimeAmount = (OverTimeRate / 100) * Amount
                        lblInterestAmount.Caption = Interest
                        lblAmountDue.Caption = Amount + OverTimeAmount + Interest
                        lblAmountPaid.Caption = lblAmountDue.Caption
                        lblChargeRate.Caption = lblPayOvertimeRate.Caption
                        lblChargeAmount.Caption = OverTimeAmount
                    Else
                        lblInterestAmount.Caption = Interest
                        lblAmountDue.Caption = Amount + Interest
                        lblAmountPaid.Caption = lblAmountDue.Caption
                    End If
        End With
        
    Else
        MsgBox "Enter a Valid Loan Number In Order To Continue", vbInformation + vbOKOnly, "EMPTY FIELD"
        Exit Sub
    End If
End Sub

Private Sub cmdPayFirst_Click()
    On Error Resume Next
    LoanPaymentRec.MoveFirst
End Sub

Private Sub cmdPayLast_Click()
    On Error Resume Next
    LoanPaymentRec.MoveLast
End Sub

Private Sub cmdPayNext_Click()
    On Error Resume Next
    With LoanPaymentRec
    .MoveNext
    If .EOF Then
    .MoveLast
    MsgBox "End Of File ,No Records Available", vbInformation, "END OF RECORDS"
    End If
    End With
End Sub

Private Sub cmdPayPrevious_Click()
    On Error Resume Next
    With LoanPaymentRec
    .MovePrevious
    If .BOF Then
    .MoveFirst
    MsgBox "Begining Of File ,No Records Available", vbInformation, "BEGINING OF RECORDS"
    End If
    End With
End Sub

Private Sub cmdPaySave_Click()
    On Error Resume Next
            
        lblPayDate.Caption = Date
        lblPayTime.Caption = Time
        
        With Cnn
            .Execute "insert into loan_payment values ('" & txtPayLoanNum.Text & "','" & lblPayCustName.Caption & "','" & _
            lblPayLoanAmount.Caption & "','" & lblInterestRate.Caption & "','" & lblAmountDue.Caption & "','" & lblAmountPaid.Caption & "','" & lblChargeAmount.Caption & _
            "', '" & lblChargeRate.Caption & "', '" & lblPayDate.Caption & "', '" & lblPayTime.Caption & "')"
            MsgBox "Records Saved Successfully", vbInformation + vbOKOnly, "SAVED"
            
            cmdWithdraw.Caption = "&Pay Loan"
        End With
            
        Cnn.Execute "delete * from loan where loan_number = '" & txtPayLoanNum.Text & "'"
        LoanRec.MoveLast
        
            If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                txtPayLoanNum.Locked = True
            End If
        
        cmdPaySave.Enabled = False
        cmdPayFirst.Enabled = True
        cmdPayLast.Enabled = True
        cmdPayNext.Enabled = True
        cmdPayPrevious.Enabled = True
        cmdPayConfirm.Enabled = False
            
        LoanPaymentRec.MoveLast
End Sub

Private Sub CmdPrevious_Click()
    On Error GoTo dem
    With LoanRec
    .MovePrevious
    Image1.Picture = LoadPicture(lblCustPic.Caption)
    Image3.Picture = LoadPicture(lblCustSign.Caption)
    Image4.Picture = LoadPicture(lblGuarSign.Caption)
    If .BOF Then
    .MoveFirst
    Image1.Picture = LoadPicture(lblCustPic.Caption)
    Image3.Picture = LoadPicture(lblCustSign.Caption)
    Image4.Picture = LoadPicture(lblGuarSign.Caption)
    MsgBox "Begining Of File ,No Records Available", vbInformation, "BEGINING OF RECORDS"
    End If
    End With
dem:
    Exit Sub
End Sub

Private Sub CmdSave_Click()
    On Error Resume Next
    If (txtCustName.Text <> "") And (TxtAddress.Text <> "") And (TxtPhoneNum.Text <> "") And (txtLoanAmount.Text <> "") And (txtValidId.Text <> "") And (CboSex.Text <> "") Then
        
        If (lblCustPic.Caption <> "") And (lblCustSign.Caption <> "") Then
           
                If lblTimePeriod.Caption <> "" Then
                    
                    'If ChkJoint.Value = 1 Then GoTo Test
                    
                        If (txtItemName.Text <> "" And txtValue.Text <> "") Or (lblGuarName.Caption <> "") Then
                        
                            If lblLoanNum.Caption = "" Then
                                LoanNum
                            End If
                            
                            If LblDate.Caption = "" Then
                                LblDate.Caption = Date
                            End If
                            
                            If lblTime.Caption = "" Then
                                lblTime.Caption = Time
                            End If
                            
                                
                                
                                With Cnn
                                    .Execute "insert into loan values ('" & lblLoanNum.Caption & _
                                    "', '" & txtCustName.Text & "', '" & TxtPhoneNum.Text & "', '" & txtValidId.Text & _
                                    "', '" & DTPicker1.Value & "', '" & TxtAddress.Text & "', '" & CboSex.Text & "', '" & LblDate.Caption & _
                                    "', '" & lblTime.Caption & "', '" & lblCustPic.Caption & "', '" & lblCustSign.Caption & "', '" & txtLoanAmount.Text & "', '" & lblInterestRate.Caption & _
                                    "', '" & txtName1.Text & "', '" & txtName2.Text & "', '" & txtName3.Text & "', '" & lblTimePeriod.Caption & "', '" & lblDateOfReturn.Caption & "', '" & txtItemName.Text & "', '" & txtValue.Text & _
                                    "', '" & lblGuarName.Caption & "', '" & txtGuarAccNum.Text & "', '" & lblAccBalance.Caption & "', '" & lblGuarSex.Caption & "', '" & lblPhoneNum.Caption & "', '" & lblGuarSign.Caption & "')"
                                    MsgBox "Records saved Successfully", vbInformation + vbOKOnly, "SAVED"

                                    LoanRec.MoveLast
                                    CmdAdd.Caption = "&Add New"
                                End With
                                
                                    If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                                        CmdLoad.Enabled = False
                                        cmdSign.Enabled = False
                                        CmdSave.Enabled = False
                                        
                                        txtCustName.Locked = True
                                        TxtAddress.Locked = True
                                        TxtPhoneNum.Locked = True
                                        txtGuarAccNum.Locked = True
                                        txtItemName.Locked = True
                                        txtValue.Locked = True
                                        DTPicker1.Enabled = False
                                        CboSex.Locked = True
                                        txtPayLoanNum.Locked = True
                                        txtValidId.Locked = True
                                        txtLoanAmount.Locked = True
                                    End If
                                
                                CmdFirst.Enabled = True
                                CmdLast.Enabled = True
                                CmdNext.Enabled = True
                                CmdPrevious.Enabled = True
                                ChkJoint.Value = 0
                                ChkJoint.Enabled = False
                                cmdConfirm.Enabled = False
                                
                                Opt90Days.Enabled = False
                                Opt6months.Enabled = False
                                Opt1Year.Enabled = False
                                Opt2Years.Enabled = False
                                Opt3Years.Enabled = False
                                
                                Image1.Picture = LoadPicture(lblCustPic.Caption)
                                Image3.Picture = LoadPicture(lblCustSign.Caption)
                                Image4.Picture = LoadPicture(lblGuarSign.Caption)
                        Else
                            MsgBox "Sorry, You Are Not Eligible For This Loan. You Must Provide a Colateral Security Or a Guaranter.", vbInformation + vbOKOnly, "NOT ELIGIBLE"
                            Exit Sub
                        End If
                        
'Test:
                       ' If (txtName1.Text = "") Or (txtName2.Text = "") Or (txtName3.Text = "") Then
                            'MsgBox "Enter Name(s) Of Partner(s) In Order To Continue", vbInformation + vbOKOnly, "EMPTY FIELDS"
                            'Exit Sub
                        'End If
                        
            Else
                MsgBox "Select The Time Period For The Loan In Order To Continue", vbInformation + vbOKOnly, "SELECT TIME PERIOD"
                Exit Sub
            End If
            
        Else
            MsgBox "Upload Customer's Picture And Signature For Processing !!!", vbInformation + vbOKOnly, "EMPTY FIELDS"
            Exit Sub
        End If
    Else
        MsgBox "Empty Fields Detected. Please Enter Data For Processing !!!", vbInformation + vbOKOnly, "EMPTY FIELDS"
        Exit Sub
    End If
End Sub

Private Sub cmdSign_Click()
    On Error Resume Next
    With CommonDialog1
        .Filter = "Picture Files |*.bmp;*.wmf;*.jpg;*.gif;*.dat;*.pcx;*.psd;*.png"
        .CancelError = True
        .ShowOpen
            If Err Then
                Exit Sub
            Else
                Image3.Picture = LoadPicture(CommonDialog1.FileName)
                lblCustSign.Caption = CommonDialog1.FileName
            End If
    End With
End Sub

Private Sub Form_Load()
    On Error Resume Next
    
    Connect
    
    Set lblLoanNum.DataSource = LoanRec
    lblLoanNum.DataField = "loan_number"
    
    Set txtCustName.DataSource = LoanRec
    txtCustName.DataField = "customer_name"
    
    Set TxtAddress.DataSource = LoanRec
    TxtAddress.DataField = "address"
    
    Set TxtPhoneNum.DataSource = LoanRec
    TxtPhoneNum.DataField = "phone_number"
    
    Set txtLoanAmount.DataSource = LoanRec
    txtLoanAmount.DataField = "loan_amount"
    
    Set txtValidId.DataSource = LoanRec
    txtValidId.DataField = "valid_id_number"
    
    Set txtItemName.DataSource = LoanRec
    txtItemName.DataField = "name_of_colateral"
    
    Set txtValue.DataSource = LoanRec
    txtValue.DataField = "value_of_colateral"
    
    Set lblInterestRate.DataSource = LoanRec
    lblInterestRate.DataField = "interest_rate"
    
    Set lblDateOfReturn.DataSource = LoanRec
    lblDateOfReturn.DataField = "return_date"
    
    Set LblDate.DataSource = LoanRec
    LblDate.DataField = "date_of_transaction"
    
    Set lblTime.DataSource = LoanRec
    lblTime.DataField = "time_of_transaction"
    
    Set CboSex.DataSource = LoanRec
    CboSex.DataField = "sex"
    
    Set DTPicker1.DataSource = LoanRec
    DTPicker1.DataField = "date_of_birth"
    
    Set txtName1.DataSource = LoanRec
    txtName1.DataField = "name_1"
    
    Set txtName2.DataSource = LoanRec
    txtName2.DataField = "name_2"
    
    Set txtName3.DataSource = LoanRec
    txtName3.DataField = "name_3"
    
    Set lblGuarName.DataSource = LoanRec
    lblGuarName.DataField = "name_of_guaranter"
    
    Set txtGuarAccNum.DataSource = LoanRec
    txtGuarAccNum.DataField = "account_number_of_guaranter"
    
    Set lblPhoneNum.DataSource = LoanRec
    lblPhoneNum.DataField = "phone_number_of_guaranter"
    
    Set lblAccBalance.DataSource = LoanRec
    lblAccBalance.DataField = "account_balance_of_guaranter"
    
    Set lblGuarSex.DataSource = LoanRec
    lblGuarSex.DataField = "sex_of_guaranter"
    
    Set lblTimePeriod.DataSource = LoanRec
    lblTimePeriod.DataField = "time_period"
    
    Set lblCustPic.DataSource = LoanRec
    lblCustPic.DataField = "picture"
    
    Set lblCustSign.DataSource = LoanRec
    lblCustSign.DataField = "signature"
    
    Set lblGuarSign.DataSource = LoanRec
    lblGuarSign.DataField = "signature_of_guaranter"
    
    
    
    Set txtPayLoanNum.DataSource = LoanPaymentRec
    txtPayLoanNum.DataField = "loan_number"
    
    Set lblPayCustName.DataSource = LoanPaymentRec
    lblPayCustName.DataField = "customer_name"
    
    Set lblPayLoanAmount.DataSource = LoanPaymentRec
    lblPayLoanAmount.DataField = "loan_amount"
    
    Set lblInterestAmount.DataSource = LoanPaymentRec
    lblInterestAmount.DataField = "interest"
    
    Set lblAmountDue.DataSource = LoanPaymentRec
    lblAmountDue.DataField = "amount_due"
    
    Set lblAmountPaid.DataSource = LoanPaymentRec
    lblAmountPaid.DataField = "amount_paid"
    
    Set lblChargeAmount.DataSource = LoanPaymentRec
    lblChargeAmount.DataField = "overtime_amount"
    
    Set lblChargeRate.DataSource = LoanPaymentRec
    lblChargeRate.DataField = "overtime_rate"
    
    Set lblPayTime.DataSource = LoanPaymentRec
    lblPayTime.DataField = "time_of_transaction"
    
    Set lblPayDate.DataSource = LoanPaymentRec
    lblPayDate.DataField = "date_of_transaction"
    
    Set DataGrid1.DataSource = LoanPaymentRec
    
    ChkJoint.Enabled = False
    txtName1.Enabled = False
    txtName2.Enabled = False
    txtName3.Enabled = False
    
    Opt90Days.Enabled = False
    Opt6months.Enabled = False
    Opt1Year.Enabled = False
    Opt2Years.Enabled = False
    Opt3Years.Enabled = False
    
    cmdConfirm.Enabled = False
    cmdPayConfirm.Enabled = False
    cmdPaySave.Enabled = False
    
    Set lblCustName.DataSource = AccRec
    lblCustName.DataField = "account_name"
    
    Set lblCustPhone.DataSource = AccRec
    lblCustPhone.DataField = "phone_number"
    
    Set lblCustBalance.DataSource = AccRec
    lblCustBalance.DataField = "account_balance"
    
    Set lblCustSex.DataSource = AccRec
    lblCustSex.DataField = "sex"
    
    Set lblSignature.DataSource = AccRec
    lblSignature.DataField = "signature"
    
    Set lblPayOvertimeRate.DataSource = OverTimeChargesRec
    lblPayOvertimeRate.DataField = "rate"
    
    Image1.Picture = LoadPicture(lblCustPic.Caption)
    Image3.Picture = LoadPicture(lblCustSign.Caption)
    Image4.Picture = LoadPicture(lblGuarSign.Caption)
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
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
    
    MDIFrmAccount.StatusBar1.Panels(4).Text = ""
End Sub

Private Sub txtSearch3_Click()

End Sub

Private Sub Opt1Year_Click()
    On Error Resume Next
    Dim Amount As Double
    Amount = Val(txtLoanAmount.Text)
    
    If Opt1Year.Value = True Then
        If Amount >= Loan1YearRec.Fields(10).Value Then
            lblInterestRate.Caption = Loan1YearRec.Fields(11).Value
        ElseIf Amount >= Loan1YearRec.Fields(8).Value Then
            lblInterestRate.Caption = Loan1YearRec.Fields(9).Value
        ElseIf Amount >= Loan1YearRec.Fields(6) Then
            lblInterestRate.Caption = Loan1YearRec.Fields(7).Value
        ElseIf Amount >= Loan1YearRec.Fields(4).Value Then
            lblInterestRate.Caption = Loan1YearRec.Fields(5).Value
        ElseIf Amount >= Loan1YearRec.Fields(2).Value Then
            lblInterestRate.Caption = Loan1YearRec.Fields(3).Value
        ElseIf Amount >= Loan1YearRec.Fields(0).Value Then
            lblInterestRate.Caption = Loan1YearRec.Fields(1).Value
        End If
        
        lblDateOfReturn.Caption = Date + 365
        lblTimePeriod.Caption = "1 YEAR"
    End If
End Sub

Private Sub Opt2Years_Click()
    On Error Resume Next
    Dim Amount As Double
    Amount = Val(txtLoanAmount.Text)
    
    If Opt2Years.Value = True Then
        If Amount >= Loan2YearsRec.Fields(10).Value Then
            lblInterestRate.Caption = Loan2YearsRec.Fields(11).Value
        ElseIf Amount >= Loan2YearsRec.Fields(8).Value Then
            lblInterestRate.Caption = Loan2YearsRec.Fields(9).Value
        ElseIf Amount >= Loan2YearsRec.Fields(6).Value Then
            lblInterestRate.Caption = Loan2YearsRec.Fields(7).Value
        ElseIf Amount >= Loan2YearsRec.Fields(4).Value Then
            lblInterestRate.Caption = Loan2YearsRec.Fields(5).Value
        ElseIf Amount >= Loan2YearsRec.Fields(2).Value Then
            lblInterestRate.Caption = Loan2YearsRec.Fields(3).Value
        ElseIf Amount >= Loan2YearsRec.Fields(0).Value Then
            lblInterestRate.Caption = Loan2YearsRec.Fields(1).Value
        End If
        
        lblDateOfReturn.Caption = Date + 730
        lblTimePeriod.Caption = "2 YEARS"
    End If
End Sub

Private Sub Opt6months_Click()
    On Error Resume Next
    Dim Amount As Double
    Amount = Val(txtLoanAmount.Text)
    
    If Opt6months.Value = True Then
        If Amount >= Loan6MonthsRec.Fields(10).Value Then
            lblInterestRate.Caption = Loan6MonthsRec.Fields(11).Value
        ElseIf Amount >= Loan6MonthsRec.Fields(8).Value Then
            lblInterestRate.Caption = Loan6MonthsRec.Fields(9).Value
        ElseIf Amount >= Loan6MonthsRec.Fields(6).Value Then
            lblInterestRate.Caption = Loan6MonthsRec.Fields(7).Value
        ElseIf Amount >= Loan6MonthsRec.Fields(4).Value Then
            lblInterestRate.Caption = Loan6MonthsRec.Fields(5).Value
        ElseIf Amount >= Loan6MonthsRec.Fields(2).Value Then
            lblInterestRate.Caption = Loan6MonthsRec.Fields(3).Value
        ElseIf Amount >= Loan6MonthsRec.Fields(0).Value Then
            lblInterestRate.Caption = Loan6MonthsRec.Fields(1).Value
        End If
        
        lblDateOfReturn.Caption = Date + 180
        lblTimePeriod.Caption = "6 MONTHS"
    End If
End Sub

Private Sub Opt90Days_Click()
    On Error Resume Next
    Dim Amount As Double
    Amount = Val(txtLoanAmount.Text)
    
    If Opt90Days.Value = True Then
        If Amount >= Loan90DaysRec.Fields(10).Value Then
            lblInterestRate.Caption = Loan90DaysRec.Fields(11).Value
        ElseIf Amount >= Loan90DaysRec.Fields(8).Value Then
            lblInterestRate.Caption = Loan90DaysRec.Fields(9).Value
        ElseIf Amount >= Loan90DaysRec.Fields(6).Value Then
            lblInterestRate.Caption = Loan90DaysRec.Fields(7).Value
        ElseIf Amount >= Loan90DaysRec.Fields(4).Value Then
            lblInterestRate.Caption = Loan90DaysRec.Fields(5).Value
        ElseIf Amount >= Loan90DaysRec.Fields(2).Value Then
            lblInterestRate.Caption = Loan90DaysRec.Fields(3).Value
        ElseIf Amount >= Loan90DaysRec.Fields(0).Value Then
            lblInterestRate.Caption = Loan90DaysRec.Fields(1).Value
        End If
        
       lblDateOfReturn.Caption = Date + 90
       lblTimePeriod.Caption = "90 DAYS"
    End If
End Sub

Private Sub Opt3Years_Click()
    On Error Resume Next
    Dim Amount As Double
    Amount = Val(txtLoanAmount.Text)
    
    If Opt3Years.Value = True Then
        If Amount >= Loan3YearsRec.Fields(10).Value Then
            lblInterestRate.Caption = Loan3YearsRec.Fields(11).Value
        ElseIf Amount >= Loan3YearsRec.Fields(8).Value Then
            lblInterestRate.Caption = Loan3YearsRec.Fields(9).Value
        ElseIf Amount >= Loan3YearsRec.Fields(6).Value Then
            lblInterestRate.Caption = Loan3YearsRec.Fields(7).Value
        ElseIf Amount >= Loan3YearsRec.Fields(4).Value Then
            lblInterestRate.Caption = Loan3YearsRec.Fields(5).Value
        ElseIf Amount >= Loan3YearsRec.Fields(2).Value Then
            lblInterestRate.Caption = Loan3YearsRec.Fields(3).Value
        ElseIf Amount >= Loan3YearsRec.Fields(0).Value Then
            lblInterestRate.Caption = Loan3YearsRec.Fields(1).Value
        End If
        
        lblDateOfReturn.Caption = Date + 1095
        lblTimePeriod.Caption = "3 YEARS"
    End If
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
    If SSTab1.Tab = 0 Then
            MDIFrmAccount.MnuAccDatabase.Enabled = False
            MDIFrmAccount.MnuDeptDatabase.Enabled = False
            MDIFrmAccount.MnuWithDatabase.Enabled = False
            MDIFrmAccount.MnuLoanAppDatabase.Enabled = True
            MDIFrmAccount.MnuPaymentDatabase.Enabled = False
            MDIFrmAccount.MnuFDDatabase.Enabled = False
            MDIFrmAccount.MnuFDWithDatabase.Enabled = False
            
            MDIFrmAccount.MnuCustomers.Enabled = False
            MDIFrmAccount.MnuDept.Enabled = False
            MDIFrmAccount.MnuWith.Enabled = False
            MDIFrmAccount.MnuFindLoanApp.Enabled = True
            MDIFrmAccount.MnuFindLoanPayment.Enabled = False
            MDIFrmAccount.MnuFindFD.Enabled = False
            MDIFrmAccount.MnuFindFDWith.Enabled = False
            
            MDIFrmAccount.MnuCustAccSort.Enabled = False
            MDIFrmAccount.MnuCustDeptSort.Enabled = False
            MDIFrmAccount.MnuCustWithSort.Enabled = False
            MDIFrmAccount.MnuLoanApp.Enabled = True
            MDIFrmAccount.MnuLoanPayment.Enabled = False
            MDIFrmAccount.MnuFixedDeposit.Enabled = False
            MDIFrmAccount.MnuFDWith.Enabled = False
            
            MDIFrmAccount.StatusBar1.Panels(4).Text = "LOAN APPLICATION FORM"
    Else
            MDIFrmAccount.MnuAccDatabase.Enabled = False
            MDIFrmAccount.MnuDeptDatabase.Enabled = False
            MDIFrmAccount.MnuWithDatabase.Enabled = False
            MDIFrmAccount.MnuLoanAppDatabase.Enabled = False
            MDIFrmAccount.MnuPaymentDatabase.Enabled = True
            MDIFrmAccount.MnuFDDatabase.Enabled = False
            MDIFrmAccount.MnuFDWithDatabase.Enabled = False
            
            MDIFrmAccount.MnuCustomers.Enabled = False
            MDIFrmAccount.MnuDept.Enabled = False
            MDIFrmAccount.MnuWith.Enabled = False
            MDIFrmAccount.MnuFindLoanApp.Enabled = False
            MDIFrmAccount.MnuFindLoanPayment.Enabled = True
            MDIFrmAccount.MnuFindFD.Enabled = False
            MDIFrmAccount.MnuFindFDWith.Enabled = False
            
            MDIFrmAccount.MnuCustAccSort.Enabled = False
            MDIFrmAccount.MnuCustDeptSort.Enabled = False
            MDIFrmAccount.MnuCustWithSort.Enabled = False
            MDIFrmAccount.MnuLoanApp.Enabled = False
            MDIFrmAccount.MnuLoanPayment.Enabled = True
            MDIFrmAccount.MnuFixedDeposit.Enabled = False
            MDIFrmAccount.MnuFDWith.Enabled = False
            
            MDIFrmAccount.StatusBar1.Panels(4).Text = "LOAN PAYMENT INFORMATION"
    End If
End Sub

Private Sub txtCustName_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtGuarAccNum_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtItemName_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtLoanAmount_Change()
    Opt90Days.Value = False
    Opt6months.Value = False
    Opt1Year.Value = False
    Opt2Years.Value = False
    Opt3Years.Value = False
End Sub

Private Sub txtLoanAmount_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = 46) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtName1_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtName2_Change()
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtName3_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub TxtPhoneNum_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtValue_LostFocus()
    txtCustName.SetFocus
End Sub
