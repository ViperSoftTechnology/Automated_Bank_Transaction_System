VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "Mscomctl.ocx"
Begin VB.MDIForm MDIFrmAccount 
   BackColor       =   &H00FF8080&
   ClientHeight    =   5145
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   12075
   Icon            =   "MDIFrmAccount.frx":0000
   LinkTopic       =   "MDIForm1"
   WindowState     =   2  'Maximized
   Begin VB.Timer Timer4 
      Interval        =   100
      Left            =   7920
      Top             =   3120
   End
   Begin VB.Timer Timer3 
      Interval        =   200
      Left            =   12840
      Top             =   2880
   End
   Begin VB.Timer Timer2 
      Interval        =   2000
      Left            =   12120
      Top             =   1320
   End
   Begin VB.Timer Timer1 
      Interval        =   3000
      Left            =   11040
      Top             =   1200
   End
   Begin VB.PictureBox picSideBar 
      Align           =   3  'Align Left
      BackColor       =   &H00404040&
      Height          =   3930
      Left            =   0
      ScaleHeight     =   3870
      ScaleWidth      =   4365
      TabIndex        =   1
      Top             =   840
      Width           =   4425
      Begin VB.Frame Frame1 
         BackColor       =   &H00404040&
         Caption         =   " FIXED DEPOSIT ACCOUNT"
         BeginProperty Font 
            Name            =   "Algerian"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   3375
         Left            =   120
         TabIndex        =   11
         Top             =   4320
         Width           =   4095
         Begin VB.Line Line12 
            BorderColor     =   &H00FFFFFF&
            BorderWidth     =   2
            X1              =   1560
            X2              =   1560
            Y1              =   240
            Y2              =   3360
         End
         Begin VB.Line Line10 
            BorderColor     =   &H00FFFFFF&
            BorderWidth     =   2
            X1              =   3120
            X2              =   3120
            Y1              =   240
            Y2              =   3360
         End
         Begin VB.Label TP2 
            BackStyle       =   0  'Transparent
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
            Height          =   300
            Left            =   1680
            TabIndex        =   32
            Top             =   1080
            Width           =   1335
         End
         Begin VB.Label TP3 
            BackStyle       =   0  'Transparent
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
            Height          =   300
            Left            =   1680
            TabIndex        =   31
            Top             =   1560
            Width           =   1335
         End
         Begin VB.Label TP4 
            BackStyle       =   0  'Transparent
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
            Height          =   300
            Left            =   1680
            TabIndex        =   30
            Top             =   2040
            Width           =   1335
         End
         Begin VB.Label TP6 
            BackStyle       =   0  'Transparent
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
            Height          =   255
            Left            =   1680
            TabIndex        =   29
            Top             =   3000
            Width           =   1335
         End
         Begin VB.Label TP5 
            BackStyle       =   0  'Transparent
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
            Height          =   300
            Left            =   1680
            TabIndex        =   28
            Top             =   2520
            Width           =   1335
         End
         Begin VB.Label R2 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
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
            Height          =   300
            Left            =   3240
            TabIndex        =   27
            Top             =   1080
            Width           =   735
         End
         Begin VB.Label R3 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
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
            Height          =   300
            Left            =   3240
            TabIndex        =   26
            Top             =   1560
            Width           =   735
         End
         Begin VB.Label R4 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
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
            Height          =   300
            Left            =   3240
            TabIndex        =   25
            Top             =   2040
            Width           =   735
         End
         Begin VB.Label R5 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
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
            Height          =   300
            Left            =   3240
            TabIndex        =   24
            Top             =   2520
            Width           =   735
         End
         Begin VB.Label R6 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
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
            Height          =   255
            Left            =   3240
            TabIndex        =   23
            Top             =   3000
            Width           =   735
         End
         Begin VB.Label A2 
            BackStyle       =   0  'Transparent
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
               Name            =   "Calibri"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   300
            Left            =   120
            TabIndex        =   22
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label A3 
            BackStyle       =   0  'Transparent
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
               Name            =   "Calibri"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   300
            Left            =   120
            TabIndex        =   21
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label A4 
            BackStyle       =   0  'Transparent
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
               Name            =   "Calibri"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   300
            Left            =   120
            TabIndex        =   20
            Top             =   2040
            Width           =   1215
         End
         Begin VB.Label A6 
            BackStyle       =   0  'Transparent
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
               Name            =   "Calibri"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   255
            Left            =   120
            TabIndex        =   19
            Top             =   3000
            Width           =   1215
         End
         Begin VB.Label A5 
            BackStyle       =   0  'Transparent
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
               Name            =   "Calibri"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   300
            Left            =   120
            TabIndex        =   18
            Top             =   2520
            Width           =   1215
         End
         Begin VB.Label R1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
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
            Height          =   300
            Left            =   3240
            TabIndex        =   17
            Top             =   600
            Width           =   735
         End
         Begin VB.Label TP1 
            BackStyle       =   0  'Transparent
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
            Height          =   300
            Left            =   1680
            TabIndex        =   16
            Top             =   600
            Width           =   1335
         End
         Begin VB.Label A1 
            BackStyle       =   0  'Transparent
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
               Name            =   "Calibri"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   300
            Left            =   120
            TabIndex        =   15
            Top             =   600
            Width           =   1215
         End
         Begin VB.Line Line9 
            BorderColor     =   &H00FFFFFF&
            BorderWidth     =   2
            X1              =   0
            X2              =   4080
            Y1              =   2880
            Y2              =   2880
         End
         Begin VB.Line Line8 
            BorderColor     =   &H00FFFFFF&
            BorderWidth     =   2
            X1              =   0
            X2              =   4080
            Y1              =   2400
            Y2              =   2400
         End
         Begin VB.Line Line7 
            BorderColor     =   &H00FFFFFF&
            BorderWidth     =   2
            X1              =   0
            X2              =   4080
            Y1              =   1920
            Y2              =   1920
         End
         Begin VB.Line Line6 
            BorderColor     =   &H00FFFFFF&
            BorderWidth     =   2
            X1              =   0
            X2              =   4080
            Y1              =   1440
            Y2              =   1440
         End
         Begin VB.Line Line5 
            BorderColor     =   &H00FFFFFF&
            BorderWidth     =   2
            X1              =   0
            X2              =   4080
            Y1              =   960
            Y2              =   960
         End
         Begin VB.Line Line4 
            BorderColor     =   &H00FFFFFF&
            BorderWidth     =   2
            X1              =   0
            X2              =   4080
            Y1              =   480
            Y2              =   480
         End
         Begin VB.Label lblTimePeriod 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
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
            Height          =   255
            Left            =   1680
            TabIndex        =   14
            Top             =   240
            Width           =   1335
         End
         Begin VB.Label lblPercent 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "RATE %"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3120
            TabIndex        =   13
            Top             =   240
            Width           =   855
         End
         Begin VB.Label lblAmount 
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT (GH¢)"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   12
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Label lblFixedDeposit 
         BackStyle       =   0  'Transparent
         Caption         =   "FIXED DEPOSIT"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1200
         MouseIcon       =   "MDIFrmAccount.frx":0442
         MousePointer    =   99  'Custom
         TabIndex        =   33
         ToolTipText     =   "Open a Fixed Deposit Account Right Here !!"
         Top             =   3600
         Width           =   1935
      End
      Begin VB.Image Image1 
         Height          =   480
         Index           =   4
         Left            =   120
         Picture         =   "MDIFrmAccount.frx":074C
         Stretch         =   -1  'True
         Top             =   3480
         Width           =   1005
      End
      Begin VB.Line Line11 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   3
         X1              =   0
         X2              =   4440
         Y1              =   960
         Y2              =   960
      End
      Begin VB.Shape Shape2 
         BorderColor     =   &H000080FF&
         BorderWidth     =   2
         Height          =   3375
         Left            =   0
         Shape           =   4  'Rounded Rectangle
         Top             =   4320
         Width           =   4335
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H000080FF&
         BorderWidth     =   2
         Height          =   1695
         Left            =   0
         Shape           =   4  'Rounded Rectangle
         Top             =   7920
         Width           =   4335
      End
      Begin VB.Image Image1 
         Height          =   480
         Index           =   3
         Left            =   120
         Picture         =   "MDIFrmAccount.frx":2B51
         Stretch         =   -1  'True
         Top             =   1080
         Width           =   1005
      End
      Begin VB.Image Image1 
         Height          =   480
         Index           =   2
         Left            =   120
         Picture         =   "MDIFrmAccount.frx":479C
         Stretch         =   -1  'True
         Top             =   2880
         Width           =   1005
      End
      Begin VB.Image Image1 
         Height          =   465
         Index           =   0
         Left            =   120
         Picture         =   "MDIFrmAccount.frx":5090
         Stretch         =   -1  'True
         Top             =   2280
         Width           =   1005
      End
      Begin VB.Image Image1 
         Height          =   480
         Index           =   1
         Left            =   120
         Picture         =   "MDIFrmAccount.frx":6A7B
         Stretch         =   -1  'True
         Top             =   1680
         Width           =   1005
      End
      Begin VB.Label lblStatus 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   10
         Top             =   600
         Width           =   2895
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "STATUS :"
         BeginProperty Font 
            Name            =   "Algerian"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   9
         Top             =   600
         Width           =   975
      End
      Begin VB.Label lblUser 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   8
         Top             =   120
         Width           =   2895
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Welcome :"
         BeginProperty Font 
            Name            =   "Algerian"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   120
         Width           =   1215
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   3
         X1              =   0
         X2              =   4560
         Y1              =   9720
         Y2              =   9720
      End
      Begin VB.Image imgCurrency 
         Height          =   1455
         Left            =   120
         Stretch         =   -1  'True
         Top             =   8040
         Width           =   4095
      End
      Begin VB.Label lblLoan 
         BackStyle       =   0  'Transparent
         Caption         =   "LOAN FACILITY"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1200
         MouseIcon       =   "MDIFrmAccount.frx":7A98
         MousePointer    =   99  'Custom
         TabIndex        =   6
         ToolTipText     =   "Fill Your Loan Application Form Right Here !!"
         Top             =   3000
         Width           =   1935
      End
      Begin VB.Label lblDeposit 
         BackStyle       =   0  'Transparent
         Caption         =   "DEPOSIT FORM"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1200
         MouseIcon       =   "MDIFrmAccount.frx":7DA2
         MousePointer    =   99  'Custom
         TabIndex        =   5
         ToolTipText     =   "Make All Deposits Right Here !!"
         Top             =   2400
         Width           =   1935
      End
      Begin VB.Label lblWithdrawal 
         BackStyle       =   0  'Transparent
         Caption         =   "WITHDRAWAL FORM"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1200
         MouseIcon       =   "MDIFrmAccount.frx":80AC
         MousePointer    =   99  'Custom
         TabIndex        =   4
         ToolTipText     =   "Make All Withrawals Right Here !!"
         Top             =   1800
         Width           =   2535
      End
      Begin VB.Label lblAccount 
         BackStyle       =   0  'Transparent
         Caption         =   "CUSTOMERS ACCOUNT"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1200
         MouseIcon       =   "MDIFrmAccount.frx":83B6
         MousePointer    =   99  'Custom
         TabIndex        =   3
         ToolTipText     =   "Create  a New Account And Also View Customers Account Information !!"
         Top             =   1200
         Width           =   2895
      End
      Begin VB.Image imgCards 
         Height          =   3135
         Left            =   240
         Stretch         =   -1  'True
         Top             =   4440
         Width           =   3855
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   3
         X1              =   0
         X2              =   4560
         Y1              =   7800
         Y2              =   7800
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   3
         X1              =   0
         X2              =   4440
         Y1              =   4200
         Y2              =   4200
      End
      Begin VB.Label Label2 
         BackColor       =   &H0080FFFF&
         Height          =   855
         Left            =   0
         TabIndex        =   2
         Top             =   0
         Width           =   4455
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12075
      _ExtentX        =   21299
      _ExtentY        =   1482
      ButtonWidth     =   2196
      ButtonHeight    =   1429
      Style           =   1
      ImageList       =   "i32x32"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   19
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Exit"
            Object.ToolTipText     =   "Exit Appplication"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Find"
            Object.ToolTipText     =   "Search/Find"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sort"
            Object.ToolTipText     =   "Sort"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Switch Users"
            Object.ToolTipText     =   "Switch To Different User"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Edit"
            Object.ToolTipText     =   "Edit Entries"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Reports"
            Object.ToolTipText     =   "Create Individual Reports"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Tools"
            Object.ToolTipText     =   "Tools"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Help"
            Object.ToolTipText     =   "Help Centre"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button19 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
      EndProperty
      BorderStyle     =   1
      MousePointer    =   99
      MouseIcon       =   "MDIFrmAccount.frx":86C0
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   9480
      Top             =   1200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList i32x32 
      Left            =   7800
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   32
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":89DA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":96B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":9C4E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":A1E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":A782
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":AD1C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":B2B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":B314
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":B8AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":BE48
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":C3E2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":C440
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":C49E
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":C4FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":C55A
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":CAF4
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":D7CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":E4A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":F182
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":FE5C
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":10B36
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":11810
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":124EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":131C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":13E9E
            Key             =   ""
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":14B78
            Key             =   ""
         EndProperty
         BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":15852
            Key             =   ""
         EndProperty
         BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":1652C
            Key             =   ""
         EndProperty
         BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":17206
            Key             =   ""
         EndProperty
         BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":17EE0
            Key             =   ""
         EndProperty
         BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":18BBA
            Key             =   ""
         EndProperty
         BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFrmAccount.frx":19894
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   34
      Top             =   4770
      Width           =   12075
      _ExtentX        =   21299
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   7
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   1
            Alignment       =   1
            Enabled         =   0   'False
            TextSave        =   "CAPS"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   2
            Alignment       =   1
            Enabled         =   0   'False
            TextSave        =   "NUM"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   2
            Object.Width           =   13229
            MinWidth        =   13229
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            TextSave        =   "11:40 AM"
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            TextSave        =   "10/3/2013"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Menu MnuFile 
      Caption         =   "&File"
      Begin VB.Menu MnuExit 
         Caption         =   "Exit"
         Shortcut        =   ^X
      End
   End
   Begin VB.Menu MnuFind 
      Caption         =   "Find"
      Begin VB.Menu MnuCustomers 
         Caption         =   "Customers Account By"
         Begin VB.Menu MnuCustAcc 
            Caption         =   "Account No."
         End
         Begin VB.Menu MnuFName 
            Caption         =   "First Name"
         End
         Begin VB.Menu MnuLName 
            Caption         =   "Last Name"
         End
      End
      Begin VB.Menu MnuDept 
         Caption         =   "Customers Deposit By"
         Begin VB.Menu MnuDeptTransId 
            Caption         =   "Transaction Id"
         End
         Begin VB.Menu MnuDeptAccNo 
            Caption         =   "Account No."
         End
         Begin VB.Menu MnuDeptDate 
            Caption         =   "Date Of Transaction"
         End
      End
      Begin VB.Menu MnuWith 
         Caption         =   "Customers Withdrawal By"
         Begin VB.Menu MnuWithTransId 
            Caption         =   "Transaction Id"
         End
         Begin VB.Menu MnuWithAccNo 
            Caption         =   "Account No."
         End
         Begin VB.Menu MnuWithDate 
            Caption         =   "Date Of Transaction"
         End
      End
      Begin VB.Menu MnuFindLoanApp 
         Caption         =   "Loan Application By"
         Begin VB.Menu MnuFindLoanNum 
            Caption         =   "Loan Number"
         End
         Begin VB.Menu MnuFindCustName 
            Caption         =   "Customer Name"
         End
         Begin VB.Menu MnuFindTransDate 
            Caption         =   "Date Of Transaction"
         End
      End
      Begin VB.Menu MnuFindLoanPayment 
         Caption         =   "Loan Payment By"
         Begin VB.Menu MnuFindPayNum 
            Caption         =   "Loan Number"
         End
         Begin VB.Menu MnuFindPayCustName 
            Caption         =   "Customer Name"
         End
         Begin VB.Menu MnuFindPayTransDate 
            Caption         =   "Date Of Transaction"
         End
      End
      Begin VB.Menu MnuFindFD 
         Caption         =   "Fixed Deposit Account By"
         Begin VB.Menu FindFDNum 
            Caption         =   "Fixed Deposit Number"
         End
         Begin VB.Menu MnuFindFDCustName 
            Caption         =   "Customer Name"
         End
         Begin VB.Menu MnuFindFDTransDate 
            Caption         =   "Date Of Transaction"
         End
      End
      Begin VB.Menu MnuFindFDWith 
         Caption         =   "Fixed Deposit Withdrawal By"
         Begin VB.Menu mnuFindFDWithNum 
            Caption         =   "Fixed Deposit Number"
         End
         Begin VB.Menu MnuFindFDWithCustName 
            Caption         =   "Customer Name"
         End
         Begin VB.Menu MnuFindFDWithTransDate 
            Caption         =   "Date Of Transaction"
         End
      End
   End
   Begin VB.Menu MnuSort 
      Caption         =   "Sort"
      Begin VB.Menu MnuCustAccSort 
         Caption         =   "Customers Account By:"
         Begin VB.Menu MnuAccount 
            Caption         =   "Account No."
         End
         Begin VB.Menu MnuFN 
            Caption         =   "First Name"
         End
         Begin VB.Menu MnuLN 
            Caption         =   "Last Name"
         End
      End
      Begin VB.Menu MnuCustDeptSort 
         Caption         =   "Customers Deposit By: "
         Begin VB.Menu MnuId 
            Caption         =   "Transaction Id"
         End
         Begin VB.Menu MnuNo 
            Caption         =   "Account No."
         End
         Begin VB.Menu MnuTransDate 
            Caption         =   "Date Of Transaction"
         End
      End
      Begin VB.Menu MnuCustWithSort 
         Caption         =   "Customers Withdrawals By:"
         Begin VB.Menu MnuWithId 
            Caption         =   "Transaction Id"
         End
         Begin VB.Menu MnuWithNo 
            Caption         =   "Account No."
         End
         Begin VB.Menu MnuWithTransDate 
            Caption         =   "Date Of Transaction"
         End
      End
      Begin VB.Menu MnuLoanApp 
         Caption         =   "Loan Application By:"
         Begin VB.Menu MnuLoanNum 
            Caption         =   "Loan Number"
         End
         Begin VB.Menu MnuCustName 
            Caption         =   "Customer Name"
         End
         Begin VB.Menu MnuLoanTransDate 
            Caption         =   "Date Of Transaction"
         End
      End
      Begin VB.Menu MnuLoanPayment 
         Caption         =   "Loan Payment By:"
         Begin VB.Menu MnuPayLoanNum 
            Caption         =   "Loan Number"
         End
         Begin VB.Menu MnuPayCustName 
            Caption         =   "Customer Name"
         End
         Begin VB.Menu MnuPayTransDate 
            Caption         =   "Date Of Transaction"
         End
      End
      Begin VB.Menu MnuFixedDeposit 
         Caption         =   "Fixed deposit Account By:"
         Begin VB.Menu MnuFDNum 
            Caption         =   "Fixed Deposit Number"
         End
         Begin VB.Menu MnuFDCustName 
            Caption         =   "Customer Name"
         End
         Begin VB.Menu MnuFDTransDate 
            Caption         =   "Date Of Transaction"
         End
      End
      Begin VB.Menu MnuFDWith 
         Caption         =   "Fixed Deposit Withdrawals By: "
         Begin VB.Menu MnuWithFDNum 
            Caption         =   "Fixed Deposit Number"
         End
         Begin VB.Menu MnuWithFDCustName 
            Caption         =   "Customer Name"
         End
         Begin VB.Menu MnuWithFDTransDate 
            Caption         =   "Date Of Transaction"
         End
      End
   End
   Begin VB.Menu MnuSwitch 
      Caption         =   "&Switch Users"
   End
   Begin VB.Menu MnuEdit 
      Caption         =   "&Edit"
      Begin VB.Menu MnuAccDatabase 
         Caption         =   "Delete All Records In Customers Account Database"
      End
      Begin VB.Menu MnuDeptDatabase 
         Caption         =   "Delete All Records In Deposit Database"
      End
      Begin VB.Menu MnuWithDatabase 
         Caption         =   "Delete All Records In Withdrawal Database"
      End
      Begin VB.Menu MnuLoanAppDatabase 
         Caption         =   "Delete All Records In Loan Application Database"
      End
      Begin VB.Menu MnuPaymentDatabase 
         Caption         =   "Delete All Records In Loan Payment Database"
      End
      Begin VB.Menu MnuFDDatabase 
         Caption         =   "Delete All Records In Fixed Deposit Account Database"
      End
      Begin VB.Menu MnuFDWithDatabase 
         Caption         =   "Delete All Records In Fixed Deposit Withdrawal Database"
      End
      Begin VB.Menu MnuEditApp 
         Caption         =   "EDIT APPLICATION CONFIGURATION"
      End
   End
   Begin VB.Menu MnuReports 
      Caption         =   "Reports"
      Begin VB.Menu MnuCusAcc 
         Caption         =   "Customers Accounts"
         Begin VB.Menu MnuCusAccGenRpt 
            Caption         =   "General Report"
         End
         Begin VB.Menu MnuCusAccIndRpt 
            Caption         =   "Individual Report"
         End
      End
      Begin VB.Menu MnuCusDep 
         Caption         =   "Customers Deposits"
         Begin VB.Menu mnuCusDepGenRpt 
            Caption         =   "General Report"
         End
         Begin VB.Menu MnuCusDepIndRpt 
            Caption         =   "Individual Report"
         End
      End
      Begin VB.Menu MnuCusWith 
         Caption         =   "Customers Withdrawals"
         Begin VB.Menu MnuCusWithGenRpt 
            Caption         =   "General Report"
         End
         Begin VB.Menu MnuCusWithIndRpt 
            Caption         =   "Individual Report"
         End
      End
      Begin VB.Menu MnuLoanFacility 
         Caption         =   "Loan Facility"
         Begin VB.Menu MnuLoanAppRpt 
            Caption         =   "All Loan Applicants"
         End
         Begin VB.Menu MnuPaidLoansRpt 
            Caption         =   "Paid Loans"
         End
         Begin VB.Menu MnuDefaultersRpt 
            Caption         =   "Defaulters"
         End
      End
      Begin VB.Menu MnuFDAccount 
         Caption         =   "Fixed Deposit Account"
         Begin VB.Menu MnuFDGeneralRpt 
            Caption         =   "General Report"
         End
         Begin VB.Menu MnuFDIndividualRpt 
            Caption         =   "Individual Report"
         End
         Begin VB.Menu MnuFDWithRpt 
            Caption         =   "Fixed Deposit Withdrawals"
         End
      End
      Begin VB.Menu MnuStatement 
         Caption         =   "Statement Of Account"
      End
   End
   Begin VB.Menu MnuTools 
      Caption         =   "&Tools"
      Begin VB.Menu MnuBackup 
         Caption         =   "Backup Database"
      End
      Begin VB.Menu MnuRestore 
         Caption         =   "Restore Database"
      End
      Begin VB.Menu MnuChange 
         Caption         =   "Change User Name And  Password"
      End
      Begin VB.Menu MnuCreate 
         Caption         =   "Create User"
      End
      Begin VB.Menu MnuDelete 
         Caption         =   "Delete User"
      End
      Begin VB.Menu MnuCalc 
         Caption         =   "System Calculator"
      End
      Begin VB.Menu MnuNotepad 
         Caption         =   "System Notepad"
      End
   End
   Begin VB.Menu MnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu MnuAboutProgrammer 
         Caption         =   "About The Programmer"
      End
      Begin VB.Menu MnuAboutApplication 
         Caption         =   "About The Application"
      End
   End
End
Attribute VB_Name = "MDIFrmAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Counter2 As Integer
Dim Num As Integer
Private Declare Function PlaySound Lib "winmm.dll" Alias "PlaySoundA" (ByVal lpszName As String, ByVal hModule As Long, ByVal dwFlags As Long) As Long

Private Sub FindFDNum_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER FIXED DEPOSIT NUMBER", "SEARCH", "", 6000, 6000)
        With FixedDepositRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[fixed_deposit_number]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub lblAccount_Click()
    On Error Resume Next
    Dim Sound As Long
    Sound = PlaySound(App.Path & "\click.wav", 0, 0)
    
    Load FrmAccount
    Unload FrmDeposit
    Unload FrmWithdrawal
    Unload frmLoan
    Unload frmFixedDeposit
    
    
    MnuCustomers.Enabled = True
    MnuDept.Enabled = False
    MnuWith.Enabled = False
    MnuFindLoanApp.Enabled = False
    MnuFindLoanPayment.Enabled = False
    MnuFindFD.Enabled = False
    MnuFindFDWith.Enabled = False
    
    MnuAccDatabase.Enabled = True
    MnuDeptDatabase.Enabled = False
    MnuWithDatabase.Enabled = False
    MnuLoanAppDatabase.Enabled = False
    MnuPaymentDatabase.Enabled = False
    MnuFDDatabase.Enabled = False
    MnuFDWithDatabase.Enabled = False
    
    MnuCustAccSort.Enabled = True
    MnuCustDeptSort.Enabled = False
    MnuCustWithSort.Enabled = False
    MnuLoanApp.Enabled = False
    MnuLoanPayment.Enabled = False
    MnuFixedDeposit.Enabled = False
    MnuFDWith.Enabled = False
    
    If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
        FrmAccount.cmdDelete.Enabled = False
        MnuAccDatabase.Enabled = False
        FrmAccount.CmdLoad.Enabled = False
        FrmAccount.cmdSign.Enabled = False
        FrmAccount.CmdSave.Enabled = False
        
        FrmAccount.TxtFName.Locked = True
        FrmAccount.TxtLName.Locked = True
        FrmAccount.TxtPhone.Locked = True
        FrmAccount.TxtBranch.Locked = True
        FrmAccount.TxtAddress.Locked = True
        FrmAccount.DTPicker1.Enabled = False
        FrmAccount.CboSex.Locked = True
        FrmAccount.CboAccType.Locked = True
        FrmAccount.txtNatId.Locked = True
        FrmAccount.txtEmail.Locked = True
        
    End If
End Sub

Private Sub lblAccount_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    lblAccount.ForeColor = vbWhite
    lblAccount.FontUnderline = True
End Sub

Private Sub lblDeposit_Click()
    On Error Resume Next
    Dim Sound As Long
    Sound = PlaySound(App.Path & "\click.wav", 0, 0)
    
    Load FrmDeposit
    Unload FrmAccount
    Unload FrmWithdrawal
    Unload frmLoan
    Unload frmFixedDeposit
    
    MnuCustomers.Enabled = False
    MnuDept.Enabled = True
    MnuWith.Enabled = False
    MnuFindLoanApp.Enabled = False
    MnuFindLoanPayment.Enabled = False
    MnuFindFD.Enabled = False
    MnuFindFDWith.Enabled = False
    
    MnuAccDatabase.Enabled = False
    MnuDeptDatabase.Enabled = True
    MnuWithDatabase.Enabled = False
    MnuLoanAppDatabase.Enabled = False
    MnuPaymentDatabase.Enabled = False
    MnuFDDatabase.Enabled = False
    MnuFDWithDatabase.Enabled = False
    
    MnuCustAccSort.Enabled = False
    MnuCustDeptSort.Enabled = True
    MnuCustWithSort.Enabled = False
    MnuLoanApp.Enabled = False
    MnuLoanPayment.Enabled = False
    MnuFixedDeposit.Enabled = False
    MnuFDWith.Enabled = False
    
    
    If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
        MnuDeptDatabase.Enabled = False
        
        FrmDeposit.TxtDeptAccNo.Locked = True
        FrmDeposit.txtAmount.Locked = True
        FrmDeposit.txtChequeNumber.Locked = True
        FrmDeposit.txtDescription.Locked = True
        FrmDeposit.txtPaidInBy.Locked = True
        FrmDeposit.OptCash.Enabled = False
        FrmDeposit.OptCheque.Enabled = False
        
    End If

End Sub

Private Sub lblDeposit_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    lblDeposit.ForeColor = vbWhite
    lblDeposit.FontUnderline = True
End Sub

Private Sub lblFixedDeposit_Click()
    On Error Resume Next
    Dim Sound As Long
    Sound = PlaySound(App.Path & "\click.wav", 0, 0)
    
    Load frmFixedDeposit
    Unload FrmDeposit
    Unload FrmAccount
    Unload FrmWithdrawal
    Unload frmLoan
    
        If frmFixedDeposit.SSTab1.Tab = 0 Then
            MnuAccDatabase.Enabled = False
            MnuDeptDatabase.Enabled = False
            MnuWithDatabase.Enabled = False
            MnuLoanAppDatabase.Enabled = False
            MnuPaymentDatabase.Enabled = False
            MnuFDDatabase.Enabled = True
            MnuFDWithDatabase.Enabled = False
            
            MnuCustomers.Enabled = False
            MnuDept.Enabled = False
            MnuWith.Enabled = False
            MnuFindLoanApp.Enabled = False
            MnuFindLoanPayment.Enabled = False
            MnuFindFD.Enabled = True
            MnuFindFDWith.Enabled = False
            
            MnuCustAccSort.Enabled = False
            MnuCustDeptSort.Enabled = False
            MnuCustWithSort.Enabled = False
            MnuLoanApp.Enabled = False
            MnuLoanPayment.Enabled = False
            MnuFixedDeposit.Enabled = True
            MnuFDWith.Enabled = False
            
            MDIFrmAccount.StatusBar1.Panels(5).Text = "FIXED DEPOSIT ACCOUNT"
        Else
            MnuAccDatabase.Enabled = False
            MnuDeptDatabase.Enabled = False
            MnuWithDatabase.Enabled = False
            MnuLoanAppDatabase.Enabled = False
            MnuPaymentDatabase.Enabled = False
            MnuFDDatabase.Enabled = False
            MnuFDWithDatabase.Enabled = True
            
            MnuCustomers.Enabled = False
            MnuDept.Enabled = False
            MnuWith.Enabled = False
            MnuFindLoanApp.Enabled = False
            MnuFindLoanPayment.Enabled = False
            MnuFindFD.Enabled = False
            MnuFindFDWith.Enabled = True
            
            MnuCustAccSort.Enabled = False
            MnuCustDeptSort.Enabled = False
            MnuCustWithSort.Enabled = False
            MnuLoanApp.Enabled = False
            MnuLoanPayment.Enabled = False
            MnuFixedDeposit.Enabled = False
            MnuFDWith.Enabled = True
            
            MDIFrmAccount.StatusBar1.Panels(5).Text = "FIXED DEPOSIT WITHDRAWAL FORM"
        End If
        
        If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
            MnuFDDatabase.Enabled = False
            MnuFDWithDatabase.Enabled = False
            frmFixedDeposit.CmdLoad.Enabled = False
            frmFixedDeposit.cmdSign.Enabled = False
            frmFixedDeposit.CmdSave.Enabled = False
                
            frmFixedDeposit.txtPayableTo.Locked = True
            frmFixedDeposit.TxtAddress.Locked = True
            frmFixedDeposit.TxtPhoneNum.Locked = True
            frmFixedDeposit.DTPicker1.Enabled = False
            frmFixedDeposit.CboSex.Locked = True
            frmFixedDeposit.txtValidId.Locked = True
            frmFixedDeposit.txtAmount.Locked = True
            frmFixedDeposit.txtWithFixDepNum.Locked = False
        End If
End Sub

Private Sub lblFixedDeposit_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    lblFixedDeposit.ForeColor = vbWhite
    lblFixedDeposit.FontUnderline = True
End Sub

Private Sub lblLoan_Click()
    On Error Resume Next
    Dim Sound As Long
    Sound = PlaySound(App.Path & "\click.wav", 0, 0)
    
    Load frmLoan
    Unload FrmDeposit
    Unload FrmAccount
    Unload FrmWithdrawal
    Unload frmFixedDeposit
    
        If frmLoan.SSTab1.Tab = 0 Then
            MnuAccDatabase.Enabled = False
            MnuDeptDatabase.Enabled = False
            MnuWithDatabase.Enabled = False
            MnuLoanAppDatabase.Enabled = True
            MnuPaymentDatabase.Enabled = False
            MnuFDDatabase.Enabled = False
            MnuFDWithDatabase.Enabled = False
            
            MnuCustomers.Enabled = False
            MnuDept.Enabled = False
            MnuWith.Enabled = False
            MnuFindLoanApp.Enabled = True
            MnuFindLoanPayment.Enabled = False
            MnuFindFD.Enabled = False
            MnuFindFDWith.Enabled = False
            
            MnuCustAccSort.Enabled = False
            MnuCustDeptSort.Enabled = False
            MnuCustWithSort.Enabled = False
            MnuLoanApp.Enabled = True
            MnuLoanPayment.Enabled = False
            MnuFixedDeposit.Enabled = False
            MnuFDWith.Enabled = False
            
            MDIFrmAccount.StatusBar1.Panels(5).Text = "LOAN APPLICATION FORM"
        Else
            MnuAccDatabase.Enabled = False
            MnuDeptDatabase.Enabled = False
            MnuWithDatabase.Enabled = False
            MnuLoanAppDatabase.Enabled = False
            MnuPaymentDatabase.Enabled = True
            MnuFDDatabase.Enabled = False
            MnuFDWithDatabase.Enabled = False
            
            MnuCustomers.Enabled = False
            MnuDept.Enabled = False
            MnuWith.Enabled = False
            MnuFindLoanApp.Enabled = False
            MnuFindLoanPayment.Enabled = True
            MnuFindFD.Enabled = False
            MnuFindFDWith.Enabled = False
            
            MnuCustAccSort.Enabled = False
            MnuCustDeptSort.Enabled = False
            MnuCustWithSort.Enabled = False
            MnuLoanApp.Enabled = False
            MnuLoanPayment.Enabled = True
            MnuFixedDeposit.Enabled = False
            MnuFDWith.Enabled = False
            
            MDIFrmAccount.StatusBar1.Panels(5).Text = "LOAN PAYMENT INFORMATION"
        End If
        
        
        If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
            MnuLoanAppDatabase.Enabled = False
            MnuPaymentDatabase.Enabled = False
            frmLoan.CmdLoad.Enabled = False
            frmLoan.cmdSign.Enabled = False
            frmLoan.CmdSave.Enabled = False
            
            frmLoan.txtCustName.Locked = True
            frmLoan.TxtAddress.Locked = True
            frmLoan.TxtPhoneNum.Locked = True
            frmLoan.txtGuarAccNum.Locked = True
            frmLoan.txtItemName.Locked = True
            frmLoan.txtValue.Locked = True
            frmLoan.DTPicker1.Enabled = False
            frmLoan.CboSex.Locked = True
            frmLoan.txtPayLoanNum.Locked = True
            frmLoan.txtValidId.Locked = True
            frmLoan.txtLoanAmount.Locked = True
        End If
    
End Sub

Private Sub lblLoan_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    lblLoan.ForeColor = vbWhite
    lblLoan.FontUnderline = True
End Sub

Private Sub lblWithdrawal_Click()
    On Error Resume Next
    Dim Sound As Long
    Sound = PlaySound(App.Path & "\click.wav", 0, 0)
    
    Load FrmWithdrawal
    Unload FrmDeposit
    Unload FrmAccount
    Unload frmLoan
    Unload frmFixedDeposit
    
    MnuCustomers.Enabled = False
    MnuDept.Enabled = False
    MnuWith.Enabled = True
    MnuFindLoanApp.Enabled = False
    MnuFindLoanPayment.Enabled = False
    MnuFindFD.Enabled = False
    MnuFindFDWith.Enabled = False
    
    MnuAccDatabase.Enabled = False
    MnuDeptDatabase.Enabled = False
    MnuWithDatabase.Enabled = True
    MnuLoanAppDatabase.Enabled = False
    MnuPaymentDatabase.Enabled = False
    MnuFDDatabase.Enabled = False
    MnuFDWithDatabase.Enabled = False
    
    MnuCustAccSort.Enabled = False
    MnuCustDeptSort.Enabled = False
    MnuCustWithSort.Enabled = True
    MnuLoanApp.Enabled = False
    MnuLoanPayment.Enabled = False
    MnuFixedDeposit.Enabled = False
    MnuFDWith.Enabled = False
    
    
    If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
        MnuWithDatabase.Enabled = False
        
        
        FrmWithdrawal.TxtAccNo.Locked = True
        FrmWithdrawal.txtAmount.Locked = True
        FrmWithdrawal.txtChequeNumber.Locked = True
        FrmWithdrawal.txtDescription.Locked = True
        FrmWithdrawal.txtWithdrawnBy.Locked = True
        FrmWithdrawal.OptWithForm.Enabled = False
        FrmWithdrawal.OptCheque.Enabled = False
        
        
    End If
End Sub

Private Sub lblWithdrawal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    lblWithdrawal.ForeColor = vbWhite
    lblWithdrawal.FontUnderline = True
End Sub

Private Sub MDIForm_Load()
    On Error Resume Next
    Counter1 = 0
    Counter2 = 0
    imgCards.Visible = False
    Shape2.Visible = False
    
    MnuAccDatabase.Enabled = False
    MnuDeptDatabase.Enabled = False
    MnuWithDatabase.Enabled = False
    MnuLoanAppDatabase.Enabled = False
    MnuPaymentDatabase.Enabled = False
    MnuFDDatabase.Enabled = False
    MnuFDWithDatabase.Enabled = False
    
    MnuCustomers.Enabled = False
    MnuDept.Enabled = False
    MnuWith.Enabled = False
    MnuFindLoanApp.Enabled = False
    MnuFindLoanPayment.Enabled = False
    MnuFindFD.Enabled = False
    MnuFindFDWith.Enabled = False
    
    MnuCustAccSort.Enabled = False
    MnuCustDeptSort.Enabled = False
    MnuCustWithSort.Enabled = False
    MnuLoanApp.Enabled = False
    MnuLoanPayment.Enabled = False
    MnuFixedDeposit.Enabled = False
    MnuFDWith.Enabled = False
    
    
    DataEnvironment1.Connection1.Provider = "Microsoft.Jet.OLEDB.4.0"
    DataEnvironment1.Connection1.Open App.Path & "\KIM.mdb"
    
    StatusBar1.Panels(5).Text = "STANBIC BANK GHANA, Your No#1 Financial Institution In The Country !!!.           Bank On Our Side !                                                  "
End Sub

Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    On Error Resume Next
    Dim query As String
    query = "ARE YOU SURE YOU WANT TO END THIS APPLICATION ?"
    If MsgBox(query, vbQuestion + vbYesNoCancel + vbDefaultButton2, "QUERY") = vbYes Then
    End
    Else: Cancel = True
    End If
End Sub

Private Sub MnuAboutApplication_Click()
    On Error Resume Next
    frmAboutApplication.Show 1
End Sub

Private Sub MnuAboutProgrammer_Click()
    On Error Resume Next
    frmAboutProgrammer.Show 1
End Sub

Private Sub MnuAccDatabase_Click()
    On Error Resume Next
    Dim ant As String
    ant = "You Are About To Delete All the Records Stored In Your Database. Do You Wish To Continue ?"
    If MsgBox(ant, vbInformation + vbYesNoCancel + vbDefaultButton2, "INFORMATION") = vbYes Then
    With AccRec
    .MoveFirst
    Do
    AccRec.Delete
    AccRec.MoveNext
    Loop Until (AccRec.EOF = True)
    
    MsgBox "All Records Deleted Successfully.Click On The CREATE ACCOUNT Button In Order To Create Accounts For Customers !!!", vbInformation, "All Records Deleted"
    End With
    End If
End Sub

Private Sub MnuAccount_Click()
    AccRec.Sort = "account_no"
End Sub

Private Sub MnuBackup_Click()
    On Error Resume Next
    Dim fso As New FileSystemObject
    Dim a, b As String
    With CommonDialog1
        .DialogTitle = "BACKUP"
        .Filter = "Microsoft Database Files |*.mdb"
        .Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
        .CancelError = True
        .ShowSave
        If Err Then
        Exit Sub
        Else
        b = .FileName
        a = App.Path & "\KIM.mdb"
        fso.CopyFile a, b, True
        Set fso = Nothing
        
        MsgBox "YOUR DATABASE HAS BEEN SUCCESSFULLY BACKED-UP", vbInformation + vbOKOnly, "BACKUP SUCCESSFUL"
        End If
    End With
End Sub

Private Sub MnuCalc_Click()
    On Error Resume Next
    Dim C As String
    C = Shell("calc.exe", vbNormalFocus)
    Exit Sub
End Sub

Private Sub MnuChange_Click()
    On Error Resume Next
    FrmChange.Show vbModal
End Sub

Private Sub MnuCreate_Click()
    On Error Resume Next
    FrmCreate.Show vbModal
End Sub

Private Sub MnuCusAccGenRpt_Click()
    On Error Resume Next
    Load frmCusGenReport
    
    MnuCusAccGenRpt.Enabled = True
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = False
    
End Sub

Private Sub MnuCusAccIndRpt_Click()
    On Error Resume Next
    Load frmIndCusReport
    frmIndCusReport.txtAccNum.SetFocus
    
    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = True
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = False
    
End Sub

Private Sub mnuCusDepGenRpt_Click()
    On Error Resume Next
    Load frmDepGenReport
    
    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = True
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = False
    
End Sub

Private Sub MnuCusDepIndRpt_Click()
    On Error Resume Next
    Load frmIndDeptReport
    frmIndDeptReport.txtAccNum.SetFocus
    
    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = True
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = False
    
End Sub

Private Sub MnuCustAcc_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER ACCOUNT No.", "SEARCH", "", 6000, 6000)
        With AccRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[account_no]='" & vip & "'"
        FrmAccount.Image1.Picture = LoadPicture(FrmAccount.LblImg.Caption)
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        FrmAccount.Image1.Picture = LoadPicture(FrmAccount.LblImg.Caption)
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuCustName_Click()
    On Error Resume Next
    LoanRec.Sort = "customer_name"
End Sub

Private Sub MnuCusWithGenRpt_Click()
    On Error Resume Next
    Load frmWithGenReport
    
    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = True
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = False
    
End Sub

Private Sub MnuCusWithIndRpt_Click()
    Load frmIndWithReport
    frmIndWithReport.txtAccNum.SetFocus
    
    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = True
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = False
    
End Sub

Private Sub MnuDefaultersRpt_Click()
    Load frmDefaultersReport
    
    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = True
End Sub

Private Sub MnuDelete_Click()
    FrmDelete.Show vbModal
End Sub

Private Sub MnuDeptAccNo_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER ACCOUNT No.", "SEARCH", "", 6000, 6000)
        With DepRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[account_no]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuDeptDatabase_Click()
    On Error Resume Next
    Dim ant As String
    ant = "You Are About To Delete All the Records Stored In Your Database. Do You Wish To Continue ?"
    If MsgBox(ant, vbInformation + vbYesNoCancel + vbDefaultButton2, "INFORMATION") = vbYes Then
    With DepRec
    .MoveFirst
    Do
    DepRec.Delete
    DepRec.MoveNext
    Loop Until (DepRec.EOF = True)
    MsgBox "All Records Deleted Successfully.Click On The DEPOSIT Button In Order To Deposit Money !!!", vbInformation, "All Records Deleted"
    End With
    End If
End Sub

Private Sub MnuDeptDate_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER ACCOUNT No.", "SEARCH", "", 6000, 6000)
        With DepRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[date_of_transaction]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuDeptTransId_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER ACCOUNT No.", "SEARCH", "", 6000, 6000)
        With DepRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[transaction_id]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuEditApp_Click()
    frmEdit.Show 1
End Sub

Private Sub MnuExit_Click()
    Call MDIForm_QueryUnload(1, 1)
End Sub

Private Sub MnuFDCustName_Click()
    FixedDepositRec.Sort = "payable_to"
End Sub

Private Sub MnuFDDatabase_Click()
    On Error Resume Next
    Dim ant As String
    ant = "You Are About To Delete All the Records Stored In Your Database. Do You Wish To Continue ?"
    If MsgBox(ant, vbInformation + vbYesNoCancel + vbDefaultButton2, "INFORMATION") = vbYes Then
    With FixedDepositRec
    .MoveFirst
    Do
    FixedDepositRec.Delete
    FixedDepositRec.MoveNext
    Loop Until (FixedDepositRec.EOF = True)
    
    MsgBox "All Records Deleted Successfully.Click On The CREATE ACCOUNT Button In Order To Create a New Account !!!", vbInformation, "All Records Deleted"
    End With
    End If
End Sub

Private Sub MnuFDGeneralRpt_Click()
    On Error Resume Next
    Load frmGenFixedDepReport
    
    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = True
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = False
End Sub

Private Sub MnuFDIndividualRpt_Click()
    On Error Resume Next
    Load frmIndFixedDepReport

    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = True
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = False
End Sub

Private Sub MnuFDNum_Click()
    On Error Resume Next
    FixedDepositRec.Sort = "fixed_deposit_number"
End Sub

Private Sub MnuFDTransDate_Click()
    On Error Resume Next
    FixedDepositRec.Sort = "date_of_transaction"
End Sub

Private Sub MnuFDWithDatabase_Click()
    On Error Resume Next
    Dim ant As String
    ant = "You Are About To Delete All the Records Stored In Your Database. Do You Wish To Continue ?"
    If MsgBox(ant, vbInformation + vbYesNoCancel + vbDefaultButton2, "INFORMATION") = vbYes Then
    With FixedDepWithRec
    .MoveFirst
    Do
    FixedDepWithRec.Delete
    FixedDepWithRec.MoveNext
    Loop Until (FixedDepWithRec.EOF = True)
    
    MsgBox "All Records Deleted Successfully. Click On The WITHRAW Button In Order To Withdraw The Amount Deposited !!!", vbInformation, "All Records Deleted"
    End With
    End If
End Sub

Private Sub MnuFDWithRpt_Click()
    On Error Resume Next
    Load frmGenFixedDepWithReport
    
    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = True
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = False
End Sub

Private Sub MnuFindCustName_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER CUSTOMER NAME", "SEARCH", "", 6000, 6000)
        With LoanRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[customer_name]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuFindFDCustName_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER CUSTOMER NAME", "SEARCH", "", 6000, 6000)
        With FixedDepositRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[payable_to]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuFindFDTransDate_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER DATE OF TRANSACTION", "SEARCH", "", 6000, 6000)
        With FixedDepositRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[date_of_transaction]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuFindFDWithCustName_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER CUSTOMER NAME", "SEARCH", "", 6000, 6000)
        With FixedDepWithRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[customer_name]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub mnuFindFDWithNum_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER FIXED DEPOSIT NUMBER", "SEARCH", "", 6000, 6000)
        With FixedDepWithRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[fixed_deposit_number]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuFindFDWithTransDate_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER DATE OF TRANSACTION", "SEARCH", "", 6000, 6000)
        With FixedDepWithRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[date_of_transaction]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuFindLoanNum_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER LOAN NUMBER", "SEARCH", "", 6000, 6000)
        With LoanRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[loan_number]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuFindPayCustName_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER CUSTOMER NAME", "SEARCH", "", 6000, 6000)
        With LoanPaymentRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[customer_name]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuFindPayNum_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER LOAN NUMBER", "SEARCH", "", 6000, 6000)
        With LoanPaymentRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[loan_number]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuFindPayTransDate_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER DATE OF TRANSACTION", "SEARCH", "", 6000, 6000)
        With LoanPaymentRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[date_of_transaction]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuFindTransDate_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER DATE OF TRANSACTION", "SEARCH", "", 6000, 6000)
        With LoanRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[date_of_transaction]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuFN_Click()
    On Error Resume Next
    AccRec.Sort = "first_name"
End Sub

Private Sub MnuFName_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER ACCOUNT No.", "SEARCH", "", 6000, 6000)
        With AccRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[first_name]='" & vip & "'"
        FrmAccount.Image1.Picture = LoadPicture(FrmAccount.LblImg.Caption)
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        FrmAccount.Image1.Picture = LoadPicture(FrmAccount.LblImg.Caption)
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuId_Click()
    On Error Resume Next
    DepRec.Sort = "transaction_id"
End Sub

Private Sub MnuLN_Click()
    On Error Resume Next
    AccRec.Sort = "last_name"
End Sub

Private Sub MnuLName_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER ACCOUNT No.", "SEARCH", "", 6000, 6000)
        With AccRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[last_name]='" & vip & "'"
        FrmAccount.Image1.Picture = LoadPicture(FrmAccount.LblImg.Caption)
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        FrmAccount.Image1.Picture = LoadPicture(FrmAccount.LblImg.Caption)
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuLoanAppDatabase_Click()
    On Error Resume Next
    Dim ant As String
    ant = "You Are About To Delete All the Records Stored In Your Database. Do You Wish To Continue ?"
    If MsgBox(ant, vbInformation + vbYesNoCancel + vbDefaultButton2, "INFORMATION") = vbYes Then
    With LoanRec
    .MoveFirst
    Do
    LoanRec.Delete
    LoanRec.MoveNext
    Loop Until (LoanRec.EOF = True)
    
    MsgBox "All Records Deleted Successfully.Click On The ADD NEW Button In Order To Enter New Records !!!", vbInformation, "All Records Deleted"
    End With
    End If
End Sub

Private Sub MnuLoanAppRpt_Click()
    On Error Resume Next
    Load frmAllLoanAppReport
    
    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = True
    MnuPaidLoansRpt.Enabled = False
    MnuDefaultersRpt.Enabled = False
End Sub

Private Sub MnuLoanNum_Click()
    On Error Resume Next
    LoanRec.Sort = "loan_number"
End Sub

Private Sub MnuLoanTransDate_Click()
    On Error Resume Next
    LoanRec.Sort = "date_of_transaction"
End Sub

Private Sub MnuNo_Click()
    On Error Resume Next
    DepRec.Sort = "account_no"
End Sub


Private Sub MnuNotepad_Click()
    On Error Resume Next
    Dim n As String
    n = Shell("notepad.exe", vbNormalFocus)
    Exit Sub
End Sub

Private Sub MnuPaidLoansRpt_Click()
    On Error Resume Next
    Load frmPaidLoansReport
    
    MnuCusAccGenRpt.Enabled = False
    MnuCusAccIndRpt.Enabled = False
    mnuCusDepGenRpt.Enabled = False
    MnuCusDepIndRpt.Enabled = False
    MnuCusWithGenRpt.Enabled = False
    MnuCusWithIndRpt.Enabled = False
    MnuFDIndividualRpt.Enabled = False
    MnuFDGeneralRpt.Enabled = False
    MnuFDWithRpt.Enabled = False
    MnuLoanAppRpt.Enabled = False
    MnuPaidLoansRpt.Enabled = True
    MnuDefaultersRpt.Enabled = False
End Sub

Private Sub MnuPayCustName_Click()
    On Error Resume Next
    LoanPaymentRec.Sort = "customer_name"
End Sub

Private Sub MnuPayLoanNum_Click()
    On Error Resume Next
    LoanPaymentRec.Sort = "loan_number"
End Sub

Private Sub MnuPaymentDatabase_Click()
    On Error Resume Next
    Dim ant As String
    ant = "You Are About To Delete All the Records Stored In Your Database. Do You Wish To Continue ?"
    If MsgBox(ant, vbInformation + vbYesNoCancel + vbDefaultButton2, "INFORMATION") = vbYes Then
    With LoanPaymentRec
    .MoveFirst
    Do
    LoanPaymentRec.Delete
    LoanPaymentRec.MoveNext
    Loop Until (LoanPaymentRec.EOF = True)
    
    MsgBox "All Records Deleted Successfully.Click On The PAYMENT Button In Order To Enter New Payments !!!", vbInformation, "All Records Deleted"
    End With
    End If
End Sub

Private Sub MnuPayTransDate_Click()
    On Error Resume Next
    LoanPaymentRec.Sort = "date_of_transaction"
End Sub

Private Sub MnuRestore_Click()
    On Error Resume Next
    Dim fso As New FileSystemObject
    Dim a, b As String
    With CommonDialog1
        .DialogTitle = "RESTORE DATABASE"
        .Filter = "Microsoft Database Files |*.mdb"
        .Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
        .CancelError = True
        .ShowOpen
        If Err Then
        Exit Sub
        Else
        a = App.Path & "\KIM.mdb"
        b = .FileName
        fso.CopyFile b, a, True
        Set fso = Nothing
        
        MsgBox "YOUR DATABASE HAS BEEN SUCCESSFULLY RESTORED FROM BACKUP. RESTART THE PROGRAM TO EFFECT CHANGES!!!", vbInformation + vbOKOnly, "RESTORED SUCCESSFULLY"
        End If
    End With
End Sub

Private Sub MnuStatement_Click()
    On Error Resume Next
    Load frmStatement
    
End Sub

Private Sub MnuSwitch_Click()
    On Error Resume Next
    
    Connect
    Num = 3
    
    Set frmLogin.lblName.DataSource = LoginRec
    frmLogin.lblName.DataField = "user_name"
    
    Set frmLogin.lblPassword.DataSource = LoginRec
    frmLogin.lblPassword.DataField = "password"
    
    Set frmLogin.lblPrivillege.DataSource = LoginRec
    frmLogin.lblPrivillege.DataField = "privillege"
    
    frmLogin.txtPassword.Text = ""
    
    frmLogin.Show vbModal
    frmLogin.cmdCancel.Enabled = False
End Sub

Private Sub MnuTransDate_Click()
    On Error Resume Next
    DepRec.Sort = "date_of_transaction"
End Sub

Private Sub MnuWithAccNo_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER ACCOUNT No.", "SEARCH", "", 6000, 6000)
        With WithRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[account_no]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub MnuWithDatabase_Click()
    On Error Resume Next
    Dim ant As String
    ant = "You Are About To Delete All the Records Stored In Your Database. Do You Wish To Continue ?"
    If MsgBox(ant, vbInformation + vbYesNoCancel + vbDefaultButton2, "INFORMATION") = vbYes Then
    With WithRec
    .MoveFirst
    Do
    WithRec.Delete
    WithRec.MoveNext
    Loop Until (WithRec.EOF = True)
    
    MsgBox "All Records Deleted Successfully.Click On The WITHDRAW Button In Order To Withdraw Money !!!", vbInformation, "All Records Deleted"
    End With
    End If
End Sub

Private Sub MnuWithDate_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER ACCOUNT No.", "SEARCH", "", 6000, 6000)
        With WithRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[date_of_transaction]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With

End Sub

Private Sub MnuWithFDCustName_Click()
    On Error Resume Next
    FixedDepWithRec.Sort = "customer_name"
End Sub

Private Sub MnuWithFDNum_Click()
    On Error Resume Next
    FixedDepWithRec.Sort = "fixed_deposit_number"
End Sub

Private Sub MnuWithFDTransDate_Click()
    On Error Resume Next
    FixedDepWithRec.Sort = "date_of_transaction"
End Sub

Private Sub MnuWithId_Click()
    On Error Resume Next
    WithRec.Sort = "transaction_id"
End Sub

Private Sub MnuWithNo_Click()
    On Error Resume Next
    WithRec.Sort = "account_no"
End Sub

Private Sub MnuWithTransDate_Click()
    WithRec.Sort = "date_of_transaction"
End Sub

Private Sub MnuWithTransId_Click()
    On Error Resume Next
    Dim vip As String
    Dim nic As Variant
    vip = InputBox("ENTER ACCOUNT No.", "SEARCH", "", 6000, 6000)
        With WithRec
        If vip <> "" Then
        nic = .Bookmark
        .MoveFirst
        .Find "[transaction_id]='" & vip & "'"
        If .EOF Then
        MsgBox "No Matching Records Found", vbInformation + vbOKOnly, "TYPE MISMATCH"
        .Bookmark = nic
        End If
        Else
        Exit Sub
        End If
        End With
End Sub

Private Sub picSideBar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    
    lblAccount.ForeColor = vbBlack
    lblWithdrawal.ForeColor = vbBlack
    lblDeposit.ForeColor = vbBlack
    lblLoan.ForeColor = vbBlack
    lblFixedDeposit.ForeColor = vbBlack
    
    lblAccount.FontUnderline = False
    lblWithdrawal.FontUnderline = False
    lblDeposit.FontUnderline = False
    lblLoan.FontUnderline = False
    lblFixedDeposit.FontUnderline = False
End Sub

Private Sub Timer1_Timer()
    On Error Resume Next
    Billboard
    
End Sub

Private Sub Timer2_Timer()
    On Error Resume Next
    Timer2.Enabled = True
    
    Counter2 = Counter2 + 1
    If Counter2 = 1 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img1.jpg")
    ElseIf Counter2 = 2 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img2.jpg")
    ElseIf Counter2 = 4 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img3.jpg")
    ElseIf Counter2 = 6 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img4.jpg")
    ElseIf Counter2 = 8 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img5.jpg")
    ElseIf Counter2 = 10 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img6.jpg")
    ElseIf Counter2 = 12 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img7.jpg")
    ElseIf Counter2 = 14 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img8.jpg")
    ElseIf Counter2 = 16 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img9.jpg")
    ElseIf Counter2 = 18 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img10.jpg")
    ElseIf Counter2 = 20 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img11.jpg")
    ElseIf Counter2 = 22 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img12.jpg")
    ElseIf Counter2 = 24 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img13.jpg")
    ElseIf Counter2 = 26 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img14.jpg")
    ElseIf Counter2 = 28 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img15.jpg")
    ElseIf Counter2 = 30 Then
        imgCurrency = LoadPicture(App.Path & "\Currency\img16.jpg")
    ElseIf Counter2 = 32 Then
        Counter2 = 0
    End If
End Sub

Private Sub Timer3_Timer()
    On Error Resume Next
    StatusBar1.Panels(5).Text = Right(StatusBar1.Panels(5).Text, Len(StatusBar1.Panels(5).Text) - 1) & Left(StatusBar1.Panels(5).Text, 1)
End Sub

Private Sub Timer4_Timer()
    On Error Resume Next
    
    If (A1.Visible = False) And (TP1.Visible = False) And (R1.Visible = False) Then
        A1.Visible = True
        TP1.Visible = True
        R1.Visible = True
    ElseIf (A2.Visible = False) And (TP2.Visible = False) And (R2.Visible = False) Then
        A2.Visible = True
        TP2.Visible = True
        R2.Visible = True
    ElseIf (A3.Visible = False) And (TP3.Visible = False) And (R3.Visible = False) Then
        A3.Visible = True
        TP3.Visible = True
        R3.Visible = True
    ElseIf (A4.Visible = False) And (TP4.Visible = False) And (R4.Visible = False) Then
        A4.Visible = True
        TP4.Visible = True
        R4.Visible = True
    ElseIf (A5.Visible = False) And (TP5.Visible = False) And (R5.Visible = False) Then
        A5.Visible = True
        TP5.Visible = True
        R5.Visible = True
    ElseIf (A6.Visible = False) And (TP6.Visible = False) And (R6.Visible = False) Then
        A6.Visible = True
        TP6.Visible = True
        R6.Visible = True
        Timer4.Enabled = False
    Else
        A1.Visible = False
        A2.Visible = False
        A3.Visible = False
        A4.Visible = False
        A5.Visible = False
        A6.Visible = False
        
        TP1.Visible = False
        TP2.Visible = False
        TP3.Visible = False
        TP4.Visible = False
        TP5.Visible = False
        TP6.Visible = False
        
        R1.Visible = False
        R2.Visible = False
        R3.Visible = False
        R4.Visible = False
        R5.Visible = False
        R6.Visible = False
    End If
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    On Error Resume Next
    Select Case Button.Index
    
    Case 3: PopupMenu MnuFile, , Button.Left, (Button.Top + Button.Height)
    Case 5: PopupMenu MnuFind, , Button.Left, (Button.Top + Button.Height)
    Case 7: PopupMenu MnuSort, , Button.Left, (Button.Top + Button.Height)
    Case 11: PopupMenu MnuEdit, , Button.Left, (Button.Top + Button.Height)
    Case 13: PopupMenu MnuReports, , Button.Left, (Button.Top + Button.Height)
    Case 15: PopupMenu MnuTools, , Button.Left, (Button.Top + Button.Height)
    Case 17: PopupMenu MnuHelp, , Button.Left, (Button.Top + Button.Height)
    
    Case 9:
            Connect
            Num = 3
            
            Set frmLogin.lblName.DataSource = LoginRec
            frmLogin.lblName.DataField = "user_name"
            
            Set frmLogin.lblPassword.DataSource = LoginRec
            frmLogin.lblPassword.DataField = "password"
            
            Set frmLogin.lblPrivillege.DataSource = LoginRec
            frmLogin.lblPrivillege.DataField = "privillege"
            
            frmLogin.txtPassword.Text = ""
            
            frmLogin.cmdCancel.Enabled = False
            frmLogin.Show 1
            frmLogin.txtPassword.Text = ""
   
                
    End Select
End Sub
