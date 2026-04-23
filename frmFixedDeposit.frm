VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmFixedDeposit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "FIXED DEPOSIT ACCOUNT"
   ClientHeight    =   9240
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12615
   Icon            =   "frmFixedDeposit.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9240
   ScaleWidth      =   12615
   ShowInTaskbar   =   0   'False
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   11640
      Top             =   240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   8415
      Left            =   0
      TabIndex        =   6
      Top             =   840
      Width           =   12615
      _ExtentX        =   22251
      _ExtentY        =   14843
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "FIXED DEPOSIT ACCOUNT"
      TabPicture(0)   =   "frmFixedDeposit.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Shape1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame5"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Frame6"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frame7"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).ControlCount=   6
      TabCaption(1)   =   "FIXED DEPOSIT WITHDRAWAL FORM"
      TabPicture(1)   =   "frmFixedDeposit.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Line1"
      Tab(1).Control(1)=   "Shape2"
      Tab(1).Control(2)=   "DataGrid1"
      Tab(1).Control(3)=   "Frame8"
      Tab(1).Control(4)=   "Frame11"
      Tab(1).Control(5)=   "Frame9"
      Tab(1).ControlCount=   6
      Begin VB.Frame Frame9 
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
         Left            =   -74640
         TabIndex        =   67
         Top             =   4080
         Width           =   5535
         Begin VB.CommandButton cmdWithLast 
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
            MouseIcon       =   "frmFixedDeposit.frx":047A
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":0784
            Style           =   1  'Graphical
            TabIndex        =   71
            ToolTipText     =   "Move To Last Record"
            Top             =   240
            Width           =   1095
         End
         Begin VB.CommandButton cmdWithPrevious 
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
            MouseIcon       =   "frmFixedDeposit.frx":0D23
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":102D
            Style           =   1  'Graphical
            TabIndex        =   70
            ToolTipText     =   "Move To Previous Record"
            Top             =   240
            Width           =   1095
         End
         Begin VB.CommandButton cmdWithNext 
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
            MouseIcon       =   "frmFixedDeposit.frx":15B4
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":18BE
            Style           =   1  'Graphical
            TabIndex        =   69
            ToolTipText     =   "Move To Next Record"
            Top             =   240
            Width           =   1095
         End
         Begin VB.CommandButton cmdWithFirst 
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
            MouseIcon       =   "frmFixedDeposit.frx":1E3B
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":2145
            Style           =   1  'Graphical
            TabIndex        =   68
            ToolTipText     =   "Move To First Record"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame11 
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
         Left            =   -65400
         TabIndex        =   64
         Top             =   2280
         Width           =   2895
         Begin VB.CommandButton cmdWithSave 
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
            MouseIcon       =   "frmFixedDeposit.frx":26D9
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":29E3
            Style           =   1  'Graphical
            TabIndex        =   66
            Top             =   240
            Width           =   1095
         End
         Begin VB.CommandButton cmdWithdraw 
            Caption         =   "&Withdraw"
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
            MouseIcon       =   "frmFixedDeposit.frx":304D
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":3357
            Style           =   1  'Graphical
            TabIndex        =   65
            ToolTipText     =   "Create A New Customer Account"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame8 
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
         Height          =   3255
         Left            =   -74640
         TabIndex        =   52
         Top             =   600
         Width           =   9135
         Begin VB.Frame Frame10 
            Caption         =   "IMMATURED WITHDRAWAL CHARGES"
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
            Left            =   5520
            TabIndex        =   72
            Top             =   1560
            Width           =   3495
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
               TabIndex        =   76
               Top             =   360
               Width           =   1290
            End
            Begin VB.Label lblChargeRate 
               Alignment       =   2  'Center
               BorderStyle     =   1  'Fixed Single
               Height          =   345
               Left            =   2400
               TabIndex        =   75
               Top             =   600
               Width           =   975
            End
            Begin VB.Label lblChargeAmount 
               Alignment       =   2  'Center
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
               TabIndex        =   74
               Top             =   600
               Width           =   1815
            End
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
               TabIndex        =   73
               Top             =   360
               Width           =   825
            End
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
            Left            =   5160
            MouseIcon       =   "frmFixedDeposit.frx":39C1
            MousePointer    =   99  'Custom
            TabIndex        =   63
            Top             =   360
            Width           =   975
         End
         Begin VB.TextBox txtWithFixDepNum 
            Height          =   350
            Left            =   2520
            TabIndex        =   58
            Top             =   360
            Width           =   2535
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "MATURITY VALUE (GH¢) :"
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
            TabIndex        =   87
            Top             =   1320
            Width           =   2010
         End
         Begin VB.Label lblWithMatValue 
            Alignment       =   2  'Center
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
            Left            =   2520
            TabIndex        =   86
            Top             =   1320
            Width           =   2535
         End
         Begin VB.Label Label26 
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
            Left            =   840
            TabIndex        =   62
            Top             =   840
            Width           =   1545
         End
         Begin VB.Label Label25 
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
            Left            =   1080
            TabIndex        =   61
            Top             =   1800
            Width           =   1290
         End
         Begin VB.Label Label24 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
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
            Height          =   240
            Left            =   1800
            TabIndex        =   60
            Top             =   2280
            Width           =   525
         End
         Begin VB.Label Label23 
            Alignment       =   2  'Center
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
            Left            =   1800
            TabIndex        =   59
            Top             =   2760
            Width           =   495
         End
         Begin VB.Label lblWithCustName 
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   2520
            TabIndex        =   57
            Top             =   840
            Width           =   4695
         End
         Begin VB.Label lblWithAmount 
            Alignment       =   2  'Center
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
            Left            =   2520
            TabIndex        =   56
            Top             =   1800
            Width           =   2535
         End
         Begin VB.Label lblWithTime 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   2520
            TabIndex        =   55
            Top             =   2760
            Width           =   1335
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "FIXED DEPOSIT NUMBER :"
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
            TabIndex        =   54
            Top             =   360
            Width           =   2130
         End
         Begin VB.Label lblWithDate 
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
            Left            =   2520
            TabIndex        =   53
            Top             =   2280
            Width           =   2535
         End
      End
      Begin VB.Frame Frame7 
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
         Left            =   7920
         TabIndex        =   50
         Top             =   960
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
            MouseIcon       =   "frmFixedDeposit.frx":3CCB
            MousePointer    =   99  'Custom
            TabIndex        =   51
            ToolTipText     =   "Load Account Holder's Picture"
            Top             =   1920
            Width           =   1815
         End
         Begin VB.Image ImgPic 
            BorderStyle     =   1  'Fixed Single
            Height          =   1575
            Left            =   120
            Stretch         =   -1  'True
            Top             =   240
            Width           =   1815
         End
      End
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
         Height          =   1935
         Left            =   9960
         TabIndex        =   48
         Top             =   1560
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
            MouseIcon       =   "frmFixedDeposit.frx":3FD5
            MousePointer    =   99  'Custom
            TabIndex        =   49
            Top             =   1320
            Width           =   1575
         End
         Begin VB.Image ImgSign 
            BorderStyle     =   1  'Fixed Single
            Height          =   855
            Left            =   120
            Stretch         =   -1  'True
            Top             =   360
            Width           =   1575
         End
      End
      Begin VB.Frame Frame5 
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
         Left            =   8280
         TabIndex        =   45
         Top             =   6000
         Width           =   2895
         Begin VB.CommandButton CmdAdd 
            Caption         =   "&Create Account"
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
            MouseIcon       =   "frmFixedDeposit.frx":42DF
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":45E9
            Style           =   1  'Graphical
            TabIndex        =   47
            ToolTipText     =   "Create A New Customer Account"
            Top             =   240
            Width           =   1095
         End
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
            MouseIcon       =   "frmFixedDeposit.frx":4C53
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":4F5D
            Style           =   1  'Graphical
            TabIndex        =   46
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame4 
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
         Left            =   6960
         TabIndex        =   40
         Top             =   7080
         Width           =   5535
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
            MouseIcon       =   "frmFixedDeposit.frx":55C7
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":58D1
            Style           =   1  'Graphical
            TabIndex        =   44
            ToolTipText     =   "Move To First Record"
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
            MouseIcon       =   "frmFixedDeposit.frx":5E65
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":616F
            Style           =   1  'Graphical
            TabIndex        =   43
            ToolTipText     =   "Move To Next Record"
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
            MouseIcon       =   "frmFixedDeposit.frx":66EC
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":69F6
            Style           =   1  'Graphical
            TabIndex        =   42
            ToolTipText     =   "Move To Previous Record"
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
            MouseIcon       =   "frmFixedDeposit.frx":6F7D
            MousePointer    =   99  'Custom
            Picture         =   "frmFixedDeposit.frx":7287
            Style           =   1  'Graphical
            TabIndex        =   41
            ToolTipText     =   "Move To Last Record"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "FIXED DEPOSIT INFORMATION"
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
         Height          =   7575
         Left            =   120
         TabIndex        =   7
         Top             =   600
         Width           =   6855
         Begin VB.Frame Frame2 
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
            TabIndex        =   17
            Top             =   5280
            Width           =   2055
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
               Height          =   255
               Left            =   120
               MouseIcon       =   "frmFixedDeposit.frx":7826
               MousePointer    =   99  'Custom
               TabIndex        =   22
               Top             =   1440
               Width           =   1095
            End
            Begin VB.OptionButton Opt1Year 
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
               Height          =   255
               Left            =   120
               MouseIcon       =   "frmFixedDeposit.frx":7B30
               MousePointer    =   99  'Custom
               TabIndex        =   21
               Top             =   1080
               Width           =   1095
            End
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
               Height          =   255
               Left            =   120
               MouseIcon       =   "frmFixedDeposit.frx":7E3A
               MousePointer    =   99  'Custom
               TabIndex        =   20
               Top             =   360
               Width           =   1095
            End
            Begin VB.OptionButton Opt6months 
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
               Height          =   255
               Left            =   120
               MouseIcon       =   "frmFixedDeposit.frx":8144
               MousePointer    =   99  'Custom
               TabIndex        =   19
               Top             =   720
               Width           =   1215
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
               Height          =   255
               Left            =   120
               MouseIcon       =   "frmFixedDeposit.frx":844E
               MousePointer    =   99  'Custom
               TabIndex        =   18
               Top             =   1800
               Width           =   1695
            End
         End
         Begin VB.Frame Frame3 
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
            Left            =   2280
            TabIndex        =   9
            Top             =   5280
            Width           =   3975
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
               MouseIcon       =   "frmFixedDeposit.frx":8758
               MousePointer    =   99  'Custom
               TabIndex        =   13
               Top             =   360
               Width           =   1335
            End
            Begin VB.TextBox txtName1 
               Height          =   350
               Left            =   960
               TabIndex        =   12
               Top             =   720
               Width           =   2895
            End
            Begin VB.TextBox txtName2 
               Height          =   350
               Left            =   960
               TabIndex        =   11
               Top             =   1200
               Width           =   2895
            End
            Begin VB.TextBox txtName3 
               Height          =   350
               Left            =   960
               TabIndex        =   10
               Top             =   1680
               Width           =   2895
            End
            Begin VB.Label Label4 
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
               TabIndex        =   16
               Top             =   720
               Width           =   570
            End
            Begin VB.Label Label5 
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
               TabIndex        =   15
               Top             =   1200
               Width           =   570
            End
            Begin VB.Label Label6 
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
               TabIndex        =   14
               Top             =   1680
               Width           =   570
            End
         End
         Begin VB.TextBox txtPayableTo 
            Height          =   350
            Left            =   1920
            TabIndex        =   0
            Top             =   1920
            Width           =   3735
         End
         Begin VB.TextBox txtAmount 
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
            Left            =   1920
            TabIndex        =   4
            Top             =   3840
            Width           =   2535
         End
         Begin VB.ComboBox CboSex 
            Height          =   315
            Left            =   5280
            MouseIcon       =   "frmFixedDeposit.frx":8A62
            MousePointer    =   99  'Custom
            TabIndex        =   8
            Top             =   2400
            Width           =   1335
         End
         Begin VB.TextBox TxtPhoneNum 
            Height          =   350
            Left            =   1920
            TabIndex        =   1
            Top             =   2400
            Width           =   2175
         End
         Begin VB.TextBox TxtAddress 
            Height          =   350
            Left            =   1920
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   2
            Top             =   2880
            Width           =   3495
         End
         Begin VB.TextBox txtValidId 
            Height          =   350
            Left            =   1920
            TabIndex        =   3
            Top             =   3360
            Width           =   2895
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
            Left            =   4680
            TabIndex        =   84
            Top             =   4320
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
            MouseIcon       =   "frmFixedDeposit.frx":8D6C
            CalendarBackColor=   49152
            CalendarTitleForeColor=   255
            Format          =   100532225
            CurrentDate     =   40731
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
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
            Height          =   240
            Left            =   3360
            TabIndex        =   83
            Top             =   4800
            Width           =   1680
         End
         Begin VB.Label lblInterestRate 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   5160
            TabIndex        =   82
            Top             =   4800
            Width           =   855
         End
         Begin VB.Label lblTimePeriod 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   1320
            TabIndex        =   81
            Top             =   4800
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
            TabIndex        =   80
            Top             =   4800
            Width           =   1170
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "MATURITY DATE :"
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
            TabIndex        =   39
            Top             =   960
            Width           =   1395
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "MATURITY VALUE (GH¢) :"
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
            TabIndex        =   38
            Top             =   1440
            Width           =   2010
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "PAYABLE TO :"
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
            Left            =   720
            TabIndex        =   37
            Top             =   1920
            Width           =   1110
         End
         Begin VB.Label Label3 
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
            Left            =   480
            TabIndex        =   36
            Top             =   3840
            Width           =   1290
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "FIXED DEPOSIT NUMBER :"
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
            TabIndex        =   35
            Top             =   480
            Width           =   2130
         End
         Begin VB.Label lblFixDepNum 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   2520
            TabIndex        =   34
            Top             =   480
            Width           =   2535
         End
         Begin VB.Label lblTime 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Height          =   345
            Left            =   5400
            TabIndex        =   33
            Top             =   3840
            Width           =   1215
         End
         Begin VB.Label Label11 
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
            Left            =   4800
            TabIndex        =   32
            Top             =   3840
            Width           =   495
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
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
            Height          =   240
            Left            =   480
            TabIndex        =   31
            Top             =   4320
            Width           =   525
         End
         Begin VB.Label lblMatDate 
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
            Left            =   2520
            TabIndex        =   30
            Top             =   960
            Width           =   2535
         End
         Begin VB.Label lblMatValue 
            Alignment       =   2  'Center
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
            Left            =   2520
            TabIndex        =   29
            Top             =   1440
            Width           =   2535
         End
         Begin VB.Label Label13 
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
            Left            =   4680
            TabIndex        =   28
            Top             =   2400
            Width           =   495
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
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
            Left            =   360
            TabIndex        =   27
            Top             =   2400
            Width           =   1455
         End
         Begin VB.Label Label14 
            Alignment       =   2  'Center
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
            Height          =   255
            Left            =   840
            TabIndex        =   26
            Top             =   2880
            Width           =   975
         End
         Begin VB.Label Label16 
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
            Left            =   120
            TabIndex        =   25
            Top             =   3360
            Width           =   1695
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
            Left            =   1080
            TabIndex        =   24
            Top             =   4320
            Width           =   2175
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
            Left            =   4080
            TabIndex        =   23
            Top             =   4320
            Width           =   495
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   2535
         Left            =   -74760
         TabIndex        =   79
         ToolTipText     =   "Database Records For All Deposit Transactions"
         Top             =   5520
         Width           =   12135
         _ExtentX        =   21405
         _ExtentY        =   4471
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
      Begin VB.Shape Shape2 
         Height          =   2895
         Left            =   -74880
         Shape           =   4  'Rounded Rectangle
         Top             =   5280
         Width           =   12375
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   -75000
         X2              =   -62400
         Y1              =   3960
         Y2              =   3960
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H8000000F&
         BackStyle       =   1  'Opaque
         Height          =   3015
         Left            =   7440
         Shape           =   4  'Rounded Rectangle
         Top             =   720
         Width           =   4815
      End
   End
   Begin VB.Label lblImmature 
      Height          =   375
      Left            =   7320
      TabIndex        =   85
      Top             =   9720
      Width           =   1575
   End
   Begin VB.Label lblCustSign 
      Height          =   255
      Left            =   2040
      TabIndex        =   78
      Top             =   9840
      Width           =   1575
   End
   Begin VB.Label lblCustPic 
      Height          =   255
      Left            =   240
      TabIndex        =   77
      Top             =   9840
      Width           =   1335
   End
   Begin VB.Image Image1 
      Height          =   840
      Index           =   4
      Left            =   0
      Picture         =   "frmFixedDeposit.frx":9086
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1485
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "FIXED DEPOSIT ACCOUNT FORM"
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
      Left            =   5640
      TabIndex        =   5
      Top             =   240
      Width           =   5655
   End
   Begin VB.Image Image2 
      Height          =   900
      Index           =   1
      Left            =   1440
      Picture         =   "frmFixedDeposit.frx":B48B
      Stretch         =   -1  'True
      Top             =   0
      Width           =   11400
   End
End
Attribute VB_Name = "frmFixedDeposit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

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
    
    If CmdAdd.Caption = "&Create Account" Then
        
        FixedDepositRec.AddNew
        
        txtPayableTo.SetFocus
        CmdAdd.Caption = "&Cancel Session"
        ImgPic.Picture = LoadPicture("")
        ImgSign.Picture = LoadPicture("")
        CmdAdd.ToolTipText = "Cancel New Account Creation"
        
        
        CmdLoad.Enabled = True
        cmdSign.Enabled = True
        CmdSave.Enabled = True
                
        txtPayableTo.Locked = False
        TxtAddress.Locked = False
        TxtPhoneNum.Locked = False
        DTPicker1.Enabled = True
        CboSex.Locked = False
        txtValidId.Locked = False
        txtAmount.Locked = False
        
        CmdFirst.Enabled = False
        CmdLast.Enabled = False
        CmdNext.Enabled = False
        CmdPrevious.Enabled = False
        ChkJoint.Enabled = True
        cmdConfirm.Enabled = True
        
        Opt90Days.Enabled = True
        Opt6months.Enabled = True
        Opt1Year.Enabled = True
        Opt2Years.Enabled = True
        Opt3Years.Enabled = True
    
    Else
        FixedDepositRec.CancelBatch
        CmdAdd.Caption = "&Create Account"
        CmdAdd.ToolTipText = "Create a New Customer Account"
        
            If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                CmdLoad.Enabled = False
                cmdSign.Enabled = False
                CmdSave.Enabled = False
                
                txtPayableTo.Locked = True
                TxtAddress.Locked = True
                TxtPhoneNum.Locked = True
                DTPicker1.Enabled = False
                CboSex.Locked = True
                txtValidId.Locked = True
                txtAmount.Locked = True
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
        
        FixedDepositRec.MoveLast
        
        ImgPic.Picture = LoadPicture(lblCustPic.Caption)
        ImgSign.Picture = LoadPicture(lblCustSign.Caption)
    
    End If

End Sub

Private Sub cmdConfirm_Click()
    On Error Resume Next
    
    Dim MaturityValue, ImmaturedRate, ImmaturedAmount As Double
    Dim MaturityDate As Date
    
    If txtWithFixDepNum.Text <> "" Then
    
        With FixedDepositRec
            .MoveFirst
            .Find "[fixed_deposit_number]='" & Me.txtWithFixDepNum.Text & "'"
                If .EOF Then
                    MsgBox "Account Number Does Not Exist !!. Enter a Valid Loan Number", vbInformation + vbOKOnly, "TYPE MISMATCH"
                    txtWithFixDepNum.SetFocus
                    Exit Sub
                End If
                
                cmdWithSave.Enabled = True
                lblWithCustName.Caption = txtPayableTo.Text
                lblWithMatValue.Caption = lblMatValue.Caption
                
                MaturityValue = Val(lblMatValue.Caption)
                MaturityDate = lblMatDate.Caption
                ImmaturedRate = Val(lblImmature.Caption)
                
                    If Date < MaturityDate Then
                        ImmaturedAmount = (ImmaturedRate / 100) * MaturityValue
                        lblChargeAmount.Caption = ImmaturedAmount
                        lblChargeRate.Caption = lblImmature.Caption
                        lblWithAmount.Caption = MaturityValue - ImmaturedAmount
                    Else
                        lblWithAmount.Caption = MaturityValue
                    End If
                
        End With
        
    Else
        MsgBox "Enter a Valid Account Number In Order To Continue", vbInformation + vbOKOnly, "EMPTY FIELD"
        Exit Sub
    End If
End Sub

Private Sub CmdFirst_Click()
    On Error Resume Next
    FixedDepositRec.MoveFirst
    ImgPic.Picture = LoadPicture(lblCustPic.Caption)
    ImgSign.Picture = LoadPicture(lblCustSign.Caption)
End Sub

Private Sub CmdLast_Click()
    On Error Resume Next
    FixedDepositRec.MoveLast
    ImgPic.Picture = LoadPicture(lblCustPic.Caption)
    ImgSign.Picture = LoadPicture(lblCustSign.Caption)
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
                ImgPic.Picture = LoadPicture(CommonDialog1.FileName)
                lblCustPic.Caption = CommonDialog1.FileName
            End If
    End With
End Sub

Private Sub CmdNext_Click()
    On Error GoTo dem
    With FixedDepositRec
    .MoveNext
    ImgPic.Picture = LoadPicture(lblCustPic.Caption)
    ImgSign.Picture = LoadPicture(lblCustSign.Caption)
    If .EOF Then
    .MoveLast
    ImgPic.Picture = LoadPicture(lblCustPic.Caption)
    ImgSign.Picture = LoadPicture(lblCustSign.Caption)
    MsgBox "End Of File ,No Records Available", vbInformation, "END OF RECORDS"
    End If
    End With
dem:
    Exit Sub
End Sub

Private Sub CmdPrevious_Click()
    On Error GoTo dem
    With FixedDepositRec
    .MovePrevious
    ImgPic.Picture = LoadPicture(lblCustPic.Caption)
    ImgSign.Picture = LoadPicture(lblCustSign.Caption)
    If .BOF Then
    .MoveFirst
    ImgPic.Picture = LoadPicture(lblCustPic.Caption)
    ImgSign.Picture = LoadPicture(lblCustSign.Caption)
    MsgBox "Begining Of File ,No Records Available", vbInformation, "BEGINING OF RECORDS"
    End If
    End With
dem:
    Exit Sub
End Sub

Private Sub CmdSave_Click()
    On Error Resume Next
    If (txtPayableTo.Text <> "") And (TxtAddress.Text <> "") And (TxtPhoneNum.Text <> "") And (txtAmount.Text <> "") And (txtValidId.Text <> "") And (CboSex.Text <> "") Then
        
        If (lblCustPic.Caption <> "") And (lblCustSign.Caption <> "") Then
           
                If lblTimePeriod.Caption <> "" Then
                    
                    'If ChkJoint.Value = 1 Then GoTo Test
                        
                            If lblFixDepNum.Caption = "" Then
                                FDNum
                            End If
                            
                            If LblDate.Caption = "" Then
                                LblDate.Caption = Date
                            End If
                            
                            If lblTime.Caption = "" Then
                                lblTime.Caption = Time
                            End If
                            
                                
                                
                                With Cnn
                                    .Execute "insert into fixed_deposit values ('" & lblFixDepNum.Caption & _
                                    "', '" & lblMatDate.Caption & "', '" & lblMatValue.Caption & "', '" & txtPayableTo.Text & _
                                    "', '" & TxtPhoneNum.Text & "', '" & DTPicker1.Value & "', '" & CboSex.Text & "', '" & TxtAddress.Text & "', '" & txtValidId.Text & _
                                    "', '" & txtAmount.Text & "', '" & lblInterestRate.Caption & "', '" & LblDate.Caption & "', '" & lblTime.Caption & "', '" & lblTimePeriod.Caption & _
                                    "', '" & txtName1.Text & "', '" & txtName2.Text & "', '" & txtName3.Text & "', '" & lblCustPic.Caption & "', '" & lblCustSign.Caption & "')"
                                    MsgBox "Records saved Successfully", vbInformation + vbOKOnly, "SAVED"

                                    FixedDepositRec.MoveLast
                                    CmdAdd.Caption = "&Create Account"
                                End With
                                
                                    If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                                        CmdLoad.Enabled = False
                                        cmdSign.Enabled = False
                                        CmdSave.Enabled = False
                                        
                                        txtPayableTo.Locked = True
                                        TxtAddress.Locked = True
                                        TxtPhoneNum.Locked = True
                                        DTPicker1.Enabled = False
                                        CboSex.Locked = True
                                        txtValidId.Locked = True
                                        txtAmount.Locked = True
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
                                
                                ImgPic.Picture = LoadPicture(lblCustPic.Caption)
                                ImgSign.Picture = LoadPicture(lblCustSign.Caption)
                        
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
                ImgSign.Picture = LoadPicture(CommonDialog1.FileName)
                lblCustSign.Caption = CommonDialog1.FileName
            End If
    End With
End Sub

Private Sub cmdWithdraw_Click()
    On Error Resume Next
    If cmdWithdraw.Caption = "&Withdraw" Then
    
        FixedDepWithRec.AddNew
        txtWithFixDepNum.SetFocus
        cmdWithdraw.Caption = "&Cancel Withdrawal"
        cmdWithdraw.ToolTipText = "Cancel Withdrawal"
        
        txtWithFixDepNum.Locked = False
        cmdWithFirst.Enabled = False
        cmdWithLast.Enabled = False
        cmdWithNext.Enabled = False
        cmdWithPrevious.Enabled = False
        cmdWithSave.Enabled = True
        cmdConfirm.Enabled = True
        
    Else
        FixedDepWithRec.CancelBatch
        cmdWithdraw.Caption = "&Withdraw"
        cmdWithdraw.ToolTipText = "Make A Withdrawal"
        
            If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                txtWithFixDepNum.Locked = True
            End If
        
        cmdWithFirst.Enabled = True
        cmdWithLast.Enabled = True
        cmdWithNext.Enabled = True
        cmdWithPrevious.Enabled = True
        cmdWithSave.Enabled = False
        cmdConfirm.Enabled = False
        
        FixedDepWithRec.MoveLast
    End If
End Sub

Private Sub cmdWithFirst_Click()
    On Error Resume Next
    FixedDepWithRec.MoveFirst
End Sub

Private Sub cmdWithLast_Click()
    On Error Resume Next
    FixedDepWithRec.MoveLast
End Sub

Private Sub cmdWithNext_Click()
    On Error Resume Next
    With FixedDepWithRec
    .MoveNext
    If .EOF Then
    .MoveLast
    MsgBox "End Of File ,No Records Available", vbInformation, "END OF RECORDS"
    End If
    End With
End Sub

Private Sub cmdWithPrevious_Click()
    On Error Resume Next
    With FixedDepWithRec
    .MovePrevious
    If .BOF Then
    .MoveFirst
    MsgBox "Begining Of File ,No Records Available", vbInformation, "BEGINING OF RECORDS"
    End If
    End With
End Sub

Private Sub cmdWithSave_Click()
    On Error Resume Next
    
    lblWithDate.Caption = Date
    lblWithTime.Caption = Time
        
    With Cnn
        .Execute "insert into fixed_deposit_withdrawal values ('" & txtWithFixDepNum.Text & "','" & lblWithCustName.Caption & "','" & lblWithMatValue.Caption & "','" & _
        lblWithAmount.Caption & "','" & lblChargeAmount.Caption & "','" & lblChargeRate.Caption & "','" & lblWithDate.Caption & "','" & lblWithTime.Caption & "')"
        MsgBox "Records Saved Successfully", vbInformation + vbOKOnly, "SAVED"
        
        cmdWithdraw.Caption = "&Withdraw"
    End With
        
        Cnn.Execute "delete * from fixed_deposit where fixed_deposit_number = '" & txtWithFixDepNum.Text & "'"
        LoanRec.MoveLast
        
            If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                txtWithFixDepNum.Locked = True
            End If
        
    cmdWithSave.Enabled = False
    cmdWithFirst.Enabled = True
    cmdWithLast.Enabled = True
    cmdWithNext.Enabled = True
    cmdWithPrevious.Enabled = True
    cmdConfirm.Enabled = False
    cmdWithSave.Enabled = False
            
    FixedDepWithRec.MoveLast
End Sub

Private Sub Form_Load()
    On Error Resume Next
    
    Connect
    
    Set lblFixDepNum.DataSource = FixedDepositRec
    lblFixDepNum.DataField = "fixed_deposit_number"
    
    Set lblMatDate.DataSource = FixedDepositRec
    lblMatDate.DataField = "maturity_date"
    
    Set lblMatValue.DataSource = FixedDepositRec
    lblMatValue.DataField = "maturity_value"
    
    Set txtPayableTo.DataSource = FixedDepositRec
    txtPayableTo.DataField = "payable_to"
    
    Set TxtPhoneNum.DataSource = FixedDepositRec
    TxtPhoneNum.DataField = "phone_number"
    
    Set TxtAddress.DataSource = FixedDepositRec
    TxtAddress.DataField = "address"
    
    Set txtValidId.DataSource = FixedDepositRec
    txtValidId.DataField = "valid_id_number"
    
    Set txtAmount.DataSource = FixedDepositRec
    txtAmount.DataField = "amount"
    
    Set LblDate.DataSource = FixedDepositRec
    LblDate.DataField = "date_of_transaction"
    
    Set lblTime.DataSource = FixedDepositRec
    lblTime.DataField = "time_of_transaction"
    
    Set lblInterestRate.DataSource = FixedDepositRec
    lblInterestRate.DataField = "interest_rate"
    
    Set CboSex.DataSource = FixedDepositRec
    CboSex.DataField = "sex"
    
    Set DTPicker1.DataSource = FixedDepositRec
    DTPicker1.DataField = "date_of_birth"
    
    Set txtName1.DataSource = FixedDepositRec
    txtName1.DataField = "name_1"
    
    Set txtName2.DataSource = FixedDepositRec
    txtName2.DataField = "name_2"
    
    Set txtName3.DataSource = FixedDepositRec
    txtName3.DataField = "name_3"
    
    Set lblTimePeriod.DataSource = FixedDepositRec
    lblTimePeriod.DataField = "time_period"
    
    Set lblCustPic.DataSource = FixedDepositRec
    lblCustPic.DataField = "picture"
    
    Set lblCustSign.DataSource = FixedDepositRec
    lblCustSign.DataField = "signature"
    
    ChkJoint.Enabled = False
    txtName1.Enabled = False
    txtName2.Enabled = False
    txtName3.Enabled = False
    cmdConfirm.Enabled = False
    cmdWithSave.Enabled = False
    
    Opt90Days.Enabled = False
    Opt6months.Enabled = False
    Opt1Year.Enabled = False
    Opt2Years.Enabled = False
    Opt3Years.Enabled = False
    
    Set txtWithFixDepNum.DataSource = FixedDepWithRec
    txtWithFixDepNum.DataField = "fixed_deposit_number"
    
    Set lblWithCustName.DataSource = FixedDepWithRec
    lblWithCustName.DataField = "customer_name"
    
    Set lblWithMatValue.DataSource = FixedDepWithRec
    lblWithMatValue.DataField = "maturity_value"
    
    Set lblWithAmount.DataSource = FixedDepWithRec
    lblWithAmount.DataField = "amount"
    
    Set lblWithDate.DataSource = FixedDepWithRec
    lblWithDate.DataField = "date_of_transaction"
    
    Set lblWithTime.DataSource = FixedDepWithRec
    lblWithTime.DataField = "time_of_transaction"
    
    Set lblWithCustName.DataSource = FixedDepWithRec
    lblWithCustName.DataField = "customer_name"
    
    Set lblChargeAmount.DataSource = FixedDepWithRec
    lblChargeAmount.DataField = "immatured_charge_amount"
    
    Set lblChargeRate.DataSource = FixedDepWithRec
    lblChargeRate.DataField = "immatured_charge_rate"
    
    Set lblImmature.DataSource = ImmatureChargesRec
    lblImmature.DataField = "rate"
    
    Set DataGrid1.DataSource = FixedDepWithRec
    
    ImgPic.Picture = LoadPicture(lblCustPic.Caption)
    ImgSign.Picture = LoadPicture(lblCustSign.Caption)
    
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

Private Sub Opt2Years_Click()
    On Error Resume Next
    Dim Amount, Interest, Rate As Double
    Amount = Val(txtAmount.Text)
    
    If Opt2Years.Value = True Then
        If Amount >= Fixed2YearsRec.Fields(10).Value Then
            lblInterestRate.Caption = Fixed2YearsRec.Fields(11).Value
        ElseIf Amount >= Fixed2YearsRec.Fields(8).Value Then
            lblInterestRate.Caption = Fixed2YearsRec.Fields(9).Value
        ElseIf Amount >= Fixed2YearsRec.Fields(6).Value Then
            lblInterestRate.Caption = Fixed2YearsRec.Fields(7).Value
        ElseIf Amount >= Fixed2YearsRec.Fields(4).Value Then
            lblInterestRate.Caption = Fixed2YearsRec.Fields(5).Value
        ElseIf Amount >= Fixed2YearsRec.Fields(2).Value Then
            lblInterestRate.Caption = Fixed2YearsRec.Fields(3).Value
        ElseIf Amount >= Fixed2YearsRec.Fields(0).Value Then
            lblInterestRate.Caption = Fixed2YearsRec.Fields(1).Value
        End If
        
        Rate = Val(lblInterestRate.Caption)
        Interest = (Rate / 100) * Amount
        lblMatDate.Caption = Date + 730
        lblMatValue.Caption = Amount + Interest
        lblTimePeriod.Caption = "2 YEARS"
    End If
End Sub

Private Sub Opt3Years_Click()
    On Error Resume Next
    Dim Amount, Interest, Rate As Double
    Amount = Val(txtAmount.Text)
    
    If Opt3Years.Value = True Then
        If Amount >= Fixed3YearsRec.Fields(10).Value Then
            lblInterestRate.Caption = Fixed3YearsRec.Fields(11).Value
        ElseIf Amount >= Fixed3YearsRec.Fields(8).Value Then
            lblInterestRate.Caption = Fixed3YearsRec.Fields(9).Value
        ElseIf Amount >= Fixed3YearsRec.Fields(6).Value Then
            lblInterestRate.Caption = Fixed3YearsRec.Fields(7).Value
        ElseIf Amount >= Fixed3YearsRec.Fields(4).Value Then
            lblInterestRate.Caption = Fixed3YearsRec.Fields(5).Value
        ElseIf Amount >= Fixed3YearsRec.Fields(2).Value Then
            lblInterestRate.Caption = fixedYearsRec.Fields(3).Value
        ElseIf Amount >= Fixed3YearsRec.Fields(0).Value Then
            lblInterestRate.Caption = Fixed3YearsRec.Fields(1).Value
        End If
        
        Rate = Val(lblInterestRate.Caption)
        Interest = (Rate / 100) * Amount
        lblMatDate.Caption = Date + 1095
        lblMatValue.Caption = Amount + Interest
        lblTimePeriod.Caption = "3 YEARS"
    End If
End Sub

Private Sub Opt6months_Click()
    On Error Resume Next
    Dim Amount, Interest, Rate As Double
    Amount = Val(txtAmount.Text)
    
    If Opt6months.Value = True Then
        If Amount >= Fixed6MonthsRec.Fields(10).Value Then
            lblInterestRate.Caption = Fixed6MonthsRec.Fields(11).Value
        ElseIf Amount >= Fixed6MonthsRec.Fields(8).Value Then
            lblInterestRate.Caption = Fixed6MonthsRec.Fields(9).Value
        ElseIf Amount >= Fixed6MonthsRec.Fields(6).Value Then
            lblInterestRate.Caption = Fixed6MonthsRec.Fields(7).Value
        ElseIf Amount >= Fixed6MonthsRec.Fields(4).Value Then
            lblInterestRate.Caption = Fixed6MonthsRec.Fields(5).Value
        ElseIf Amount >= Fixed6MonthsRec.Fields(2).Value Then
            lblInterestRate.Caption = Fixed6MonthsRec.Fields(3).Value
        ElseIf Amount >= Fixed6MonthsRec.Fields(0).Value Then
            lblInterestRate.Caption = Fixed6MonthsRec.Fields(1).Value
        End If
        
        Rate = Val(lblInterestRate.Caption)
        Interest = (Rate / 100) * Amount
        lblMatDate.Caption = Date + 180
        lblMatValue.Caption = Amount + Interest
        lblTimePeriod.Caption = "6 MONTHS"
    End If
End Sub

Private Sub Opt90Days_Click()
    On Error Resume Next
    Dim Amount, Interest, Rate As Double
    Amount = Val(txtAmount.Text)
    
    If Opt90Days.Value = True Then
        If Amount >= Fixed90DaysRec.Fields(10).Value Then
            lblInterestRate.Caption = Fixed90DaysRec.Fields(11).Value
        ElseIf Amount >= Fixed90DaysRec.Fields(8).Value Then
            lblInterestRate.Caption = Fixed90DaysRec.Fields(9).Value
        ElseIf Amount >= Fixed90DaysRec.Fields(6).Value Then
            lblInterestRate.Caption = Fixed90DaysRec.Fields(7).Value
        ElseIf Amount >= Fixed90DaysRec.Fields(4).Value Then
            lblInterestRate.Caption = Fixed90DaysRec.Fields(5).Value
        ElseIf Amount >= Fixed90DaysRec.Fields(2).Value Then
            lblInterestRate.Caption = Fixed90DaysRec.Fields(3).Value
        ElseIf Amount >= Fixed90DaysRec.Fields(0).Value Then
            lblInterestRate.Caption = Fixed90DaysRec.Fields(1).Value
        End If
        
        Rate = Val(lblInterestRate.Caption)
        Interest = (Rate / 100) * Amount
        lblMatDate.Caption = Date + 90
        lblMatValue.Caption = Amount + Interest
        lblTimePeriod.Caption = "90 DAYS"
    End If
End Sub

Private Sub Opt1Year_Click()
    On Error Resume Next
    Dim Amount, Interest, Rate As Double
    Amount = Val(txtAmount.Text)
    
    If Opt1Year.Value = True Then
        If Amount >= Fixed1YearRec.Fields(10).Value Then
            lblInterestRate.Caption = Fixed1YearRec.Fields(11).Value
        ElseIf Amount >= Fixed1YearRec.Fields(8).Value Then
            lblInterestRate.Caption = Fixed1YearRec.Fields(9).Value
        ElseIf Amount >= Fixed1YearRec.Fields(6) Then
            lblInterestRate.Caption = Fixed1YearRec.Fields(7).Value
        ElseIf Amount >= Fixed1YearRec.Fields(4).Value Then
            lblInterestRate.Caption = Fixed1YearRec.Fields(5).Value
        ElseIf Amount >= Fixed1YearRec.Fields(2).Value Then
            lblInterestRate.Caption = Fixed1YearRec.Fields(3).Value
        ElseIf Amount >= Fixed1YearRec.Fields(0).Value Then
            lblInterestRate.Caption = Fixed1YearRec.Fields(1).Value
        End If
        
        Rate = Val(lblInterestRate.Caption)
        Interest = (Rate / 100) * Amount
        lblMatDate.Caption = Date + 365
        lblMatValue.Caption = Amount + Interest
        lblTimePeriod.Caption = "1 YEAR"
    End If
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
    If SSTab1.Tab = 0 Then
        MDIFrmAccount.MnuAccDatabase.Enabled = False
        MDIFrmAccount.MnuDeptDatabase.Enabled = False
        MDIFrmAccount.MnuWithDatabase.Enabled = False
        MDIFrmAccount.MnuLoanAppDatabase.Enabled = False
        MDIFrmAccount.MnuPaymentDatabase.Enabled = False
        MDIFrmAccount.MnuFDDatabase.Enabled = True
        MDIFrmAccount.MnuFDWithDatabase.Enabled = False
        
        MDIFrmAccount.MnuCustomers.Enabled = False
        MDIFrmAccount.MnuDept.Enabled = False
        MDIFrmAccount.MnuWith.Enabled = False
        MDIFrmAccount.MnuFindLoanApp.Enabled = False
        MDIFrmAccount.MnuFindLoanPayment.Enabled = False
        MDIFrmAccount.MnuFindFD.Enabled = True
        MDIFrmAccount.MnuFindFDWith.Enabled = False
        
        MDIFrmAccount.MnuCustAccSort.Enabled = False
        MDIFrmAccount.MnuCustDeptSort.Enabled = False
        MDIFrmAccount.MnuCustWithSort.Enabled = False
        MDIFrmAccount.MnuLoanApp.Enabled = False
        MDIFrmAccount.MnuLoanPayment.Enabled = False
        MDIFrmAccount.MnuFixedDeposit.Enabled = True
        MDIFrmAccount.MnuFDWith.Enabled = False
        
        MDIFrmAccount.StatusBar1.Panels(4).Text = "FIXED DEPOSIT ACCOUNT"
    Else
        MDIFrmAccount.MnuAccDatabase.Enabled = False
        MDIFrmAccount.MnuDeptDatabase.Enabled = False
        MDIFrmAccount.MnuWithDatabase.Enabled = False
        MDIFrmAccount.MnuLoanAppDatabase.Enabled = False
        MDIFrmAccount.MnuPaymentDatabase.Enabled = False
        MDIFrmAccount.MnuFDDatabase.Enabled = False
        MDIFrmAccount.MnuFDWithDatabase.Enabled = True
        
        MDIFrmAccount.MnuCustomers.Enabled = False
        MDIFrmAccount.MnuDept.Enabled = False
        MDIFrmAccount.MnuWith.Enabled = False
        MDIFrmAccount.MnuFindLoanApp.Enabled = False
        MDIFrmAccount.MnuFindLoanPayment.Enabled = False
        MDIFrmAccount.MnuFindFD.Enabled = False
        MDIFrmAccount.MnuFindFDWith.Enabled = True
        
        MDIFrmAccount.MnuCustAccSort.Enabled = False
        MDIFrmAccount.MnuCustDeptSort.Enabled = False
        MDIFrmAccount.MnuCustWithSort.Enabled = False
        MDIFrmAccount.MnuLoanApp.Enabled = False
        MDIFrmAccount.MnuLoanPayment.Enabled = False
        MDIFrmAccount.MnuFixedDeposit.Enabled = False
        MDIFrmAccount.MnuFDWith.Enabled = True
        
        MDIFrmAccount.StatusBar1.Panels(4).Text = "FIXED DEPOSIT WITHDRAWAL FORM"
    End If
End Sub

Private Sub txtAmount_Change()
    Opt90Days.Value = False
    Opt6months.Value = False
    Opt1Year.Value = False
    Opt2Years.Value = False
    Opt3Years.Value = False
End Sub

Private Sub txtAmount_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = 46) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtAmount_LostFocus()
    txtPayableTo.SetFocus
End Sub

Private Sub txtName1_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtName2_KeyPress(KeyAscii As Integer)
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

Private Sub txtPayableTo_KeyPress(KeyAscii As Integer)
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
