VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmAccount 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "CUSTOMERS ACCOUNT"
   ClientHeight    =   8760
   ClientLeft      =   180
   ClientTop       =   300
   ClientWidth     =   13950
   Icon            =   "FrmAccount.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8760
   ScaleWidth      =   13950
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
      Left            =   12120
      TabIndex        =   37
      Top             =   1680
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
         MouseIcon       =   "FrmAccount.frx":0442
         MousePointer    =   99  'Custom
         TabIndex        =   38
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
      Left            =   10080
      TabIndex        =   35
      Top             =   1080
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
         MouseIcon       =   "FrmAccount.frx":074C
         MousePointer    =   99  'Custom
         TabIndex        =   36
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
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   13440
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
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
      Left            =   0
      TabIndex        =   21
      Top             =   7680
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
         MouseIcon       =   "FrmAccount.frx":0A56
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":0D60
         Style           =   1  'Graphical
         TabIndex        =   25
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
         MouseIcon       =   "FrmAccount.frx":12FF
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":1609
         Style           =   1  'Graphical
         TabIndex        =   24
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
         MouseIcon       =   "FrmAccount.frx":1B90
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":1E9A
         Style           =   1  'Graphical
         TabIndex        =   23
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
         MouseIcon       =   "FrmAccount.frx":2417
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":2721
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Move To First Record"
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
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
      Height          =   3855
      Left            =   0
      TabIndex        =   11
      Top             =   1080
      Width           =   9975
      Begin VB.TextBox txtEmail 
         Height          =   350
         Left            =   6840
         ScrollBars      =   1  'Horizontal
         TabIndex        =   6
         Top             =   3240
         Width           =   3015
      End
      Begin VB.TextBox txtNatId 
         Height          =   350
         Left            =   1920
         TabIndex        =   3
         Top             =   2760
         Width           =   3015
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
         Left            =   1920
         TabIndex        =   42
         Top             =   2280
         Width           =   2175
         _ExtentX        =   3836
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
         MouseIcon       =   "FrmAccount.frx":2CB5
         CalendarBackColor=   49152
         CalendarTitleForeColor=   255
         Format          =   104988673
         CurrentDate     =   40731
      End
      Begin VB.ComboBox CboSex 
         Height          =   315
         Left            =   8520
         MouseIcon       =   "FrmAccount.frx":2FCF
         MousePointer    =   99  'Custom
         TabIndex        =   29
         Top             =   2760
         Width           =   1335
      End
      Begin VB.ComboBox CboAccType 
         Height          =   315
         Left            =   7800
         MouseIcon       =   "FrmAccount.frx":32D9
         MousePointer    =   99  'Custom
         TabIndex        =   27
         Top             =   2280
         Width           =   2055
      End
      Begin VB.TextBox TxtBranch 
         Height          =   350
         Left            =   7800
         TabIndex        =   5
         Top             =   1800
         Width           =   2055
      End
      Begin VB.TextBox TxtAddress 
         Height          =   350
         Left            =   1920
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Top             =   3240
         Width           =   3495
      End
      Begin VB.TextBox TxtPhone 
         Height          =   350
         Left            =   1920
         TabIndex        =   2
         Top             =   1800
         Width           =   2175
      End
      Begin VB.TextBox TxtLName 
         Height          =   350
         Left            =   1920
         TabIndex        =   1
         Top             =   1320
         Width           =   2175
      End
      Begin VB.TextBox TxtFName 
         Height          =   350
         Left            =   1920
         TabIndex        =   0
         Top             =   840
         Width           =   2175
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         Caption         =   "EMAIL :"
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
         Left            =   6120
         TabIndex        =   47
         Top             =   3240
         Width           =   615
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
         TabIndex        =   46
         Top             =   2760
         Width           =   1695
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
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
         Height          =   255
         Left            =   5760
         TabIndex        =   45
         Top             =   2760
         Width           =   495
      End
      Begin VB.Label lblTime 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Height          =   350
         Left            =   6360
         TabIndex        =   44
         Top             =   2760
         Width           =   1215
      End
      Begin VB.Label Label15 
         Caption         =   "ACCOUNT NAME :"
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
         TabIndex        =   41
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label lblAccName 
         BorderStyle     =   1  'Fixed Single
         Height          =   350
         Left            =   6600
         TabIndex        =   40
         Top             =   360
         Width           =   3255
      End
      Begin VB.Label LblAccNo 
         BorderStyle     =   1  'Fixed Single
         Height          =   345
         Left            =   1920
         TabIndex        =   34
         Top             =   360
         Width           =   2175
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
         Height          =   350
         Left            =   7800
         TabIndex        =   33
         Top             =   840
         Width           =   2055
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         Caption         =   "DATE OF BIRTH :"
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
         TabIndex        =   31
         Top             =   2280
         Width           =   1455
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Caption         =   "DATE OF CREATION :"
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
         Left            =   6000
         TabIndex        =   30
         Top             =   840
         Width           =   1695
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
         Left            =   7920
         TabIndex        =   28
         Top             =   2760
         Width           =   495
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         Caption         =   "ACCOUNT TYPE :"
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
         Left            =   6240
         TabIndex        =   26
         Top             =   2280
         Width           =   1455
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         Caption         =   "BRANCH :"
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
         Left            =   6840
         TabIndex        =   20
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label10 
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
         Left            =   720
         TabIndex        =   19
         Top             =   3240
         Width           =   1095
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         Caption         =   "CURRENT BALANCE (GH¢) :"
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
         Left            =   5400
         TabIndex        =   18
         Top             =   1320
         Width           =   2295
      End
      Begin VB.Label Label8 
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
         Left            =   240
         TabIndex        =   17
         Top             =   1800
         Width           =   1575
      End
      Begin VB.Label LblBalance 
         Alignment       =   2  'Center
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
         Height          =   350
         Left            =   7800
         TabIndex        =   16
         Top             =   1320
         Width           =   2055
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Caption         =   "LAST NAME :"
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
         Left            =   600
         TabIndex        =   15
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "FIRST NAME :"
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
         Left            =   600
         TabIndex        =   14
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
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
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   1695
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   1935
      Left            =   240
      TabIndex        =   8
      ToolTipText     =   "Database Records For All Account Holders"
      Top             =   5400
      Width           =   13455
      _ExtentX        =   23733
      _ExtentY        =   3413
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
      Left            =   9720
      TabIndex        =   7
      Top             =   7680
      Width           =   4215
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
         MouseIcon       =   "FrmAccount.frx":35E3
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":38ED
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton CmdDelete 
         Caption         =   "&Close Account"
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
         MouseIcon       =   "FrmAccount.frx":3F57
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":4261
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Delete Selected Row's Records"
         Top             =   240
         Width           =   1095
      End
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
         MouseIcon       =   "FrmAccount.frx":47E1
         MousePointer    =   99  'Custom
         Picture         =   "FrmAccount.frx":4AEB
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Create A New Customer Account"
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Image Image4 
      Height          =   855
      Left            =   0
      Picture         =   "FrmAccount.frx":5155
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1335
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "CUSTOMERS  BANK  ACCOUNT  INFORMATION"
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
      Left            =   5280
      TabIndex        =   48
      Top             =   240
      Width           =   8055
   End
   Begin VB.Image Image2 
      Height          =   900
      Left            =   1320
      Picture         =   "FrmAccount.frx":6DA0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   12720
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H8000000F&
      BackStyle       =   1  'Opaque
      Height          =   2415
      Left            =   0
      Shape           =   4  'Rounded Rectangle
      Top             =   5160
      Width           =   13935
   End
   Begin VB.Label lblSign 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   7920
      TabIndex        =   39
      Top             =   9480
      Width           =   1575
   End
   Begin VB.Label LblImg 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   5880
      TabIndex        =   32
      Top             =   9480
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "ACCOUNT  DATABASE"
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
      TabIndex        =   12
      Top             =   5280
      Width           =   2415
   End
   Begin VB.Line Line1 
      BorderStyle     =   2  'Dash
      X1              =   0
      X2              =   13920
      Y1              =   5040
      Y2              =   5040
   End
End
Attribute VB_Name = "FrmAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboAccType_DropDown()
    On Error Resume Next
    CboAccType.Clear
    CboAccType.AddItem "CURRENT"
    CboAccType.AddItem "SAVINGS"
End Sub

Private Sub CboAccType_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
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

Private Sub CmdAdd_Click()
    On Error Resume Next
    
    If CmdAdd.Caption = "&Create Account" Then
        
        AccRec.AddNew
        
        TxtFName.SetFocus
        CmdAdd.Caption = "&Cancel Session"
        Image1.Picture = LoadPicture("")
        Image3.Picture = LoadPicture("")
        CmdAdd.ToolTipText = "Cancel New Account Creation"
        
        TxtFName.Locked = False
        TxtLName.Locked = False
        TxtPhone.Locked = False
        TxtBranch.Locked = False
        TxtAddress.Locked = False
        DTPicker1.Enabled = True
        CboSex.Locked = False
        CboAccType.Locked = False
        txtNatId.Locked = False
        txtEmail.Locked = False
        CmdLoad.Enabled = True
        cmdSign.Enabled = True
        CmdSave.Enabled = True
        cmdDelete.Enabled = True
        
        CmdFirst.Enabled = False
        CmdLast.Enabled = False
        CmdNext.Enabled = False
        CmdPrevious.Enabled = False
    
    Else
        AccRec.CancelBatch
        CmdAdd.Caption = "&Create Account"
        CmdAdd.ToolTipText = "Create A New Customer Account"
        
            If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                CmdLoad.Enabled = False
                cmdSign.Enabled = False
                TxtFName.Locked = True
                TxtLName.Locked = True
                TxtPhone.Locked = True
                TxtBranch.Locked = True
                TxtAddress.Locked = True
                DTPicker1.Enabled = False
                CboSex.Locked = True
                CboAccType.Locked = True
                CmdSave.Enabled = False
                cmdDelete.Enabled = False
                txtNatId.Locked = True
                txtEmail.Locked = True
            End If
        
        CmdFirst.Enabled = True
        CmdLast.Enabled = True
        CmdNext.Enabled = True
        CmdPrevious.Enabled = True
        AccRec.MoveLast
        
        Image1.Picture = LoadPicture(LblImg.Caption)
        Image3.Picture = LoadPicture(lblSign.Caption)
    
    End If

End Sub

Private Sub CmdDelete_Click()
    On Error Resume Next
    Dim query As String
    query = "ARE YOU SURE YOU WANT TO CLOSE THIS ACCOUNT?"
    If AccRec.EOF Then
        MsgBox "No More Records To Delete,Create New Accounts", vbInformation + vbOKOnly, "NO MORE RECORDS"

    ElseIf MsgBox(query, vbQuestion + vbYesNoCancel + vbDefaultButton2, "DELETE?") = vbYes Then
        AccRec.Delete
        MsgBox "Account Closed Successfully", vbInformation + vbOKOnly, "CLOSED"
        Image1.Picture = LoadPicture(LblImg.Caption)
        Image3.Picture = LoadPicture(lblSign.Caption)
    End If
End Sub

Private Sub CmdFirst_Click()
    On Error GoTo dem
    AccRec.MoveFirst
    Image1.Picture = LoadPicture(LblImg.Caption)
    Image3.Picture = LoadPicture(lblSign.Caption)
dem:
    Exit Sub
End Sub

Private Sub CmdLast_Click()
    On Error GoTo dem
    AccRec.MoveLast
    Image1.Picture = LoadPicture(LblImg.Caption)
    Image3.Picture = LoadPicture(lblSign.Caption)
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
                LblImg.Caption = CommonDialog1.FileName
            End If
    End With
End Sub

Private Sub CmdNext_Click()
    On Error GoTo dem
    With AccRec
    .MoveNext
    Image1.Picture = LoadPicture(LblImg.Caption)
    Image3.Picture = LoadPicture(lblSign.Caption)
    If .EOF Then
    .MoveLast
    Image1.Picture = LoadPicture(LblImg.Caption)
    Image3.Picture = LoadPicture(lblSign.Caption)
    MsgBox "End Of File ,No Records Available", vbInformation, "END OF RECORDS"
    End If
    End With
dem:
    Exit Sub
End Sub

Private Sub CmdPrevious_Click()
    On Error GoTo dem
    With AccRec
    .MovePrevious
    Image1.Picture = LoadPicture(LblImg.Caption)
    Image3.Picture = LoadPicture(lblSign.Caption)
    If .BOF Then
    .MoveFirst
    Image1.Picture = LoadPicture(LblImg.Caption)
    Image3.Picture = LoadPicture(lblSign.Caption)
    MsgBox "Begining Of File ,No Records Available", vbInformation, "BEGINING OF RECORDS"
    End If
    End With
dem:
    Exit Sub
End Sub

Private Sub CmdSave_Click()
    On Error Resume Next
    If (TxtFName.Text <> "") And (TxtLName.Text <> "") And (TxtPhone.Text <> "") And (txtNatId.Text <> "") And (TxtAddress.Text <> "") And (TxtBranch.Text <> "") And (CboAccType.Text <> "") And (CboSex.Text <> "") And (txtEmail.Text <> "") Then
        
        If (LblImg.Caption <> "") And (lblSign.Caption <> "") Then
            lblAccName.Caption = TxtFName.Text & " " & TxtLName.Text
            
                If LblAccNo.Caption = "" Then
                    CusAccNumber
                End If
                
                If LblDate.Caption = "" Then
                    LblDate.Caption = Date
                End If
                
                If lblTime.Caption = "" Then
                    lblTime.Caption = Time
                End If
            
            
            
            With Cnn
                .Execute "insert into customers values ('" & LblAccNo.Caption & _
                "', '" & TxtFName.Text & "', '" & TxtLName.Text & "', '" & TxtPhone.Text & _
                "', '" & DTPicker1.Value & "', '" & txtNatId.Text & "','" & txtEmail.Text & "','" & TxtAddress.Text & "', '" & CboSex.Text & _
                "', '" & TxtBranch.Text & "', '" & LblDate.Caption & "', '" & lblTime.Caption & "', '" & CboAccType.Text & "', '" & lblAccName.Caption & _
                "', '" & LblBalance.Caption & "', '" & LblImg.Caption & "', '" & lblSign.Caption & "')"
                MsgBox "Records saved Successfully", vbInformation + vbOKOnly, "SAVED"
                
                AccRec.MoveLast
                CmdAdd.Caption = "&Create Account"
            End With
            
                If frmLogin.lblPrivillege.Caption = "GENERAL USER" Then
                    CmdSave.Enabled = False
                    CmdLoad.Enabled = False
                    cmdSign.Enabled = False
                    TxtFName.Locked = True
                    TxtLName.Locked = True
                    TxtPhone.Locked = True
                    TxtBranch.Locked = True
                    TxtAddress.Locked = True
                    DTPicker1.Enabled = False
                    CboSex.Locked = True
                    CboAccType.Locked = True
                    cmdDelete.Enabled = False
                    txtNatId.Locked = True
                    txtEmail.Locked = True
                End If
            
            CmdFirst.Enabled = True
            CmdLast.Enabled = True
            CmdNext.Enabled = True
            CmdPrevious.Enabled = True
            
            Image1.Picture = LoadPicture(LblImg.Caption)
            Image3.Picture = LoadPicture(lblSign.Caption)
            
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
                lblSign.Caption = CommonDialog1.FileName
            End If
    End With
End Sub


Private Sub DTPicker1_Change()
    If DTPicker1.Value > Date Then
        MsgBox "Date Of Birth Can't Be A Future Date. Please Enter A Valid Date", vbInformation + vbOKOnly, "INVALID DATE"
        DTPicker1.Value = Date
        Exit Sub
    End If
End Sub


Private Sub Form_Load()
    On Error Resume Next
    Connect
    
    Set LblAccNo.DataSource = AccRec
    LblAccNo.DataField = "account_no"
    
    Set TxtFName.DataSource = AccRec
    TxtFName.DataField = "first_name"
    
    Set txtNatId.DataSource = AccRec
    txtNatId.DataField = "valid_id_number"
    
    Set txtEmail.DataSource = AccRec
    txtEmail.DataField = "email_address"
    
    Set TxtLName.DataSource = AccRec
    TxtLName.DataField = "last_name"
    
    Set TxtPhone.DataSource = AccRec
    TxtPhone.DataField = "phone_number"
    
    Set DTPicker1.DataSource = AccRec
    DTPicker1.DataField = "date_of_birth"
    
    Set TxtAddress.DataSource = AccRec
    TxtAddress.DataField = "address"
    
    Set TxtBranch.DataSource = AccRec
    TxtBranch.DataField = "branch"
    
    Set LblDate.DataSource = AccRec
    LblDate.DataField = "date_of_creation"
    
    Set lblTime.DataSource = AccRec
    lblTime.DataField = "time_of_creation"
    
    Set CboAccType.DataSource = AccRec
    CboAccType.DataField = "account_type"
    
    Set CboSex.DataSource = AccRec
    CboSex.DataField = "sex"
    
    Set LblBalance.DataSource = AccRec
    LblBalance.DataField = "account_balance"
    
    Set LblImg.DataSource = AccRec
    LblImg.DataField = "picture"
    
    Set lblSign.DataSource = AccRec
    lblSign.DataField = "signature"
    
    Set lblAccName.DataSource = AccRec
    lblAccName.DataField = "account_name"
    
    Set DataGrid1.DataSource = AccRec
    
    Image1.Picture = LoadPicture(LblImg.Caption)
    Image3.Picture = LoadPicture(lblSign.Caption)
    
    DataGrid1.Columns(12).Visible = False
    DataGrid1.Columns(13).Visible = False
    
    MDIFrmAccount.StatusBar1.Panels(4).Text = "CUSTOMERS ACCOUNT INFORMATION"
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
    
    AccRec.CancelBatch
    MDIFrmAccount.StatusBar1.Panels(4).Text = ""
End Sub

Private Sub TxtBranch_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = vbKeySpace) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub


Private Sub txtEmail_LostFocus()
    On Error Resume Next
    TxtFName.SetFocus
End Sub

Private Sub TxtFName_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub TxtLName_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = vbKeyBack) Or (KeyAscii = 45 Or KeyAscii = 95) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtNatId_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKeyA And KeyAscii <= vbKeyZ) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub TxtPhone_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or (KeyAscii = vbKeyBack) Then
        Exit Sub
    Else
        KeyAscii = 0
    End If
End Sub
