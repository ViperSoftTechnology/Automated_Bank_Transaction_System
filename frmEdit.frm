VERSION 5.00
Begin VB.Form frmEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "EDIT "
   ClientHeight    =   9120
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   13935
   Icon            =   "frmEdit.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9120
   ScaleWidth      =   13935
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame37 
      Caption         =   "MINIMUM BALANCE"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   855
      Left            =   7680
      TabIndex        =   165
      Top             =   8160
      Width           =   3255
      Begin VB.TextBox txtMinBalance 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   1
         EndProperty
         Height          =   280
         Left            =   1680
         TabIndex        =   166
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label5 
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
         Height          =   255
         Left            =   240
         TabIndex        =   167
         Top             =   360
         Width           =   1335
      End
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
      Left            =   12480
      MouseIcon       =   "frmEdit.frx":0442
      MousePointer    =   99  'Custom
      Picture         =   "frmEdit.frx":074C
      Style           =   1  'Graphical
      TabIndex        =   163
      Top             =   7800
      Width           =   1095
   End
   Begin VB.Frame Frame36 
      Caption         =   "SAVINGS ACCOUNT"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   855
      Left            =   4080
      TabIndex        =   159
      Top             =   8160
      Width           =   3375
      Begin VB.TextBox txtSavingsInt 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   1
         EndProperty
         Height          =   280
         Left            =   1800
         TabIndex        =   162
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label4 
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
         Height          =   255
         Left            =   240
         TabIndex        =   164
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.Frame Frame35 
      Caption         =   "CURRENT ACCOUNT"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   855
      Left            =   0
      TabIndex        =   154
      Top             =   8160
      Width           =   3855
      Begin VB.TextBox txtCurrentCharges 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   1
         EndProperty
         Height          =   280
         Left            =   2280
         TabIndex        =   161
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label3 
         Caption         =   "BANK CHARGES (GH¢) :"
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
         Left            =   240
         TabIndex        =   160
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame Frame34 
      Caption         =   "IMMATURE WITHDRAWAL CHARGES ON FIXED DEPOSIT"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   855
      Left            =   3840
      TabIndex        =   153
      Top             =   7200
      Width           =   4815
      Begin VB.TextBox txtImmatureWithCharges 
         Height          =   280
         Left            =   3840
         TabIndex        =   157
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "PERCENTAGE ON AMOUNT DEPOSITED (%) :"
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
         Left            =   240
         TabIndex        =   158
         Top             =   360
         Width           =   3615
      End
   End
   Begin VB.Frame Frame33 
      Caption         =   "OVERTIME CHARGES ON LOAN FACILITY"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   855
      Left            =   0
      TabIndex        =   152
      Top             =   7200
      Width           =   3615
      Begin VB.TextBox txtLoanOvertimeCharges 
         Height          =   280
         Left            =   2640
         TabIndex        =   155
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "PERCENTAGE ON LOAN (%) :"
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
         Left            =   240
         TabIndex        =   156
         Top             =   360
         Width           =   2295
      End
   End
   Begin VB.Frame Frame17 
      Caption         =   "FIXED DEPOSIT ACCOUNT"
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
      Height          =   3375
      Left            =   0
      TabIndex        =   76
      Top             =   3600
      Width           =   13935
      Begin VB.Frame Frame30 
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
         ForeColor       =   &H00008000&
         Height          =   3015
         Left            =   120
         TabIndex        =   137
         Top             =   240
         Width           =   2655
         Begin VB.Frame Frame32 
            Caption         =   "RATE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   1800
            TabIndex        =   145
            Top             =   360
            Width           =   735
            Begin VB.TextBox txtFixed90Rate2 
               Height          =   280
               Left            =   120
               TabIndex        =   151
               Top             =   720
               Width           =   495
            End
            Begin VB.TextBox txtFixed90Rate3 
               Height          =   280
               Left            =   120
               TabIndex        =   150
               Top             =   1080
               Width           =   495
            End
            Begin VB.TextBox txtFixed90Rate4 
               Height          =   280
               Left            =   120
               TabIndex        =   149
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtFixed90Rate5 
               Height          =   280
               Left            =   120
               TabIndex        =   148
               Top             =   1800
               Width           =   495
            End
            Begin VB.TextBox txtFixed90Rate6 
               Height          =   280
               Left            =   120
               TabIndex        =   147
               Top             =   2160
               Width           =   495
            End
            Begin VB.TextBox txtFixed90Rate1 
               Height          =   280
               Left            =   120
               TabIndex        =   146
               Top             =   360
               Width           =   495
            End
         End
         Begin VB.Frame Frame31 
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
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   120
            TabIndex        =   138
            Top             =   360
            Width           =   1575
            Begin VB.TextBox txtFixed90Amount2 
               Height          =   280
               Left            =   120
               TabIndex        =   144
               Top             =   720
               Width           =   1335
            End
            Begin VB.TextBox txtFixed90Amount3 
               Height          =   280
               Left            =   120
               TabIndex        =   143
               Top             =   1080
               Width           =   1335
            End
            Begin VB.TextBox txtFixed90Amount4 
               Height          =   280
               Left            =   120
               TabIndex        =   142
               Top             =   1440
               Width           =   1335
            End
            Begin VB.TextBox txtFixed90Amount5 
               Height          =   280
               Left            =   120
               TabIndex        =   141
               Top             =   1800
               Width           =   1335
            End
            Begin VB.TextBox txtFixed90Amount6 
               Height          =   280
               Left            =   120
               TabIndex        =   140
               Top             =   2160
               Width           =   1335
            End
            Begin VB.TextBox txtFixed90Amount1 
               Height          =   280
               Left            =   120
               TabIndex        =   139
               Top             =   360
               Width           =   1335
            End
         End
      End
      Begin VB.Frame Frame27 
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
         ForeColor       =   &H00008000&
         Height          =   3015
         Left            =   2880
         TabIndex        =   122
         Top             =   240
         Width           =   2655
         Begin VB.Frame Frame29 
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
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   120
            TabIndex        =   130
            Top             =   360
            Width           =   1575
            Begin VB.TextBox txtFixed6Amount1 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   136
               Top             =   360
               Width           =   1335
            End
            Begin VB.TextBox txtFixed6Amount6 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   135
               Top             =   2160
               Width           =   1335
            End
            Begin VB.TextBox txtFixed6Amount5 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   134
               Top             =   1800
               Width           =   1335
            End
            Begin VB.TextBox txtFixed6Amount4 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   133
               Top             =   1440
               Width           =   1335
            End
            Begin VB.TextBox txtFixed6Amount3 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   132
               Top             =   1080
               Width           =   1335
            End
            Begin VB.TextBox txtFixed6Amount2 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   131
               Top             =   720
               Width           =   1335
            End
         End
         Begin VB.Frame Frame28 
            Caption         =   "RATE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   1800
            TabIndex        =   123
            Top             =   360
            Width           =   735
            Begin VB.TextBox txtFixed6Rate1 
               Height          =   280
               Left            =   120
               TabIndex        =   129
               Top             =   360
               Width           =   495
            End
            Begin VB.TextBox txtFixed6Rate6 
               Height          =   280
               Left            =   120
               TabIndex        =   128
               Top             =   2160
               Width           =   495
            End
            Begin VB.TextBox txtFixed6Rate5 
               Height          =   280
               Left            =   120
               TabIndex        =   127
               Top             =   1800
               Width           =   495
            End
            Begin VB.TextBox txtFixed6Rate4 
               Height          =   280
               Left            =   120
               TabIndex        =   126
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtFixed6Rate3 
               Height          =   280
               Left            =   120
               TabIndex        =   125
               Top             =   1080
               Width           =   495
            End
            Begin VB.TextBox txtFixed6Rate2 
               Height          =   280
               Left            =   120
               TabIndex        =   124
               Top             =   720
               Width           =   495
            End
         End
      End
      Begin VB.Frame Frame24 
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
         ForeColor       =   &H00008000&
         Height          =   3015
         Left            =   5640
         TabIndex        =   107
         Top             =   240
         Width           =   2655
         Begin VB.Frame Frame26 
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
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   120
            TabIndex        =   115
            Top             =   360
            Width           =   1575
            Begin VB.TextBox txtFixed1Amount1 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   121
               Top             =   360
               Width           =   1335
            End
            Begin VB.TextBox txtFixed1Amount6 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   120
               Top             =   2160
               Width           =   1335
            End
            Begin VB.TextBox txtFixed1Amount5 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   119
               Top             =   1800
               Width           =   1335
            End
            Begin VB.TextBox txtFixed1Amount4 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   118
               Top             =   1440
               Width           =   1335
            End
            Begin VB.TextBox txtFixed1Amount3 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   117
               Top             =   1080
               Width           =   1335
            End
            Begin VB.TextBox txtFixed1Amount2 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   116
               Top             =   720
               Width           =   1335
            End
         End
         Begin VB.Frame Frame25 
            Caption         =   "RATE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   1800
            TabIndex        =   108
            Top             =   360
            Width           =   735
            Begin VB.TextBox txtFixed1Rate1 
               Height          =   280
               Left            =   120
               TabIndex        =   114
               Top             =   360
               Width           =   495
            End
            Begin VB.TextBox txtFixed1Rate6 
               Height          =   280
               Left            =   120
               TabIndex        =   113
               Top             =   2160
               Width           =   495
            End
            Begin VB.TextBox txtFixed1Rate5 
               Height          =   280
               Left            =   120
               TabIndex        =   112
               Top             =   1800
               Width           =   495
            End
            Begin VB.TextBox txtFixed1Rate4 
               Height          =   280
               Left            =   120
               TabIndex        =   111
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtFixed1Rate3 
               Height          =   280
               Left            =   120
               TabIndex        =   110
               Top             =   1080
               Width           =   495
            End
            Begin VB.TextBox txtFixed1Rate2 
               Height          =   280
               Left            =   120
               TabIndex        =   109
               Top             =   720
               Width           =   495
            End
         End
      End
      Begin VB.Frame Frame21 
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
         ForeColor       =   &H00008000&
         Height          =   3015
         Left            =   8400
         TabIndex        =   92
         Top             =   240
         Width           =   2655
         Begin VB.Frame Frame23 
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
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   120
            TabIndex        =   100
            Top             =   360
            Width           =   1575
            Begin VB.TextBox txtFixed2Amount1 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   106
               Top             =   360
               Width           =   1335
            End
            Begin VB.TextBox txtFixed2Amount6 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   105
               Top             =   2160
               Width           =   1335
            End
            Begin VB.TextBox txtFixed2Amount5 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   104
               Top             =   1800
               Width           =   1335
            End
            Begin VB.TextBox txtFixed2Amount4 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   103
               Top             =   1440
               Width           =   1335
            End
            Begin VB.TextBox txtFixed2Amount3 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   102
               Top             =   1080
               Width           =   1335
            End
            Begin VB.TextBox txtFixed2Amount2 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   101
               Top             =   720
               Width           =   1335
            End
         End
         Begin VB.Frame Frame22 
            Caption         =   "RATE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   1800
            TabIndex        =   93
            Top             =   360
            Width           =   735
            Begin VB.TextBox txtFixed2Rate1 
               Height          =   280
               Left            =   120
               TabIndex        =   99
               Top             =   360
               Width           =   495
            End
            Begin VB.TextBox txtFixed2Rate6 
               Height          =   280
               Left            =   120
               TabIndex        =   98
               Top             =   2160
               Width           =   495
            End
            Begin VB.TextBox txtFixed2Rate5 
               Height          =   280
               Left            =   120
               TabIndex        =   97
               Top             =   1800
               Width           =   495
            End
            Begin VB.TextBox txtFixed2Rate4 
               Height          =   280
               Left            =   120
               TabIndex        =   96
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtFixed2Rate3 
               Height          =   280
               Left            =   120
               TabIndex        =   95
               Top             =   1080
               Width           =   495
            End
            Begin VB.TextBox txtFixed2Rate2 
               Height          =   280
               Left            =   120
               TabIndex        =   94
               Top             =   720
               Width           =   495
            End
         End
      End
      Begin VB.Frame Frame18 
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
         ForeColor       =   &H00008000&
         Height          =   3015
         Left            =   11160
         TabIndex        =   77
         Top             =   240
         Width           =   2655
         Begin VB.Frame Frame20 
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
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   120
            TabIndex        =   85
            Top             =   360
            Width           =   1575
            Begin VB.TextBox txtFixed3YearsAmount1 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   91
               Top             =   360
               Width           =   1335
            End
            Begin VB.TextBox txtFixed3YearsAmount6 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   90
               Top             =   2160
               Width           =   1335
            End
            Begin VB.TextBox txtFixed3YearsAmount5 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   89
               Top             =   1800
               Width           =   1335
            End
            Begin VB.TextBox txtFixed3YearsAmount4 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   88
               Top             =   1440
               Width           =   1335
            End
            Begin VB.TextBox txtFixed3YearsAmount3 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   87
               Top             =   1080
               Width           =   1335
            End
            Begin VB.TextBox txtFixed3YearsAmount2 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   86
               Top             =   720
               Width           =   1335
            End
         End
         Begin VB.Frame Frame19 
            Caption         =   "RATE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   1800
            TabIndex        =   78
            Top             =   360
            Width           =   735
            Begin VB.TextBox txtFixed3YearsRate1 
               Height          =   280
               Left            =   120
               TabIndex        =   84
               Top             =   360
               Width           =   495
            End
            Begin VB.TextBox txtFixed3YearsRate6 
               Height          =   280
               Left            =   120
               TabIndex        =   83
               Top             =   2160
               Width           =   495
            End
            Begin VB.TextBox txtFixed3YearsRate5 
               Height          =   280
               Left            =   120
               TabIndex        =   82
               Top             =   1800
               Width           =   495
            End
            Begin VB.TextBox txtFixed3YearsRate4 
               Height          =   280
               Left            =   120
               TabIndex        =   81
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtFixed3YearsRate3 
               Height          =   280
               Left            =   120
               TabIndex        =   80
               Top             =   1080
               Width           =   495
            End
            Begin VB.TextBox txtFixed3YearsRate2 
               Height          =   280
               Left            =   120
               TabIndex        =   79
               Top             =   720
               Width           =   495
            End
         End
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "LOAN FACILITY"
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
      Height          =   3375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   13935
      Begin VB.Frame Frame14 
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
         ForeColor       =   &H00008000&
         Height          =   3015
         Left            =   11160
         TabIndex        =   61
         Top             =   240
         Width           =   2655
         Begin VB.Frame Frame16 
            Caption         =   "RATE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   1800
            TabIndex        =   69
            Top             =   360
            Width           =   735
            Begin VB.TextBox txtLoan3YearsRate2 
               Height          =   280
               Left            =   120
               TabIndex        =   75
               Top             =   720
               Width           =   495
            End
            Begin VB.TextBox txtLoan3YearsRate3 
               Height          =   280
               Left            =   120
               TabIndex        =   74
               Top             =   1080
               Width           =   495
            End
            Begin VB.TextBox txtLoan3YearsRate4 
               Height          =   280
               Left            =   120
               TabIndex        =   73
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtLoan3YearsRate5 
               Height          =   280
               Left            =   120
               TabIndex        =   72
               Top             =   1800
               Width           =   495
            End
            Begin VB.TextBox txtLoan3YearsRate6 
               Height          =   280
               Left            =   120
               TabIndex        =   71
               Top             =   2160
               Width           =   495
            End
            Begin VB.TextBox txtLoan3YearsRate1 
               Height          =   280
               Left            =   120
               TabIndex        =   70
               Top             =   360
               Width           =   495
            End
         End
         Begin VB.Frame Frame15 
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
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   120
            TabIndex        =   62
            Top             =   360
            Width           =   1575
            Begin VB.TextBox txtLoan3YearsAmount2 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   68
               Top             =   720
               Width           =   1335
            End
            Begin VB.TextBox txtLoan3YearsAmount3 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   67
               Top             =   1080
               Width           =   1335
            End
            Begin VB.TextBox txtLoan3YearsAmount4 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   66
               Top             =   1440
               Width           =   1335
            End
            Begin VB.TextBox txtLoan3YearsAmount5 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   65
               Top             =   1800
               Width           =   1335
            End
            Begin VB.TextBox txtLoan3YearsAmount6 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   64
               Top             =   2160
               Width           =   1335
            End
            Begin VB.TextBox txtLoan3YearsAmount1 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   63
               Top             =   360
               Width           =   1335
            End
         End
      End
      Begin VB.Frame Frame11 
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
         ForeColor       =   &H00008000&
         Height          =   3015
         Left            =   8400
         TabIndex        =   46
         Top             =   240
         Width           =   2655
         Begin VB.Frame Frame13 
            Caption         =   "RATE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   1800
            TabIndex        =   54
            Top             =   360
            Width           =   735
            Begin VB.TextBox txtLoan2Rate2 
               Height          =   280
               Left            =   120
               TabIndex        =   60
               Top             =   720
               Width           =   495
            End
            Begin VB.TextBox txtLoan2Rate3 
               Height          =   280
               Left            =   120
               TabIndex        =   59
               Top             =   1080
               Width           =   495
            End
            Begin VB.TextBox txtLoan2Rate4 
               Height          =   280
               Left            =   120
               TabIndex        =   58
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtLoan2Rate5 
               Height          =   280
               Left            =   120
               TabIndex        =   57
               Top             =   1800
               Width           =   495
            End
            Begin VB.TextBox txtLoan2Rate6 
               Height          =   280
               Left            =   120
               TabIndex        =   56
               Top             =   2160
               Width           =   495
            End
            Begin VB.TextBox txtLoan2Rate1 
               Height          =   280
               Left            =   120
               TabIndex        =   55
               Top             =   360
               Width           =   495
            End
         End
         Begin VB.Frame Frame12 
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
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   120
            TabIndex        =   47
            Top             =   360
            Width           =   1575
            Begin VB.TextBox txtLoan2Amount2 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   53
               Top             =   720
               Width           =   1335
            End
            Begin VB.TextBox txtLoan2Amount3 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   52
               Top             =   1080
               Width           =   1335
            End
            Begin VB.TextBox txtLoan2Amount4 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   51
               Top             =   1440
               Width           =   1335
            End
            Begin VB.TextBox txtLoan2Amount5 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   50
               Top             =   1800
               Width           =   1335
            End
            Begin VB.TextBox txtLoan2Amount6 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   49
               Top             =   2160
               Width           =   1335
            End
            Begin VB.TextBox txtLoan2Amount1 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   48
               Top             =   360
               Width           =   1335
            End
         End
      End
      Begin VB.Frame Frame8 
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
         ForeColor       =   &H00008000&
         Height          =   3015
         Left            =   5640
         TabIndex        =   31
         Top             =   240
         Width           =   2655
         Begin VB.Frame Frame10 
            Caption         =   "RATE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   1800
            TabIndex        =   39
            Top             =   360
            Width           =   735
            Begin VB.TextBox txtLoan1Rate2 
               Height          =   280
               Left            =   120
               TabIndex        =   45
               Top             =   720
               Width           =   495
            End
            Begin VB.TextBox txtLoan1Rate3 
               Height          =   280
               Left            =   120
               TabIndex        =   44
               Top             =   1080
               Width           =   495
            End
            Begin VB.TextBox txtLoan1Rate4 
               Height          =   280
               Left            =   120
               TabIndex        =   43
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtLoan1Rate5 
               Height          =   280
               Left            =   120
               TabIndex        =   42
               Top             =   1800
               Width           =   495
            End
            Begin VB.TextBox txtLoan1Rate6 
               Height          =   280
               Left            =   120
               TabIndex        =   41
               Top             =   2160
               Width           =   495
            End
            Begin VB.TextBox txtLoan1Rate1 
               Height          =   280
               Left            =   120
               TabIndex        =   40
               Top             =   360
               Width           =   495
            End
         End
         Begin VB.Frame Frame9 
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
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   120
            TabIndex        =   32
            Top             =   360
            Width           =   1575
            Begin VB.TextBox txtLoan1Amount2 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   38
               Top             =   720
               Width           =   1335
            End
            Begin VB.TextBox txtLoan1Amount3 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   37
               Top             =   1080
               Width           =   1335
            End
            Begin VB.TextBox txtLoan1Amount4 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   36
               Top             =   1440
               Width           =   1335
            End
            Begin VB.TextBox txtLoan1Amount5 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   35
               Top             =   1800
               Width           =   1335
            End
            Begin VB.TextBox txtLoan1Amount6 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   34
               Top             =   2160
               Width           =   1335
            End
            Begin VB.TextBox txtLoan1Amount1 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   33
               Top             =   360
               Width           =   1335
            End
         End
      End
      Begin VB.Frame Frame3 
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
         ForeColor       =   &H00008000&
         Height          =   3015
         Left            =   2880
         TabIndex        =   16
         Top             =   240
         Width           =   2655
         Begin VB.Frame Frame7 
            Caption         =   "RATE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   1800
            TabIndex        =   24
            Top             =   360
            Width           =   735
            Begin VB.TextBox txtLoan6Rate2 
               Height          =   280
               Left            =   120
               TabIndex        =   30
               Top             =   720
               Width           =   495
            End
            Begin VB.TextBox txtLoan6Rate3 
               Height          =   280
               Left            =   120
               TabIndex        =   29
               Top             =   1080
               Width           =   495
            End
            Begin VB.TextBox txtLoan6Rate4 
               Height          =   280
               Left            =   120
               TabIndex        =   28
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtLoan6Rate5 
               Height          =   280
               Left            =   120
               TabIndex        =   27
               Top             =   1800
               Width           =   495
            End
            Begin VB.TextBox txtLoan6Rate6 
               Height          =   280
               Left            =   120
               TabIndex        =   26
               Top             =   2160
               Width           =   495
            End
            Begin VB.TextBox txtLoan6Rate1 
               Height          =   280
               Left            =   120
               TabIndex        =   25
               Top             =   360
               Width           =   495
            End
         End
         Begin VB.Frame Frame6 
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
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   120
            TabIndex        =   17
            Top             =   360
            Width           =   1575
            Begin VB.TextBox txtLoan6Amount2 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   23
               Top             =   720
               Width           =   1335
            End
            Begin VB.TextBox txtLoan6Amount3 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   22
               Top             =   1080
               Width           =   1335
            End
            Begin VB.TextBox txtLoan6Amount4 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   21
               Top             =   1440
               Width           =   1335
            End
            Begin VB.TextBox txtLoan6Amount5 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   20
               Top             =   1800
               Width           =   1335
            End
            Begin VB.TextBox txtLoan6Amount6 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   19
               Top             =   2160
               Width           =   1335
            End
            Begin VB.TextBox txtLoan6Amount1 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   280
               Left            =   120
               TabIndex        =   18
               Top             =   360
               Width           =   1335
            End
         End
      End
      Begin VB.Frame Frame1 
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
         ForeColor       =   &H00008000&
         Height          =   3015
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   2655
         Begin VB.Frame Frame4 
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
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   120
            TabIndex        =   9
            Top             =   360
            Width           =   1575
            Begin VB.TextBox txtLoan90Amount1 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "0.00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   1
               EndProperty
               Height          =   280
               Left            =   120
               TabIndex        =   15
               Top             =   360
               Width           =   1335
            End
            Begin VB.TextBox txtLoan90Amount6 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "0.00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   1
               EndProperty
               Height          =   280
               Left            =   120
               TabIndex        =   14
               Top             =   2160
               Width           =   1335
            End
            Begin VB.TextBox txtLoan90Amount5 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "0.00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   1
               EndProperty
               Height          =   280
               Left            =   120
               TabIndex        =   13
               Top             =   1800
               Width           =   1335
            End
            Begin VB.TextBox txtLoan90Amount4 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "0.00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   1
               EndProperty
               Height          =   280
               Left            =   120
               TabIndex        =   12
               Top             =   1440
               Width           =   1335
            End
            Begin VB.TextBox txtLoan90Amount3 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "0.00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   1
               EndProperty
               Height          =   280
               Left            =   120
               TabIndex        =   11
               Top             =   1080
               Width           =   1335
            End
            Begin VB.TextBox txtLoan90Amount2 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "0.00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   1
               EndProperty
               Height          =   280
               Left            =   120
               TabIndex        =   10
               Top             =   720
               Width           =   1335
            End
         End
         Begin VB.Frame Frame5 
            Caption         =   "RATE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   2535
            Left            =   1800
            TabIndex        =   2
            Top             =   360
            Width           =   735
            Begin VB.TextBox txtLoan90Rate1 
               Height          =   280
               Left            =   120
               TabIndex        =   8
               Top             =   360
               Width           =   495
            End
            Begin VB.TextBox txtLoan90Rate6 
               Height          =   280
               Left            =   120
               TabIndex        =   7
               Top             =   2160
               Width           =   495
            End
            Begin VB.TextBox txtLoan90Rate5 
               Height          =   280
               Left            =   120
               TabIndex        =   6
               Top             =   1800
               Width           =   495
            End
            Begin VB.TextBox txtLoan90Rate4 
               Height          =   280
               Left            =   120
               TabIndex        =   5
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtLoan90Rate3 
               Height          =   280
               Left            =   120
               TabIndex        =   4
               Top             =   1080
               Width           =   495
            End
            Begin VB.TextBox txtLoan90Rate2 
               Height          =   280
               Left            =   120
               TabIndex        =   3
               Top             =   720
               Width           =   495
            End
         End
      End
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H8000000F&
      BackStyle       =   1  'Opaque
      Height          =   1215
      Left            =   12240
      Shape           =   4  'Rounded Rectangle
      Top             =   7560
      Width           =   1575
   End
   Begin VB.Line Line2 
      BorderWidth     =   2
      X1              =   0
      X2              =   13920
      Y1              =   7080
      Y2              =   7080
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   13920
      Y1              =   3480
      Y2              =   3480
   End
End
Attribute VB_Name = "frmEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdSave_Click()
    On Error Resume Next
    Loan90DaysRec.Save
    Loan6MonthsRec.Save
    Loan1YearRec.Save
    Loan2YearsRec.Save
    Loan3YearsRec.Save
    Fixed90DaysRec.Save
    Fixed6MonthsRec.Save
    Fixed1YearRec.Save
    Fixed2YearsRec.Save
    Fixed3YearsRec.Save
    CurAccChargesRec.Save
    SavAccInterestRec.Save
    OverTimeChargesRec.Save
    ImmatureChargesRec.Save
    MsgBox "Records saved Successfully", vbInformation + vbOKOnly, "SAVED"
End Sub

Private Sub Form_Load()
    On Error Resume Next
    Connect
    
    Loan90Days
    Loan6Months
    Loan1Year
    Loan2Years
    Loan3Years
    
    Fixed90Days
    Fixed6Months
    Fixed1Year
    Fixed2Years
    Fixed3Years
    
    Immature
    OverTime
    CurrentAccCharges
    SavingsAccInterest
    MinBalance
    
End Sub

Private Sub txtFixed90Amount1_Change()
    txtFixed6Amount1.Text = txtFixed90Amount1.Text
    txtFixed1Amount1.Text = txtFixed90Amount1.Text
    txtFixed2Amount1.Text = txtFixed90Amount1.Text
    txtFixed3YearsAmount1.Text = txtFixed90Amount1.Text
End Sub

Private Sub txtFixed90Amount2_Change()
    txtFixed6Amount2.Text = txtFixed90Amount2.Text
    txtFixed1Amount2.Text = txtFixed90Amount2.Text
    txtFixed2Amount2.Text = txtFixed90Amount2.Text
    txtFixed3YearsAmount2.Text = txtFixed90Amount2.Text
End Sub

Private Sub txtFixed90Amount3_Change()
    txtFixed6Amount3.Text = txtFixed90Amount3.Text
    txtFixed1Amount3.Text = txtFixed90Amount3.Text
    txtFixed2Amount3.Text = txtFixed90Amount3.Text
    txtFixed3YearsAmount3.Text = txtFixed90Amount3.Text
End Sub

Private Sub txtFixed90Amount4_Change()
    txtFixed6Amount4.Text = txtFixed90Amount4.Text
    txtFixed1Amount4.Text = txtFixed90Amount4.Text
    txtFixed2Amount4.Text = txtFixed90Amount4.Text
    txtFixed3YearsAmount4.Text = txtFixed90Amount4.Text
End Sub

Private Sub txtFixed90Amount5_Change()
    txtFixed6Amount5.Text = txtFixed90Amount5.Text
    txtFixed1Amount5.Text = txtFixed90Amount5.Text
    txtFixed2Amount5.Text = txtFixed90Amount5.Text
    txtFixed3YearsAmount5.Text = txtFixed90Amount5.Text
End Sub

Private Sub txtFixed90Amount6_Change()
    txtFixed6Amount6.Text = txtFixed90Amount6.Text
    txtFixed1Amount6.Text = txtFixed90Amount6.Text
    txtFixed2Amount6.Text = txtFixed90Amount6.Text
    txtFixed3YearsAmount6.Text = txtFixed90Amount6.Text
End Sub

Private Sub txtLoan90Amount1_Change()
    txtLoan6Amount1.Text = txtLoan90Amount1.Text
    txtLoan1Amount1.Text = txtLoan90Amount1.Text
    txtLoan2Amount1.Text = txtLoan90Amount1.Text
    txtLoan3YearsAmount1.Text = txtLoan90Amount1.Text
End Sub

Private Sub txtLoan90Amount2_Change()
    txtLoan6Amount2.Text = txtLoan90Amount2.Text
    txtLoan1Amount2.Text = txtLoan90Amount2.Text
    txtLoan2Amount2.Text = txtLoan90Amount2.Text
    txtLoan3YearsAmount2.Text = txtLoan90Amount2.Text
End Sub

Private Sub txtLoan90Amount3_Change()
    txtLoan6Amount3.Text = txtLoan90Amount3.Text
    txtLoan1Amount3.Text = txtLoan90Amount3.Text
    txtLoan2Amount3.Text = txtLoan90Amount3.Text
    txtLoan3YearsAmount3.Text = txtLoan90Amount3.Text
End Sub

Private Sub txtLoan90Amount4_Change()
    txtLoan6Amount4.Text = txtLoan90Amount4.Text
    txtLoan1Amount4.Text = txtLoan90Amount4.Text
    txtLoan2Amount4.Text = txtLoan90Amount4.Text
    txtLoan3YearsAmount4.Text = txtLoan90Amount4.Text
End Sub

Private Sub txtLoan90Amount5_Change()
    txtLoan6Amount5.Text = txtLoan90Amount5.Text
    txtLoan1Amount5.Text = txtLoan90Amount5.Text
    txtLoan2Amount5.Text = txtLoan90Amount5.Text
    txtLoan3YearsAmount5.Text = txtLoan90Amount5.Text
End Sub

Private Sub txtLoan90Amount6_Change()
    txtLoan6Amount6.Text = txtLoan90Amount6.Text
    txtLoan1Amount6.Text = txtLoan90Amount6.Text
    txtLoan2Amount6.Text = txtLoan90Amount6.Text
    txtLoan3YearsAmount6.Text = txtLoan90Amount6.Text
End Sub
