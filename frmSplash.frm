VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSplash 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3060
   ClientLeft      =   255
   ClientTop       =   1410
   ClientWidth     =   6345
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmSplash.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3060
   ScaleWidth      =   6345
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H000080FF&
      Height          =   2835
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6105
      Begin VB.Timer Timer2 
         Interval        =   200
         Left            =   5280
         Top             =   1800
      End
      Begin MSComctlLib.ProgressBar ProgressBar1 
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   2400
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   450
         _Version        =   393216
         Appearance      =   1
         Scrolling       =   1
      End
      Begin VB.Timer Timer1 
         Interval        =   50
         Left            =   5400
         Top             =   720
      End
      Begin VB.Label lblV2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "V"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   5160
         TabIndex        =   16
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblI 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "I"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   5280
         TabIndex        =   15
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblP 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "P"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   5400
         TabIndex        =   14
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblE3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "E"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   5520
         TabIndex        =   13
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblR 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "R"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   5640
         TabIndex        =   12
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblD 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "D"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4800
         TabIndex        =   11
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblE2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "E"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4920
         TabIndex        =   10
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblV 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "V"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   4080
         TabIndex        =   9
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblE 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "E"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   4200
         TabIndex        =   8
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblN 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "N"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   4320
         TabIndex        =   7
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblO 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "O"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   4440
         TabIndex        =   6
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblM 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "M"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   4560
         TabIndex        =   5
         Top             =   1440
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Loading Program .............."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   2160
         Width           =   2415
      End
      Begin VB.Image imgLogo 
         Height          =   945
         Left            =   120
         Picture         =   "frmSplash.frx":000C
         Stretch         =   -1  'True
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label lblProductName 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AUTOMATED BANK TRANSACTION SYSTEM"
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   870
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   5880
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblCompanyProduct 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Programmed By:"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   2280
         TabIndex        =   1
         Top             =   1440
         Width           =   1680
      End
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub Timer1_Timer()
    On Error Resume Next
    Static Pac As Integer
    
        If Pac <= 100 Then
            ProgressBar1.Value = Pac
            Pac = Pac + 1
            If Pac = 30 Then
                Label1.Caption = "Initializing Setup........"
                imgLogo.Picture = LoadPicture(App.Path & "\Buttons\Logo2.jpg")
            ElseIf Pac > 60 Then
                Label1.Caption = "Launching Program........."
                imgLogo.Picture = LoadPicture(App.Path & "\Buttons\Logo1.jpg")
            End If
        Else
            Unload Me
            frmLogin.Show 1
        End If
End Sub

Private Sub Timer2_Timer()
    On Error Resume Next
    
    If lblV.Visible = False Then
    lblV.Visible = True
    ElseIf lblE.Visible = False Then
    lblE.Visible = True
    ElseIf lblN.Visible = False Then
    lblN.Visible = True
    ElseIf lblO.Visible = False Then
    lblO.Visible = True
    ElseIf lblM.Visible = False Then
    lblM.Visible = True
    ElseIf lblD.Visible = False Then
    lblD.Visible = True
    ElseIf lblE2.Visible = False Then
    lblE2.Visible = True
    ElseIf lblV2.Visible = False Then
    lblV2.Visible = True
    ElseIf lblI.Visible = False Then
    lblI.Visible = True
    ElseIf lblP.Visible = False Then
    lblP.Visible = True
    ElseIf lblE3.Visible = False Then
    lblE3.Visible = True
    ElseIf lblR.Visible = False Then
    lblR.Visible = True
    Else
    lblV.Visible = False
    lblE.Visible = False
    lblN.Visible = False
    lblO.Visible = False
    lblM.Visible = False
    lblD.Visible = False
    lblE2.Visible = False
    lblV2.Visible = False
    lblI.Visible = False
    lblP.Visible = False
    lblE3.Visible = False
    lblR.Visible = False
    End If
    
End Sub
