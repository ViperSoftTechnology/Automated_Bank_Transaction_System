VERSION 5.00
Begin VB.Form frmAboutApplication 
   BackColor       =   &H00404040&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ABOUT THE APPLICATION"
   ClientHeight    =   3600
   ClientLeft      =   2340
   ClientTop       =   1935
   ClientWidth     =   6000
   ClipControls    =   0   'False
   Icon            =   "frmAboutApplication.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2484.784
   ScaleMode       =   0  'User
   ScaleWidth      =   5634.31
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H000080FF&
      Height          =   3375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5775
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2895
         Left            =   240
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   1
         Text            =   "frmAboutApplication.frx":0442
         Top             =   240
         Width           =   5295
      End
   End
End
Attribute VB_Name = "frmAboutApplication"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
