VERSION 5.00
Begin VB.Form frmMOfficersEntryC 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8892
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   11661
   ControlBox      =   0   'False
   Icon            =   "frmMOfficersEntryC.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8892
   ScaleWidth      =   11661
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdRefresh 
      BackColor       =   &H00C0C000&
      Caption         =   "&Refresh"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7800
      TabIndex        =   157
      ToolTipText     =   "Click for Refresh"
      Top             =   8160
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9240
      TabIndex        =   156
      ToolTipText     =   "Click for Save Record"
      Top             =   8160
      Width           =   1335
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00C0C000&
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6360
      TabIndex        =   155
      ToolTipText     =   "Click for Form Close"
      Top             =   8160
      Width           =   1335
   End
   Begin VB.TextBox txtAttBonus 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000012&
      Height          =   285
      Left            =   1620
      TabIndex        =   148
      Top             =   3510
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtTransDRate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000012&
      Height          =   285
      Left            =   1620
      TabIndex        =   147
      Top             =   3150
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtExtFRate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000012&
      Height          =   285
      Left            =   1620
      TabIndex        =   146
      Top             =   2760
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton cmdAutoUpdate 
      Caption         =   "&Update from Attendance"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3120
      TabIndex        =   145
      ToolTipText     =   "Update Record"
      Top             =   8160
      Visible         =   0   'False
      Width           =   2655
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Denomination"
      Height          =   345
      Left            =   1020
      TabIndex        =   144
      Top             =   1530
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00C0C000&
      Caption         =   "Update from Pay Advice"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   143
      ToolTipText     =   "Update Record"
      Top             =   8160
      Visible         =   0   'False
      Width           =   2655
   End
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
      Caption         =   "&Z"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   -930
      TabIndex        =   142
      Top             =   300
      Width           =   345
   End
   Begin VB.TextBox txtRateAbs 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   6960
      Locked          =   -1  'True
      TabIndex        =   135
      ToolTipText     =   "Rate Per Day"
      Top             =   3540
      Width           =   2055
   End
   Begin VB.TextBox txtAbsDays 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2520
      TabIndex        =   5
      ToolTipText     =   "Type Absent Days"
      Top             =   3540
      Width           =   2175
   End
   Begin VB.Frame Frame2 
      Caption         =   "Deduction"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   2385
      Left            =   6585
      TabIndex        =   92
      Top             =   4740
      Width           =   3145
      Begin VB.TextBox txtAbsAmount 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   24
         ToolTipText     =   "Absent Amount"
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtTransportD 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   1680
         TabIndex        =   25
         ToolTipText     =   "Deduction Transport"
         Top             =   585
         Width           =   1215
      End
      Begin VB.TextBox txtOthersD 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   1680
         TabIndex        =   29
         ToolTipText     =   "Type Deduction Others"
         Top             =   1965
         Width           =   1215
      End
      Begin VB.TextBox txtSubs 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   26
         ToolTipText     =   "PF Subscription"
         Top             =   930
         Width           =   1215
      End
      Begin VB.TextBox txtLoan 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   27
         ToolTipText     =   "PF Loan"
         Top             =   1275
         Width           =   1215
      End
      Begin VB.TextBox txtInterest 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   28
         ToolTipText     =   "Interest on Loan"
         Top             =   1620
         Width           =   1215
      End
      Begin VB.Label Label79 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   141
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label80 
         Caption         =   "Absent Amount"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   140
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblBus 
         Caption         =   "Transport"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   102
         Top             =   585
         Width           =   1365
      End
      Begin VB.Label lblBus1 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   101
         Top             =   585
         Width           =   255
      End
      Begin VB.Label Label50 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   100
         Top             =   1965
         Width           =   255
      End
      Begin VB.Label Label51 
         Caption         =   "Others (If Any)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   99
         Top             =   1965
         Width           =   1335
      End
      Begin VB.Label Label39 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   98
         Top             =   930
         Width           =   255
      End
      Begin VB.Label Label53 
         Caption         =   "PF Subscription"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   97
         Top             =   930
         Width           =   1335
      End
      Begin VB.Label Label55 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   96
         Top             =   1275
         Width           =   255
      End
      Begin VB.Label Label64 
         Caption         =   "PF Loan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   95
         Top             =   1275
         Width           =   1335
      End
      Begin VB.Label Label65 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   94
         Top             =   1620
         Width           =   255
      End
      Begin VB.Label Label66 
         Caption         =   "Interst on Loan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   93
         Top             =   1620
         Width           =   1335
      End
   End
   Begin VB.Frame Frame3 
      Height          =   2385
      Left            =   9705
      TabIndex        =   103
      Top             =   4740
      Width           =   1590
      Begin VB.TextBox txtFracD 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   930
         Locked          =   -1  'True
         TabIndex        =   39
         ToolTipText     =   "Fraction"
         Top             =   210
         Width           =   525
      End
      Begin VB.TextBox txtGrossPayD 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.83
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   42
         ToolTipText     =   "Gross Payment Dollar"
         Top             =   1950
         Width           =   1335
      End
      Begin VB.TextBox txtRateD 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   41
         ToolTipText     =   "Rate Per U S $"
         Top             =   1365
         Width           =   1335
      End
      Begin VB.TextBox txtNetPay 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.83
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   40
         ToolTipText     =   "Net Payment"
         Top             =   780
         Width           =   1335
      End
      Begin VB.Label Label83 
         Caption         =   "Fraction : "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   151
         Top             =   210
         Width           =   795
      End
      Begin VB.Label Label54 
         Caption         =   "Gross Pay $"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.83
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   120
         TabIndex        =   106
         Top             =   1710
         Width           =   1215
      End
      Begin VB.Label Label52 
         Caption         =   "Rate Per US $"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   105
         Top             =   1125
         Width           =   1215
      End
      Begin VB.Label Label40 
         Caption         =   "Net Payment"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.83
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   120
         TabIndex        =   104
         Top             =   540
         Width           =   1215
      End
   End
   Begin VB.Frame Frame8 
      Height          =   845
      Left            =   6585
      TabIndex        =   134
      Top             =   7005
      Width           =   4705
   End
   Begin VB.Frame Frame1 
      Caption         =   "Earnings"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   3105
      Left            =   480
      TabIndex        =   107
      Top             =   4740
      Width           =   6135
      Begin VB.TextBox txtDinAllow 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   3030
         Locked          =   -1  'True
         TabIndex        =   21
         ToolTipText     =   "Others"
         Top             =   60
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtTrAllow 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   20
         ToolTipText     =   "Others"
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtFrac 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   4680
         TabIndex        =   19
         ToolTipText     =   "Fraction Pay"
         Top             =   1860
         Width           =   1215
      End
      Begin VB.TextBox txtWEarned 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   14
         ToolTipText     =   "Wages Earned"
         Top             =   2610
         Width           =   1215
      End
      Begin VB.TextBox txtFoodPay 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   4680
         Locked          =   -1  'True
         TabIndex        =   16
         ToolTipText     =   "Food Pay"
         Top             =   735
         Width           =   1215
      End
      Begin VB.TextBox txtOthers 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   4680
         TabIndex        =   22
         ToolTipText     =   "Others"
         Top             =   2235
         Width           =   1215
      End
      Begin VB.TextBox txtAttenBonus 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   4680
         TabIndex        =   18
         ToolTipText     =   "Attendence Bonus"
         Top             =   1485
         Width           =   1215
      End
      Begin VB.TextBox txtTotalAmount 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   4680
         Locked          =   -1  'True
         TabIndex        =   23
         ToolTipText     =   "Total Amount"
         Top             =   2610
         Width           =   1215
      End
      Begin VB.TextBox txtOTPay 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   4680
         Locked          =   -1  'True
         TabIndex        =   15
         ToolTipText     =   "Over Time Pay"
         Top             =   360
         Width           =   1215
      End
      Begin VB.TextBox txtGrossPay 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   13
         ToolTipText     =   "Gross Pay"
         Top             =   2235
         Width           =   1215
      End
      Begin VB.TextBox txtTransport 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   1680
         TabIndex        =   11
         ToolTipText     =   "Type Transport"
         Top             =   1485
         Width           =   1215
      End
      Begin VB.TextBox txtSpAllow 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   12
         ToolTipText     =   "Special Allowance"
         Top             =   1860
         Width           =   1215
      End
      Begin VB.TextBox txtMedical 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   1680
         TabIndex        =   10
         ToolTipText     =   "Type Medical"
         Top             =   1110
         Width           =   1215
      End
      Begin VB.TextBox txtHouseRent 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   9
         ToolTipText     =   "House Rent"
         Top             =   735
         Width           =   1215
      End
      Begin VB.TextBox txtBasic 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   8
         ToolTipText     =   "Basic"
         Top             =   360
         Width           =   1215
      End
      Begin VB.TextBox txtFoodAllow 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   285
         Left            =   4680
         TabIndex        =   17
         ToolTipText     =   "Deduction Food Allowance"
         Top             =   1110
         Width           =   1215
      End
      Begin VB.Label Label81 
         Caption         =   "Fraction Pay"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3120
         TabIndex        =   150
         Top             =   1860
         Width           =   1185
      End
      Begin VB.Label Label82 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4440
         TabIndex        =   149
         Top             =   1860
         Width           =   255
      End
      Begin VB.Label Label35 
         Caption         =   "Wages Earned"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   240
         TabIndex        =   133
         Top             =   2610
         Width           =   1215
      End
      Begin VB.Label Label34 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   1440
         TabIndex        =   132
         Top             =   2610
         Width           =   255
      End
      Begin VB.Label Label38 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4440
         TabIndex        =   131
         Top             =   735
         Width           =   255
      End
      Begin VB.Label Label41 
         Caption         =   "Food Pay"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3120
         TabIndex        =   130
         Top             =   735
         Width           =   1095
      End
      Begin VB.Label Label44 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4440
         TabIndex        =   129
         Top             =   2235
         Width           =   255
      End
      Begin VB.Label Label45 
         Caption         =   "Others (If Any)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3120
         TabIndex        =   128
         Top             =   2235
         Width           =   1335
      End
      Begin VB.Label Label42 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4440
         TabIndex        =   127
         Top             =   1485
         Width           =   255
      End
      Begin VB.Label Label43 
         Caption         =   "Attend. Bonus"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3120
         TabIndex        =   126
         Top             =   1485
         Width           =   1215
      End
      Begin VB.Label Label47 
         Caption         =   "Total Amount"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   3120
         TabIndex        =   125
         Top             =   2610
         Width           =   1215
      End
      Begin VB.Label Label46 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   4440
         TabIndex        =   124
         Top             =   2610
         Width           =   255
      End
      Begin VB.Label Label37 
         Caption         =   "Over Time Pay"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3120
         TabIndex        =   123
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label36 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   4440
         TabIndex        =   122
         Top             =   360
         Width           =   255
      End
      Begin VB.Label Label12 
         Caption         =   "Gross Pay"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   240
         TabIndex        =   121
         Top             =   2235
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   1440
         TabIndex        =   120
         Top             =   2235
         Width           =   255
      End
      Begin VB.Label Label21 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   119
         Top             =   1485
         Width           =   255
      End
      Begin VB.Label Label4 
         Caption         =   "Transport"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   118
         Top             =   1485
         Width           =   1095
      End
      Begin VB.Label Label22 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1440
         TabIndex        =   117
         Top             =   735
         Width           =   255
      End
      Begin VB.Label Label20 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   116
         Top             =   1110
         Width           =   255
      End
      Begin VB.Label Label19 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1440
         TabIndex        =   115
         Top             =   1860
         Width           =   255
      End
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1440
         TabIndex        =   114
         Top             =   360
         Width           =   255
      End
      Begin VB.Label Label6 
         Caption         =   "Special Allow"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   113
         Top             =   1860
         Width           =   1095
      End
      Begin VB.Label Label5 
         Caption         =   "Medical"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   112
         Top             =   1110
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "House Rent"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   111
         Top             =   735
         Width           =   1095
      End
      Begin VB.Label Label2 
         Caption         =   "Basic"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   110
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label63 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4440
         TabIndex        =   109
         Top             =   1110
         Width           =   255
      End
      Begin VB.Label Label61 
         Caption         =   "Ext Food Allow"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3120
         TabIndex        =   108
         Top             =   1110
         Width           =   1335
      End
   End
   Begin VB.Frame Frame7 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   10200
      TabIndex        =   91
      Top             =   2190
      Width           =   1215
      Begin VB.OptionButton optLeftYes 
         Caption         =   "Yes"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   0
         TabIndex        =   34
         Top             =   100
         Width           =   615
      End
      Begin VB.OptionButton optLeftNo 
         Caption         =   "No"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   645
         TabIndex        =   35
         Top             =   100
         UseMaskColor    =   -1  'True
         Width           =   615
      End
   End
   Begin VB.Frame Frame6 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   10200
      TabIndex        =   90
      Top             =   1830
      Width           =   1215
      Begin VB.OptionButton optLVNo 
         Caption         =   "No"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   645
         TabIndex        =   33
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   615
      End
      Begin VB.OptionButton optLVYes 
         Caption         =   "Yes"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   0
         TabIndex        =   32
         Top             =   120
         Width           =   615
      End
   End
   Begin VB.Frame Frame5 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   10200
      TabIndex        =   89
      Top             =   1470
      Width           =   1215
      Begin VB.OptionButton optHeldNo 
         Caption         =   "No"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   645
         TabIndex        =   31
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   615
      End
      Begin VB.OptionButton optHeldYes 
         Caption         =   "Yes"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   0
         TabIndex        =   30
         Top             =   120
         Width           =   615
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Type of Leave"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   1860
      Left            =   9240
      TabIndex        =   75
      Top             =   2760
      Width           =   2070
      Begin VB.TextBox txtLeaveMedical 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1210
         TabIndex        =   37
         ToolTipText     =   "Medical Leave"
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox txtCasual 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1210
         TabIndex        =   36
         ToolTipText     =   "Casual Leave"
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtEarned 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1210
         TabIndex        =   38
         ToolTipText     =   "Earned Leave"
         Top             =   1320
         Width           =   615
      End
      Begin VB.Label Label72 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   960
         TabIndex        =   82
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label Label71 
         Caption         =   "Earned"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   81
         Top             =   1320
         Width           =   615
      End
      Begin VB.Label Label70 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   960
         TabIndex        =   80
         Top             =   960
         Width           =   255
      End
      Begin VB.Label Label69 
         Caption         =   "Medical"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   79
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label68 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   960
         TabIndex        =   78
         Top             =   600
         Width           =   255
      End
      Begin VB.Label Label67 
         Caption         =   "Casual"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   77
         Top             =   600
         Width           =   615
      End
      Begin VB.Label Label62 
         Alignment       =   2  'Center
         Caption         =   "Days"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   1200
         TabIndex        =   76
         Top             =   320
         Width           =   615
      End
   End
   Begin VB.ComboBox cboSubDept 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   6960
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      ToolTipText     =   "Select Sub Department"
      Top             =   1935
      Width           =   2055
   End
   Begin VB.ComboBox cboDept 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2520
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      ToolTipText     =   "Select Department"
      Top             =   1935
      Width           =   2175
   End
   Begin VB.TextBox txtRateAtten 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   6960
      Locked          =   -1  'True
      TabIndex        =   48
      ToolTipText     =   "Rate Per Month"
      Top             =   3150
      Width           =   2055
   End
   Begin VB.TextBox txtRatePay 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   6960
      Locked          =   -1  'True
      TabIndex        =   47
      ToolTipText     =   "Rate of Pay"
      Top             =   2370
      Width           =   2055
   End
   Begin VB.ComboBox cboMonthName 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2520
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "Select Name of Month"
      Top             =   1530
      Width           =   2175
   End
   Begin VB.TextBox txtRateFood 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   6960
      Locked          =   -1  'True
      TabIndex        =   46
      ToolTipText     =   "Rate Per Day"
      Top             =   4320
      Width           =   2055
   End
   Begin VB.TextBox txtFoodDays 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2520
      TabIndex        =   7
      ToolTipText     =   "Type Food Sub Days"
      Top             =   4320
      Width           =   2175
   End
   Begin VB.TextBox txtRateOT 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   6960
      Locked          =   -1  'True
      TabIndex        =   45
      ToolTipText     =   "Rate Per Day"
      Top             =   3930
      Width           =   2055
   End
   Begin VB.TextBox txtOverTime 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2520
      TabIndex        =   6
      ToolTipText     =   "Type Extra Working Day"
      Top             =   3930
      Width           =   2175
   End
   Begin VB.TextBox txtAttenDays 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2520
      TabIndex        =   4
      ToolTipText     =   "Type Days Attend"
      Top             =   3150
      Width           =   2175
   End
   Begin VB.TextBox txtWorkDays 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   6960
      Locked          =   -1  'True
      MaxLength       =   2
      TabIndex        =   44
      ToolTipText     =   "Monthly Total Working Days"
      Top             =   1530
      Width           =   2055
   End
   Begin VB.ComboBox cboEmpCode 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2520
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      ToolTipText     =   "Select Employee Code No."
      Top             =   2370
      Width           =   2175
   End
   Begin VB.TextBox txtEmpName 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   2520
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   43
      ToolTipText     =   "Employee Name"
      Top             =   2760
      Width           =   6495
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Staff Salary (C)"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Index           =   1
      Left            =   120
      TabIndex        =   154
      Top             =   240
      Width           =   6615
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   2
      Left            =   0
      TabIndex        =   153
      Top             =   7920
      Width           =   11655
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   152
      Top             =   0
      Width           =   11655
   End
   Begin VB.Label Label78 
      Caption         =   "Rate Per Day"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5040
      TabIndex        =   139
      Top             =   3540
      Width           =   1335
   End
   Begin VB.Label Label77 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6720
      TabIndex        =   138
      Top             =   3540
      Width           =   255
   End
   Begin VB.Label Label76 
      Caption         =   "Absent Days"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   480
      TabIndex        =   137
      Top             =   3540
      Width           =   1245
   End
   Begin VB.Label Label75 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2280
      TabIndex        =   136
      Top             =   3540
      Width           =   255
   End
   Begin VB.Label Label48 
      Caption         =   "Held Up"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   9240
      TabIndex        =   88
      Top             =   1545
      Width           =   735
   End
   Begin VB.Label Label49 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9960
      TabIndex        =   87
      Top             =   1545
      Width           =   255
   End
   Begin VB.Label Label56 
      Caption         =   "M Leave"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   225
      Left            =   9240
      TabIndex        =   86
      Top             =   1920
      Width           =   735
   End
   Begin VB.Label Label57 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9960
      TabIndex        =   85
      Top             =   1905
      Width           =   255
   End
   Begin VB.Label Label73 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9960
      TabIndex        =   84
      Top             =   2265
      Width           =   255
   End
   Begin VB.Label Label74 
      Caption         =   "Left"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   9240
      TabIndex        =   83
      Top             =   2265
      Width           =   615
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   2
      Left            =   2280
      TabIndex        =   74
      Top             =   1935
      Width           =   255
   End
   Begin VB.Label Label58 
      Caption         =   "Department"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   480
      TabIndex        =   73
      Top             =   1935
      Width           =   1455
   End
   Begin VB.Label Label59 
      Caption         =   "Sub Department"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5040
      TabIndex        =   72
      Top             =   1935
      Width           =   1455
   End
   Begin VB.Label Label60 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6720
      TabIndex        =   71
      Top             =   1935
      Width           =   255
   End
   Begin VB.Label Label33 
      Caption         =   "Rate Per Month"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5040
      TabIndex        =   70
      Top             =   3150
      Width           =   1335
   End
   Begin VB.Label Label32 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6720
      TabIndex        =   69
      Top             =   3150
      Width           =   255
   End
   Begin VB.Label Label31 
      Caption         =   "Rate of Pay"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5040
      TabIndex        =   68
      Top             =   2370
      Width           =   1335
   End
   Begin VB.Label Label30 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6720
      TabIndex        =   67
      Top             =   2370
      Width           =   255
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   0
      Left            =   2280
      TabIndex        =   66
      Top             =   1530
      Width           =   255
   End
   Begin VB.Label Label29 
      Caption         =   "Name of Month"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   480
      TabIndex        =   65
      Top             =   1530
      Width           =   1455
   End
   Begin VB.Label Label28 
      Caption         =   "Rate Per Day"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5040
      TabIndex        =   64
      Top             =   4320
      Width           =   1335
   End
   Begin VB.Label Label27 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6720
      TabIndex        =   63
      Top             =   4320
      Width           =   255
   End
   Begin VB.Label Label26 
      Caption         =   "Food Sub Days"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   480
      TabIndex        =   62
      Top             =   4320
      Width           =   1575
   End
   Begin VB.Label Label25 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2280
      TabIndex        =   61
      Top             =   4320
      Width           =   255
   End
   Begin VB.Label Label24 
      Caption         =   "Rate Per Day"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5040
      TabIndex        =   60
      Top             =   3930
      Width           =   1335
   End
   Begin VB.Label Label23 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6720
      TabIndex        =   59
      Top             =   3930
      Width           =   255
   End
   Begin VB.Label Label16 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2280
      TabIndex        =   58
      Top             =   3930
      Width           =   255
   End
   Begin VB.Label Label14 
      Caption         =   "Days Attend"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   480
      TabIndex        =   57
      Top             =   3150
      Width           =   1335
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2280
      TabIndex        =   56
      Top             =   3150
      Width           =   255
   End
   Begin VB.Label Label8 
      Caption         =   "Total Working Days"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   5040
      TabIndex        =   55
      Top             =   1530
      Width           =   1695
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6720
      TabIndex        =   54
      Top             =   1530
      Width           =   255
   End
   Begin VB.Label Label17 
      Caption         =   "Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   480
      TabIndex        =   53
      Top             =   2760
      Width           =   495
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   1
      Left            =   2280
      TabIndex        =   52
      Top             =   2760
      Width           =   255
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2280
      TabIndex        =   51
      Top             =   2370
      Width           =   255
   End
   Begin VB.Label Label9 
      Caption         =   "Employee Code"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   480
      TabIndex        =   50
      Top             =   2370
      Width           =   1335
   End
   Begin VB.Label Label18 
      Caption         =   "Extra Working Days"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   1
      Left            =   480
      TabIndex        =   49
      Top             =   3930
      Width           =   1695
   End
   Begin VB.Line Line4 
      BorderColor     =   &H00C0E0FF&
      BorderWidth     =   2
      X1              =   -480
      X2              =   8520
      Y1              =   10560
      Y2              =   10560
   End
End
Attribute VB_Name = "frmMOfficersEntryC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DaysInMonth As Integer

Private Sub cboDept_Click()
    SubDeptName cboSubDept, cboDept
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cboEmpCode_Click()
Dim curPFSubs As Currency, boPFMember As Boolean, boPFValidity As Boolean
Dim bytMonthSL As Byte, bytPFMSL As Byte
Dim strMonth As String, strYear As String
    
    If Len(cboEmpCode) = 0 Then Exit Sub
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
        Set r = New ADODB.Recordset
        StrRecord = "SELECT Name,CurrRate,MLeave,MLeft,FracPay, Wstatus FROM Employee_Information WHERE ComID=" & CompanyID & "AND EmployeeCode='" & cboEmpCode.Text & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            If r![MLeave] = True Then
                MsgBox "This Worker enjoy Maternity Leave", vbInformation, cnstMsgInfo
                Call TextBoxNull
                Screen.MousePointer = vbDefault
                cboEmpCode.SetFocus
                Exit Sub
            End If
            If r![MLeft] = True Then
                MsgBox "This Worker already Left", vbInformation, cnstMsgInfo
                Call TextBoxNull
                Screen.MousePointer = vbDefault
                cboEmpCode.SetFocus
                Exit Sub
            End If
            
            txtEmpName.Tag = r("Wstatus").Value
            txtEmpName.Text = " " & r![Name]
            txtRatePay.Text = Format(r![CurrRate], "##,##0.00")
            txtAttenDays.Text = txtWorkDays.Text
            txtFoodDays.Text = 0#
            txtAbsDays.Text = 0#
            txtOverTime.Text = 0#
            txtRateAtten.Text = Format(txtAttBonus.Text, "##,##0.00")
            
            If boJRMgt = True Then
                txtBasic.Text = Format(CInt(r![CurrRate] * 50 / 100), "##,##0.00")
            Else
                txtBasic.Text = Format(CInt(r![CurrRate] * V_rateBasic / 100), "##,##0.00")
            End If
            txtHouseRent.Text = Format(CInt(txtBasic.Text * V_rateHRent / 100), "##,##0.00")
            txtRateOT.Text = Format(CSng(txtRatePay / txtWorkDays), "##,##0.00")
            txtRateAbs.Text = Format(CSng(txtBasic.Text / txtWorkDays.Text), "##,##0.000")
            If r![CurrRate] > 1499 Then
                txtMedical.Text = "150.00"
                txtTransport.Text = "0.00" '"100.00"
            Else
                txtMedical.Text = "0.00"
                txtTransport.Text = "0.00"
            End If
            
            txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
            txtGrossPay.Text = txtRatePay.Text
            txtWEarned.Text = Format(CInt(txtRatePay.Text), "##,##0.00")
            txtAbsAmount.Text = "0.00"
            txtOTPay.Text = "0.00"
            txtFoodPay.Text = "0.00"
            txtFoodAllow.Text = "0.00"
            txtAttenBonus.Text = "0.00"
            txtFrac.Text = IIf(IsNull(r![FracPay]), "0.00", Format(r![FracPay], "##,##0.00"))
            txtTrAllow.Text = "0.00"
            txtDinAllow.Text = "0.00"
            txtOthers.Text = "0.00"
            txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
            txtTransportD.Text = "0.00"
            curPFSubs = Format(CInt(txtBasic.Text * V_ratePF / 100), "##,##0.00")
            txtSubs.Text = "0.00"
            txtLoan.Text = "0.00"
            txtInterest.Text = "0.00"
            txtOthersD.Text = "0.00"
            txtFracD.Text = "0"
            optHeldNo.Value = True
            optLVNo.Value = True
            optLeftNo.Value = True
            txtCasual.Text = "0"
            txtLeaveMedical.Text = "0"
            txtEarned.Text = "0"
        End If
        r.Close

''      StrRecord = "SELECT FracPayEL FROM Emp_EL_Payment WHERE (([Month]='DECEMBER') AND ([Year]='2005') AND (EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
''      r.Open StrRecord, MainConn, adOpenStatic
''      If r.EOF = False And r.BOF = False Then
''          If r![FracPayEL] > 0 Then txtFrac.Text = Format(CInt(txtFrac.Text) + r![FracPayEL], "##,##0.00")
''      End If
''      r.Close
        strMonth = FindPrevMonth(cboMonthName.Text)
        strYear = PeriodYear
        
        '''''''''''''''''''''''''''''
        '''''Bonus Fraction '''''''''
        '''''''''''''''''''''''''''''
        StrRecord = "SELECT EmployeeCode, FracPayD FROM Bonus_Entry WHERE (([Month]='" & cboMonthName & "') AND ([Year]='" & strYear & "') AND (EmployeeCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            If r![FracPayD] > 0 Then txtOthers.Text = Format(CInt(txtOthers.Text) + r![FracPayD], "##,##0.00")
            txtOthersD.Text = Format(CInt(txtOthersD.Text) + CInt(cnstStamp), "##,##0.00")
        End If
        r.Close
        '''''''''''''''''''''''''''''
        
        

        If Left(cboMonthName, 3) = "JAN" Then strYear = CStr(CInt(strYear) - 1)

        StrRecord = "SELECT TransportD FROM Salary_And_WagesN WHERE Month='" & strMonth & "'AND Year='" & strYear & "'" _
            & " AND EmployeeCode='" & cboEmpCode.Text & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "'AND ComID=" & CompanyID & ";"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            If r![TransportD] > 0 Then txtTransportD.Text = Format(CInt(r![TransportD]), "##,##0.00")
        End If
        r.Close

        boPFMember = False
        boPFValidity = False
        StrRecord = "SELECT PFMonth,PFYear FROM New_Emp_PF_Member WHERE ((ComID=" & CompanyID & ")" _
            & " AND (EmpCode='" & cboEmpCode.Text & "') AND (PFMember = 1)) GROUP BY PFMonth,PFYear;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            boPFMember = True
            If CInt(PeriodYear) > CInt(r![PFYear]) Then
                boPFValidity = True
            Else
                strMonth = r![PFMonth]
                strYear = r![PFYear]
            End If
        End If
        r.Close

        If boPFMember = True And boPFValidity = False Then
            StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & cboMonthName.Text & "';"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then bytMonthSL = r![SLNO] Else bytMonthSL = 0
            r.Close
            
            StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & strMonth & "';"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then bytPFMSL = r![SLNO] Else bytPFMSL = 0
            r.Close
    
            If CInt(PeriodYear) = CInt(strYear) And bytMonthSL >= bytPFMSL Then boPFValidity = True
        End If

        If boPFValidity = True Then txtSubs.Text = Format(curPFSubs, "##0.00")
        txtFracD.Text = FractionD 'CDbl(NetPayment - cnstStamp) Mod 100
        txtNetPay.Text = Format(NetPayment, "##,##0")

        StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND ComID=" & CompanyID & ";"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then txtRateD.Text = Format(r![Rate], "##,##0.00") Else txtRateD.Text = "$0.00"
        r.Close

        If Len(txtRateD.Text) > 0 Then
            If CCur(Replace(txtRateD.Text, "$", "")) > 0 Then txtGrossPayD.Text = Format(CSng(txtGrossPay.Text / txtRateD.Text), "$##,##0.00") Else txtGrossPayD.Text = "$0.00"
        End If

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If
Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cboMonthName_Change()
    DaysInMonth = fncTotalDay(cboMonthName.ListIndex + 1)
    txtWorkDays.Text = DaysInMonth
End Sub

Private Sub cboMonthName_Click()
    txtWorkDays.Text = fncTotalDay(cboMonthName.ListIndex + 1)
End Sub

Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_Click()
    cboEmpCode.Clear
    txtAttBonus.Text = "100"
    txtRateFood.Text = Format(V_rateFoodPay, "##,##0.00")
    txtExtFRate.Text = "5"
    txtTransDRate.Text = "100"
    
'    If cboSubDept.Text = "WET PROCESSING" Then
'      txtExtFRate.Text = "6"
'      'If CompanyID = 1 Then
'        txtAttBonus.Text = "200"
'        txtRateFood.Text = "10.00"
'      'End If
'    End If
    Set r = New ADODB.Recordset
        Mysql = "Select FoodAmt,AttnBonusA,ExtraFoodAmt From FoodAttendRate Where ComID = " & CompanyID & " And Department = '" & cboDept.Text & "' And SubDept = '" & cboSubDept.Text & "'"
        r.Open Mysql, MainConn, adOpenDynamic, adLockPessimistic
        If r.EOF = False And r.BOF = False Then
'        If r.RecordCount > 0 Then
            txtAttBonus.Text = r![AttnBonusA]
            txtRateFood.Text = r![FoodAmt]
            txtExtFRate.Text = r![ExtraFoodAmt]
        End If
    Set r = Nothing
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If cmdAutoUpdate.Visible Then
            cmdAutoUpdate.SetFocus
        Else
            SendKeys "{TAB}"
        End If
    End If
End Sub
Private Sub cboSubDept_LostFocus()
'    If boJRMgt = True And boSRMgt = True Then
'        ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, ""
    If boJRMgt = True Then
        ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "J"
    Else
        'If Mid(cboDept.Text, 1, 5) = "STAFF" Then
            ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "F"
        'Else
        '    ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "W"
        'End If
    End If
End Sub
Private Sub cmdAutoUpdate_Click()
    
    MsgBox "Contact to the Software Department...", vbInformation, cnstMsgInfo
    Exit Sub
    
    If ((boJRMgt = True) And (Mid(cboDept.Text, 1, 2) <> "JR")) Then
        MsgBox "Invalid department selected", vbCritical, App.Title
        cboDept.SetFocus
        Exit Sub
    End If

    If ((boJRMgt = False) And (Mid(cboDept.Text, 1, 5) <> "STAFF")) Then
        MsgBox "Invalid department selected", vbCritical, App.Title
        cboDept.SetFocus
        Exit Sub
    End If

    Dim bytOneT As Byte, bytFiveH As Byte, bytOneH As Byte, bytFifty As Byte, bytTwenty As Byte
    Dim bytTen As Byte, bytFive As Byte, bytTwo As Byte, bytOne As Byte
    Dim curGross As Currency, curBasic As Currency, curHRent As Currency, curOTPay As Currency
    Dim curFoodPay As Currency, curWagesE As Currency, curPFSubs As Currency, curOthersE As Currency
    Dim sngRateD As Single, sngGrossD As Single
    Dim boPFMember As Boolean, boPFValidity As Boolean
    Dim bytMonthSL As Byte, bytPFMSL As Byte
    Dim strMonth As String, strYear As String

    If Len(cboMonthName) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonthName.SetFocus
        Exit Sub
    End If
    If Len(cboDept) = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
        Exit Sub
    End If
    If Len(cboSubDept) = 0 Then
        MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
        Exit Sub
    End If
    If Len(txtExtFRate) = 0 Then
        MsgBox "Enter Rate of Extra Food Allow", vbInformation, cnstMsgInfo
        txtExtFRate.SetFocus
        Exit Sub
    End If
    If Len(txtTransDRate) = 0 Then
        MsgBox "Enter Rate of Transport Deduction", vbInformation, cnstMsgInfo
        txtTransDRate.SetFocus
        Exit Sub
    End If

    If MsgBox("Are you sure to Auto Update Salary", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

        Set r = New ADODB.Recordset
        Set R1 = New ADODB.Recordset
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
            MainComm.Execute

            StrRecord = "SELECT * FROM Emp_Monthly_AttendN WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonthName.Text & "') AND (dtYear='" & PeriodYear & "')" _
                & " AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "') AND (AttDay>0));"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(DollarRate,[Year],[Month],EmployeeCode,AttenDays,OTHours,FoodDays,FoodAllow,CasLeaveDay,MedLeaveDay,EarLeaveDay,AbsentDay,DeptName,SubDeptName," _
                        & " WorkDays,TransAllow,DinnerAllow, Wstatus) VALUES(" & r![ComID] & ",'" & PeriodYear & "','" & cboMonthName.Text & "','" & r![empcode] & "'," & r![AttDay] & "," & r![OTHrs] & "," & (r![FoodDay] + r![OtFDay]) & "," _
                        & " " & (r![ExtFDay] + r![OtExtF]) & "," & r![EmpCL] & "," & r![EmpSL] & "," & r![EmpEL] & "," & r![AbsDay] & ",'" & r![DeptName] & "','" & r![subdept] & "', " & DaysInMonth & "," & r![TransAllow] & "," & r![DinnerAllow] & ", '" & r![WSTATUS] & "');"

''                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(DollarRate,[Year],[Month],EmployeeCode,AttenDays,OTHours,FoodDays,FoodAllow,CasLeaveDay,MedLeaveDay,EarLeaveDay,AbsentDay,DeptName,SubDeptName," _
''                        & " WorkDays,TransAllow,DinnerAllow, Wstatus) VALUES(" & r![ComID] & ",'" & PeriodYear & "','" & cboMonthName.Text & "','" & r![EmpCode] & "'," & r![AttDay] & "," & r![OTHrs] & "," & (r![FoodDay] + r![OtFDay]) & "," _
''                        & " " & (r![ExtFDay] + r![OtExtF]) & "," & r![EmpCL] & "," & r![EmpSL] & "," & r![EmpEL] & "," & r![AbsDay] & ",'" & r![DeptName] & "','" & r![subdept] & "',30," & r![TransAllow] & "," & r![DinnerAllow] & ", '" & r![EmpSL] & "');"
                    MainComm.Execute
      
                ''  Update Dinner Allowance = 0
                    MainComm.CommandText = "SET NOCOUNT ON Update Temp_Salary_And_Wages Set DinnerAllow = 0"
                    MainComm.Execute
    
                    StrRecord = "SELECT ExtDay,TiffinDay FROM Emp_Monthly_Extra_Day WHERE ((EmpCode='" & r![empcode] & "') AND (ComID=" & CompanyID & ") AND (dtMonth='" & cboMonthName.Text & "') AND (dtYear='" & PeriodYear & "'));"
                    R1.Open StrRecord, MainConn, adOpenStatic
                    If R1.EOF = False And R1.BOF = False Then
                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET OTHours=[OTHours]+" & R1![ExtDay] & ",FoodAllow=[FoodAllow]+" & R1![TiffinDay] & " WHERE EmployeeCode='" & r![empcode] & "';"
                        MainComm.Execute
                    End If
                    
                    R1.Close
                r.MoveNext
                Loop
            End If
            r.Close

            MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Salary_And_Wages FROM Temp_Salary_And_Wages INNER JOIN Employee_Information ON (Temp_Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode)" _
                & " AND (Temp_Salary_And_Wages.DollarRate = Employee_Information.ComID) WHERE Employee_Information.WStatus = 'S';"
            MainComm.Execute
    
            StrRecord = "SELECT EmployeeCode From Temp_Salary_And_Wages GROUP BY EmployeeCode;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.RecordCount = 0 Then
                MsgBox "Employee Attendance not found", vbInformation, cnstMsgInfo
                MainConn.RollbackTrans
                cboSubDept.SetFocus
                Screen.MousePointer = vbDefault
            Exit Sub
            End If
            r.Close

            If boJRMgt = False Then
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Transport=0 WHERE RatePay<1500;"
                MainComm.Execute
            End If

            StrRecord = "SELECT Temp_Salary_And_Wages.EmployeeCode,Employee_Information.CurrRate,Employee_Information.FracPay,Employee_Information.FracPayot,Temp_Salary_And_Wages.AttenDays,Temp_Salary_And_Wages.AbsentDay,Temp_Salary_And_Wages.OTHours,Temp_Salary_And_Wages.FoodDays," _
                & " Temp_Salary_And_Wages.FoodAllow FROM Temp_Salary_And_Wages INNER JOIN Employee_Information ON (Temp_Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode) AND (Temp_Salary_And_Wages.DollarRate = Employee_Information.ComID);"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    curGross = CInt(r![CurrRate])
                    If boJRMgt = True Then
                        curBasic = CInt((curGross * 50 / 100))
                    Else
                        curBasic = CInt((curGross * V_rateBasic) / 100)
                    End If
                    curHRent = CInt((curBasic * V_rateHRent) / 100)
                    ''curOTPay = CInt(r![OTHours] * (curGross / 30))
                    curOTPay = CInt(r![OTHours] * (curGross / CInt(txtWorkDays.Text)))
                    curFoodPay = CInt(r![FoodDays] * CSng(txtRateFood.Text))
    
                    If r![AttenDays] = CInt(txtWorkDays) Then curWagesE = curGross Else curWagesE = CInt((curGross / CInt(txtWorkDays.Text)) * r![AttenDays])
                    curOthersE = 0
''                  Fraction Payment Of EL
                  'StrRecord = "SELECT FracPayEL FROM Emp_EL_Payment WHERE (([Month]='DECEMBER') AND ([Year]='2007') AND (EmpCode='" & r![EmployeeCode] & "') AND (ComID=" & CompanyID & "));"
                  'R1.Open StrRecord, MainConn, adOpenStatic
''                  If R1.EOF = False And R1.BOF = False Then curOthersE = CInt((R1![OtFDay] + R1![OtExtF]) * CSng(txtExtFRate.Text))
''                    If R1.EOF = False And R1.BOF = False Then curOthersE = CInt(R1![FracPayD])
                  '  If R1.EOF = False And R1.BOF = False Then curOthersE = curOthersE + CInt(R1![FracPayEL])
                  'R1.Close

''                  April Fraction Deduction
''                  StrRecord = "Select isnull((B.Fracpay -  A.FracPayD), 0) AS DiffValUE from salary_and_wages AS A "
''                  StrRecord = StrRecord + " inner join Salary_And_WagesN AS B on A.ComID = B.ComID and A.deptname = B.Deptname and A.SubDeptName = B.Subdeptname and A.employeecode = B.employeeCode and A.year = B.year "
''                  StrRecord = StrRecord + " where A.comid = " & CompanyID & " and A.month = 'FEBRUARY' and B.Month = 'MARCH' and A.year = '2007' and A.FracpayD <>B.Fracpay and A.EmployeeCode = '" & r![EmployeeCode] & "'"
''                  MainComm.CommandText = StrRecord
''                  Set R1 = MainComm.Execute
''                  If R1.EOF = False And R1.BOF = False Then curOthersD = CCur(R1![DiffValue])

                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET RatePay=" & curGross & ",Basic=" & curBasic & ",HouseRent=" & curHRent & ",WEarned=" & curWagesE & "," _
                        & " Medical=150,Transport=100,OTPay=" & curOTPay & ",FoodPay=" & curFoodPay & ",FoodAllow=" & CInt(r![FoodAllow] * CSng(txtExtFRate.Text)) & ",AttenBonus=0," _
                        & " FracPay=" & CInt(r![FracPay]) & ",OthersE=" & curOthersE & ",OthersD=0,Subs=0,Cont=0,Loan=0,Interest=0,AbsAmount=0,FracPayD=0 WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                    MainComm.Execute

                  ''== For Advance Salary
                  'MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET OthersD =  B.AdvAmount from Temp_Salary_And_Wages AS A, (select COMID, Year, Month, EmpCode, AdvAmount FROM Temp_Emp_Advance_Salary WHERE Empcode = '" & r![EmployeeCode] & "'  And Status = 1) as B where B.COMID = " & CompanyID & " AND A.EmployeeCode = B.EmpCode and A.month = B.month and a.year = b.year and b.year ='" & PeriodYear & "' AND B.MONTH = '" & cboMonthName.Text & "' and B.empcode = '" & r![EmployeeCode] & "';"
                  'MainComm.Execute
    
                  ''== For Advance Salary Before Increment
                  'MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET OthersD =  B.AdvAmount from Temp_Salary_And_Wages AS A, (select COMID, Year, Month, EmpCode, AdvAmount FROM Temp_Emp_Advance_Salary WHERE Empcode = '" & r![EmployeeCode] & "' AND STATUS = 1) as B where B.COMID = " & CompanyID & " AND A.EmployeeCode = B.EmpCode and A.month = B.month and a.year = b.year and b.year ='2007' AND B.MONTH = 'JULY' and B.empcode = '" & r![EmployeeCode] & "';"
                  'MainComm.Execute

                  '== For Add Bonus Fraction
                  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET OthersE =  B.FracPayD from Temp_Salary_And_Wages AS A, (select COMID, Year, Month, EmployeeCode, FracPayD FROM Bonus_Entry WHERE EmployeeCode = '" & r![EmployeeCode] & "') as B where B.COMID = " & CompanyID & " AND A.EmployeeCode = B.EmployeeCode and A.month = B.month and a.year = b.year and b.year ='" & PeriodYear & "' AND B.MONTH = '" & cboMonthName.Text & "' and B.EmployeeCode = '" & r![EmployeeCode] & "';"
                  MainComm.Execute
    
                  ''== For Eid Lunch/Dinner
                  'If CompanyID <> 5 Then
                  '    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET DinnerAllow =  B.Days * B.Rate from Temp_Salary_And_Wages AS A, (Select Comid, EmpCode, SUM(Days) AS 'DAYS', Rate from PresentListInEid WHERE Department = '" & cboDept.Text & "' and Section='" & cboSubDept.Text & "' AND Empcode = '" & r![EmployeeCode] & "' AND  EidMonth In ('December', 'January')  group by Comid, Empcode, Rate) as B where B.COMID = " & CompanyID & " AND A.EmployeeCode = B.EmpCode and B.EmpCode = '" & r![EmployeeCode] & "';"
                  '    MainComm.Execute
                  'End If
                r.MoveNext
                Loop
            End If
            r.Close

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET SpAllow=[RatePay]-([Basic]+[HouseRent]+[Medical]+[Transport]);"
            MainComm.Execute

            strMonth = FindPrevMonth(cboMonthName.Text)
            strYear = PeriodYear

            If Left(cboMonthName, 3) = "JAN" Then strYear = CStr(CInt(strYear) - 1)

            StrRecord = "SELECT EmployeeCode,Basic From Temp_Salary_And_Wages;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    If R1.State = 1 Then R1.Close
                    curTransD = 0
                    If boJRMgt = False Then
                        StrRecord = "SELECT BusAvail FROM Employee_Information WHERE ((EmployeeCode='" & r![EmployeeCode] & "') AND (ComID=" & CompanyID & "));"
                        R1.Open StrRecord, MainConn, adOpenStatic
                        
                        If R1.EOF = False And R1.BOF = False Then
                            If UCase(R1![BusAvail]) = "Y" Then curTransD = CInt(txtTransDRate.Text)
                        End If
                    R1.Close
                    End If
         
                    boPFMember = False
                    boPFValidity = False
                    
                    StrRecord = "SELECT PFMonth,PFYear FROM New_Emp_PF_Member WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & r![EmployeeCode] & "') AND (PFMember = 1)) GROUP BY PFMonth,PFYear;"
                    R1.Open StrRecord, MainConn, adOpenStatic
                    If R1.EOF = False And R1.BOF = False Then
                        boPFMember = True
                        If CInt(PeriodYear) > CInt(R1![PFYear]) Then
                            boPFValidity = True
                        Else
                            strMonth = R1![PFMonth]
                            strYear = R1![PFYear]
                        End If
                    End If
                    R1.Close
    
                    If boPFMember = True And boPFValidity = False Then
                        StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & cboMonthName.Text & "';"
                        R1.Open StrRecord, MainConn, adOpenStatic
                        If R1.EOF = False And R1.BOF = False Then bytMonthSL = R1![SLNO] Else bytMonthSL = 0
                        R1.Close
                    
                        StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & strMonth & "';"
                        R1.Open StrRecord, MainConn, adOpenStatic
                        If R1.EOF = False And R1.BOF = False Then bytPFMSL = R1![SLNO] Else bytPFMSL = 0
                        R1.Close
        
                        If CInt(PeriodYear) = CInt(strYear) And bytMonthSL >= bytPFMSL Then boPFValidity = True
                    End If
                    
                    ''If boPFValidity = True Then curPFSubs = CInt(r![BASIC] * V_ratePF / 100) Else curPFSubs = 0
                    If boPFValidity = True Then curPFSubs = CInt(r![BASIC] * V_ratePF / 100) Else curPFSubs = 0
    
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET TransportD=" & curTransD & ",Subs=" & curPFSubs & ",Cont=" & curPFSubs & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                    MainComm.Execute
    
                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Salary_And_WagesN WHERE ((Month='" & cboMonthName.Text & "') AND (Year='" & PeriodYear & "')" _
                        & " AND (EmployeeCode='" & r![EmployeeCode] & "') AND (DeptName='" & cboDept.Text & "') AND (ComID=" & CompanyID & "));"
                    MainComm.Execute
                r.MoveNext
                Loop
            End If
            r.Close

            If boJRMgt = True Then
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET TransportD=0;"
                MainComm.Execute
            End If

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET NetPayTK=([WEarned]+[OTPay]+[FoodPay]+[AttenBonus]+[FoodAllow]+[OthersE]+[FracPay]+[TransAllow]+[DinnerAllow])-([AbsAmount]+[TransportD]+[OthersD]+[Subs]+[Loan]+[Interest]+[FracPayD]);"
            MainComm.Execute
    
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET NetPayTK = 0 WHERE NetPayTK < 0;"
            MainComm.Execute

            StrRecord = "SELECT EmployeeCode, NetPayTK FROM Temp_Salary_And_Wages;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    curFracPayD = 0
                    
                    'If r![NetPayTK] > 5 Then curFracPayD = CDbl(r![NetPayTK] - cnstStamp) Mod 100
                    If r![NetPayTK] < 500 Then
                        ''curFracPayD = CDbl(r![NetPayTK]) Mod 50
                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ", NetPayTK=[NetPayTK]-" & curFracPayD & ", Stamp = 0 WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                    Else
                        ''curFracPayD = CDbl(r![NetPayTK] - cnstStamp) Mod 50
                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ", NetPayTK=[NetPayTK]-" & curFracPayD & ", Stamp = " & cnstStamp & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                    End If
                    MainComm.Execute

                r.MoveNext
                Loop
            End If
            r.Close

            StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE ((Month='" & cboMonthName.Text & "') AND (Year='" & PeriodYear & "') AND (ComID=" & CompanyID & "));"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then sngRateD = r![Rate] Else sngRateD = 0
            r.Close

            StrRecord = "SELECT EmployeeCode, RatePay, NetPayTK FROM Temp_Salary_And_Wages;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    If sngRateD > 0 Then sngGrossD = CSng(r![RatePay] / sngRateD) Else sngGrossD = 0
                    'If r![NetPayTK] > 0 Then curGross = CDbl(r![NetPayTK] - cnstStamp) Else curGross = 0
                    If r![NetPayTK] > 0 Then
                        If r![NetPayTK] < 500 Then
                            curGross = CDbl(r![NetPayTK])
                        Else
                            curGross = CDbl(r![NetPayTK] - cnstStamp)
                        End If
                    Else
                        curGross = 0
                    End If
    
                    Call NoteCounting(CDbl(curGross), bytOneT, bytFiveH, bytOneH, bytFifty, bytTwenty, bytTen, bytFive, bytTwo, bytOne)

                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET GrossPayD=" & sngGrossD & ",OneT=" & bytOneT & ",FiveH=" & bytFiveH & "," _
                        & " OneH=" & bytOneH & ",Fifty=" & bytFifty & ",Twenty=" & bytTwenty & ",Ten=" & bytTen & "," _
                        & " Five=" & bytFive & ",Two=" & bytTwo & ",One=" & bytOne & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                    MainComm.Execute
                r.MoveNext
                Loop
            End If
            r.Close

            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Salary_And_WagesN(ComID,[Year],[Month],EmployeeCode,RatePay,AttenDays,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD," _
                & " NetPayTK,CasLeaveDay,MedLeaveDay,EarLeaveDay,GrossPayD,DeptName,SubDeptName,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,WorkDays,MonthRate,Paid,HeldUp,FracPay,FracPayD,TransAllow,DinnerAllow, Wstatus, Stamp)" _
                & " SELECT DollarRate,[Year],[Month],EmployeeCode,RatePay,AttenDays,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,CasLeaveDay,MedLeaveDay,EarLeaveDay,GrossPayD," _
                & " DeptName,SubDeptName,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,WorkDays,100 AS MonthRate,0 AS Paid,0 AS HeldUp,FracPay,FracPayD,TransAllow,DinnerAllow, Wstatus, Stamp FROM Temp_Salary_And_Wages;"
            MainComm.Execute
    MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If

    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo
    Screen.MousePointer = vbDefault
    Set r = Nothing
    Set R1 = Nothing
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
    MainComm.Execute

    cboSubDept.SetFocus
End Sub
Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub
Private Sub cmdRefresh_Click()
  Call TextBoxNull
  cboEmpCode.SetFocus
End Sub
Private Sub cmdSave_Click()
    
    MsgBox "Contact to the Software Department...", vbInformation, cnstMsgInfo
    Exit Sub

    Dim TypeHeldUp As Byte
    Dim V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One As Byte

    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
    If optHeldNo.Value = True Then TypeHeldUp = 0 Else TypeHeldUp = 1

    If Len(cboMonthName) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonthName.SetFocus
    Exit Sub
    End If
    If Len(txtWorkDays) = 0 Then
        MsgBox "Type Total Working Days", vbInformation, cnstMsgInfo
        txtWorkDays.SetFocus
    Exit Sub
    End If
    If Len(cboDept) = 0 Then
        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If
    If Len(cboSubDept) = 0 Then
        MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    If CInt(txtRatePay.Text) = 0 Then
        MsgBox "Rate Pay must be not equal to '0'", vbInformation, cnstMsgInfo
    Exit Sub
    End If
    If CInt(txtNetPay.Text) < 0 Then
        MsgBox "Net Payment must be 'grather' or 'equal' than '0'", vbCritical, cnstMsgInfo
        txtAttenDays.SetFocus
    Exit Sub
    End If
    If Len(txtRateD) = 0 Then
        MsgBox "Type Dollar Rate", vbInformation, cnstMsgInfo
        txtRateD.SetFocus
    Exit Sub
    End If
    If CCur(txtGrossPayD) < 0 Then
        MsgBox "Dollar must be 'grather' or 'equal' than '0'", vbInformation, cnstMsgInfo
        txtRateD.SetFocus
    Exit Sub
    End If

    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    StrRecord = "Select SalaryData From Lock_Data_Editing Where Comid = " & CompanyID & " and LockYear = " & PeriodYear & " and LockMonth = '" & cboMonthName.ListIndex + 1 & "'"
    MainComm.CommandText = StrRecord
    Set r = MainComm.Execute
    If r.EOF = False And r.BOF = False Then
        If r.Fields(0).Value = 1 Then
            MsgBox "Salary already locked of this month.", vbCritical, App.Title
            cboMonthName.SetFocus
        Exit Sub
        End If
    End If
    If r.State = 1 Then r.Close

    StrRecord = "SELECT EmployeeCode FROM Salary_And_WagesN WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "' AND (EntryStatus='A')" _
          & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Salary already Updated", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    r.Close

    If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    If CInt(txtFracD.Text) < 0 Then txtFracD.Text = "0"
    txtFracD.Refresh

    If CDbl(txtNetPay.Text) < 500 Then
        Call NoteCounting(CInt(txtNetPay.Text) - (CInt(txtFracD.Text)), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One)
    Else
        Call NoteCounting(CInt(txtNetPay.Text) - (CInt(txtFracD.Text) + cnstStamp), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One)
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
        
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    DeleteRow = 0
    MainConn.BeginTrans
        If CDbl(txtNetPay.Text) < 500 Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Salary_And_WagesN VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonthName.Text & "','" & PeriodYear & "'," _
                & " " & CInt(txtRatePay.Text) & "," & CSng(txtAttenDays.Text) & "," & CInt(txtRateAtten.Text) & "," & CSng(txtOverTime.Text) & "," & CByte(txtFoodDays.Text) & "," _
                & " " & CInt(txtBasic.Text) & "," & CInt(txtHouseRent.Text) & "," & CInt(txtMedical.Text) & "," & CInt(txtTransport.Text) & "," & CInt(txtSpAllow.Text) & "," _
                & " " & CInt(txtWEarned.Text) & "," & CInt(txtOTPay.Text) & "," & CInt(txtFoodPay.Text) & "," & CInt(txtAttenBonus.Text) & "," & CInt(txtOthers.Text) & "," _
                & " " & CInt(txtTransportD) & "," & CInt(txtOthersD.Text) & "," & CInt(txtNetPay.Text) - CInt(txtFracD.Text) & "," & CSng(txtGrossPayD.Text) & "," & CSng(txtCasual.Text) & "," _
                & " " & CSng(txtLeaveMedical.Text) & "," & CSng(txtEarned.Text) & ",0,'" & TypeHeldUp & "','" & cboDept.Text & "','" & cboSubDept.Text & "'," & CByte(txtWorkDays) & "," _
                & " " & V_OneT & "," & V_FiveH & "," & V_OneH & "," & V_Fifty & "," & V_Twenty & "," & V_Ten & "," & V_Five & "," & V_Two & "," & V_One & "," & CInt(txtFoodAllow.Text) & "," _
                & " " & CInt(txtSubs.Text) & "," & CInt(txtSubs.Text) & "," & CInt(txtLoan.Text) & "," & CInt(txtInterest.Text) & "," & CSng(txtAbsDays.Text) & "," _
                & " " & CInt(txtAbsAmount.Text) & "," & CInt(txtFrac.Text) & "," & CInt(txtFracD.Text) & "," & CInt(txtTrAllow.Text) & "," & CInt(txtDinAllow.Text) & ", 0, '" & txtEmpName.Tag & "'," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
        Else
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Salary_And_WagesN VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonthName.Text & "','" & PeriodYear & "'," _
                & " " & CInt(txtRatePay.Text) & "," & CSng(txtAttenDays.Text) & "," & CInt(txtRateAtten.Text) & "," & CSng(txtOverTime.Text) & "," & CByte(txtFoodDays.Text) & "," _
                & " " & CInt(txtBasic.Text) & "," & CInt(txtHouseRent.Text) & "," & CInt(txtMedical.Text) & "," & CInt(txtTransport.Text) & "," & CInt(txtSpAllow.Text) & "," _
                & " " & CInt(txtWEarned.Text) & "," & CInt(txtOTPay.Text) & "," & CInt(txtFoodPay.Text) & "," & CInt(txtAttenBonus.Text) & "," & CInt(txtOthers.Text) & "," _
                & " " & CInt(txtTransportD) & "," & CInt(txtOthersD.Text) & "," & CInt(txtNetPay.Text) - CInt(txtFracD.Text) & "," & CSng(txtGrossPayD.Text) & "," & CSng(txtCasual.Text) & "," _
                & " " & CSng(txtLeaveMedical.Text) & "," & CSng(txtEarned.Text) & ",0,'" & TypeHeldUp & "','" & cboDept.Text & "','" & cboSubDept.Text & "'," & CByte(txtWorkDays) & "," _
                & " " & V_OneT & "," & V_FiveH & "," & V_OneH & "," & V_Fifty & "," & V_Twenty & "," & V_Ten & "," & V_Five & "," & V_Two & "," & V_One & "," & CInt(txtFoodAllow.Text) & "," _
                & " " & CInt(txtSubs.Text) & "," & CInt(txtSubs.Text) & "," & CInt(txtLoan.Text) & "," & CInt(txtInterest.Text) & "," & CSng(txtAbsDays.Text) & "," _
                & " " & CInt(txtAbsAmount.Text) & "," & CInt(txtFrac.Text) & "," & CInt(txtFracD.Text) & "," & CInt(txtTrAllow.Text) & "," & CInt(txtDinAllow.Text) & "," & CInt(cnstStamp) & ", '" & txtEmpName.Tag & "'," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
        End If
        MainComm.Execute

        If optLVYes.Value = True Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeave=1 WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
        ElseIf optLVNo.Value = True Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeave=0 WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
        End If
        MainComm.Execute

        If optLeftYes.Value = True Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeft=1 WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
        ElseIf optLeftNo.Value = True Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeft=0 WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
        End If
        MainComm.Execute
    MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If
       
Call TextBoxNull
cboEmpCode.SetFocus

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdShow_Click()
    If strUserlogvar <> cnstUserlogvar Then Exit Sub
    
    cmdAutoUpdate.Visible = True
    ''cmdUpdate.Visible = True
    txtExtFRate.Visible = True
    txtTransDRate.Visible = True
    txtAttBonus.Visible = True
End Sub
Private Sub cmdUpdate_Click()

MsgBox "Contact to the Software Department...", vbInformation, cnstMsgInfo
Exit Sub
    
Dim bytOneT As Byte, bytFiveH As Byte, bytOneH As Byte, bytFifty As Byte, bytTwenty As Byte
Dim bytTen As Byte, bytFive As Byte, bytTwo As Byte, bytOne As Byte

Dim curGross As Currency, curBasic As Currency, curHRent As Currency, curOTPay As Currency
Dim curFoodPay As Currency, curWagesE As Currency, curPFSubs As Currency
Dim sngRateD As Single, sngGrossD As Single
Dim boPFMember As Boolean, boPFValidity As Boolean
Dim bytMonthSL As Byte, bytPFMSL As Byte
Dim strMonth As String, strYear As String

If Len(cboMonthName) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If Len(cboSubDept) = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If
If Len(txtExtFRate) = 0 Then
  MsgBox "Enter Rate of Extra Food Allow", vbInformation, cnstMsgInfo
  txtExtFRate.SetFocus
  Exit Sub
End If
If Len(txtTransDRate) = 0 Then
  MsgBox "Enter Rate of Transport Deduction", vbInformation, cnstMsgInfo
  txtTransDRate.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Auto Update Salary", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set R1 = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(DollarRate,[Month],[Year],EmployeeCode,AttenDays,AbsentDay,OTHours,FoodDays,TransportD,CasLeaveDay,MedLeaveDay,EarLeaveDay,DeptName,SubDeptName,WorkDays)" _
      & " SELECT Pay_Advice_Officer.ComID,Pay_Advice_Officer.Month,Pay_Advice_Officer.Year,Pay_Advice_Officer.EmpCode,Pay_Advice_Officer.AttDay,Pay_Advice_Officer.AbsDay,Pay_Advice_Officer.ExtDay,Pay_Advice_Officer.TiffinDay," _
      & " Pay_Advice_Officer.TransD,Pay_Advice_Officer.CLDay,Pay_Advice_Officer.MLDay,Pay_Advice_Officer.ELDay,Pay_Advice_Officer.Dept,Pay_Advice_Officer.SubDept,30 AS WorkDays From Pay_Advice_Officer" _
      & " WHERE (((Pay_Advice_Officer.ComID)=" & CompanyID & ") AND ((Pay_Advice_Officer.Month)='" & cboMonthName.Text & "') AND ((Pay_Advice_Officer.Year)='" & PeriodYear & "')" _
      & " AND ((Pay_Advice_Officer.Dept)='" & cboDept.Text & "') AND ((Pay_Advice_Officer.SubDept)='" & cboSubDept.Text & "'));"
MainComm.Execute

StrRecord = "SELECT EmployeeCode From Temp_Salary_And_Wages GROUP BY EmployeeCode;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Pay Advice not found", vbInformation, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

StrRecord = "SELECT Temp_Salary_And_Wages.EmployeeCode,Employee_Information.CurrRate,Employee_Information.BusAvail,Temp_Salary_And_Wages.AttenDays,Temp_Salary_And_Wages.AbsentDay,Temp_Salary_And_Wages.OTHours,Temp_Salary_And_Wages.FoodDays" _
          & " FROM Temp_Salary_And_Wages INNER JOIN Employee_Information ON (Temp_Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode) AND (Temp_Salary_And_Wages.DollarRate = Employee_Information.ComID);"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    curGross = CInt(r![CurrRate])
    If boJRMgt = True Then
      curBasic = CInt((curGross * 50 / 100))
    Else
      curBasic = CInt((curGross * V_rateBasic) / 100)
    End If
    curHRent = CInt((curBasic * V_rateHRent) / 100)
    curOTPay = CInt(r![OTHours] * (curGross / 30))
    curFoodPay = CInt((r![FoodDays] * CSng(txtExtFRate.Text)))
    
    If r![AttenDays] = 30 Then curWagesE = curGross Else curWagesE = CInt((curGross / 30) * r![AttenDays])
    
    If cboMonthName.Text = "FEBRUARY" Then
      If r![AttenDays] = 28 Or r![AttenDays] = 29 Then curWagesE = curGross
      If r![AbsentDay] <> 0 Then curWagesE = CInt((curGross / 30) * r![AttenDays])
    End If
    
    'If UCase(R![BusAvail]) = "Y" Then bytMonthSL = 1 Else bytMonthSL = 0
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET RatePay=" & curGross & ",Basic=" & curBasic & ",HouseRent=" & curHRent & ",WEarned=" & curWagesE & ",Medical=150," _
          & " Transport=100,OTPay=0,FoodPay=0,FoodAllow=0,AttenBonus=0,OthersE=0,FracPay=0,OthersD=0,Subs=0,Cont=0,Loan=0,Interest=0,AbsAmount=0,FracPayD=0 WHERE EmployeeCode='" & r![EmployeeCode] & "';"
    MainComm.Execute
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET OTPay=" & curOTPay & ",FoodAllow=" & curFoodPay & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
    MainComm.Execute
    
    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET TransportD=" & bytMonthSL & " WHERE EmployeeCode='" & R![EmployeeCode] & "';"
    'MainComm.Execute

    r.MoveNext
  Loop
End If
r.Close

If boJRMgt = False Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Transport=0 WHERE RatePay<1500;"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET TransportD=" & CInt(txtTransDRate.Text) & " WHERE TransportD=1;"
  MainComm.Execute
''  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET TransportD=100 WHERE ((TransportD=1) AND (SubDeptName<>'WASHING'));"
''  MainComm.Execute
''  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET TransportD=50 WHERE ((TransportD=1) AND (SubDeptName='WASHING'));"
''  MainComm.Execute
End If

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET SpAllow=[RatePay]-([Basic]+[HouseRent]+[Medical]+[Transport]);"
MainComm.Execute

strMonth = FindPrevMonth(cboMonthName.Text)
strYear = PeriodYear

If Left(cboMonthName, 3) = "JAN" Then strYear = CStr(CInt(strYear) - 1)

StrRecord = "SELECT EmployeeCode,Basic From Temp_Salary_And_Wages GROUP BY EmployeeCode,Basic;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF

    boPFMember = False
    boPFValidity = False
    StrRecord = "SELECT PFMonth,PFYear FROM New_Emp_PF_Member WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & r![EmployeeCode] & "') AND (PFMember = 1)) GROUP BY PFMonth,PFYear;"
    R1.Open StrRecord, MainConn, adOpenStatic
    If R1.EOF = False And R1.BOF = False Then
      boPFMember = True
      If CInt(PeriodYear) > CInt(R1![PFYear]) Then
        boPFValidity = True
      Else
        strMonth = R1![PFMonth]
        strYear = R1![PFYear]
      End If
    End If
    R1.Close

    If boPFMember = True And boPFValidity = False Then
      bytMonthSL = 0
      StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & cboMonthName.Text & "';"
      R1.Open StrRecord, MainConn, adOpenStatic
      If R1.EOF = False And R1.BOF = False Then bytMonthSL = R1![SLNO] Else bytMonthSL = 0
      R1.Close
      StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & strMonth & "';"
      R1.Open StrRecord, MainConn, adOpenStatic
      If R1.EOF = False And R1.BOF = False Then bytPFMSL = R1![SLNO] Else bytPFMSL = 0
      R1.Close
      If CInt(PeriodYear) = CInt(strYear) And bytMonthSL >= bytPFMSL Then boPFValidity = True
    End If
    If boPFValidity = True Then curPFSubs = CInt(r![BASIC] * V_ratePF / 100) Else curPFSubs = 0
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Subs=" & curPFSubs & ",Cont=" & curPFSubs & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
    MainComm.Execute

    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Salary_And_WagesN WHERE ((Month='" & cboMonthName.Text & "') AND (Year='" & PeriodYear & "')" _
          & " AND (EmployeeCode='" & r![EmployeeCode] & "') AND (DeptName='" & cboDept.Text & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute

    r.MoveNext
  Loop
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET NetPayTK=([WEarned]+[OTPay]+[FoodPay]+[AttenBonus]+[FoodAllow]+[OthersE]+[FracPay])-([AbsAmount]+[TransportD]+[OthersD]+[Subs]+[Loan]+[Interest]+[FracPayD]);"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET NetPayTK = 0 WHERE NetPayTK < 0;"
MainComm.Execute

''StrRecord = "SELECT EmployeeCode,NetPayTK FROM Temp_Salary_And_Wages;"
''r.Open StrRecord, MainConn, adOpenStatic
''If r.EOF = False And r.BOF = False Then
''  Do Until r.EOF
''    curFracPayD = 0
''    ''If r![NetPayTK] > 4 Then curFracPayD = CDbl(r![NetPayTK] - cnstStamp) Mod 50
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ",NetPayTK=[NetPayTK]-" & curFracPayD & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
''    MainComm.Execute
''    r.MoveNext
''  Loop
''End If
''r.Close

StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE ((Month='" & cboMonthName.Text & "') AND (Year='" & PeriodYear & "') AND (ComID=" & CompanyID & "));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then sngRateD = r![Rate] Else sngRateD = 0
r.Close

StrRecord = "SELECT EmployeeCode,RatePay,NetPayTK From Temp_Salary_And_Wages GROUP BY EmployeeCode,RatePay,NetPayTK;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    If sngRateD > 0 Then sngGrossD = CSng(r![RatePay] / sngRateD) Else sngGrossD = 0
    If r![NetPayTK] > 0 Then curGross = CInt(r![NetPayTK] - cnstStamp) Else curGross = 0
    NoteCounting CDbl(curGross), bytOneT, bytFiveH, bytOneH, bytFifty, bytTwenty, bytTen, bytFive, bytTwo, bytOne
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET GrossPayD=" & sngGrossD & ",OneT=" & bytOneT & ",FiveH=" & bytFiveH & "," _
          & " OneH=" & bytOneH & ",Fifty=" & bytFifty & ",Twenty=" & bytTwenty & ",Ten=" & bytTen & "," _
          & " Five=" & bytFive & ",Two=" & bytTwo & ",One=" & bytOne & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FoodDays=0;"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Salary_And_WagesN(ComID,[Year],[Month],EmployeeCode,RatePay,AttenDays,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD," _
      & " OthersD,NetPayTK,CasLeaveDay,MedLeaveDay,EarLeaveDay,GrossPayD,DeptName,SubDeptName,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,WorkDays,MonthRate,Paid,HeldUp,FracPay,FracPayD)" _
      & " SELECT DollarRate,[Year],[Month],EmployeeCode,RatePay,AttenDays,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,CasLeaveDay,MedLeaveDay," _
      & " EarLeaveDay,GrossPayD,DeptName,SubDeptName,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,0 AS AbsentDay,AbsAmount,WorkDays,100 AS MonthRate,0 AS Paid,0 AS HeldUp,FracPay,FracPayD FROM Temp_Salary_And_Wages;"
MainComm.Execute

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

MsgBox "Successfully Updated", vbInformation, cnstMsgInfo
Screen.MousePointer = vbDefault
Set r = Nothing
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute
End Sub
Private Sub Command1_Click()

Dim bytOneT As Byte, bytFiveH As Byte, bytOneH As Byte, bytFifty As Byte, bytTwenty As Byte
Dim bytTen As Byte, bytFive As Byte, bytTwo As Byte, bytOne As Byte
Dim curNetPay As Currency

If Len(cboMonthName) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If Len(cboSubDept) = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Auto Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

''''MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_WagesN SET TransportD = [TransportD] + 50, NetPayTK = [NetPayTK] + 50 WHERE (Month = '" & cboMonthName.Text & "')" _
''''      & " AND (Year = '" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "') AND (TransportD = 50);"
''''MainComm.Execute
''
''StrRecord = "SELECT EmployeeCode,NetPayTK FROM Salary_And_WagesN WHERE ((ComID=" & CompanyID & ") AND ([Month]='" & cboMonthName.Text & "')" _
''          & " AND ([Year]='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "') AND (TransportD=100));"
''R.Open StrRecord, MainConn, adOpenStatic
''If R.EOF = False And R.BOF = False Then
''  Do Until R.EOF
''    If R![NetPayTK] > 0 Then curNetPay = CInt(R![NetPayTK] - cnstStamp) Else curNetPay = 0
''    NoteCounting CDbl(curNetPay), bytFiveH, bytOneH, bytFifty, bytTwenty, bytTen, bytFive, bytTwo, bytOne
''
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_WagesN SET FiveH=" & bytFiveH & ",OneH=" & bytOneH & ",Fifty=" & bytFifty & ",Twenty=" & bytTwenty & "," _
''          & " Ten=" & bytTen & ",Five=" & bytFive & ",Two=" & bytTwo & ",One=" & bytOne & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & R![EmployeeCode] & "')" _
''          & " AND ([Month]='" & cboMonthName.Text & "') AND ([Year]='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
''    MainComm.Execute
''    R.MoveNext
''  Loop
''End If
''R.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET FoodPay = ([FoodDays] * 5), NetPayTK = ([NetPayTK] + ([FoodDays] * 5)) WHERE (Month = '" & cboMonthName.Text & "')" _
      & " AND (Year = '" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "') AND (FoodDays>0) AND (FoodPay=0);"
MainComm.Execute

StrRecord = "SELECT EmployeeCode,NetPayTK FROM OverTime_Entry WHERE ((ComID=" & CompanyID & ") AND ([Month]='" & cboMonthName.Text & "')" _
          & " AND ([Year]='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    curNetPay = CInt(r![NetPayTK])
    NoteCounting CDbl(curNetPay), bytOneT, bytFiveH, bytOneH, bytFifty, bytTwenty, bytTen, bytFive, bytTwo, bytOne

    MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET FiveH=" & bytFiveH & ",OneH=" & bytOneH & ",Fifty=" & bytFifty & ",Twenty=" & bytTwenty & "," _
          & " Ten=" & bytTen & ",Five=" & bytFive & ",Two=" & bytTwo & ",One=" & bytOne & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & r![EmployeeCode] & "')" _
          & " AND ([Month]='" & cboMonthName.Text & "') AND ([Year]='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If
       
MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub Form_Load()

'Me.Height = 7020
'Me.width = 11940
'Me.Left = 0
'Me.Top = 0
Top = (frmMOfficersEntryC.Height - Height) / 2
  Left = (frmMOfficersEntryC.width - width) / 2 + 1600
  
MDIfrmMain.lblCaption.Caption = Me.Caption
If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = "Monthly Data Entry - JR"

Call DeptName(cboDept)
Call prcMonthName(cboMonthName)

cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
Call cboMonthName_Change

Set r = New ADODB.Recordset
StrRecord = "SELECT BasicM,HRentM,FoodPayM,PFund,PFundM FROM Company_Information WHERE ID=" & CompanyID & ";"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  If r![BasicM] = 0 Then
    txtBasic.Locked = True
    txtBasic.BackColor = &HFFFFFF
  Else
    txtBasic.Locked = False
    txtBasic.BackColor = &HFFFFFF
  End If
  If r![HRentM] = 0 Then
    txtHouseRent.Locked = True
    txtHouseRent.BackColor = &HFFFFFF
  Else
    txtHouseRent.Locked = False
    txtHouseRent.BackColor = &HFFFFFF
  End If
  If r![PFundM] = 0 Then
    txtSubs.Locked = True
    txtSubs.BackColor = &HFFFFFF
  Else
    txtSubs.Locked = False
    txtSubs.BackColor = &HFFFFFF
  End If
  If r![FoodPayM] = 0 Then
    txtFoodPay.Locked = True
    txtFoodPay.BackColor = &HFFFFFF
  Else
    txtFoodPay.Locked = False
    txtFoodPay.BackColor = &HFFFFFF
  End If
End If
r.Close
Set r = Nothing
If boJRMgt = True Then
  txtFoodDays.Locked = True
  txtFoodAllow.Locked = True
  txtAttenBonus.Locked = True
  lblBus.Caption = "Income Tax"
Else
  txtFoodDays.Locked = False
  txtFoodAllow.Locked = False
  txtAttenBonus.Locked = False
  lblBus.Caption = "Transport"
End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmMOfficersEntry = Nothing
End Sub
Private Sub txtAbsAmount_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtAbsDays_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtAbsDays_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtOverTime.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtAbsDays_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtAbsDays_LostFocus()
  If Len(txtAbsDays) = 0 Then txtAbsDays.Text = "0"
  'On Error Resume Next
  'If (CSng(txtAttenDays.Text) + CSng(txtAbsDays.Text)) > CSng(txtWorkDays.Text) Then
  '  MsgBox "Days of Attend with Absent not more than Total Working Days", vbInformation, cnstMsgInfo
  '  txtAbsDays.Text = "0"
  '  txtAbsDays.SetFocus
  '  Exit Sub
  'End If
  txtAbsAmount.Text = "0.00"
  ''txtAbsAmount.Text = Format((CSng(txtAbsDays.Text) * CCur(txtRateAbs.Text)), "##,##0.00")
  'txtWEarned.Text = Format(WagesEarned, "##,##0.00")
  'txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  'txtFracD.Text = Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  'txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtAttenBonus_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtAttenBonus_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtOthers.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtAttenBonus_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtAttenBonus_LostFocus()
If txtAttenBonus.Text <> "" Then
  txtAttenBonus.Text = Format(txtAttenBonus.Text, "##,##0.00")
Else
  txtAttenBonus.Text = "0.00"
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtAttenDays_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtAttenDays_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtAbsDays.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtAttenDays_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtAttenDays_LostFocus()
On Error Resume Next
If txtAttenDays.Text <> "" Then
  If (CSng(txtAttenDays.Text) + CSng(txtAbsDays.Text)) > CSng(txtWorkDays.Text) Then
    MsgBox "Days of Attend with Absent not more than Total Working Days", vbInformation, cnstMsgInfo
    txtAttenDays.Text = "0"
    txtAttenDays.SetFocus
    Exit Sub
  End If
Else
  txtAttenDays.Text = "0"
  txtAbsDays.Text = "0"
End If
txtFoodDays.Text = "0"
txtFoodPay.Text = "0.00"
txtWEarned.Text = Format(WagesEarned, "##,##0.00")
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtBasic_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtBasic_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtHouseRent.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtBasic_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtBasic_LostFocus()
If txtBasic.Text <> "" Then
  txtBasic.Text = Format(txtBasic, "##,##0.00")
Else
  txtBasic.Text = "0.00"
End If
If txtRatePay.Text <> "" Then
  txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
End If
End Sub
Private Sub txtCasual_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtCasual_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtLeaveMedical.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtCasual_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtCasual_LostFocus()
  If txtCasual.Text = "" Then txtCasual.Text = "0"
End Sub
Private Sub txtDinAllow_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtDinAllow_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtOthers.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtDinAllow_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtDinAllow_LostFocus()
If Len(txtDinAllow) <> 0 Then
  txtDinAllow.Text = Format(txtDinAllow.Text, "##,##0.00")
Else
  txtDinAllow.Text = "0.00"
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtEarned_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtEarned_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtEarned_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtEarned_LostFocus()
  If txtEarned.Text = "" Then txtEarned.Text = "0"
End Sub
Private Sub txtFoodAllow_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFoodAllow_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtAttenBonus.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtFoodAllow_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtFoodAllow_LostFocus()
If txtFoodAllow.Text <> "" Then
  txtFoodAllow.Text = Format(txtFoodAllow.Text, "##,##0.00")
Else
  txtFoodAllow.Text = "0.00"
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtFoodDays_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFoodDays_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtFoodAllow.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtFoodDays_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtFoodDays_LostFocus()
On Error Resume Next
If Len(txtFoodDays) = 0 Then
  txtFoodDays.Text = "0"
Else
  If Val(txtFoodDays.Text) > 31 Then
    If MsgBox("Food sub days shows excess, Continue...", vbCritical + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then
      txtFoodDays.SetFocus
      Exit Sub
    End If
  End If
End If
If txtRateFood.Text <> "" Then
  txtFoodPay.Text = Format(CInt(txtFoodDays.Text * txtRateFood.Text), "##,##0.00")
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtFoodPay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFoodPay_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtFoodAllow.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtFoodPay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtFoodPay_LostFocus()
If txtFoodPay.Text <> "" Then
  txtFoodPay.Text = Format(txtFoodPay, "##,##0.00")
Else
  txtFoodPay.Text = "0.00"
End If
If txtRatePay.Text <> "" Then
  txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
End If
End Sub
Private Sub txtFrac_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFrac_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtOthers.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtFrac_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtFrac_LostFocus()
  If txtFrac.Text <> "" Then
    txtFrac.Text = Format(txtFrac.Text, "##,##0.00")
  Else
    txtFrac.Text = "0.00"
  End If
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtFracD_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFracD_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtGrossPay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtGrossPayD_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtHouseRent_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtHouseRent_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtMedical.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtHouseRent_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtHouseRent_LostFocus()
If txtHouseRent.Text <> "" Then
  txtHouseRent.Text = Format(txtHouseRent, "##,##0.00")
Else
  txtHouseRent.Text = "0.00"
End If
If txtRatePay.Text <> "" Then
  txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
End If
End Sub
Private Sub txtInterest_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtInterest_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtOthersD.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtInterest_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtInterest_LostFocus()
If txtInterest.Text <> "" Then
  txtInterest.Text = Format(txtInterest.Text, "##,##0.00")
Else
  txtInterest.Text = "0.00"
End If
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtLeaveMedical_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtLeaveMedical_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtEarned.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtLeaveMedical_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtLeaveMedical_LostFocus()
  If txtLeaveMedical.Text = "" Then txtLeaveMedical.Text = "0"
End Sub
Private Sub txtLoan_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtLoan_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtInterest.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtLoan_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtLoan_LostFocus()
If txtLoan.Text <> "" Then
  txtLoan.Text = Format(txtLoan.Text, "##,##0.00")
Else
  txtLoan.Text = "0.00"
End If
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtMedical_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtMedical_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtTransport.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtMedical_LostFocus()
If txtMedical.Text <> "" Then
  txtMedical.Text = Format(txtMedical, "##,##0.00")
Else
  txtMedical.Text = "0.00"
End If
If txtRatePay.Text <> "" Then
  txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
End If
End Sub
Private Sub txtMedical_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtNetPay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOTHERS_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOTHERS_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtTransportD.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtOTHERS_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtOTHERS_LostFocus()
If txtOthers.Text <> "" Then
  txtOthers.Text = Format(txtOthers.Text, "##,##0.00")
Else
  txtOthers.Text = "0.00"
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtOthersD_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOthersD_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtCasual.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtOthersD_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtOthersD_LostFocus()
If txtOthersD.Text <> "" Then
  txtOthersD.Text = Format(txtOthersD.Text, "##,##0.00")
Else
  txtOthersD.Text = "0.00"
End If
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtOTPay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOverTime_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOverTime_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtFoodDays.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtOverTime_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtOverTime_LostFocus()
  On Error Resume Next
  If txtOverTime.Text <> "" Then
    txtOTPay.Text = Format(CInt(txtOverTime.Text * txtRateOT.Text), "##,##0.00")
  Else
    txtOTPay.Text = "0.00"
  End If
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtRateAtten_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtRateD_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtRateD_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtRateD_LostFocus()
If txtRateD.Text <> "" Then
  txtRateD.Text = Format(txtRateD.Text, "##0.00")
 Else
  txtRateD.Text = "0.00"
End If
If CCur(txtRateD) > 0 Then
  If txtGrossPay.Text = "" Then
    txtGrossPay.Text = "0"
  End If
  txtGrossPayD.Text = Format(txtGrossPay.Text / txtRateD.Text, "$##,##0.00")
Else
  txtGrossPayD.Text = "$0.00"
End If
End Sub
Private Sub txtRateFood_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtRateOT_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtSpAllow_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtSubs_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtSubs_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtLoan.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtSubs_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtSubs_LostFocus()
If Len(txtSubs) <> 0 Then
  txtSubs.Text = Format(txtSubs.Text, "##,##0.00")
Else
  txtSubs.Text = "0.00"
End If
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtTotalAmount_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTrAllow_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTrAllow_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtDinAllow.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtTrAllow_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtTrAllow_LostFocus()
If Len(txtTrAllow) <> 0 Then
  txtTrAllow.Text = Format(txtTrAllow.Text, "##,##0.00")
Else
  txtTrAllow.Text = "0.00"
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtTransport_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTransport_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtFoodPay.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtTransport_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtTransport_LostFocus()
If txtTransport.Text <> "" Then
  txtTransport.Text = Format(txtTransport.Text, "##,##0.00")
Else
  txtTransport.Text = "0.00"
End If
If txtRatePay.Text <> "" Then
  txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
End If
End Sub
Private Sub txtTransportD_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTransportD_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtSubs.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtTransportD_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtTransportD_LostFocus()
If txtTransportD.Text <> "" Then
  txtTransportD.Text = Format(txtTransportD.Text, "##,##0.00")
Else
  txtTransportD.Text = "0.00"
End If
txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtWEarned_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtWorkDays_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtWorkDays_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub

'//---  Functions ---//'

Function SpecialAllow() As Long
  Dim fBasic As Integer, fHouseRent As Integer, fMedical As Integer, fTransport As Integer
  
  If Len(txtBasic) <> 0 Then fBasic = CInt(txtBasic.Text) Else fBasic = 0#
  If Len(txtHouseRent) <> 0 Then fHouseRent = CInt(txtHouseRent.Text) Else fHouseRent = 0#
  If Len(txtMedical) <> 0 Then fMedical = CInt(txtMedical.Text) Else fMedical = 0#
  If Len(txtTransport) <> 0 Then fTransport = CInt(txtTransport.Text) Else fTransport = 0#
  
  SpecialAllow = fBasic + fHouseRent + fMedical + fTransport
End Function
Function TotalAmount() As Long
  Dim fWagesEarned As Integer, fOverTime As Integer, fFoodPay As Integer, fFoodAllow As Integer, fAttenBonus As Integer, fFraction As Integer, fTrAllow As Integer, fDinAllow As Integer, fOthers As Integer

  If Len(txtWEarned) <> 0 Then fWagesEarned = CInt(txtWEarned.Text) Else fWagesEarned = 0#
  If Len(txtOTPay) <> 0 Then fOverTime = CInt(txtOTPay.Text) Else fOverTime = 0#
  If Len(txtFoodPay) <> 0 Then fFoodPay = CInt(txtFoodPay.Text) Else fFoodPay = 0#
  If Len(txtFoodAllow.Text) <> 0 Then fFoodAllow = CInt(txtFoodAllow.Text) Else fFoodAllow = 0#
  If Len(txtAttenBonus) <> 0 Then fAttenBonus = CInt(txtAttenBonus.Text) Else fAttenBonus = 0#
  If Len(txtFrac) <> 0 Then fFraction = CInt(txtFrac.Text) Else fFraction = 0#
  If Len(txtTrAllow) <> 0 Then fTrAllow = CInt(txtTrAllow.Text) Else fTrAllow = 0#
  If Len(txtDinAllow) <> 0 Then fDinAllow = CInt(txtDinAllow.Text) Else fDinAllow = 0#
  If Len(txtOthers) <> 0 Then fOthers = CInt(txtOthers.Text) Else fOthers = 0#
  
  TotalAmount = fWagesEarned + fOverTime + fFoodPay + fFoodAllow + fAttenBonus + fFraction + fTrAllow + fDinAllow + fOthers
End Function
Function NetPayment() As Long
  Dim fTotalAmount As Integer, fAbsAmountD As Integer, fTransportD As Integer, fSubscription As Integer, fLoan As Integer, fInterest As Integer, fFractionD As Integer, fOthersD As Integer

  If Len(txtTotalAmount.Text) <> 0 Then fTotalAmount = CInt(txtTotalAmount.Text) Else fTotalAmount = 0#
  If Len(txtAbsAmount.Text) <> 0 Then fAbsAmountD = CInt(txtAbsAmount.Text) Else fAbsAmountD = 0#
  If Len(txtTransportD.Text) <> 0 Then fTransportD = CInt(txtTransportD.Text) Else fTransportD = 0#
  If Len(txtSubs.Text) <> 0 Then fSubscription = CInt(txtSubs.Text) Else fSubscription = 0#
  If Len(txtLoan.Text) <> 0 Then fLoan = CInt(txtLoan.Text) Else fLoan = 0#
  If Len(txtInterest.Text) <> 0 Then fInterest = CInt(txtInterest.Text) Else fInterest = 0#
  fFractionD = 0#
  'If Len(txtFracD.Text) <> 0 Then fFractionD = CInt(txtFracD.Text) Else fFractionD = 0#
  If Len(txtOthersD.Text) <> 0 Then fOthersD = CInt(txtOthersD.Text) Else fOthersD = 0#
  
  NetPayment = fTotalAmount - (fAbsAmountD + fTransportD + fSubscription + fLoan + fInterest + fFractionD + fOthersD)
End Function
Function WagesEarned() As Long
  Dim fRatePay As Integer, fTotalWDays As Integer, fAttenDays As Single

  If Len(txtRatePay) <> 0 Then fRatePay = CInt(txtRatePay.Text) Else fRatePay = 0#
  If Len(txtWorkDays) <> 0 Then fTotalWDays = CInt(txtWorkDays.Text) Else fTotalWDays = 0#
  ''If Len(txtAttenDays) <> 0 Then fAttenDays = CSng(txtAttenDays.Text) + CSng(txtAbsDays.Text) Else fAttenDays = 0#
  If Len(txtAttenDays) <> 0 Then fAttenDays = CSng(txtAttenDays.Text) Else fAttenDays = 0#
  If fAttenDays <> fTotalWDays Then WagesEarned = (fRatePay / fTotalWDays * fAttenDays) Else WagesEarned = fRatePay
End Function
Sub TextBoxNull()
  txtEmpName.Text = ""
  txtRatePay.Text = ""
  txtAttenDays.Text = ""
  txtFoodDays.Text = ""
  txtOverTime.Text = ""
  txtAbsDays.Text = ""
  txtBasic.Text = ""
  txtRateOT.Text = ""
  txtRateAbs.Text = ""
  txtHouseRent.Text = ""
  txtMedical.Text = ""
  txtTransport.Text = ""
  txtSpAllow.Text = ""
  txtGrossPay.Text = ""
  txtWEarned.Text = ""
  txtOTPay.Text = ""
  txtFoodPay.Text = ""
  txtAttenBonus.Text = ""
  txtFrac.Text = ""
  txtTrAllow.Text = ""
  txtDinAllow.Text = ""
  txtOthers.Text = ""
  txtTotalAmount.Text = ""
  txtAbsAmount.Text = ""
  txtTransportD.Text = ""
  txtFoodAllow.Text = ""
  txtSubs.Text = ""
  txtLoan.Text = ""
  txtInterest.Text = ""
  txtOthersD.Text = ""
  txtFracD.Text = ""
  txtNetPay.Text = ""
  txtGrossPayD.Text = ""
  optHeldNo.Value = True
  optLVNo.Value = True
  optLeftNo.Value = True
  txtCasual.Text = ""
  txtLeaveMedical.Text = ""
  txtEarned.Text = ""
End Sub

Function FractionD() As Long
'    Dim NetValue As Long
'    NetValue = NetPayment
'    If NetValue < 500 Then
'        FractionD = Format((NetValue) Mod 50, "##,##0")
'    Else
'        FractionD = Format((NetValue - cnstStamp) Mod 50, "##,##0")
'    End If
  FractionD = 0
End Function

