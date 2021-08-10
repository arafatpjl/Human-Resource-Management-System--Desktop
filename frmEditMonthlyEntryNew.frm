VERSION 5.00
Begin VB.Form frmEditMonthlyEntryNew 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8931
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   11700
   ControlBox      =   0   'False
   Icon            =   "frmEditMonthlyEntryNew.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8931
   ScaleWidth      =   11700
   ShowInTaskbar   =   0   'False
   Begin VB.OptionButton optMaternityPayment 
      Caption         =   "Maternity Payment"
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
      Left            =   9480
      TabIndex        =   161
      Top             =   2280
      Width           =   2055
   End
   Begin VB.TextBox TxtPIBDays 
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
      Height          =   300
      Left            =   2400
      TabIndex        =   153
      ToolTipText     =   "Type Food Sub Days"
      Top             =   4320
      Width           =   2175
   End
   Begin VB.TextBox TxtPIBRate 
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
      Height          =   300
      Left            =   6840
      Locked          =   -1  'True
      TabIndex        =   152
      ToolTipText     =   "Rate Per Day"
      Top             =   4320
      Width           =   2055
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
      Caption         =   "&Delete"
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
      Left            =   6120
      TabIndex        =   148
      ToolTipText     =   "Click for Delete Record"
      Top             =   8160
      Width           =   1215
   End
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
      Left            =   7440
      TabIndex        =   147
      ToolTipText     =   "Click for Refresh"
      Top             =   8160
      Width           =   1095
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
      Left            =   8640
      TabIndex        =   146
      ToolTipText     =   "Click for Update Record"
      Top             =   8160
      Width           =   1095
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
      Left            =   9840
      TabIndex        =   145
      ToolTipText     =   "Click for Form Close"
      Top             =   8160
      Width           =   975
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
      Height          =   300
      Left            =   6840
      Locked          =   -1  'True
      TabIndex        =   54
      ToolTipText     =   "Rate Per Day"
      Top             =   3180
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
      Height          =   300
      Left            =   2400
      TabIndex        =   5
      ToolTipText     =   "Type Food Sub Days"
      Top             =   3180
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
      Left            =   6465
      TabIndex        =   92
      Top             =   4740
      Width           =   3145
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
         TabIndex        =   27
         ToolTipText     =   "Interest on Loan"
         Top             =   1380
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
         TabIndex        =   26
         ToolTipText     =   "PF Loan"
         Top             =   1035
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
         TabIndex        =   25
         ToolTipText     =   "PF Subscription"
         Top             =   690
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
         TabIndex        =   28
         ToolTipText     =   "Type Deduction Others"
         Top             =   1725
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
         TabIndex        =   24
         ToolTipText     =   "Deduction Transport"
         Top             =   345
         Width           =   1215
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
         TabIndex        =   102
         Top             =   1380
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
         TabIndex        =   101
         Top             =   1380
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
         TabIndex        =   100
         Top             =   1035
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
         TabIndex        =   99
         Top             =   1035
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
         TabIndex        =   98
         Top             =   690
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
         TabIndex        =   97
         Top             =   690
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
         TabIndex        =   96
         Top             =   1725
         Width           =   1335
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
         TabIndex        =   95
         Top             =   1725
         Width           =   255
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
         TabIndex        =   94
         Top             =   345
         Width           =   255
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
         TabIndex        =   93
         Top             =   345
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Height          =   2385
      Left            =   9585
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
         TabIndex        =   38
         ToolTipText     =   "Fraction Pay"
         Top             =   210
         Width           =   525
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
         TabIndex        =   39
         ToolTipText     =   "Net Payment"
         Top             =   780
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
         TabIndex        =   40
         ToolTipText     =   "Rate Per U S $"
         Top             =   1365
         Width           =   1335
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
         TabIndex        =   41
         ToolTipText     =   "Gross Payment Dollar"
         Top             =   1950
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
         TabIndex        =   141
         Top             =   210
         Width           =   795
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
         TabIndex        =   106
         Top             =   540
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
         TabIndex        =   104
         Top             =   1710
         Width           =   1215
      End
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
      Height          =   3225
      Left            =   360
      TabIndex        =   108
      Top             =   4740
      Width           =   6135
      Begin VB.TextBox TxtPIB 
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
         Locked          =   -1  'True
         TabIndex        =   158
         ToolTipText     =   "Absent Amount"
         Top             =   2110
         Width           =   1215
      End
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
         Left            =   4680
         Locked          =   -1  'True
         TabIndex        =   149
         ToolTipText     =   "Absent Amount"
         Top             =   1750
         Width           =   1215
      End
      Begin VB.TextBox txtTrAllow 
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
         TabIndex        =   20
         ToolTipText     =   "Others"
         Top             =   90
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtDinAllow 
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
         Left            =   3030
         Locked          =   -1  'True
         TabIndex        =   21
         ToolTipText     =   "Others"
         Top             =   90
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
         Locked          =   -1  'True
         TabIndex        =   19
         ToolTipText     =   "Fraction Pay"
         Top             =   1380
         Width           =   1215
      End
      Begin VB.TextBox txtFoodAllow 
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
         TabIndex        =   17
         ToolTipText     =   "Deduction Food Allowance"
         Top             =   630
         Width           =   1215
      End
      Begin VB.TextBox txtBasic 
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   8
         ToolTipText     =   "Basic"
         Top             =   360
         Width           =   1215
      End
      Begin VB.TextBox txtHouseRent 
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   9
         ToolTipText     =   "House Rent"
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtMedical 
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
         TabIndex        =   10
         ToolTipText     =   "Type Medical"
         Top             =   1080
         Width           =   1215
      End
      Begin VB.TextBox txtSpAllow 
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   12
         ToolTipText     =   "Special Allowance"
         Top             =   1800
         Width           =   1215
      End
      Begin VB.TextBox txtTransport 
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
         TabIndex        =   11
         ToolTipText     =   "Type Transport"
         Top             =   1440
         Width           =   1215
      End
      Begin VB.TextBox txtGrossPay 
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   13
         ToolTipText     =   "Gross Pay"
         Top             =   2160
         Width           =   1215
      End
      Begin VB.TextBox txtOTPay 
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   15
         ToolTipText     =   "Over Time Pay"
         Top             =   2880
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
         Top             =   2835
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
         Top             =   1005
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
         Top             =   2460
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
         Top             =   255
         Width           =   1215
      End
      Begin VB.TextBox txtWEarned 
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   14
         ToolTipText     =   "Wages Earned"
         Top             =   2520
         Width           =   1215
      End
      Begin VB.Label Label91 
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
         TabIndex        =   160
         Top             =   2110
         Width           =   255
      End
      Begin VB.Label Label92 
         Caption         =   "PIB Amount"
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
         TabIndex        =   159
         Top             =   2110
         Width           =   1335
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
         Left            =   3120
         TabIndex        =   151
         Top             =   1750
         Width           =   1335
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
         Left            =   4440
         TabIndex        =   150
         Top             =   1750
         Width           =   255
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
         TabIndex        =   140
         Top             =   1380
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
         TabIndex        =   139
         Top             =   1380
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
         TabIndex        =   134
         Top             =   630
         Width           =   1335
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
         TabIndex        =   133
         Top             =   630
         Width           =   255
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
         TabIndex        =   132
         Top             =   360
         Width           =   735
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
         TabIndex        =   131
         Top             =   720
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
         TabIndex        =   130
         Top             =   1080
         Width           =   855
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
         TabIndex        =   129
         Top             =   1800
         Width           =   1095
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
         TabIndex        =   128
         Top             =   360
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
         TabIndex        =   127
         Top             =   1800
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
         TabIndex        =   126
         Top             =   1080
         Width           =   255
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
         TabIndex        =   125
         Top             =   720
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
         TabIndex        =   124
         Top             =   1440
         Width           =   1095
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
         TabIndex        =   123
         Top             =   1440
         Width           =   255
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
         TabIndex        =   122
         Top             =   2160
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
         Top             =   2160
         Width           =   1095
      End
      Begin VB.Label Label36 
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
         TabIndex        =   120
         Top             =   2880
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
         Left            =   120
         TabIndex        =   119
         Top             =   2880
         Width           =   1335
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
         TabIndex        =   118
         Top             =   2835
         Width           =   255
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
         TabIndex        =   117
         Top             =   2835
         Width           =   1215
      End
      Begin VB.Label Label43 
         Caption         =   "Atten. Bonus"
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
         TabIndex        =   116
         Top             =   1005
         Width           =   1215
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
         TabIndex        =   115
         Top             =   1005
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
         TabIndex        =   114
         Top             =   2460
         Width           =   1335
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
         TabIndex        =   113
         Top             =   2460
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
         TabIndex        =   112
         Top             =   255
         Width           =   1095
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
         TabIndex        =   111
         Top             =   255
         Width           =   255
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
         TabIndex        =   110
         Top             =   2520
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
         TabIndex        =   109
         Top             =   2520
         Width           =   1215
      End
   End
   Begin VB.Frame Frame8 
      Height          =   960
      Left            =   6465
      TabIndex        =   107
      Top             =   7005
      Width           =   4705
   End
   Begin VB.Frame Frame7 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   10080
      TabIndex        =   91
      Top             =   1860
      Width           =   1215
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
         TabIndex        =   34
         Top             =   100
         UseMaskColor    =   -1  'True
         Width           =   615
      End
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
         TabIndex        =   33
         Top             =   100
         Width           =   615
      End
   End
   Begin VB.Frame Frame6 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   10080
      TabIndex        =   43
      Top             =   1500
      Width           =   1215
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
         TabIndex        =   31
         Top             =   120
         Width           =   615
      End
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
         TabIndex        =   32
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   615
      End
   End
   Begin VB.Frame Frame5 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   10080
      TabIndex        =   90
      Top             =   1140
      Width           =   1215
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
         TabIndex        =   29
         Top             =   120
         Width           =   615
      End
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
         TabIndex        =   30
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   615
      End
   End
   Begin VB.ComboBox cboEmpCode 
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
      Left            =   2400
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      ToolTipText     =   "Select Employee Code No."
      Top             =   2010
      Width           =   2175
   End
   Begin VB.ComboBox cboSubDept 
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
      Left            =   6840
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      ToolTipText     =   "Select Sub Department"
      Top             =   1575
      Width           =   2055
   End
   Begin VB.ComboBox cboDept 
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
      Left            =   2400
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      ToolTipText     =   "Select Department"
      Top             =   1575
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
      Height          =   300
      Left            =   6840
      Locked          =   -1  'True
      TabIndex        =   57
      ToolTipText     =   "Rate Per Month"
      Top             =   2790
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
      Left            =   6840
      Locked          =   -1  'True
      TabIndex        =   56
      ToolTipText     =   "Rate of Pay"
      Top             =   2010
      Width           =   2055
   End
   Begin VB.ComboBox cboMonthName 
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
      Left            =   2400
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "Select Name of Month"
      Top             =   1170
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
      Height          =   300
      Left            =   6840
      Locked          =   -1  'True
      TabIndex        =   55
      ToolTipText     =   "Rate Per Day"
      Top             =   3960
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
      Height          =   300
      Left            =   2400
      TabIndex        =   7
      ToolTipText     =   "Type Food Sub Days"
      Top             =   3960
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
      Height          =   300
      Left            =   6840
      Locked          =   -1  'True
      TabIndex        =   53
      ToolTipText     =   "Rate Per Hour"
      Top             =   3570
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
      Height          =   300
      Left            =   2400
      TabIndex        =   6
      ToolTipText     =   "Type Over Time Hours"
      Top             =   3570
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
      Height          =   300
      Left            =   2400
      TabIndex        =   4
      ToolTipText     =   "Type Days Attend"
      Top             =   2790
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
      Left            =   6840
      Locked          =   -1  'True
      MaxLength       =   2
      TabIndex        =   52
      ToolTipText     =   "Monthly Total Working Days"
      Top             =   1170
      Width           =   2055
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
      Left            =   2400
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   51
      ToolTipText     =   "Employee Name"
      Top             =   2400
      Width           =   6495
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
      Left            =   9120
      TabIndex        =   42
      Top             =   2625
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
         TabIndex        =   36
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
         TabIndex        =   35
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
         TabIndex        =   37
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
         TabIndex        =   50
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
         TabIndex        =   49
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
         TabIndex        =   48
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
         TabIndex        =   47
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
         TabIndex        =   46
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
         TabIndex        =   45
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
         TabIndex        =   44
         Top             =   285
         Width           =   615
      End
   End
   Begin VB.Label Label87 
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
      Left            =   2160
      TabIndex        =   157
      Top             =   4320
      Width           =   255
   End
   Begin VB.Label Label88 
      Caption         =   "PIB Days"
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
      Left            =   360
      TabIndex        =   156
      Top             =   4320
      Width           =   1395
   End
   Begin VB.Label Label89 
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
      Left            =   6600
      TabIndex        =   155
      Top             =   4320
      Width           =   255
   End
   Begin VB.Label Label90 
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
      Left            =   4920
      TabIndex        =   154
      Top             =   4320
      Width           =   1335
   End
   Begin VB.Label Label86 
      BackColor       =   &H8000000D&
      Height          =   855
      Left            =   0
      TabIndex        =   144
      Top             =   8040
      Width           =   11775
   End
   Begin VB.Label Label85 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Work Force"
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
      Height          =   390
      Left            =   240
      TabIndex        =   143
      Top             =   240
      Width           =   1905
   End
   Begin VB.Label Label84 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   142
      Top             =   0
      Width           =   11775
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
      Left            =   4920
      TabIndex        =   138
      Top             =   3180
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
      Left            =   6600
      TabIndex        =   137
      Top             =   3180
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
      Left            =   360
      TabIndex        =   136
      Top             =   3180
      Width           =   1185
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
      Left            =   2160
      TabIndex        =   135
      Top             =   3180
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
      Left            =   9120
      TabIndex        =   89
      Top             =   1215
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
      Left            =   9840
      TabIndex        =   88
      Top             =   1215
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
      Height          =   255
      Left            =   9120
      TabIndex        =   87
      Top             =   1590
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
      Height          =   285
      Left            =   9840
      TabIndex        =   86
      Top             =   1575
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
      Left            =   9840
      TabIndex        =   85
      Top             =   1935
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
      Left            =   9120
      TabIndex        =   84
      Top             =   1935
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
      Left            =   2160
      TabIndex        =   83
      Top             =   1575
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
      Left            =   360
      TabIndex        =   82
      Top             =   1575
      Width           =   1215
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
      Left            =   4920
      TabIndex        =   81
      Top             =   1575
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
      Left            =   6600
      TabIndex        =   80
      Top             =   1575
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
      Left            =   4920
      TabIndex        =   79
      Top             =   2790
      Width           =   1395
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
      Left            =   6600
      TabIndex        =   78
      Top             =   2790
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
      Left            =   4920
      TabIndex        =   77
      Top             =   2010
      Width           =   1185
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
      Left            =   6600
      TabIndex        =   76
      Top             =   2010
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
      Left            =   2160
      TabIndex        =   75
      Top             =   1170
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
      Left            =   360
      TabIndex        =   74
      Top             =   1170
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
      Left            =   4920
      TabIndex        =   73
      Top             =   3960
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
      Left            =   6600
      TabIndex        =   72
      Top             =   3960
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
      Left            =   360
      TabIndex        =   71
      Top             =   3960
      Width           =   1365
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
      Left            =   2160
      TabIndex        =   70
      Top             =   3960
      Width           =   255
   End
   Begin VB.Label Label24 
      Caption         =   "Rate Per Hour"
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
      Left            =   4920
      TabIndex        =   69
      Top             =   3570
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
      Left            =   6600
      TabIndex        =   68
      Top             =   3570
      Width           =   255
   End
   Begin VB.Label Label18 
      Caption         =   "Over Time Hours"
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
      Left            =   360
      TabIndex        =   67
      Top             =   3570
      Width           =   1485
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
      Left            =   2160
      TabIndex        =   66
      Top             =   3570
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
      Left            =   360
      TabIndex        =   65
      Top             =   2790
      Width           =   1185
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
      Left            =   2160
      TabIndex        =   64
      Top             =   2790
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
      Left            =   4920
      TabIndex        =   63
      Top             =   1170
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
      Left            =   6600
      TabIndex        =   62
      Top             =   1170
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
      Left            =   360
      TabIndex        =   61
      Top             =   2415
      Width           =   585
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
      Left            =   2160
      TabIndex        =   60
      Top             =   2415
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
      Left            =   2160
      TabIndex        =   59
      Top             =   2010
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
      Left            =   360
      TabIndex        =   58
      Top             =   2010
      Width           =   1365
   End
End
Attribute VB_Name = "frmEditMonthlyEntryNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  SubDeptName cboSubDept, cboDept
'''  txtRateFood.Text = Format(V_rateFoodPay, "##,##0.00")
'''  If cboDept.Text = "WET PROCESSING" Then
'''    'If CompanyID = 1 Then
'''      txtRateFood.Text = "10.00"
'''    'End If
'''  End If
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboEmpCode_Click()
If Len(cboEmpCode) = 0 Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
StrRecord = "SELECT * FROM Employee_Information WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode & "'" _
           & " AND Department='" & cboDept.Text & "' AND section='" & cboSubDept.Text & "';"
           
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  r.Close
  Call TextBoxNull
  Screen.MousePointer = vbDefault
  Exit Sub
End If
If r![WSTATUS] <> "W" Then
  r.Close
  Call TextBoxNull
  Screen.MousePointer = vbDefault
  Exit Sub
End If
txtRatePay.Text = Format(r![CurrRate], "##,##0.00")

txtRateAtten.Text = 100
txtAttenDays.Text = 0
txtAbsDays.Text = 0
txtOverTime.Text = 0
txtFoodDays.Text = 0
TxtPIBDays.Text = 0


  txtBasic.Text = Format(Round(((r![CurrRate] - VW_rateMedical) * VW_rateBasic), 0), "##,##0.00")
  
  ' txtRateAtten.Text = Format(txtAttBonus.Text, "##,##0.00")
            
            txtRateOT.Text = Format(CSng(txtBasic.Text / 104), "##,##0.000")
         
            txtRateAbs.Text = Format(CInt((r![CurrRate] - txtBasic.Text) / txtWorkDays.Text), "##,##0.000")
            
            Mysql = "SELECT RATE FROM Emp_PIB_Rate WHERE (EmployeeCode='" & cboEmpCode.Text & "');"
         
        Set R1 = New ADODB.Recordset
        R1.Open Mysql, MainConn, adOpenStatic
            If R1.EOF = False And R1.BOF = False Then
                TxtPIBRate.Text = Format(R1![Rate], "##,##0.00")
            End If
            R1.Close
            
            
'            txtRateAbs.Text = "0.000"
            txtHouseRent.Text = Format(CInt(txtBasic.Text * VW_rateHRent), "##,##0.00")
            If r![CurrRate] > 1499 Then
                txtMedical.Text = CInt(VW_rateMedical)
'                txtTransport.Text = "100.00"
                 txtTransport.Text = "0.00"
            Else
                txtMedical.Text = "0.00"
                txtTransport.Text = "0.00"
            End If
            
            txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
            If CInt(txtSpAllow.Text) > 0 Then
               txtHouseRent.Text = Format(CInt(txtHouseRent.Text) + CInt(txtSpAllow.Text), "##,##0.00")
               txtSpAllow.Text = "0.00"
            End If
            txtGrossPay.Text = txtRatePay.Text
            txtWEarned.Text = Format(CInt(txtRatePay.Text), "##,##0.00")
            txtAbsAmount.Text = "0.00"
            txtOTPay.Text = "0.00"
            txtFoodPay.Text = Format(CInt(txtFoodDays.Text * CSng(txtRateFood.Text)), "##,##0.00")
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

'txtBasic.Text = Format(r![BASIC], "##,##0.00")
'txtHouseRent.Text = Format(r![HouseRent], "##,##0.00")
'txtMedical.Text = Format(r![Medical], "##,##0.00")
'txtTransport.Text = Format(r![Transport], "##,##0.00")
'txtSpAllow.Text = Format(r![SpAllow], "##,##0.00")
'txtGrossPay.Text = Format(r![RatePay], "##,##0.00")
'txtWEarned.Text = Format(r![WEarned], "##,##0.00")
'txtOTPay.Text = Format(r![OTPay], "##,##0.00")

'If r![OTPay] > 0 And r![OTHours] > 0 Then
'  txtRateOT.Text = Format(r![OTPay] / r![OTHours], "##,##0.000")
'Else
'  txtRateOT.Text = Format((txtBasic.Text / 104), "##,##0.000")
'End If
'
'If r![PIB] > 0 And r![PIB_Days] > 0 Then
'  TxtPIBRate.Text = Format(r![PIB] / r![PIB_Days], "##,##0.000")
'Else
'  TxtPIBRate.Text = "0.00"
'End If
'
'txtFoodPay.Text = Format(r![FoodPay], "##,##0.00")
'If r![AbsAmount] > 0 And r![AbsentDay] > 0 Then
'  txtRateAbs.Text = Format(r![AbsAmount] / r![AbsentDay], "##,##0.000")
'Else
'  'txtRateAbs.Text = "0.000"
'  txtRateAbs.Text = Format(((r![Medical] + r![HouseRent]) / txtWorkDays.Text), "##,##0.000")
'End If
'txtFoodAllow.Text = Format(r![FoodAllow], "##,##0.00")
'txtAttenBonus.Text = Format(r![AttenBonus], "##,##0.00")
'txtFrac.Text = Format(r![FracPay], "##,##0.00")
'txtTrAllow.Text = Format(r![TransAllow], "##,##0.00")
'txtDinAllow.Text = Format(r![DinnerAllow], "##,##0.00")
'txtOthers.Text = Format(r![OthersE], "##,##0.00")
'txtAbsAmount.Text = Format(r![AbsAmount], "##,##0.00")
'TxtPIB.Text = Format(r![PIB], "##,##0.00")
'txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'txtTransportD.Text = Format(r![TransportD], "##,##0.00")
'txtSubs.Text = Format(r![Subs], "##,##0.00")
'txtLoan.Text = Format(r![Loan], "##,##0.00")
'txtInterest.Text = Format(r![Interest], "##,##0.00")
'txtOthersD.Text = Format(r![OthersD], "##,##0.00")
'txtFracD.Text = Format(r![FracPayD], "##0")
'txtNetPay.Text = Format(r![NetPayTK], "##,##0.00")
'txtGrossPayD.Text = Format(r![GrossPayD], "$##,##0.00")
'If r![GrossPayD] <> 0 Then
'  txtRateD.Text = Format(Round(txtGrossPay.Text / txtGrossPayD.Text), "$##,##0.00")
'Else
'  txtRateD.Text = "$0.00"
'End If
'txtCasual.Text = r![CasLeaveDay]
'txtLeaveMedical.Text = r![MedLeaveDay]
'txtEarned.Text = r![EarLeaveDay]
'If r![HeldUp] = True Then optHeldYes.Value = True Else optHeldNo.Value = True
r.Close

StrRecord = "SELECT Name,MLeave,MLeft,FracPay FROM Employee_Information WHERE ComID=" & CompanyID & "AND EmployeeCode='" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtEmpName.Text = " " & r![Name]
  If r![MLeave] = True Then optLVYes.Value = True Else optLVNo.Value = True
  If r![MLeft] = True Then optLeftYes.Value = True Else optLeftNo.Value = True
End If
r.Close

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

Private Sub cboMonthName_Click()
    txtWorkDays.Text = fncTotalDay(cboMonthName.ListIndex + 1)
End Sub

Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
  txtRateFood.Text = Format(V_rateFoodPay, "##,##0.00")
  
  
  
  Set r = New ADODB.Recordset
        Mysql = "Select FoodAmt,AttnBonusA,AttnBonusB,AttnBonussign,ExtraFoodAmt From FoodAttendRate Where ComID = " & CompanyID & " And Department = '" & cboDept.Text & "' And SubDept = '" & cboSubDept.Text & "' AND WSTATUS='W'"
        r.Open Mysql, MainConn, adOpenDynamic, adLockPessimistic
        If r.EOF = False And r.BOF = False Then

            txtRateFood.Text = r![FoodAmt]
            
            
            
            
        End If
    Set r = Nothing
  
'  If cboDept.Text = "WET PROCESSING" And cboSubDept.Text <> "UNIT-4" Then
'    txtRateFood.Text = "10.00"
'  End If






End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_LostFocus()

  If Len(cboSubDept) = 0 Then Exit Sub
  
  
   If optMaternityPayment.Value = True Then
   
    Set r = New ADODB.Recordset
  
      StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
          & " AND ([Section]='" & cboSubDept.Text & "')  AND (MLeft = 0) AND (WStatus = 'W'));"
        r.Open StrRecord, MainConn, adOpenStatic
        
        If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboEmpCode.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
        End If
        
        r.Close
    Set r = Nothing
    Exit Sub
    
     End If
    

'    If boJRMgt = True And boSRMgt = True Then
'        EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
'    ElseIf boJRMgt = True Then
'        EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
'    Else
'        If Mid(cboDept.Text, 1, 5) = "STAFF" Then
'            EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
'        Else
            EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
'        End If
'    End If
End Sub
Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub
Private Sub cmdDelete_Click()
        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
        DeleteRow = 1
If Len(cboEmpCode.Text) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If
If Len(txtNetPay.Text) = 0 Then
  MsgBox "Record not fount to Delete", vbInformation, cnstMsgInfo
  Exit Sub
End If

If MsgBox("Are you sure to Delete this Record Permanently", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON Insert Into Salary_And_Wages_DelEdit Select ComID,EmployeeCode,[Month],[Year],RatePay,AttenDays,MonthRate,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,Paid,HeldUp,DeptName,SubDeptName,WorkDays,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,PIB_Days,PIB,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,Signot," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE(),  EntryStatus FROM Salary_And_Wages WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "'" _
    & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Salary_And_Wages WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "'" _
    & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"
MainComm.Execute

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

Screen.MousePointer = vbDefault
MsgBox "Successfully Deleted", vbInformation, cnstMsgInfo

Call TextBoxNull
cboEmpCode.SetFocus

End Sub
Private Sub cmdRefresh_Click()
  Call TextBoxNull
  cboEmpCode.SetFocus
End Sub
Private Sub cmdSave_Click()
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
    If CSng(txtAttenDays.Text) + CSng(txtAbsDays.Text) > CSng(txtWorkDays.Text) Then
        MsgBox "Days of Attend must be equal or less than Total Working Days", vbInformation, cnstMsgInfo
        txtAbsDays.SetFocus
    Exit Sub
    End If
    If CInt(txtNetPay.Text) < 0 Then
        MsgBox "Net Payment must be 'grather' or 'equal' than '0'", vbCritical, cnstMsgInfo
        txtAttenDays.SetFocus
    Exit Sub
    End If

    Set r = New Recordset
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
    Set r = Nothing

    If MsgBox("Are you sure you want to Update this Record", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    If CInt(txtFracD.Text) < 0 Then txtFracD.Text = "0"
    txtFracD.Refresh
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
    txtNetPay.Refresh

'    If CDbl(txtNetPay.Text) < 500 Then
'        NoteCounting CInt(txtNetPay.Text) - (CInt(txtFracD.Text)), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
'    Else
'        NoteCounting CInt(txtNetPay.Text) - (CInt(txtFracD.Text) + cnstStamp), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
'    End If
    If CDbl(txtNetPay.Text) < 1000 Then
        NoteCounting CInt(txtNetPay.Text), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
    Else
        NoteCounting CInt(txtNetPay.Text) - cnstStamp, V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    DeleteRow = 2
    MainConn.BeginTrans
    
            MainComm.CommandText = "SET NOCOUNT ON  Insert Into Salary_And_Wages_DelEdit Select ComID,EmployeeCode,[Month],[Year],RatePay,AttenDays,MonthRate,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,Paid,HeldUp,DeptName,SubDeptName,WorkDays,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,PIB_Days, PIB, FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,Signot," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE(),  EntryStatus from Salary_And_Wages WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "')" _
            & " AND ([Month]='" & cboMonthName.Text & "') AND ([Year]='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
            MainComm.Execute
        If CDbl(txtNetPay.Text) < 500 Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET AttenDays=" & CSng(txtAttenDays.Text) & ",OTHours=" & CSng(txtOverTime.Text) & ",FoodDays=" & CByte(txtFoodDays.Text) & "," _
                & " AbsentDay=" & CSng(txtAbsDays.Text) & ",Basic=" & CInt(txtBasic.Text) & ",HouseRent=" & CInt(txtHouseRent.Text) & ",Medical=" & CInt(txtMedical.Text) & ",Transport=" & CInt(txtTransport.Text) & "," _
                & " SpAllow=" & CInt(txtSpAllow.Text) & ",WEarned=" & CInt(txtWEarned.Text) & ",OTPay=" & CInt(txtOTPay.Text) & ",FoodPay=" & CInt(txtFoodPay.Text) & ",AttenBonus=" & CInt(txtAttenBonus.Text) & "," _
                & " OthersE=" & CInt(txtOthers.Text) & ",AbsAmount=" & CInt(txtAbsAmount.Text) & ",PIB_Days=" & CInt(TxtPIBDays.Text) & ",PIB=" & CInt(TxtPIB.Text) & ",TransportD=" & CInt(txtTransportD.Text) & ",FoodAllow=" & CInt(txtFoodAllow.Text) & ",Subs=" & CInt(txtSubs.Text) & "," _
                & " Cont=" & CInt(txtSubs.Text) & ",Loan=" & CInt(txtLoan.Text) & ",Interest=" & CInt(txtInterest.Text) & ",OthersD=" & CInt(txtOthersD.Text) & ",NetPayTK=" & CInt(txtNetPay.Text) & "," _
                & " GrossPayD=" & CSng(txtGrossPayD.Text) & ",OneT=" & V_OneT & ",FiveH=" & V_FiveH & ",OneH=" & V_OneH & ",Fifty=" & V_Fifty & ",Twenty=" & V_Twenty & ",Ten=" & V_Ten & ",Five=" & V_Five & ",Two=" & V_Two & ",One=" & V_One & "," _
                & " CasLeaveDay=" & CSng(txtCasual.Text) & ",MedLeaveDay=" & CSng(txtLeaveMedical.Text) & ",EarLeaveDay=" & CSng(txtEarned.Text) & ",HeldUp=" & TypeHeldUp & ",FracPay=" & CInt(txtFrac.Text) & "," _
                & " FracPayD=" & CInt(txtFracD.Text) & ",TransAllow=" & CInt(txtTrAllow.Text) & ",DinnerAllow=" & CInt(txtDinAllow.Text) & ",DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "')" _
                & " AND ([Month]='" & cboMonthName.Text & "') AND ([Year]='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
        Else
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET AttenDays=" & CSng(txtAttenDays.Text) & ",OTHours=" & CSng(txtOverTime.Text) & ",FoodDays=" & CByte(txtFoodDays.Text) & "," _
                & " AbsentDay=" & CSng(txtAbsDays.Text) & ",Basic=" & CInt(txtBasic.Text) & ",HouseRent=" & CInt(txtHouseRent.Text) & ",Medical=" & CInt(txtMedical.Text) & ",Transport=" & CInt(txtTransport.Text) & "," _
                & " SpAllow=" & CInt(txtSpAllow.Text) & ",WEarned=" & CInt(txtWEarned.Text) & ",OTPay=" & CInt(txtOTPay.Text) & ",FoodPay=" & CInt(txtFoodPay.Text) & ",AttenBonus=" & CInt(txtAttenBonus.Text) & "," _
                & " OthersE=" & CInt(txtOthers.Text) & ",AbsAmount=" & CInt(txtAbsAmount.Text) & ",PIB_Days=" & CInt(TxtPIBDays.Text) & ",PIB=" & CInt(TxtPIB.Text) & ",TransportD=" & CInt(txtTransportD.Text) & ",FoodAllow=" & CInt(txtFoodAllow.Text) & ",Subs=" & CInt(txtSubs.Text) & "," _
                & " Cont=" & CInt(txtSubs.Text) & ",Loan=" & CInt(txtLoan.Text) & ",Interest=" & CInt(txtInterest.Text) & ",OthersD=" & CInt(txtOthersD.Text) & ",NetPayTK=" & CInt(txtNetPay.Text) & "," _
                & " GrossPayD=" & CSng(txtGrossPayD.Text) & ",OneT=" & V_OneT & ",FiveH=" & V_FiveH & ",OneH=" & V_OneH & ",Fifty=" & V_Fifty & ",Twenty=" & V_Twenty & ",Ten=" & V_Ten & ",Five=" & V_Five & ",Two=" & V_Two & ",One=" & V_One & "," _
                & " CasLeaveDay=" & CSng(txtCasual.Text) & ",MedLeaveDay=" & CSng(txtLeaveMedical.Text) & ",EarLeaveDay=" & CSng(txtEarned.Text) & ",HeldUp=" & TypeHeldUp & ",FracPay=" & CInt(txtFrac.Text) & "," _
                & " FracPayD=" & CInt(txtFracD.Text) & ",TransAllow=" & CInt(txtTrAllow.Text) & ",DinnerAllow=" & CInt(txtDinAllow.Text) & ", Stamp=" & cnstStamp & ",DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE()  WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "')" _
                & " AND ([Month]='" & cboMonthName.Text & "') AND ([Year]='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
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

Screen.MousePointer = vbDefault
MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

Call TextBoxNull
cboEmpCode.SetFocus

End Sub
Private Sub Form_Load()

'Me.Height = 7020
'Me.width = 11940
'Me.Left = 0
'Me.Top = 0
a = 0
MDIfrmMain.lblCaption.Caption = Me.Caption
Top = (frmEditMonthlyEntry.Height - Height) / 2
  Left = (frmEditMonthlyEntry.width - width) / 2 + 1600
  
 Set r = New ADODB.Recordset
StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r![Editstatus] = 1 Then
  cmdSave.Enabled = True
  Else
   cmdSave.Enabled = False
End If
If r![DelStatus] = 1 Then
  cmdDelete.Enabled = True
  Else
   cmdDelete.Enabled = False
End If
   r.Close
   
DeptName cboDept
prcMonthName cboMonthName
cboMonthName.Text = MonthName(Month(DateAdd("M", -1, Date)))
txtWorkDays.Text = fncTotalDay(cboMonthName.ListIndex + 1)

Set r = New ADODB.Recordset
StrRecord = "SELECT BasicM,HRentM,FoodPayM,PFund,PFundM FROM Company_Information WHERE ID=" & CompanyID & ";"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  If r![BasicM] = 0 Then
    txtBasic.Locked = True
    txtBasic.BackColor = &H8000000F
  Else
    txtBasic.Locked = False
    txtBasic.BackColor = &H80000016
  End If
  If r![HRentM] = 0 Then
    txtHouseRent.Locked = True
    txtHouseRent.BackColor = &H8000000F
  Else
    txtHouseRent.Locked = False
    txtHouseRent.BackColor = &H80000016
  End If
  If r![PFundM] = 0 Then
    txtSubs.Locked = True
    txtSubs.BackColor = &H8000000F
  Else
    txtSubs.Locked = False
    txtSubs.BackColor = &H80000016
  End If
  If r![FoodPayM] = 0 Then
    txtFoodPay.Locked = True
    txtFoodPay.BackColor = &H8000000F
  Else
    txtFoodPay.Locked = False
    txtFoodPay.BackColor = &H80000016
  End If
End If
r.Close
Set r = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEditMonthlyEntry = Nothing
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


On Error Resume Next
    If Len(txtAbsDays) > 31 Then
        
            MsgBox "Days of absent must be less than Total Working Days", vbInformation, cnstMsgInfo
            txtAbsDays.SetFocus
        Exit Sub
    End If
    txtAbsAmount.Text = Format(txtRateAbs.Text * txtAbsDays, "##,##0.00")
    txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'    txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0






'  If Len(txtAbsDays) = 0 Then txtAbsDays.Text = "0"
'  txtAbsAmount.Text = "0.00"
''  On Error Resume Next
''  txtAbsAmount.Text = Format((CSng(txtAbsDays.Text) * CCur(txtRateAbs.Text)), "##,##0.00")
''  txtWEarned.Text = Format(WagesEarned, "##,##0.00")
''  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
''  txtFracD.Text = Format((NetPayment - cnstStamp) Mod 100, "##,##0")
''  txtNetPay.Text = Format(NetPayment, "##,##0.00")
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
  If Len(txtAttenBonus) <> 0 Then txtAttenBonus.Text = Format(txtAttenBonus.Text, "##,##0.00") Else txtAttenBonus.Text = "0.00"
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'  txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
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
    If Len(txtAttenDays) <> 0 Then
        If CSng(txtAttenDays.Text) > CSng(txtWorkDays.Text) Then
            MsgBox "Days of Attend must be equal or less than Total Working Days", vbInformation, cnstMsgInfo
            txtAttenDays.SetFocus
        Exit Sub
        End If
    Else
        txtAttenDays.Text = "0"
    End If
    txtWEarned.Text = Format(WagesEarned, "##,##0.00")
    txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'    txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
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
  If Len(txtBasic) <> 0 Then txtBasic.Text = Format(txtBasic, "##,##0.00") Else txtBasic.Text = "0.00"
  If Len(txtRatePay) <> 0 Then txtSpAllow.Text = Format(CCur(txtRatePay) - SpecialAllow, "##,##0.00")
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
  If Len(txtCasual) = 0 Then txtCasual.Text = "0"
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
  If Len(txtEarned) = 0 Then txtEarned.Text = "0"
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
  If Len(txtFoodAllow) <> 0 Then txtFoodAllow.Text = Format(txtFoodAllow.Text, "##,##0.00") Else txtFoodAllow.Text = "0.00"
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
 a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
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
  txtFoodPay.Text = Format((CSng(txtFoodDays.Text) * CCur(txtRateFood.Text)), "##,##0.00")
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'  txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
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
  If Len(txtFoodPay) <> 0 Then txtFoodPay.Text = Format(txtFoodPay, "##,##0.00") Else txtFoodPay.Text = "0.00"
  If Len(txtRatePay) <> 0 Then txtSpAllow.Text = Format(CCur(txtRatePay) - SpecialAllow, "##,##0.00")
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
Private Sub txtFracD_GotFocus()
'  SendKeys "{Home}+{End}"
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
If Len(txtHouseRent) <> 0 Then
  txtHouseRent.Text = Format(txtHouseRent, "##,##0.00")
Else
  txtHouseRent.Text = "0.00"
End If
If Len(txtRatePay) <> 0 Then
  txtSpAllow.Text = Format(CCur(txtRatePay) - SpecialAllow, "##,##0.00")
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
  If Len(txtInterest) <> 0 Then txtInterest.Text = Format(txtInterest.Text, "##,##0.00") Else txtInterest.Text = "0.00"
'  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'  txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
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
  If Len(txtLeaveMedical) = 0 Then txtLeaveMedical.Text = "0"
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
  If Len(txtLoan) <> 0 Then txtLoan.Text = Format(txtLoan.Text, "##,##0.00") Else txtLoan.Text = "0.00"
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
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
  If Len(txtMedical) <> 0 Then txtMedical.Text = Format(txtMedical, "##,##0.00") Else txtMedical.Text = "0.00"
  If Len(txtRatePay) <> 0 Then txtSpAllow.Text = Format(CCur(txtRatePay) - SpecialAllow, "##,##0.00")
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
  If Len(txtOthers) <> 0 Then txtOthers.Text = Format(txtOthers.Text, "##,##0.00") Else txtOthers.Text = "0.00"
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'  txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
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
  If Len(txtOthersD) <> 0 Then txtOthersD.Text = Format(txtOthersD.Text, "##,##0.00") Else txtOthersD.Text = "0.00"
'  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'  txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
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
  If Len(txtOverTime) = 0 Then
    txtOverTime.Text = "0"
  Else
    If Val(txtOverTime.Text) > 200 Then
      If MsgBox("Overtime shows excess, Continue...", vbCritical + vbYesNo + vbDefaultButton2, cnstMsgInfo) = vbNo Then
        txtOverTime.SetFocus
        Exit Sub
      End If
    End If
  End If
  txtOTPay.Text = Format(CInt(CSng(txtOverTime.Text) * txtRateOT.Text), "##,##0.00")
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'  txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub TxtPIB_LostFocus()
  If TxtPIB.Text <> "" Then
    TxtPIB.Text = Format(TxtPIB.Text, "##,##0.00")
  Else
    TxtPIB.Text = "0.00"
  End If
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
End Sub

Private Sub txtRateAbs_GotFocus()
  SendKeys "{Home}+{End}"
End Sub

Private Sub txtRateAbs_LostFocus()
TxtPIB.Text = Format(CCur(TxtPIBDays.Text) / CCur(TxtPIBRate.Text), "$##,##0.00")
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
If Len(txtRateD) <> 0 Then
  txtRateD.Text = Format(txtRateD.Text, "##0.00")
 Else
  txtRateD.Text = "0.00"
End If
If CCur(txtRateD) > 0 Then
  If Len(txtGrossPay) = 0 Then
    txtGrossPay.Text = "0"
  End If
  txtGrossPayD.Text = Format(CCur(txtGrossPay.Text) / CCur(txtRateD.Text), "$##,##0.00")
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
  If Len(txtSubs) <> 0 Then txtSubs.Text = Format(txtSubs.Text, "##,##0.00") Else txtSubs.Text = "0.00"
'  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'  txtNetPay.Text = Format(NetPayment, "##,##0.00")
a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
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
'txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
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
  If Len(txtTransport) <> 0 Then txtTransport.Text = Format(txtTransport.Text, "##,##0.00") Else txtTransport.Text = "0.00"
  If Len(txtRatePay) <> 0 Then txtSpAllow.Text = Format(CCur(txtRatePay) - SpecialAllow, "##,##0.00")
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
  If Len(txtTransportD) <> 0 Then txtTransportD.Text = Format(txtTransportD.Text, "##,##0.00") Else txtTransportD.Text = "0.00"
'  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'  txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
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
  Dim fWagesEarned As Integer, fabs As Integer, fOverTime As Integer, fFoodPay As Integer, fFoodAllow As Integer, fAttenBonus As Integer, fFraction As Integer, fTrAllow As Integer, fDinAllow As Integer, fOthers As Integer, fPIB As Integer

  If Len(txtWEarned) <> 0 Then fWagesEarned = CInt(txtWEarned.Text) Else fWagesEarned = 0#
  If Len(txtOTPay) <> 0 Then fOverTime = CInt(txtOTPay.Text) Else fOverTime = 0#
  If Len(txtFoodPay) <> 0 Then fFoodPay = CInt(txtFoodPay.Text) Else fFoodPay = 0#
  If Len(txtFoodAllow.Text) <> 0 Then fFoodAllow = CInt(txtFoodAllow.Text) Else fFoodAllow = 0#
  If Len(txtAttenBonus) <> 0 Then fAttenBonus = CInt(txtAttenBonus.Text) Else fAttenBonus = 0#
  If Len(txtFrac) <> 0 Then fFraction = CInt(txtFrac.Text) Else fFraction = 0#
  If Len(txtTrAllow) <> 0 Then fTrAllow = CInt(txtTrAllow.Text) Else fTrAllow = 0#
  If Len(txtDinAllow) <> 0 Then fDinAllow = CInt(txtDinAllow.Text) Else fDinAllow = 0#
  If Len(txtOthers) <> 0 Then fOthers = CInt(txtOthers.Text) Else fOthers = 0#
  If Len(txtAbsAmount) <> 0 Then fabs = CInt(txtAbsAmount) Else fabs = 0#
  If Len(TxtPIB) <> 0 Then fPIB = CInt(TxtPIB) Else fPIB = 0#
  
  TotalAmount = fabs + fWagesEarned + fOverTime + fFoodPay + fFoodAllow + fAttenBonus + fFraction + fTrAllow + fDinAllow + fOthers + fPIB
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
  If a = 1 Then
  NetPayment = fTotalAmount - (fTransportD + fSubscription + fLoan + fInterest + fOthersD)
  'NetPayment = fTotalAmount - (fAbsAmountD + fTransportD + fSubscription + fLoan + fInterest + fOthersD)
  Else
  NetPayment = fTotalAmount - (fTransportD + fSubscription + fLoan + fInterest + fFractionD + fOthersD)
  'NetPayment = fTotalAmount - (fAbsAmountD + fTransportD + fSubscription + fLoan + fInterest + fFractionD + fOthersD)
  End If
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
  txtRateAtten.Text = ""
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
  TxtPIBDays.Text = ""
  TxtPIBRate.Text = ""
  TxtPIB.Text = ""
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

Private Function FractionD() As Long
    Dim NetValue As Long
    NetValue = NetPayment
    If NetValue < 500 Then
        FractionD = Format((NetValue) Mod 50, "##,##0")
    Else
        FractionD = Format((NetValue - cnstStamp) Mod 50, "##,##0")
    End If
End Function


