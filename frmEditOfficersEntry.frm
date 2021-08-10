VERSION 5.00
Begin VB.Form frmEditOfficersEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8606
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   11310
   ControlBox      =   0   'False
   Icon            =   "frmEditOfficersEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8606
   ScaleWidth      =   11310
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtDesigAddi 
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
      Left            =   4446
      Locked          =   -1  'True
      TabIndex        =   173
      Top             =   2704
      Visible         =   0   'False
      Width           =   273
   End
   Begin VB.TextBox txtDesig 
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
      Left            =   4446
      Locked          =   -1  'True
      TabIndex        =   172
      Top             =   2340
      Visible         =   0   'False
      Width           =   273
   End
   Begin VB.TextBox txtAccNo 
      Alignment       =   2  'Center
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
      Height          =   286
      Left            =   8918
      Locked          =   -1  'True
      TabIndex        =   170
      Top             =   1014
      Width           =   2210
   End
   Begin VB.TextBox txtFrac 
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
      Left            =   9450
      Locked          =   -1  'True
      TabIndex        =   34
      Top             =   4992
      Width           =   1095
   End
   Begin VB.CheckBox chkFraction 
      Caption         =   "Fraction Addition"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   9480
      TabIndex        =   169
      Top             =   4550
      Width           =   1035
   End
   Begin VB.Frame Frame11 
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
      Height          =   2295
      Left            =   6285
      TabIndex        =   156
      Top             =   5370
      Width           =   3090
      Begin VB.TextBox txtFracD 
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
         TabIndex        =   32
         Top             =   1590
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
         TabIndex        =   31
         Top             =   1260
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
         TabIndex        =   30
         Top             =   930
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
         TabIndex        =   29
         Top             =   600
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
         TabIndex        =   33
         Top             =   1920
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
         Locked          =   -1  'True
         TabIndex        =   28
         Top             =   270
         Width           =   1215
      End
      Begin VB.Label Label105 
         Caption         =   "Fraction Adjust."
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
         TabIndex        =   168
         Top             =   1590
         Width           =   1365
      End
      Begin VB.Label Label106 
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
         TabIndex        =   167
         Top             =   1590
         Width           =   255
      End
      Begin VB.Label Label107 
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
         TabIndex        =   166
         Top             =   1260
         Width           =   1335
      End
      Begin VB.Label Label108 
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
         TabIndex        =   165
         Top             =   1260
         Width           =   255
      End
      Begin VB.Label Label109 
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
         TabIndex        =   164
         Top             =   930
         Width           =   855
      End
      Begin VB.Label Label110 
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
         TabIndex        =   163
         Top             =   930
         Width           =   255
      End
      Begin VB.Label Label111 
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
         TabIndex        =   162
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label112 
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
         TabIndex        =   161
         Top             =   600
         Width           =   255
      End
      Begin VB.Label Label113 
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
         TabIndex        =   160
         Top             =   1920
         Width           =   1335
      End
      Begin VB.Label Label114 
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
         TabIndex        =   159
         Top             =   1920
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
         TabIndex        =   158
         Top             =   270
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
         TabIndex        =   157
         Top             =   270
         Width           =   975
      End
   End
   Begin VB.Frame Frame12 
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
      Height          =   2295
      Left            =   180
      TabIndex        =   131
      Top             =   5370
      Width           =   6135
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
         TabIndex        =   27
         Top             =   1920
         Width           =   1215
      End
      Begin VB.TextBox txtTransPay 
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
         Top             =   1590
         Width           =   1215
      End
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   21
         Top             =   1920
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   19
         Top             =   1260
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
         Left            =   4680
         TabIndex        =   24
         Top             =   930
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
         Left            =   4680
         TabIndex        =   25
         Top             =   1260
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
         TabIndex        =   23
         Top             =   600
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   17
         Top             =   600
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   930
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
         TabIndex        =   26
         Top             =   1590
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   4680
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   270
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
         TabIndex        =   16
         Top             =   270
         Width           =   1215
      End
      Begin VB.Label Label117 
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
         TabIndex        =   155
         Top             =   1920
         Width           =   255
      End
      Begin VB.Label Label118 
         Caption         =   "Total Earnings"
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
         TabIndex        =   154
         Top             =   1920
         Width           =   1215
      End
      Begin VB.Label Label119 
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
         TabIndex        =   153
         Top             =   1260
         Width           =   255
      End
      Begin VB.Label Label120 
         Caption         =   "Conv. Allow"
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
         TabIndex        =   152
         Top             =   1260
         Width           =   1065
      End
      Begin VB.Label Label121 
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
         TabIndex        =   151
         Top             =   930
         Width           =   255
      End
      Begin VB.Label Label122 
         Caption         =   "Dinner Allow"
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
         TabIndex        =   150
         Top             =   930
         Width           =   1155
      End
      Begin VB.Label Label123 
         Caption         =   "Transport Pay"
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
         TabIndex        =   149
         Top             =   1590
         Width           =   1335
      End
      Begin VB.Label Label124 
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
         TabIndex        =   148
         Top             =   1590
         Width           =   255
      End
      Begin VB.Label Label125 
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
         Left            =   120
         TabIndex        =   147
         Top             =   1920
         Width           =   1335
      End
      Begin VB.Label Label126 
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
         TabIndex        =   146
         Top             =   1920
         Width           =   255
      End
      Begin VB.Label Label127 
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
         TabIndex        =   145
         Top             =   1260
         Width           =   255
      End
      Begin VB.Label Label128 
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
         TabIndex        =   144
         Top             =   1260
         Width           =   1335
      End
      Begin VB.Label Label129 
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
         TabIndex        =   143
         Top             =   600
         Width           =   1275
      End
      Begin VB.Label Label130 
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
         TabIndex        =   142
         Top             =   600
         Width           =   255
      End
      Begin VB.Label Label131 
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
         TabIndex        =   141
         Top             =   600
         Width           =   255
      End
      Begin VB.Label Label132 
         Caption         =   "Extra Days Pay"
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
         TabIndex        =   140
         Top             =   600
         Width           =   1305
      End
      Begin VB.Label Label133 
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
         Left            =   120
         TabIndex        =   139
         Top             =   930
         Width           =   1215
      End
      Begin VB.Label Label134 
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
         TabIndex        =   138
         Top             =   930
         Width           =   255
      End
      Begin VB.Label Label135 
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
         TabIndex        =   137
         Top             =   1590
         Width           =   1335
      End
      Begin VB.Label Label136 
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
         TabIndex        =   136
         Top             =   1590
         Width           =   255
      End
      Begin VB.Label Label137 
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
         TabIndex        =   135
         Top             =   270
         Width           =   1095
      End
      Begin VB.Label Label138 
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
         TabIndex        =   134
         Top             =   270
         Width           =   255
      End
      Begin VB.Label Label139 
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
         TabIndex        =   133
         Top             =   270
         Width           =   255
      End
      Begin VB.Label Label140 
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
         Left            =   120
         TabIndex        =   132
         Top             =   270
         Width           =   1215
      End
   End
   Begin VB.Frame Frame13 
      Height          =   2295
      Left            =   9345
      TabIndex        =   127
      Top             =   5370
      Width           =   1650
      Begin VB.TextBox txtNetPay 
         Alignment       =   2  'Center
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
         Left            =   150
         Locked          =   -1  'True
         TabIndex        =   35
         Top             =   510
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
         Left            =   150
         Locked          =   -1  'True
         TabIndex        =   36
         Top             =   1185
         Width           =   1335
      End
      Begin VB.TextBox txtGrossPayD 
         Alignment       =   2  'Center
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
         Left            =   150
         Locked          =   -1  'True
         TabIndex        =   37
         Top             =   1860
         Width           =   1335
      End
      Begin VB.Label Label141 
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
         Left            =   150
         TabIndex        =   130
         Top             =   210
         Width           =   1215
      End
      Begin VB.Label Label142 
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
         Left            =   150
         TabIndex        =   129
         Top             =   945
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
         Left            =   150
         TabIndex        =   128
         Top             =   1560
         Width           =   1215
      End
   End
   Begin VB.Frame Frame10 
      Caption         =   "Pay Structure"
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
      Height          =   871
      Left            =   180
      TabIndex        =   118
      Top             =   4470
      Width           =   8550
      Begin VB.TextBox txtGrossPay 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   510
         Width           =   1275
      End
      Begin VB.TextBox txtSpAllow 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Height          =   285
         Left            =   7150
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   510
         Width           =   1248
      End
      Begin VB.TextBox txtTransport 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Left            =   5910
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   510
         Width           =   1245
      End
      Begin VB.TextBox txtMedical 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         TabIndex        =   12
         Top             =   510
         Width           =   1245
      End
      Begin VB.TextBox txtHouseRent 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Height          =   285
         Left            =   3445
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   510
         Width           =   1245
      End
      Begin VB.TextBox txtBasic 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Height          =   285
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   240
         Width           =   1275
      End
      Begin VB.Label Label100 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   286
         Left            =   7150
         TabIndex        =   123
         Top             =   234
         Width           =   1248
      End
      Begin VB.Label Label101 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   286
         Left            =   5915
         TabIndex        =   122
         Top             =   234
         Width           =   1248
      End
      Begin VB.Label Label2 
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
         Left            =   1800
         TabIndex        =   126
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label1 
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
         Left            =   450
         TabIndex        =   125
         Top             =   510
         Width           =   885
      End
      Begin VB.Label Label99 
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
         Left            =   1800
         TabIndex        =   124
         Top             =   510
         Width           =   255
      End
      Begin VB.Label Label102 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   4680
         TabIndex        =   121
         Top             =   240
         Width           =   1245
      End
      Begin VB.Label Label103 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   3450
         TabIndex        =   120
         Top             =   240
         Width           =   1245
      End
      Begin VB.Label Label104 
         Caption         =   "Basic Pay"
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
         Left            =   450
         TabIndex        =   119
         Top             =   240
         Width           =   885
      End
   End
   Begin VB.TextBox txtTransDay 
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
      Left            =   2250
      TabIndex        =   8
      Top             =   3780
      Width           =   2175
   End
   Begin VB.TextBox txtRateTrans 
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
      Height          =   300
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   113
      Top             =   3780
      Width           =   2055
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
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   108
      Top             =   4155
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
      Left            =   2250
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   4155
      Width           =   2175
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
      Left            =   10020
      TabIndex        =   41
      Top             =   8040
      Width           =   975
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Update"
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
      Left            =   8760
      TabIndex        =   38
      Top             =   8040
      Width           =   1095
   End
   Begin VB.CommandButton cmdRefresh 
      BackColor       =   &H00C0C000&
      Caption         =   "&Refresh"
      Enabled         =   0   'False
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
      Left            =   7530
      TabIndex        =   39
      Top             =   8040
      Width           =   1095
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
      Left            =   6390
      TabIndex        =   40
      Top             =   8040
      Width           =   975
   End
   Begin VB.TextBox txtRateAbs 
      Alignment       =   2  'Center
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
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   100
      Top             =   2715
      Width           =   2055
   End
   Begin VB.TextBox txtAbsDays 
      Alignment       =   2  'Center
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
      Height          =   300
      Left            =   2250
      TabIndex        =   5
      Top             =   2715
      Width           =   2175
   End
   Begin VB.Frame Frame7 
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   9900
      TabIndex        =   99
      Top             =   2080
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
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   0
         TabIndex        =   46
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
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   645
         TabIndex        =   47
         Top             =   100
         UseMaskColor    =   -1  'True
         Width           =   615
      End
   End
   Begin VB.Frame Frame6 
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   9900
      TabIndex        =   98
      Top             =   1729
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
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   645
         TabIndex        =   45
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
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   0
         TabIndex        =   44
         Top             =   120
         Width           =   615
      End
   End
   Begin VB.Frame Frame5 
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   9900
      TabIndex        =   97
      Top             =   1365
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
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   645
         TabIndex        =   43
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
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   0
         TabIndex        =   42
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
      Left            =   8940
      TabIndex        =   57
      Top             =   2574
      Width           =   2070
      Begin VB.TextBox txtEarned 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1210
         TabIndex        =   50
         Top             =   1380
         Width           =   615
      End
      Begin VB.TextBox txtCasual 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1210
         TabIndex        =   48
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtLeaveMedical 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1210
         TabIndex        =   49
         Top             =   990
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
         TabIndex        =   64
         Top             =   320
         Width           =   615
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
         TabIndex        =   63
         Top             =   600
         Width           =   615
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
         TabIndex        =   62
         Top             =   600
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
         TabIndex        =   61
         Top             =   990
         Width           =   735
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
         TabIndex        =   60
         Top             =   990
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
         TabIndex        =   59
         Top             =   1380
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
         TabIndex        =   58
         Top             =   1380
         Width           =   255
      End
   End
   Begin VB.TextBox txtEmpName 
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
      Height          =   315
      Left            =   2250
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   56
      Top             =   1950
      Width           =   6495
   End
   Begin VB.TextBox txtWorkDays 
      Alignment       =   2  'Center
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
      Height          =   315
      Left            =   6690
      Locked          =   -1  'True
      MaxLength       =   2
      TabIndex        =   55
      Top             =   840
      Width           =   2055
   End
   Begin VB.TextBox txtAttenDays 
      Alignment       =   2  'Center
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
      Height          =   300
      Left            =   2250
      TabIndex        =   4
      Top             =   2340
      Width           =   2175
   End
   Begin VB.TextBox txtOverTime 
      Alignment       =   2  'Center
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
      Height          =   300
      Left            =   2250
      TabIndex        =   6
      Top             =   3075
      Width           =   2175
   End
   Begin VB.TextBox txtRateOT 
      Alignment       =   2  'Center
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
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   54
      Top             =   3075
      Width           =   2055
   End
   Begin VB.TextBox txtFoodDays 
      Alignment       =   2  'Center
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
      Height          =   300
      Left            =   2250
      TabIndex        =   7
      Top             =   3435
      Width           =   2175
   End
   Begin VB.TextBox txtRateFood 
      Alignment       =   2  'Center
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
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   53
      Top             =   3435
      Width           =   2055
   End
   Begin VB.ComboBox cboMonthName 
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
      Height          =   315
      Left            =   2250
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   840
      Width           =   2175
   End
   Begin VB.TextBox txtRatePay 
      Alignment       =   2  'Center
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
      Height          =   315
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   52
      Top             =   1590
      Width           =   2055
   End
   Begin VB.TextBox txtRateAtten 
      Alignment       =   2  'Center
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
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   51
      Top             =   2340
      Width           =   2055
   End
   Begin VB.ComboBox cboDept 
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
      Height          =   315
      Left            =   2250
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1215
      Width           =   2175
   End
   Begin VB.ComboBox cboSubDept 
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
      Height          =   315
      Left            =   6690
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1215
      Width           =   2055
   End
   Begin VB.ComboBox cboEmpCode 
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
      Height          =   315
      Left            =   2250
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1590
      Width           =   2175
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Working Days "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   260
      Left            =   4784
      TabIndex        =   171
      Top             =   858
      Width           =   1690
   End
   Begin VB.Label Label96 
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
      Left            =   2010
      TabIndex        =   117
      Top             =   3780
      Width           =   255
   End
   Begin VB.Label Label95 
      Caption         =   "Transport Days"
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
      Left            =   210
      TabIndex        =   116
      Top             =   3780
      Width           =   1395
   End
   Begin VB.Label Label94 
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
      Left            =   6450
      TabIndex        =   115
      Top             =   3780
      Width           =   255
   End
   Begin VB.Label Label93 
      Alignment       =   1  'Right Justify
      Caption         =   "Rate Per Day "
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
      Left            =   4770
      TabIndex        =   114
      Top             =   3780
      Width           =   1695
   End
   Begin VB.Label Label90 
      Alignment       =   1  'Right Justify
      Caption         =   "Rate Per Day "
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
      Left            =   4770
      TabIndex        =   112
      Top             =   4155
      Width           =   1695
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
      Left            =   6450
      TabIndex        =   111
      Top             =   4155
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
      Left            =   210
      TabIndex        =   110
      Top             =   4155
      Width           =   1395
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
      Left            =   2010
      TabIndex        =   109
      Top             =   4155
      Width           =   255
   End
   Begin VB.Label Label86 
      BackColor       =   &H8000000D&
      Height          =   855
      Left            =   0
      TabIndex        =   107
      Top             =   7800
      Width           =   11775
   End
   Begin VB.Label Label85 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Edit Monthly Data Entry - Staff"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   240
      TabIndex        =   106
      Top             =   120
      Width           =   4740
   End
   Begin VB.Label Label84 
      BackColor       =   &H8000000D&
      Height          =   675
      Left            =   0
      TabIndex        =   105
      Top             =   0
      Width           =   11775
   End
   Begin VB.Label Label78 
      Alignment       =   1  'Right Justify
      Caption         =   "Rate Per Day "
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
      Left            =   4770
      TabIndex        =   104
      Top             =   2715
      Width           =   1695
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
      Left            =   6450
      TabIndex        =   103
      Top             =   2715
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
      Left            =   210
      TabIndex        =   102
      Top             =   2715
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
      Left            =   2010
      TabIndex        =   101
      Top             =   2715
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
      Height          =   260
      Left            =   8944
      TabIndex        =   96
      Top             =   1443
      Width           =   741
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
      Height          =   260
      Left            =   9659
      TabIndex        =   95
      Top             =   1443
      Width           =   260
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
      Height          =   260
      Left            =   8944
      TabIndex        =   94
      Top             =   1820
      Width           =   741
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
      Height          =   260
      Left            =   9659
      TabIndex        =   93
      Top             =   1807
      Width           =   260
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
      Height          =   260
      Left            =   9659
      TabIndex        =   92
      Top             =   2158
      Width           =   260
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
      Height          =   260
      Left            =   8931
      TabIndex        =   91
      Top             =   2158
      Width           =   611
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
      Left            =   210
      TabIndex        =   90
      Top             =   1590
      Width           =   1335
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
      Left            =   2010
      TabIndex        =   89
      Top             =   1590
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
      Index           =   1
      Left            =   2010
      TabIndex        =   88
      Top             =   1950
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
      Left            =   210
      TabIndex        =   87
      Top             =   1950
      Width           =   495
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
      Left            =   6450
      TabIndex        =   86
      Top             =   840
      Width           =   255
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      Caption         =   "Bank A/C No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   260
      Left            =   8905
      TabIndex        =   85
      Top             =   767
      Width           =   2210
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
      Left            =   2010
      TabIndex        =   84
      Top             =   2340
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
      Left            =   210
      TabIndex        =   83
      Top             =   2340
      Width           =   1335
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
      Left            =   2010
      TabIndex        =   82
      Top             =   3075
      Width           =   255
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
      Height          =   255
      Left            =   210
      TabIndex        =   81
      Top             =   3075
      Width           =   1725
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
      Left            =   6450
      TabIndex        =   80
      Top             =   3075
      Width           =   255
   End
   Begin VB.Label Label24 
      Alignment       =   1  'Right Justify
      Caption         =   "Rate Per Day "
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
      Left            =   4770
      TabIndex        =   79
      Top             =   3075
      Width           =   1695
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
      Left            =   2010
      TabIndex        =   78
      Top             =   3435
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
      Left            =   210
      TabIndex        =   77
      Top             =   3435
      Width           =   1575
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
      Left            =   6450
      TabIndex        =   76
      Top             =   3435
      Width           =   255
   End
   Begin VB.Label Label28 
      Alignment       =   1  'Right Justify
      Caption         =   "Rate Per Day "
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
      Left            =   4770
      TabIndex        =   75
      Top             =   3435
      Width           =   1695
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
      Left            =   210
      TabIndex        =   74
      Top             =   840
      Width           =   1365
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
      Left            =   2010
      TabIndex        =   73
      Top             =   840
      Width           =   255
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
      Left            =   6450
      TabIndex        =   72
      Top             =   1590
      Width           =   255
   End
   Begin VB.Label Label31 
      Alignment       =   1  'Right Justify
      Caption         =   "Rate of Pay "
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
      Left            =   4770
      TabIndex        =   71
      Top             =   1590
      Width           =   1695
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
      Left            =   6450
      TabIndex        =   70
      Top             =   2340
      Width           =   255
   End
   Begin VB.Label Label33 
      Alignment       =   1  'Right Justify
      Caption         =   "Rate Per Month "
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
      Left            =   4770
      TabIndex        =   69
      Top             =   2340
      Width           =   1695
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
      Left            =   6450
      TabIndex        =   68
      Top             =   1215
      Width           =   255
   End
   Begin VB.Label Label59 
      Alignment       =   1  'Right Justify
      Caption         =   "Sub Department "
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
      Left            =   4770
      TabIndex        =   67
      Top             =   1215
      Width           =   1695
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
      Left            =   210
      TabIndex        =   66
      Top             =   1215
      Width           =   1275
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
      Left            =   2010
      TabIndex        =   65
      Top             =   1215
      Width           =   255
   End
End
Attribute VB_Name = "frmEditOfficersEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_Click()
On Error GoTo ErrorHandler
    If Len(cboEmpCode) = 0 Then Exit Sub

    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT * FROM Salary_And_Wages WHERE ComID=" & CompanyID & "AND EmployeeCode='" & cboEmpCode.Text & "'" _
        & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
        r.Close
        Call TextBoxNull
    Exit Sub
    End If

    If r![WSTATUS] = "W" Then
        r.Close
      Call TextBoxNull
    Exit Sub
    End If

    txtRatePay.Text = Format(r![RatePay], "##,##0.00")
    txtAttenDays.Text = r![AttenDays]
    txtRateAtten.Text = Format(r![MonthRate], "##,##0.00")
    txtAbsDays.Text = r![AbsentDay]
    TxtPIBDays.Text = r![PIB_Days]
    txtOverTime.Text = r![OTHours]
    txtFoodDays.Text = r![FoodDays]
    txtTransDay.Text = r![TransDay]
    txtBasic.Text = Format(r![BASIC], "##,##0.00")
    txtHouseRent.Text = Format(r![HouseRent], "##,##0.00")
    txtMedical.Text = Format(r![Medical], "##,##0.00")
    txtTransport.Text = Format(r![Transport], "##,##0.00")
    txtSpAllow.Text = Format(r![SPAllow], "##,##0.00")
    txtGrossPay.Text = Format(r![RatePay], "##,##0.00")
    txtWEarned.Text = Format(r![WEarned], "##,##0.00")
    txtOTPay.Text = Format(r![OTPay], "##,##0.00")
    
    If r![OTPay] > 0 And r![OTHours] > 0 Then
        txtRateOT.Text = Format(r![OTPay] / r![OTHours], "##,##0.000")
    Else
        txtRateOT.Text = Format(txtRatePay.Text / txtWorkDays.Text, "##,##0.000")
    End If
    txtFoodPay.Text = Format(r![FoodPay], "##,##0.00")
    
    If r![PIB] > 0 And r![PIB_Days] > 0 Then
      TxtPIBRate.Text = Format(r![PIB] / r![PIB_Days], "##,##0.000")
    Else
      TxtPIBRate.Text = "0.00"
    End If
    
    If r![AbsAmount] > 0 And r![AbsentDay] > 0 Then
    txtRateAbs.Text = Format(r![AbsAmount] / r![AbsentDay], "##,##0.000")
    Else
  'txtRateAbs.Text = "0.000"
    txtRateAbs.Text = Format(((r![RatePay] - r![BASIC]) / txtWorkDays.Text), "##,##0.000")
    End If
    
'    If r![AbsAmount] > 0 And r![AbsentDay] > 0 Then
'        txtRateAbs.Text = Format(r![AbsAmount] / r![AbsentDay], "##,##0.000")
'    Else
'        txtRateAbs.Text = "0.000"
'        ''  txtRateAbs.Text = Format((txtBasic.Text / txtWorkDays.Text), "##,##0.000")
'    End If
    
    If r![TransPay] > 0 And r![TransDay] > 0 Then
      txtRateTrans.Text = Format(CSng(100 / txtWorkDays.Tag), "##,##0.000")
    End If

    txtFoodAllow.Text = Format(r![FoodAllow], "##,##0.00")
    txtAttenBonus.Text = Format(r![AttenBonus], "##,##0.00")
    txtFrac.Text = Format(r![FracPay], "##,##0.00")
    txtTrAllow.Text = Format(r![TransAllow], "##,##0.00")
    txtDinAllow.Text = Format(r![DinnerAllow], "##,##0.00")
    txtOthers.Text = Format(r![OthersE], "##,##0.00")
    txtAbsAmount.Text = Format(r![AbsAmount], "##,##0.00")
    TxtPIB.Text = Format(r![PIB], "##,##0.00")
    txtTransPay.Text = Format(r![TransPay], "##,##0.00")
    txtTotalAmount.Text = Format(CLng(TotalAmount), "##,##0.00")
    txtTransportD.Text = Format(r![TransportD], "##,##0.00")
    txtSubs.Text = Format(r![Subs], "##,##0.00")
    txtSubs.Tag = txtSubs.Text
    txtSubs.Locked = True
    txtLoan.Text = Format(r![Loan], "##,##0.00")
    txtInterest.Text = Format(r![Interest], "##,##0.00")
    txtOthersD.Text = Format(r![OthersD], "##,##0.00")
    txtFracD.Text = Format(r![FracPayD], "##0.00")
    txtNetPay.Text = Format(r![NetPayTK], "##,##0.00")
    txtGrossPayD.Text = Format(r![GrossPayD], "##,##0.00")

    If r![GrossPayD] <> 0 Then txtRateD.Text = Format(Round(txtGrossPay.Text / txtGrossPayD.Text), "##,##0.00") Else txtRateD.Text = "$0.00"
    txtCasual.Text = r![CasLeaveDay]
    txtLeaveMedical.Text = r![MedLeaveDay]
    txtEarned.Text = r![EarLeaveDay]
    If r![HeldUp] = True Then optHeldYes.Value = True Else optHeldNo.Value = True
    r.Close

    StrRecord = "SELECT A.Name,A.MLeave,A.MLeft,A.FracPay,A.BusAvail,A.Designation,A.DesigAddi,B.Accno,B.HeldUp FROM Employee_Information A LEFT JOIN Emp_Account B" _
              & " ON A.ComID = B.Comid AND A.EmployeeCode = B.Empcode WHERE A.ComID = " & CompanyID & " AND A.EmployeeCode = '" & cboEmpCode.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        txtEmpName.Text = " " & r![Name]
        txtDesig.Text = r![Designation]
        txtDesigAddi.Text = r![DesigAddi]
        If r![MLeave] = True Then optLVYes.Value = True Else optLVNo.Value = True
        If r![MLeft] = True Then optLeftYes.Value = True Else optLeftNo.Value = True
        If r![BusAvail] = "N" Then txtRateTrans.Text = Format(CSng(100 / txtWorkDays.Tag), "##,##0.000") Else txtRateTrans.Text = "0.000"
        If IsNull(r![Accno]) Or r![Accno] = "=N/A=" Or Left(r![HeldUp], 1) = "Y" Then
          txtAccNo.Text = "CASH"
        Else
          txtAccNo.Text = r![Accno]
        End If
    End If
    r.Close

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If

    Set r = Nothing
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub cboMonthName_Click()
    If Len(txtWorkDays) = 0 Then Exit Sub
    txtWorkDays.Text = fncTotalDay(cboMonthName.ListIndex + 1)
    
    Set r = New ADODB.Recordset
    Mysql = "SELECT COUNT(A.prDate) AS OpenDay FROM Daily_Process_Status A INNER JOIN New_Month_Name B ON A.prMonth = B.MonthSL AND A.prYear = B.YearName" _
          & " WHERE B.[MonthName] = '" & cboMonthName.Text & "' AND A.prYear = '" & PeriodYear & "' AND A.[Status] IN ('R','S');"
    r.Open Mysql, MainConn, adOpenDynamic, adLockPessimistic
    If r.EOF = False And r.BOF = False Then txtWorkDays.Tag = r![OpenDay]
    Set r = Nothing
End Sub

Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_Click()
    cboEmpCode.Clear
    txtRateFood.Text = Format(V_rateFoodPay, "##,##0.00")
    If cboSubDept.Text = "WET PROCESSING" Then
        '   If CompanyID = 1 Then
                txtRateFood.Text = "10.00"
        '   End If
    End If
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_LostFocus()
'    If boJRMgt = True And boSRMgt = True Then
'        EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
    If boJRMgt = True Then
        EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
    Else
'        If Mid(cboDept.Text, 1, 5) = "STAFF" Then
            EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
'        Else
'            EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
'        End If
    End If
End Sub

Private Sub cmdClose_Click()
    If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    Unload Me
End Sub

Private Sub cmdDelete_Click()
    If MsgBox("Are you sure to Delete this Record Permanently", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    DeleteRow = 1
    MainConn.BeginTrans
    
        MainComm.CommandText = "SET NOCOUNT ON Insert Into Salary_And_Wages_DelEdit Select ComID,EmployeeCode,[Month],[Year],RatePay,AttenDays,MonthRate,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,Paid,HeldUp,DeptName,SubDeptName,WorkDays,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,PIB_Days,PIB,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,Signot," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE(),EntryStatus,TransDay,TransPay FROM Salary_And_Wages WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "'" _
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
    If CSng(txtAttenDays.Text) + CSng(txtAbsDays.Text) > CSng(txtWorkDays.Text) Then
        MsgBox "Days of Attend must be equal or less than Total Working Days", vbInformation, cnstMsgInfo
        txtAbsDays.SetFocus
    Exit Sub
    End If
    If CLng(txtNetPay.Text) < 0 Then
        MsgBox "Net Payment must be 'equal' or 'grather' than '0'", vbCritical, cnstMsgInfo
        txtAttenDays.SetFocus
    Exit Sub
    End If
    If Len(txtRateD) = 0 Then
        MsgBox "Type Dollar Rate", vbInformation, cnstMsgInfo
        txtRateD.SetFocus
    Exit Sub
    End If

    If Len(txtGrossPayD) = 0 Then
        MsgBox "Dollar must be 'equal' or 'grather' than '0'", vbInformation, cnstMsgInfo
        txtRateD.SetFocus
    Exit Sub
    End If

    Set r = New Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    DeleteRow = 2
    StrRecord = "Select SalaryData From Lock_Data_Editing Where Comid = " & CompanyID & " and LockYear = " & PeriodYear & " and LockMonth = '" & cboMonthName.ListIndex + 1 & "'"
    MainComm.CommandText = StrRecord
    Set r = MainComm.Execute
    If r.EOF = False And r.BOF = False Then
        If r.Fields(0).Value = 1 Then
            MsgBox "Salary  already locked of this month.", vbCritical, App.Title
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

    If CLng(txtNetPay.Text) <= 1000 Or txtAccNo.Text <> "CASH" Then
        NoteCounting CLng(txtNetPay.Text), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
    Else
        NoteCounting CLng(txtNetPay.Text) - cnstStamp, V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
       'NoteCounting CInt(txtNetPay.Text) - (CInt(txtFracD.Text) + cnstStamp), V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    MainConn.BeginTrans
    
    MainComm.CommandText = "SET NOCOUNT ON Insert Into Salary_And_Wages_DelEdit Select ComID,EmployeeCode,[Month],[Year],RatePay,AttenDays,MonthRate,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned," _
          & " OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,Paid,HeldUp,DeptName,SubDeptName,WorkDays,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow," _
          & " Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,PIB_Days,PIB,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,Signot," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE(),Entrystatus,TransDay,TransPay" _
          & " FROM Salary_And_Wages WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "') AND ([Month]='" & cboMonthName.Text & "') AND ([Year]='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
    MainComm.Execute
    
    If CLng(txtNetPay.Text) <= 1000 Or txtAccNo.Text <> "CASH" Then
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET AttenDays=" & CSng(txtAttenDays.Text) & ",OTHours=" & CSng(txtOverTime.Text) & ",FoodDays=" & CByte(txtFoodDays.Text) & "," _
            & " AbsentDay=" & CSng(txtAbsDays.Text) & ",Basic=" & CInt(txtBasic.Text) & ",HouseRent=" & CInt(txtHouseRent.Text) & ",Medical=" & CInt(txtMedical.Text) & ",Transport=" & CInt(txtTransport.Text) & "," _
            & " SpAllow=" & CInt(txtSpAllow.Text) & ",WEarned=" & CLng(txtWEarned.Text) & ",OTPay=" & CInt(txtOTPay.Text) & ",FoodPay=" & CInt(txtFoodPay.Text) & ",AttenBonus=" & CInt(txtAttenBonus.Text) & "," _
            & " OthersE=" & CInt(txtOthers.Text) & ",AbsAmount=" & CInt(txtAbsAmount.Text) & ",PIB_Days=" & CInt(TxtPIBDays.Text) & ",PIB=" & CInt(TxtPIB.Text) & ",TransportD=" & CInt(txtTransportD.Text) & "," _
            & " FoodAllow=" & CInt(txtFoodAllow.Text) & ",Subs=" & CInt(txtSubs.Text) & ",Cont=" & CInt(txtSubs.Text) & ",Loan=" & CInt(txtLoan.Text) & ",Interest=" & CInt(txtInterest.Text) & ",OthersD=" & CInt(txtOthersD.Text) & "," _
            & " NetPayTK=" & CLng(txtNetPay.Text) & ",GrossPayD=" & CSng(txtGrossPayD.Text) & ",OneT=" & V_OneT & ",FiveH=" & V_FiveH & ",OneH=" & V_OneH & ",Fifty=" & V_Fifty & ",Twenty=" & V_Twenty & ",Ten=" & V_Ten & "," _
            & " Five=" & V_Five & ",Two=" & V_Two & ",One=" & V_One & ",CasLeaveDay=" & CSng(txtCasual.Text) & ",MedLeaveDay=" & CSng(txtLeaveMedical.Text) & ",EarLeaveDay=" & CSng(txtEarned.Text) & ",HeldUp=" & TypeHeldUp & "," _
            & " FracPay=" & CInt(txtFrac.Text) & ",FracPayD=" & CInt(txtFracD.Text) & ",TransAllow=" & CInt(txtTrAllow.Text) & ",DinnerAllow=" & CInt(txtDinAllow.Text) & ",TransDay=" & CSng(txtTransDay.Text) & ",TransPay=" & CInt(txtTransPay.Text) & "," _
            & " BankAcc = '" & txtAccNo.Text & "',EmpCode = '" & cboEmpCode.Text & "',Designation = '" & txtDesig.Text & "',DesigAddi = '" & txtDesigAddi.Text & "',Stamp = 0,DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & "," _
            & " EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "') AND ([Month]='" & cboMonthName.Text & "') AND ([Year]='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
    Else
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET AttenDays=" & CSng(txtAttenDays.Text) & ",OTHours=" & CSng(txtOverTime.Text) & ",FoodDays=" & CByte(txtFoodDays.Text) & "," _
            & " AbsentDay=" & CSng(txtAbsDays.Text) & ",Basic=" & CInt(txtBasic.Text) & ",HouseRent=" & CInt(txtHouseRent.Text) & ",Medical=" & CInt(txtMedical.Text) & ",Transport=" & CInt(txtTransport.Text) & "," _
            & " SpAllow=" & CInt(txtSpAllow.Text) & ",WEarned=" & CLng(txtWEarned.Text) & ",OTPay=" & CInt(txtOTPay.Text) & ",FoodPay=" & CInt(txtFoodPay.Text) & ",AttenBonus=" & CInt(txtAttenBonus.Text) & "," _
            & " OthersE=" & CInt(txtOthers.Text) & ",AbsAmount=" & CInt(txtAbsAmount.Text) & ",PIB_Days=" & CInt(TxtPIBDays.Text) & ",PIB=" & CInt(TxtPIB.Text) & ",TransportD=" & CInt(txtTransportD.Text) & "," _
            & " FoodAllow=" & CInt(txtFoodAllow.Text) & ",Subs=" & CInt(txtSubs.Text) & ",Cont=" & CInt(txtSubs.Text) & ",Loan=" & CInt(txtLoan.Text) & ",Interest=" & CInt(txtInterest.Text) & ",OthersD=" & CInt(txtOthersD.Text) & "," _
            & " NetPayTK=" & CLng(txtNetPay.Text) & ",GrossPayD=" & CSng(txtGrossPayD.Text) & ",OneT=" & V_OneT & ",FiveH=" & V_FiveH & ",OneH=" & V_OneH & ",Fifty=" & V_Fifty & ",Twenty=" & V_Twenty & ",Ten=" & V_Ten & "," _
            & " Five=" & V_Five & ",Two=" & V_Two & ",One=" & V_One & ",CasLeaveDay=" & CSng(txtCasual.Text) & ",MedLeaveDay=" & CSng(txtLeaveMedical.Text) & ",EarLeaveDay=" & CSng(txtEarned.Text) & ",HeldUp=" & TypeHeldUp & "," _
            & " FracPay=" & CInt(txtFrac.Text) & ",FracPayD=" & CInt(txtFracD.Text) & ",TransAllow=" & CInt(txtTrAllow.Text) & ",DinnerAllow=" & CInt(txtDinAllow.Text) & ",TransDay=" & CSng(txtTransDay.Text) & ",TransPay=" & CInt(txtTransPay.Text) & "," _
            & " BankAcc = '" & txtAccNo.Text & "',EmpCode = '" & cboEmpCode.Text & "',Designation = '" & txtDesig.Text & "',DesigAddi = '" & txtDesigAddi.Text & "',Stamp = " & cnstStamp & ",DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & "," _
            & " EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "') AND ([Month]='" & cboMonthName.Text & "') AND ([Year]='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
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
NOTESTAFF = 1
a = 0
    MDIfrmMain.lblCaption.Caption = Me.Caption
    
    Top = (frmEditOfficersEntry.Height - Height) / 2
    Left = (frmEditOfficersEntry.width - width) / 2 + 1600
    
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = "Edit Monthly Data Entry - JR"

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
   
    prcMonthName cboMonthName
    DeptName cboDept

    cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
    txtWorkDays.Text = fncTotalDay(cboMonthName.ListIndex + 1)
    
    Set r = New ADODB.Recordset
    Mysql = "SELECT COUNT(A.prDate) AS OpenDay FROM Daily_Process_Status A INNER JOIN New_Month_Name B ON A.prMonth = B.MonthSL AND A.prYear = B.YearName" _
          & " WHERE B.[MonthName] = '" & cboMonthName.Text & "' AND A.prYear = '" & PeriodYear & "' AND A.[Status] IN ('R','S');"
    r.Open Mysql, MainConn, adOpenDynamic, adLockPessimistic
    If r.EOF = False And r.BOF = False Then txtWorkDays.Tag = r![OpenDay]
    Set r = Nothing

''    Set r = New ADODB.Recordset
''    StrRecord = "SELECT BasicM,HRentM,FoodPayM,PFund,PFundM FROM Company_Information WHERE ID=" & CompanyID & ";"
''    r.Open StrRecord, MainConn, adOpenStatic
''    If r.EOF = False And r.BOF = False Then
''        If r![BasicM] = 0 Then
''            txtBasic.Locked = True
''            txtBasic.BackColor = &HFFFFFF
''        Else
''            txtBasic.Locked = False
''            txtBasic.BackColor = &HFFFFFF
''        End If
''        If r![HRentM] = 0 Then
''            txtHouseRent.Locked = True
''            txtHouseRent.BackColor = &HFFFFFF
''        Else
''            txtHouseRent.Locked = False
''            txtHouseRent.BackColor = &HFFFFFF
''        End If
''        If r![PFundM] = 0 Then
'''            txtSubs.Locked = True
'''            txtSubs.BackColor = &HFFFFFF
''        Else
''            txtSubs.Locked = False
''            txtSubs.BackColor = &HFFFFFF
''        End If
''        If r![FoodPayM] = 0 Then
''            txtFoodPay.Locked = True
''            txtFoodPay.BackColor = &HFFFFFF
''        Else
''            txtFoodPay.Locked = False
''            txtFoodPay.BackColor = &HFFFFFF
''        End If
''    End If
''    r.Close
''    Set r = Nothing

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
  
  If strUser = "PACIFIC" Then
    txtSubs.Locked = False
    txtLoan.Locked = False
    txtInterest.Locked = False
    txtFracD.Locked = False
  End If
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmEditOfficersEntry = Nothing
End Sub

Private Sub txtAbsAmount_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtAbsDays_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtAbsDays_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtAbsDays_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtAbsDays_LostFocus()

On Error Resume Next
If Len(txtAbsDays) = 0 Then
txtAbsDays.Text = "0"
    txtAbsAmount.Text = "0.00"
    
 End If
    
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

    'If Len(txtAbsDays) = 0 Then txtAbsDays.Text = "0"
    'On Error Resume Next
    'txtAbsAmount.Text = "0.00"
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
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtAttenBonus_LostFocus()
    If Len(txtAttenBonus) <> 0 Then txtAttenBonus.Text = Format(txtAttenBonus.Text, "##,##0.00") Else txtAttenBonus.Text = "0.00"
    txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'    txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub txtAttenDays_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub txtAttenDays_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtAttenDays_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtAttenDays_LostFocus()
On Error Resume Next
    If txtAttenDays.Text <> "" Then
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
    If CSng(txtAttenDays.Text) < 3 Then txtSubs.Locked = False
    txtSubs.Text = txtSubs.Tag
    
''  If CSng(txtAttenDays.Text) <> CSng(txtWorkDays.Text) Then
''    txtSubs.Text = Format(Round((CCur(txtSubs.Tag) / CSng(txtWorkDays.Text)) * CSng(txtAttenDays.Text)), "##,##0.00")
''  End If
a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub txtBasic_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtBasic_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtBasic_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtBasic_LostFocus()
    If Len(txtBasic) <> 0 Then txtBasic.Text = Format(txtBasic, "##,##0.00") Else txtBasic.Text = "0.00"
    If Len(txtRatePay) <> 0 Then txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
End Sub

Private Sub txtCasual_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtCasual_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
  Call prcMoveTab(KeyCode)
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
'    txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub txtEarned_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtEarned_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFoodAllow_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtFoodAllow_LostFocus()
    If Len(txtFoodAllow) <> 0 Then txtFoodAllow.Text = Format(txtFoodAllow.Text, "##,##0.00") Else txtFoodAllow.Text = "0.00"
    txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'    txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub txtFoodDays_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtFoodDays_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
    If Len(txtRateFood) = 0 Then txtRateFood.Text = "0"
    txtFoodPay.Text = Format(txtFoodDays.Text * txtRateFood.Text, "##,##0.00")
    txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
    a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub txtFoodPay_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtFoodPay_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFoodPay_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtFoodPay_LostFocus()
    If Len(txtFoodPay) <> 0 Then txtFoodPay.Text = Format(txtFoodPay, "##,##0.00") Else txtFoodPay.Text = "0.00"
    If Len(txtRatePay) <> 0 Then txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
End Sub

Private Sub txtFrac_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtFrac_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFrac_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtFrac_LostFocus()
    If Len(txtFrac) <> 0 Then txtFrac.Text = Format(txtFrac.Text, "##,##0.00") Else txtFrac.Text = "0.00"
    txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'    txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub txtFracD_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtFracD_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtHouseRent_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtHouseRent_LostFocus()
    If txtHouseRent.Text <> "" Then txtHouseRent.Text = Format(txtHouseRent, "##,##0.00") Else txtHouseRent.Text = "0.00"
    If txtRatePay.Text <> "" Then txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
End Sub

Private Sub txtInterest_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtInterest_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtInterest_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtInterest_LostFocus()
    If Len(txtInterest) <> 0 Then txtInterest.Text = Format(txtInterest.Text, "##,##0.00") Else txtInterest.Text = "0.00"
'    txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub txtLeaveMedical_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtLeaveMedical_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtLoan_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtLoan_LostFocus()
    If Len(txtLoan) <> 0 Then txtLoan.Text = Format(txtLoan.Text, "##,##0.00") Else txtLoan.Text = "0.00"
'    txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub txtMedical_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtMedical_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtMedical_LostFocus()
    If Len(txtMedical) <> 0 Then txtMedical.Text = Format(txtMedical, "##,##0.00") Else txtMedical.Text = "0.00"
    If Len(txtRatePay) <> 0 Then txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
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
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtOTHERS_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtOTHERS_LostFocus()
    If Len(txtOthers) <> 0 Then txtOthers.Text = Format(txtOthers.Text, "##,##0.00") Else txtOthers.Text = "0.00"
    txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
'    txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
    a = 1
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub txtOthersD_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtOthersD_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtOverTime_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtOverTime_LostFocus()
  On Error Resume Next
  If Len(txtOverTime) <> 0 Then
    txtOTPay.Text = Format(txtOverTime.Text * txtRateOT.Text, "##,##0.00")
  Else
    txtOverTime.Text = "0"
  End If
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
  txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub TxtPIBDays_Change()
   If Len(TxtPIBRate) = 0 Then TxtPIBRate.Text = "0"
    TxtPIB.Text = Format((TxtPIBDays * TxtPIBRate), "##,##0.00")
    TxtPIB_LostFocus
End Sub

Private Sub TxtPIBDays_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub TxtPIBRate_Change()
  If Len(TxtPIBDays.Text) > 0 Then
    TxtPIB.Text = Format((TxtPIBDays * TxtPIBRate), "##,##0.00")
    TxtPIB_LostFocus
  End If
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
If Len(txtRateD) <> 0 Then txtRateD.Text = Format(txtRateD.Text, "##0.00") Else txtRateD.Text = "0.00"
If CCur(txtRateD) > 0 Then
  If txtGrossPay.Text = "" Then txtGrossPay.Text = "0"
  txtGrossPayD.Text = Format(CSng(txtGrossPay.Text / txtRateD.Text), "##,##0.00")
Else
  txtGrossPayD.Text = "$0.00"
End If
End Sub
Private Sub txtRateFood_GotFocus()
'  SendKeys "{Home}+{End}"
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
  Call prcMoveTab(KeyCode)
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
  Call prcMoveTab(KeyCode)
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
Private Sub txtTransDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTransDay_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtTransDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtTransDay_LostFocus()
  On Error Resume Next
  If Len(txtTransDay) = 0 Then
    txtTransDay.Text = "0.0"
    txtTransPay.Text = "0.00"
  Else
    If Val(txtTransDay.Text) > Val(txtAttenDays.Text) Then
      MsgBox "Transport days not more than Attendance days.", vbInformation, cnstMsgInfo
      txtTransDay.SetFocus
      Exit Sub
    End If
  End If
  If Val(txtRateTrans.Text) = 0 Then txtTransDay.Text = "0.0"
  txtTransPay.Text = Format((CInt(txtTransDay.Text) * CCur(txtRateTrans.Text)), "##,##0.00")
  If Val(txtTransPay.Text) > 100 Then txtTransPay.Text = "100.00"
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  a = 1
  txtFracD.Text = FractionD
  txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  a = 0
End Sub
Private Sub txtTransport_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTransport_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtTransport_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtTransport_LostFocus()
    If Len(txtTransport) <> 0 Then txtTransport.Text = Format(txtTransport.Text, "##,##0.00") Else txtTransport.Text = "0.00"
    If Len(txtRatePay) <> 0 Then txtSpAllow.Text = Format(CInt(txtRatePay.Text - SpecialAllow), "##,##0.00")
End Sub

Private Sub txtTransportD_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtTransportD_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtTransportD_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtTransportD_LostFocus()
    If Len(txtTransportD) <> 0 Then txtTransportD.Text = Format(txtTransportD.Text, "##,##0.00") Else txtTransportD.Text = "0.00"
'    txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
'    txtNetPay.Text = Format(NetPayment, "##,##0.00")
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
    Dim fWagesEarned As Integer, fabs As Integer, fOverTime As Integer, fFoodPay As Integer, fFoodAllow As Integer, fAttenBonus As Integer, fFraction As Integer, fTrAllow As Integer, fDinAllow As Integer, fOthers As Integer, fPIB As Integer, fTrans As Integer
    
    If Len(txtWEarned) <> 0 Then fWagesEarned = CInt(txtWEarned.Text) Else fWagesEarned = 0#
    If Len(txtOTPay) <> 0 Then fOverTime = CInt(txtOTPay.Text) Else fOverTime = 0#
    If Len(txtFoodPay) <> 0 Then fFoodPay = CInt(txtFoodPay.Text) Else fFoodPay = 0#
    If Len(txtFoodAllow.Text) <> 0 Then fFoodAllow = CInt(txtFoodAllow.Text) Else fFoodAllow = 0#
    If Len(txtAttenBonus) <> 0 Then fAttenBonus = CInt(txtAttenBonus.Text) Else fAttenBonus = 0#
    fFraction = 0#
    ''If Len(txtFrac) <> 0 Then fFraction = CInt(txtFrac.Text) Else fFraction = 0#
    If Len(txtTrAllow) <> 0 Then fTrAllow = CInt(txtTrAllow.Text) Else fTrAllow = 0#
    If Len(txtDinAllow) <> 0 Then fDinAllow = CInt(txtDinAllow.Text) Else fDinAllow = 0#
    If Len(txtOthers) <> 0 Then fOthers = CInt(txtOthers.Text) Else fOthers = 0#
    If Len(txtAbsAmount) <> 0 Then fabs = CInt(txtAbsAmount) Else fabs = 0#
    If Len(TxtPIB) <> 0 Then fPIB = CInt(TxtPIB) Else fPIB = 0#
    If Len(txtTransPay) <> 0 Then fTrans = CInt(txtTransPay) Else fTrans = 0#
    
    TotalAmount = fabs + CLng(fWagesEarned) + CLng(fOverTime) + fFoodPay + fFoodAllow + fAttenBonus + fFraction + fTrAllow + fDinAllow + fOthers + fPIB + fTrans
End Function

Function NetPayment() As Long
    Dim fTotalAmount As Long, fAbsAmountD As Integer, fTransportD As Integer, fSubscription As Integer, fLoan As Integer, fInterest As Integer, fFractionD As Integer, fOthersD As Integer
    
    If Len(txtTotalAmount.Text) <> 0 Then fTotalAmount = CLng(txtTotalAmount.Text) Else fTotalAmount = 0#
    If Len(txtAbsAmount.Text) <> 0 Then fAbsAmountD = CInt(txtAbsAmount.Text) Else fAbsAmountD = 0#
    If Len(txtTransportD.Text) <> 0 Then fTransportD = CInt(txtTransportD.Text) Else fTransportD = 0#
    If Len(txtSubs.Text) <> 0 Then fSubscription = CInt(txtSubs.Text) Else fSubscription = 0#
    If Len(txtLoan.Text) <> 0 Then fLoan = CInt(txtLoan.Text) Else fLoan = 0#
    If Len(txtInterest.Text) <> 0 Then fInterest = CInt(txtInterest.Text) Else fInterest = 0#
    fFractionD = 0#
    ''If Len(txtFracD.Text) <> 0 Then fFractionD = CInt(txtFracD.Text) Else fFractionD = 0#
    If Len(txtFrac.Text) <> 0 Then fFractionD = CInt(txtFrac.Text) Else fFractionD = 0#
    If Len(txtOthersD.Text) <> 0 Then fOthersD = CInt(txtOthersD.Text) Else fOthersD = 0#
    ''If a = 1 Then
    ''NetPayment = fTotalAmount - (fTransportD + fSubscription + fLoan + fInterest + fOthersD)
    '''NetPayment = fTotalAmount - (fAbsAmountD + fTransportD + fSubscription + fLoan + fInterest + fOthersD)
    ''Else
    NetPayment = fTotalAmount - (fTransportD + fSubscription + fLoan + fInterest + fFractionD + fOthersD)
    '''NetPayment = fTotalAmount - (fAbsAmountD + fTransportD + fSubscription + fLoan + fInterest + fFractionD + fOthersD)
    ''End If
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
  txtRatePay.Text = "0.00"
  txtAttenDays.Text = "0.0"
  txtFoodDays.Text = "0.0"
  txtOverTime.Text = "0.00"
  txtAbsDays.Text = "0.0"
  txtTransDay.Text = "0.0"
  txtBasic.Text = "0.00"
  txtRateOT.Text = "0.00"
  txtRateAbs.Text = "0.00"
  txtRateTrans.Text = "0.00"
  txtHouseRent.Text = "0.00"
  txtMedical.Text = "0.00"
  txtTransport.Text = "0.00"
  txtSpAllow.Text = "0.00"
  txtGrossPay.Text = "0.00"
  txtWEarned.Text = "0.00"
  txtOTPay.Text = "0.00"
  txtFoodPay.Text = "0.00"
  txtAttenBonus.Text = "0.00"
  txtFrac.Text = "0.00"
  txtTrAllow.Text = "0.00"
  txtDinAllow.Text = "0.00"
  txtOthers.Text = "0.00"
  txtTotalAmount.Text = "0.00"
  txtAbsAmount.Text = "0.00"
  TxtPIB.Text = "0.00"
  TxtPIBDays.Text = "0.0"
  TxtPIBRate.Text = "0.00"
  txtTransPay.Text = "0.00"
  txtTransportD.Text = "0.00"
  txtFoodAllow.Text = "0.00"
  txtSubs.Text = "0.00"
  txtSubs.Tag = "0.00"
  txtLoan.Text = "0.00"
  txtInterest.Text = "0.00"
  txtOthersD.Text = "0.00"
  txtFracD.Text = "0.00"
  txtNetPay.Text = "0.00"
  txtGrossPayD.Text = "0.00"
  optHeldNo.Value = True
  optLVNo.Value = True
  optLeftNo.Value = True
  txtCasual.Text = "0"
  txtLeaveMedical.Text = "0"
  txtEarned.Text = "0"
  txtAccNo.Text = ""
  txtDesig.Text = ""
  txtDesigAddi.Text = ""
End Sub

Function FractionD() As Long
''    Dim NetValue As Long
''    NetValue = NetPayment
''    If NetValue <= 1000 Then
''        'FractionD = Format((NetValue) Mod 100, "##,##0")
''         FractionD = 0
''    Else
''        'FractionD = Format((NetValue - cnstStamp) Mod 100, "##,##0")
''        FractionD = 0
''    End If

''    If NetValue <= 1000 Then
''        FractionD = Format(50 - (NetValue Mod 50), "##,##0")
''    Else
''        FractionD = Format(50 - ((NetValue - cnstStamp) Mod 50), "##,##0")
''    End If
    FractionD = 0
End Function

