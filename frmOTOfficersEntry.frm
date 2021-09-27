VERSION 5.00
Begin VB.Form frmOTOfficersEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8100
   ClientLeft      =   1665
   ClientTop       =   1935
   ClientWidth     =   8430
   ControlBox      =   0   'False
   Icon            =   "frmOTOfficersEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8100
   ScaleWidth      =   8430
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   6600
      TabIndex        =   79
      ToolTipText     =   "Click for Save Record"
      Top             =   7440
      Width           =   1575
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00C0C000&
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   4920
      TabIndex        =   78
      ToolTipText     =   "Click for Form Close"
      Top             =   7440
      Width           =   1575
   End
   Begin VB.TextBox txtExtFRate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000012&
      Height          =   285
      Left            =   870
      TabIndex        =   70
      Top             =   2490
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton cmdAutoUpdate 
      BackColor       =   &H00C0C000&
      Caption         =   "Update from Attendance"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5250
      TabIndex        =   69
      ToolTipText     =   "Update Record"
      Top             =   6630
      Width           =   2415
   End
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
      Caption         =   "&Z"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   -780
      TabIndex        =   68
      Top             =   90
      Width           =   345
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00C0C000&
      Caption         =   "Update from Pay Advice"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1980
      TabIndex        =   67
      ToolTipText     =   "Update Record"
      Top             =   6660
      Visible         =   0   'False
      Width           =   2355
   End
   Begin VB.Frame Frame2 
      Caption         =   "Deduction"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   1215
      Left            =   4560
      TabIndex        =   45
      Top             =   3780
      Width           =   3735
      Begin VB.TextBox txtOthersD 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   2040
         TabIndex        =   15
         Top             =   735
         Width           =   1455
      End
      Begin VB.TextBox txtTransportD 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   2040
         TabIndex        =   14
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label51 
         Caption         =   "Others (If Any)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   49
         Top             =   735
         Width           =   1335
      End
      Begin VB.Label Label50 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1800
         TabIndex        =   48
         Top             =   735
         Width           =   255
      End
      Begin VB.Label lblBus1 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1800
         TabIndex        =   47
         Top             =   300
         Width           =   255
      End
      Begin VB.Label lblBus 
         Caption         =   "Transport"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   46
         Top             =   300
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Earnings"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   2700
      Left            =   120
      TabIndex        =   50
      Top             =   3780
      Width           =   4215
      Begin VB.TextBox txtFrac 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   1470
         Width           =   1935
      End
      Begin VB.TextBox txtOTPay 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   315
         Width           =   1935
      End
      Begin VB.TextBox txtTotalAmount 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   2235
         Width           =   1935
      End
      Begin VB.TextBox txtOthers 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   2040
         TabIndex        =   10
         Top             =   1845
         Width           =   1935
      End
      Begin VB.TextBox txtFoodPay 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   700
         Width           =   1935
      End
      Begin VB.TextBox txtFoodAllow 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000012&
         Height          =   315
         Left            =   2040
         TabIndex        =   8
         Top             =   1090
         Width           =   1935
      End
      Begin VB.Label Label82 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1800
         TabIndex        =   74
         Top             =   1470
         Width           =   255
      End
      Begin VB.Label Label81 
         Caption         =   "Fraction Pay"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   73
         Top             =   1470
         Width           =   1185
      End
      Begin VB.Label Label36 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1800
         TabIndex        =   60
         Top             =   315
         Width           =   255
      End
      Begin VB.Label Label37 
         Caption         =   "O T Hours Pay"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   59
         Top             =   315
         Width           =   1215
      End
      Begin VB.Label Label46 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004080&
         Height          =   255
         Left            =   1800
         TabIndex        =   58
         Top             =   2235
         Width           =   255
      End
      Begin VB.Label Label47 
         Caption         =   "Total Amount"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   240
         TabIndex        =   57
         Top             =   2235
         Width           =   1215
      End
      Begin VB.Label Label45 
         Caption         =   "Others (If Any)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   56
         Top             =   1845
         Width           =   1335
      End
      Begin VB.Label Label44 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1800
         TabIndex        =   55
         Top             =   1845
         Width           =   255
      End
      Begin VB.Label Label41 
         Caption         =   "Food Pay"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   54
         Top             =   700
         Width           =   1095
      End
      Begin VB.Label Label38 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1800
         TabIndex        =   53
         Top             =   700
         Width           =   255
      End
      Begin VB.Label Label63 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1800
         TabIndex        =   52
         Top             =   1090
         Width           =   255
      End
      Begin VB.Label Label61 
         Caption         =   "Extra Food Allow"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   51
         Top             =   1095
         Width           =   1455
      End
   End
   Begin VB.Frame Frame3 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004080&
      Height          =   1140
      Left            =   4560
      TabIndex        =   64
      Top             =   4800
      Width           =   3735
      Begin VB.TextBox txtFracD 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   300
         Width           =   1455
      End
      Begin VB.TextBox txtNetPay 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   17
         Top             =   690
         Width           =   1455
      End
      Begin VB.Label Label83 
         Caption         =   "Fraction Pay"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   72
         Top             =   300
         Width           =   1125
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1800
         TabIndex        =   71
         Top             =   300
         Width           =   255
      End
      Begin VB.Label Label39 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004080&
         Height          =   255
         Left            =   1800
         TabIndex        =   66
         Top             =   690
         Width           =   255
      End
      Begin VB.Label Label40 
         Caption         =   "Net Payment"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   240
         TabIndex        =   65
         Top             =   690
         Width           =   1215
      End
   End
   Begin VB.Frame Frame5 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004080&
      Height          =   495
      Left            =   120
      TabIndex        =   61
      Top             =   6300
      Width           =   4215
      Begin VB.OptionButton optHeldYes 
         Caption         =   "Yes"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   2280
         TabIndex        =   12
         Top             =   210
         Width           =   615
      End
      Begin VB.OptionButton optHeldNo 
         Caption         =   "No"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   3120
         TabIndex        =   13
         Top             =   210
         Width           =   615
      End
      Begin VB.Label Label57 
         Caption         =   "Held Up"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   240
         TabIndex        =   63
         Top             =   195
         Width           =   975
      End
      Begin VB.Label Label56 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   1800
         TabIndex        =   62
         Top             =   180
         Width           =   255
      End
   End
   Begin VB.ComboBox cboSubDept 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   6600
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1680
      Width           =   1695
   End
   Begin VB.ComboBox cboDept 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2160
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1680
      Width           =   2175
   End
   Begin VB.TextBox txtRatePay 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   6600
      Locked          =   -1  'True
      TabIndex        =   22
      Text            =   "0"
      Top             =   2100
      Width           =   1695
   End
   Begin VB.ComboBox cboMonthName 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2160
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1260
      Width           =   2175
   End
   Begin VB.TextBox txtRateFood 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   6600
      Locked          =   -1  'True
      TabIndex        =   21
      Text            =   "0"
      Top             =   3345
      Width           =   1695
   End
   Begin VB.TextBox txtFoodDays 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   2160
      TabIndex        =   5
      Top             =   3345
      Width           =   2175
   End
   Begin VB.TextBox txtRateOT 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   6600
      Locked          =   -1  'True
      TabIndex        =   20
      Text            =   "0"
      Top             =   2940
      Width           =   1695
   End
   Begin VB.TextBox txtOverTime 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   2160
      TabIndex        =   4
      Top             =   2940
      Width           =   2175
   End
   Begin VB.TextBox txtWorkDays 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   6600
      Locked          =   -1  'True
      MaxLength       =   2
      TabIndex        =   19
      Top             =   1260
      Width           =   1695
   End
   Begin VB.ComboBox cboEmpCode 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2160
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2100
      Width           =   2175
   End
   Begin VB.TextBox txtEmpName 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   18
      Top             =   2505
      Width           =   6135
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   77
      Top             =   7200
      Width           =   8535
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "OT Officers Entry"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   240
      TabIndex        =   76
      Top             =   240
      Width           =   2625
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   75
      Top             =   0
      Width           =   8535
   End
   Begin VB.Label Label60 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   6360
      TabIndex        =   44
      Top             =   1680
      Width           =   255
   End
   Begin VB.Label Label59 
      Caption         =   "Sub Department"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   4680
      TabIndex        =   43
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label Label58 
      Caption         =   "Department"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   120
      TabIndex        =   42
      Top             =   1680
      Width           =   1575
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   1920
      TabIndex        =   41
      Top             =   1680
      Width           =   255
   End
   Begin VB.Label Label31 
      Caption         =   "Rate of Pay"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   4680
      TabIndex        =   40
      Top             =   2100
      Width           =   1335
   End
   Begin VB.Label Label30 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   6360
      TabIndex        =   39
      Top             =   2100
      Width           =   255
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   1920
      TabIndex        =   38
      Top             =   1260
      Width           =   255
   End
   Begin VB.Label Label29 
      Caption         =   "Name of Month"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   120
      TabIndex        =   37
      Top             =   1260
      Width           =   1455
   End
   Begin VB.Label Label28 
      Caption         =   "Rate Per Day"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   4680
      TabIndex        =   36
      Top             =   3345
      Width           =   1335
   End
   Begin VB.Label Label27 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   6360
      TabIndex        =   35
      Top             =   3345
      Width           =   255
   End
   Begin VB.Label Label26 
      Caption         =   "Food Sub Days"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   120
      TabIndex        =   34
      Top             =   3345
      Width           =   1575
   End
   Begin VB.Label Label25 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1920
      TabIndex        =   33
      Top             =   3345
      Width           =   255
   End
   Begin VB.Label Label24 
      Caption         =   "Rate Per Day"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   4680
      TabIndex        =   32
      Top             =   2940
      Width           =   1335
   End
   Begin VB.Label Label23 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   6360
      TabIndex        =   31
      Top             =   2940
      Width           =   255
   End
   Begin VB.Label Label18 
      Caption         =   "Extra Working Days"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   2940
      Width           =   1695
   End
   Begin VB.Label Label16 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1920
      TabIndex        =   29
      Top             =   2940
      Width           =   255
   End
   Begin VB.Label Label8 
      Caption         =   "Total Working Days"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   4680
      TabIndex        =   28
      Top             =   1260
      Width           =   1695
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   6360
      TabIndex        =   27
      Top             =   1260
      Width           =   255
   End
   Begin VB.Label Label17 
      Caption         =   "Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   2505
      Width           =   495
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   1920
      TabIndex        =   25
      Top             =   2505
      Width           =   255
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1920
      TabIndex        =   24
      Top             =   2100
      Width           =   255
   End
   Begin VB.Label Label9 
      Caption         =   "Employee Code"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   120
      TabIndex        =   23
      Top             =   2100
      Width           =   1335
   End
End
Attribute VB_Name = "frmOTOfficersEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DaysInMonth As Integer

Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboEmpCode_Click()
If Len(cboEmpCode) = 0 Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
StrRecord = "SELECT Name,CurrRate,FracPayOT FROM Employee_Information WHERE ComID=" & CompanyID & "AND EmployeeCode='" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtEmpName.Text = " " & r![Name]
  txtRatePay.Text = Format(r![CurrRate], "##,##0.00")
  txtOverTime.Text = "0"
  txtFoodDays.Text = "0"
  txtRateOT.Text = Format(CSng(txtRatePay.Text / txtWorkDays.Text), "##,##0.00")
  txtOTPay.Text = "0.00"
  txtFoodPay.Text = "0.00"
  txtFoodAllow.Text = "0.00"
  txtFrac.Text = Format(r![FracPayOT], "##,##0.00")
  txtOthers.Text = "0.00"
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  txtTransportD.Text = "0.00"
  txtOthersD.Text = "0.00"
  ''txtFracD.Text = "0"
  optHeldNo.Value = True
  txtFracD.Text = NetPayment Mod 50
  txtNetPay.Text = Format(NetPayment, "##,##0.00")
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
    cboMonthName.Tag = cboMonthName.ItemData(cboMonthName.ListIndex)
    DaysInMonth = fncTotalDay(cboMonthName.Tag)
End Sub

Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cboSubDept_Click()
  cboEmpCode.Clear
  txtRateFood.Text = Format(V_rateFoodPay, "##,##0.00")
  txtExtFRate.Text = "5"
  If cboSubDept.Text = "WET PROCESSING" Then
    txtExtFRate.Text = "6"
    'If CompanyID = 1 Then
      txtRateFood.Text = "10.00"
    'End If
  End If
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_LostFocus()
''  If boJRMgt = True And boSRMgt = True Then
''    EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
''  ElseIf boJRMgt = True Then
''    EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
''  Else
''    If Mid(cboDept.Text, 1, 5) = "STAFF" Then
        EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
''    Else
''        EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
''    End If
''  End If
End Sub
Private Sub cmdAutoUpdate_Click()

Dim bytOneT As Byte, bytFiveH As Byte, bytOneH As Byte, bytFifty As Byte, bytTwenty As Byte
Dim bytTen As Byte, bytFive As Byte, bytTwo As Byte, bytOne As Byte
Dim curGross As Currency, curBasic As Currency, curOTPay As Currency, curFracPayD As Currency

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

If MsgBox("Are you sure to Auto Update OT", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute

StrRecord = "SELECT * FROM Emp_Monthly_Attend WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonthName.Text & "') AND (dtYear='" & PeriodYear & "')" _
          & " AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "') AND (RestOt>0));"
r.Open StrRecord, AttenDBConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(DollarRate,[Year],[Month],EmployeeCode,OTHours,FoodDays,FoodAllow," _
          & " DeptName,SubDeptName,WorkDays)VALUES(" & r![ComID] & ",'" & PeriodYear & "','" & cboMonthName.Text & "','" & r![empcode] & "'," _
          & " " & r![RestOt] & "," & r![OtFDay] & "," & r![OtExtF] & ",'" & cboDept.Text & "','" & cboSubDept.Text & "',30);"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

StrRecord = "SELECT EmployeeCode From Temp_Salary_And_Wages;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Employee Attendance not found", vbInformation, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

StrRecord = "SELECT Temp_Salary_And_Wages.EmployeeCode,Employee_Information.CurrRate,Employee_Information.FracPayOT,Temp_Salary_And_Wages.OTHours," _
          & " Temp_Salary_And_Wages.FoodDays,Temp_Salary_And_Wages.FoodAllow,Temp_Salary_And_Wages.WorkDays FROM Temp_Salary_And_Wages INNER JOIN Employee_Information" _
          & " ON (Temp_Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode) AND (Temp_Salary_And_Wages.DollarRate = Employee_Information.ComID);"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    curGross = CInt(r![CurrRate])
    curOTPay = CInt(r![OTHours] * (curGross / 30))
    curFoodPay = CInt((r![FoodAllow] * txtExtFRate.Text))
        
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET RatePay=" & curGross & ",OTPay=" & curOTPay & ",FoodPay=0," _
          & " FracPay=" & CInt(r![FracPayOT]) & ",OthersE=0,TransportD=0,OthersD=0,FoodAllow=" & curFoodPay & ",FracPayD=0 WHERE EmployeeCode='" & r![EmployeeCode] & "';"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET NetPayTK=([OTPay]+[FoodPay]+[FoodAllow]+[FracPay]+[OthersE])-([TransportD]+[OthersD]+[FracPayD]);"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET NetPayTK = 0 WHERE NetPayTK < 0;"
MainComm.Execute

StrRecord = "SELECT EmployeeCode,NetPayTK FROM Temp_Salary_And_Wages;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    curFracPayD = 0
    If r![NetPayTK] > 0 Then curFracPayD = r![NetPayTK] Mod 50
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ",NetPayTK=[NetPayTK]-" & curFracPayD & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

StrRecord = "SELECT EmployeeCode,NetPayTK From Temp_Salary_And_Wages GROUP BY EmployeeCode,NetPayTK;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    If r![NetPayTK] > 0 Then curGross = CInt(r![NetPayTK]) Else curGross = 0
    NoteCounting CDbl(curGross), bytOneT, bytFiveH, bytOneH, bytFifty, bytTwenty, bytTen, bytFive, bytTwo, bytOne

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FiveH=" & bytFiveH & ",OneH=" & bytOneH & ",Fifty=" & bytFifty & ",Twenty=" & bytTwenty & "," _
          & " Ten=" & bytTen & ",Five=" & bytFive & ",Two=" & bytTwo & ",One=" & bytOne & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
    MainComm.Execute
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Overtime_Entry WHERE ((Month='" & cboMonthName.Text & "') AND (Year='" & PeriodYear & "')" _
          & " AND (EmployeeCode='" & r![EmployeeCode] & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Overtime_Entry(ComID,[Year],[Month],EmployeeCode,RatePay,OTHours,FoodDays,OTPay,FoodPay,OthersE," _
      & " TransportD,OthersD,NetPayTK,DeptName,SubDeptName,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,WorkDays,Paid,HeldUp,FracPayOT,FracPayOTD)" _
      & " SELECT DollarRate,[Year],[Month],EmployeeCode,RatePay,OTHours,FoodDays,OTPay,FoodPay,OthersE,TransportD,OthersD,NetPayTK,DeptName," _
      & " SubDeptName,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,WorkDays,0 AS Paid,0 AS HeldUp,FracPay,FracPayD FROM Temp_Salary_And_Wages;"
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
Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub
Private Sub cmdSave_Click()

Dim TypeHeldUp As Byte
Dim V_OneT As Byte, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One As Byte

If optHeldNo.Value = True Then TypeHeldUp = 0 Else TypeHeldUp = 1

If Len(cboMonthName) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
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
If CInt(txtNetPay.Text) < 0 Then
  MsgBox "Net Payment must be 'grather' or 'equal' than '0'", vbCritical, cnstMsgInfo
  txtOverTime.SetFocus
  Exit Sub
End If

Set r = New Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

''StrRecord = "Select OTData From Lock_Data_Editing Where Comid = " & CompanyID & " and LockYear = " & PeriodYear & " and LockMonth = '" & cboMonthName.ListIndex + 1 & "'"
''MainComm.CommandText = StrRecord
''Set r = MainComm.Execute
''If r.EOF = False And r.BOF = False Then
''    If r.Fields(0).Value = 1 Then
''        MsgBox "Overtime  already locked of this month.", vbCritical, App.Title
''        cboMonthName.SetFocus
''    Exit Sub
''    End If
''End If

StrRecord = "SELECT EmployeeCode FROM OverTime_Entry WHERE ComID=" & CompanyID & "AND EmployeeCode='" & cboEmpCode & "'" _
          & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Overtime already Updated", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If
r.Close

If MsgBox("Are you sure Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

If CInt(txtFracD.Text) < 0 Then txtFracD.Text = "0"
txtFracD.Refresh

NoteCounting CInt(txtNetPay.Text) - CInt(txtFracD.Text), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO OverTime_Entry VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonthName.Text & "','" & PeriodYear & "'," _
      & " " & CInt(txtRatePay.Text) & "," & CSng(txtOverTime.Text) & "," & CByte(txtFoodDays.Text) & "," & CInt(txtOTPay.Text) & "," & CInt(txtFoodPay.Text) & "," _
      & " " & CInt(txtOthers.Text) & "," & CInt(txtTransportD.Text) & "," & CInt(txtOthersD.Text) & "," & CInt(txtNetPay.Text) - CInt(txtFracD.Text) & ",0," & TypeHeldUp & "," _
      & " '" & cboDept.Text & "','" & cboSubDept.Text & "'," & CByte(txtWorkDays.Text) & "," & V_OneT & "," & V_FiveH & "," & V_OneH & "," & V_Fifty & "," & V_Twenty & "," _
      & " " & V_Ten & "," & V_Five & "," & V_Two & "," & V_One & "," & CInt(txtFoodAllow.Text) & "," & CInt(txtFrac.Text) & "," & CInt(txtFracD.Text) & ", 'F');"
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
  cmdUpdate.Visible = True
  cmdAutoUpdate.Visible = True
  txtExtFRate.Visible = True
End Sub
Private Sub cmdUpdate_Click()

Dim bytOneT As Byte, bytFiveH As Byte, bytOneH As Byte, bytFifty As Byte, bytTwenty As Byte
Dim bytTen As Byte, bytFive As Byte, bytTwo As Byte, bytOne As Byte
Dim curGross As Currency, curOTPay As Currency, curFoodPay As Currency, curFracPayD As Currency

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
If Len(txtExtFRate) = 0 Then
  MsgBox "Enter Rate of Extra Food Allow", vbInformation, cnstMsgInfo
  txtExtFRate.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Auto Update OT", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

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

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(DollarRate,[Month],[Year],EmployeeCode,OTHours,FoodDays,DeptName,SubDeptName,WorkDays)" _
      & " SELECT Pay_Advice_Officer.ComID,Pay_Advice_Officer.Month,Pay_Advice_Officer.Year,Pay_Advice_Officer.EmpCode,Pay_Advice_Officer.ExtDay," _
      & " Pay_Advice_Officer.TiffinDay,Pay_Advice_Officer.Dept,Pay_Advice_Officer.SubDept,30 AS WorkDays From Pay_Advice_Officer" _
      & " WHERE (((Pay_Advice_Officer.ComID)=" & CompanyID & ") AND ((Pay_Advice_Officer.Month)='" & cboMonthName.Text & "')" _
      & " AND ((Pay_Advice_Officer.Year)='" & PeriodYear & "') AND ((Pay_Advice_Officer.ExtDay)>0) AND ((Pay_Advice_Officer.Dept)='" & cboDept.Text & "'));"
MainComm.Execute

StrRecord = "SELECT EmployeeCode From Temp_Salary_And_Wages;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Pay Advice not found", vbInformation, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

StrRecord = "SELECT Temp_Salary_And_Wages.EmployeeCode,Employee_Information.CurrRate,Employee_Information.FracPayOT,Temp_Salary_And_Wages.OTHours,Temp_Salary_And_Wages.FoodDays FROM Temp_Salary_And_Wages" _
          & " INNER JOIN Employee_Information ON (Temp_Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode) AND (Temp_Salary_And_Wages.DollarRate = Employee_Information.ComID);"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    curGross = CInt(r![CurrRate])
    curOTPay = CInt(r![OTHours] * (curGross / 30))
    curFoodPay = CInt((r![FoodDays] * txtExtFRate.Text))
        
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET RatePay=" & curGross & ",OTPay=" & curOTPay & ",FoodPay=0,FracPay=" & CInt(r![FracPayOT]) & "," _
          & " OthersE=0,TransportD=0,FracPayD=0,OthersD=0,FoodAllow=" & curFoodPay & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM OverTime_Entry WHERE ((Month='" & cboMonthName.Text & "') AND (Year='" & PeriodYear & "')" _
          & " AND (EmployeeCode='" & r![EmployeeCode] & "') AND (DeptName='" & cboDept.Text & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET NetPayTK=([OTPay]+[FoodPay]+[FoodAllow]+[FracPay]+[OthersE])-([TransportD]+[OthersD]+[FracPayD]);"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET NetPayTK = 0 WHERE NetPayTK < 0;"
MainComm.Execute

StrRecord = "SELECT EmployeeCode,NetPayTK FROM Temp_Salary_And_Wages;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    curFracPayD = 0
    If r![NetPayTK] > 0 Then curFracPayD = r![NetPayTK] Mod 50
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ",NetPayTK=[NetPayTK]-" & curFracPayD & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

StrRecord = "SELECT EmployeeCode,NetPayTK From Temp_Salary_And_Wages GROUP BY EmployeeCode,NetPayTK;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    If r![NetPayTK] > 0 Then curGross = CInt(r![NetPayTK]) Else curGross = 0
    NoteCounting CDbl(curGross), bytOneT, bytFiveH, bytOneH, bytFifty, bytTwenty, bytTen, bytFive, bytTwo, bytOne
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FiveH=" & bytFiveH & ",OneH=" & bytOneH & ",Fifty=" & bytFifty & ",Twenty=" & bytTwenty & "," _
          & " Ten=" & bytTen & ",Five=" & bytFive & ",Two=" & bytTwo & ",One=" & bytOne & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO OverTime_Entry(ComID,[Year],[Month],EmployeeCode,RatePay,OTHours,FoodDays,OTPay,FoodPay,OthersE," _
      & " TransportD,OthersD,NetPayTK,DeptName,SubDeptName,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,WorkDays,Paid,HeldUp,FracPayOT,FracPayOTD)" _
      & " SELECT DollarRate,[Year],[Month],EmployeeCode,RatePay,OTHours,FoodDays,OTPay,FoodPay,OthersE,TransportD,OthersD,NetPayTK,DeptName," _
      & " SubDeptName,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,WorkDays,0 AS Paid,0 AS HeldUp,FracPay,FracPayD FROM Temp_Salary_And_Wages;"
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
Private Sub Form_Load()

MDIfrmMain.lblCaption.Caption = "Overtime Entry of Staff"

Call DeptName(cboDept)
Call prcMonthName(cboMonthName)

cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
DaysInMonth = fncTotalDay(cboMonthName.Tag)
txtWorkDays.Text = DaysInMonth

rateFoodPay

Set r = New ADODB.Recordset
StrRecord = "SELECT FoodPayM FROM Company_Information WHERE ID=" & CompanyID & ";"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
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
  Set frmOTOfficersEntry = Nothing
End Sub
Private Sub txtFoodAllow_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFoodAllow_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtOthers.SetFocus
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
  txtFracD.Text = Format(NetPayment Mod 50, "##,##0")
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

On Error GoTo ErrorHandler
txtFoodPay.Text = Format(CInt(txtFoodDays.Text * txtRateFood.Text), "##,##0.00")
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
txtFracD.Text = Format(NetPayment Mod 50, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  txtFoodDays.SetFocus
  Err.Number = 0
End If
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
If Len(txtFoodPay) <> 0 Then txtFoodPay.Text = Format(txtFoodPay.Text, "##,##0.00") Else txtFoodPay.Text = "0.00"
If Len(txtRatePay) <> 0 Then
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  txtFracD.Text = Format(NetPayment Mod 50, "##,##0")
  txtNetPay.Text = Format(NetPayment, "##,##0.00")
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
Private Sub txtFracD_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFracD_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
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
  txtFracD.Text = Format(NetPayment Mod 50, "##,##0")
  txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtOthersD_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOthersD_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  cmdSave.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtOthersD_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtOthersD_LostFocus()
  If Len(txtOthersD) <> 0 Then txtOthersD.Text = Format(txtOthersD.Text, "##,##0.00") Else txtOthersD.Text = "0.00"
  txtFracD.Text = Format(NetPayment Mod 50, "##,##0")
  txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtOTPay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOverTime_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOverTime_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtOverTime_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtOverTime_LostFocus()
On Error GoTo ErrorHandler

If txtOverTime.Text <> "" Then
  txtOTPay.Text = Format(CInt(txtOverTime.Text * txtRateOT.Text), "##,##0.00")
Else
  txtOverTime.Text = "0"
  ''txtRatePay.Text = "0"
  ''txtRateOT.Text = "0"
  ''txtRateFood.Text = "0"
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
txtFracD.Text = Format(NetPayment Mod 50, "##,##0")
txtNetPay.Text = Format(NetPayment, "##,##0.00")

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  txtOverTime.SetFocus
  Err.Number = 0
End If
End Sub
Private Sub txtRateFood_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtRateOT_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTotalAmount_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTransportD_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTransportD_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  txtOthersD.SetFocus
ElseIf KeyCode = vbKeyPageDown Then
  cmdSave.SetFocus
End If
End Sub
Private Sub txtTransportD_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtTransportD_LostFocus()
  If Len(txtTransportD) <> 0 Then txtTransportD.Text = Format(txtTransportD.Text, "##,##0.00") Else txtTransportD.Text = "0.00"
  txtFracD.Text = Format(NetPayment Mod 50, "##,##0")
  txtNetPay.Text = Format(NetPayment, "##,##0.00")
End Sub
Private Sub txtWorkDays_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Function TotalAmount() As Integer
  Dim fOverTime As Integer, fFoodPay As Integer, fFoodAllow As Integer, fFraction As Integer, fOthers As Integer
  If Len(txtOTPay) <> 0 Then fOverTime = CInt(txtOTPay.Text) Else fOverTime = 0#
  If Len(txtFoodPay) <> 0 Then fFoodPay = CInt(txtFoodPay.Text) Else fFoodPay = 0#
  If Len(txtFoodAllow) <> 0 Then fFoodAllow = CInt(txtFoodAllow.Text) Else fFoodAllow = 0#
  If Len(txtFrac) <> 0 Then fFraction = CInt(txtFrac.Text) Else fFraction = 0#
  If Len(txtOthers) <> 0 Then fOthers = CInt(txtOthers.Text) Else fOthers = 0#
  TotalAmount = fOverTime + fFoodPay + fFoodAllow + fFraction + fOthers
End Function
Function NetPayment() As Integer
  Dim fTotalAmount As Integer, fTransportD As Integer, fFractionD As Integer, fOthersD As Integer
  If Len(txtTotalAmount) <> 0 Then fTotalAmount = CInt(txtTotalAmount.Text) Else fTotalAmount = 0#
  If Len(txtTransportD) <> 0 Then fTransportD = CInt(txtTransportD.Text) Else fTransportD = 0#
  fFractionD = 0#
  If Len(txtOthersD) <> 0 Then fOthersD = CInt(txtOthersD.Text) Else fOthersD = 0#
  NetPayment = fTotalAmount - (fTransportD + fFractionD + fOthersD)
End Function
Sub TextBoxNull()
  txtEmpName.Text = ""
  txtRatePay.Text = ""
  txtFoodDays.Text = ""
  txtOverTime.Text = ""
  txtRateOT.Text = ""
  txtOTPay.Text = ""
  txtFoodPay.Text = ""
  txtFoodAllow.Text = ""
  txtFrac.Text = ""
  txtOthers.Text = ""
  txtTotalAmount.Text = ""
  txtTransportD.Text = ""
  txtOthersD.Text = ""
  txtFracD.Text = ""
  txtNetPay.Text = ""
  optHeldNo.Value = True
End Sub
