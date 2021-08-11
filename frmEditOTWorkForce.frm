VERSION 5.00
Begin VB.Form frmEditOTWorkForce 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8025
   ClientLeft      =   1560
   ClientTop       =   2040
   ClientWidth     =   8355
   ControlBox      =   0   'False
   Icon            =   "frmEditOTWorkForce.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8025
   ScaleWidth      =   8355
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Left            =   4500
      TabIndex        =   49
      Top             =   3780
      Width           =   3735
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
         TabIndex        =   53
         Top             =   300
         Width           =   975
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
         TabIndex        =   52
         Top             =   300
         Width           =   255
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
         TabIndex        =   51
         Top             =   735
         Width           =   255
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
         TabIndex        =   50
         Top             =   735
         Width           =   1335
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
      Left            =   180
      TabIndex        =   54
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
         TabIndex        =   72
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
         TabIndex        =   71
         Top             =   1470
         Width           =   1185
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
         TabIndex        =   64
         Top             =   1095
         Width           =   1455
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
         TabIndex        =   63
         Top             =   1090
         Width           =   255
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
         TabIndex        =   62
         Top             =   700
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
         TabIndex        =   61
         Top             =   700
         Width           =   1095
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
         TabIndex        =   60
         Top             =   1845
         Width           =   255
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
         TabIndex        =   59
         Top             =   1845
         Width           =   1335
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
         TabIndex        =   58
         Top             =   2235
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
         TabIndex        =   57
         Top             =   2235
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
         TabIndex        =   56
         Top             =   315
         Width           =   1215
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
         TabIndex        =   55
         Top             =   315
         Width           =   255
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
      Left            =   4500
      TabIndex        =   68
      Top             =   4860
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
         Top             =   270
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
         Top             =   660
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
         TabIndex        =   74
         Top             =   270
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
         TabIndex        =   73
         Top             =   270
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
         TabIndex        =   70
         Top             =   660
         Width           =   1215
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
         TabIndex        =   69
         Top             =   660
         Width           =   255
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
      Left            =   180
      TabIndex        =   65
      Top             =   6360
      Width           =   4215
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
         TabIndex        =   67
         Top             =   180
         Width           =   255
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
         TabIndex        =   66
         Top             =   195
         Width           =   975
      End
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   4500
      TabIndex        =   48
      Top             =   6000
      Width           =   3735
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
         Left            =   1320
         TabIndex        =   19
         ToolTipText     =   "Click for Form Close"
         Top             =   260
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         BackColor       =   &H00C0C000&
         Caption         =   "&Delete"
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
         Left            =   120
         TabIndex        =   20
         ToolTipText     =   "Click for Delete Record"
         Top             =   260
         Width           =   1095
      End
      Begin VB.CommandButton cmdSave 
         BackColor       =   &H00C0C000&
         Caption         =   "&Update"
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
         Left            =   2520
         TabIndex        =   18
         ToolTipText     =   "Click for Save Record"
         Top             =   260
         Width           =   1095
      End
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
      Left            =   2220
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   25
      Top             =   2505
      Width           =   6015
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
      Left            =   2220
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2100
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
      Left            =   6540
      Locked          =   -1  'True
      MaxLength       =   2
      TabIndex        =   24
      Top             =   1260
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
      Height          =   315
      Left            =   2220
      TabIndex        =   4
      Top             =   2940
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
      Left            =   6540
      Locked          =   -1  'True
      TabIndex        =   23
      Text            =   "0"
      Top             =   2940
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
      Height          =   315
      Left            =   2220
      TabIndex        =   5
      Top             =   3345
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
      Left            =   6540
      Locked          =   -1  'True
      TabIndex        =   22
      Text            =   "0"
      Top             =   3345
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
      Left            =   2220
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1260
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
      Left            =   6540
      Locked          =   -1  'True
      TabIndex        =   21
      Text            =   "0"
      Top             =   2100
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
      Left            =   2220
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1680
      Width           =   2175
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
      Left            =   6540
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1680
      Width           =   1695
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   77
      Top             =   7080
      Width           =   8415
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Edit OT Work Force"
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
      Width           =   2925
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   75
      Top             =   0
      Width           =   8415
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
      Left            =   180
      TabIndex        =   47
      Top             =   2100
      Width           =   1335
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
      Left            =   1980
      TabIndex        =   46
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
      Index           =   1
      Left            =   1980
      TabIndex        =   45
      Top             =   2505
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
      Left            =   180
      TabIndex        =   44
      Top             =   2505
      Width           =   495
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
      Left            =   6300
      TabIndex        =   43
      Top             =   1260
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
      Left            =   4620
      TabIndex        =   42
      Top             =   1260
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
      Left            =   1980
      TabIndex        =   41
      Top             =   2940
      Width           =   255
   End
   Begin VB.Label Label18 
      Caption         =   "Over Time Hours"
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
      Left            =   180
      TabIndex        =   40
      Top             =   2940
      Width           =   1695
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
      Left            =   6300
      TabIndex        =   39
      Top             =   2940
      Width           =   255
   End
   Begin VB.Label Label24 
      Caption         =   "Rate Per Hour"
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
      Left            =   4620
      TabIndex        =   38
      Top             =   2940
      Width           =   1335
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
      Left            =   1980
      TabIndex        =   37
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
      Left            =   180
      TabIndex        =   36
      Top             =   3345
      Width           =   1575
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
      Left            =   6300
      TabIndex        =   35
      Top             =   3345
      Width           =   255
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
      Left            =   4620
      TabIndex        =   34
      Top             =   3345
      Width           =   1335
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
      Left            =   180
      TabIndex        =   33
      Top             =   1260
      Width           =   1455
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
      Left            =   1980
      TabIndex        =   32
      Top             =   1260
      Width           =   255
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
      Left            =   6300
      TabIndex        =   31
      Top             =   2100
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
      Left            =   4620
      TabIndex        =   30
      Top             =   2100
      Width           =   1335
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
      Left            =   1980
      TabIndex        =   29
      Top             =   1680
      Width           =   255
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
      Left            =   180
      TabIndex        =   28
      Top             =   1680
      Width           =   1575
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
      Left            =   4620
      TabIndex        =   27
      Top             =   1680
      Width           =   1455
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
      Left            =   6300
      TabIndex        =   26
      Top             =   1680
      Width           =   255
   End
End
Attribute VB_Name = "frmEditOTWorkForce"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DaysInMonth As Integer

Private Sub cboDept_Click()
  SubDeptName cboSubDept, cboDept
  txtRateFood.Text = Format(V_rateFoodPay, "##,##0.00")
  If cboDept.Text = "WET PROCESSING" Then
    'If CompanyID = 1 Then
      txtRateFood.Text = "10.00"
    'End If
  End If
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboEmpCode_Click()
If Len(cboEmpCode) = 0 Then Exit Sub

On Error GoTo ErrorHandler

Set r = New ADODB.Recordset
StrRecord = "SELECT * FROM OverTime_Entry WHERE ComID=" & CompanyID & "AND EmployeeCode='" & cboEmpCode.Text & "'" _
          & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  If r![WSTATUS] <> "W" Then
    r.Close
    Call TextBoxNull
    Exit Sub
  End If
  txtRatePay.Text = Format(r![RatePay], "##,##0.00")
  txtOverTime.Text = r![OTHours]
  txtFoodDays.Text = r![FoodDays]
  txtOTPay.Text = Format(r![OTPay], "##,##0.00")
  If r![OTPay] > 0 Then
    txtRateOT.Text = Format((r![RatePay] * 60 / 100) / 104, "##,##0.000")
    'txtRateOT.Text = Format(r![OTPay] / r![OTHours], "##,##0.000")
  Else
    txtRateOT.Text = Format((r![RatePay] * 60 / 100) / 104, "##,##0.000")
  End If
  txtFoodPay.Text = Format(r![FoodPay], "##,##0.00")
  txtFoodAllow.Text = Format(r![FoodAllow], "##,##0.00")
  txtFrac.Text = Format(r![FracPayOT], "##,##0.00")
  txtOthers.Text = Format(r![OthersE], "##,##0.00")
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  txtTransportD.Text = Format(r![TransportD], "##,##0.00")
  txtOthersD.Text = Format(r![OthersD], "##,##0.00")
  txtFracD.Text = Format(r![FracPayOTD], "##0")
  txtNetPay.Text = Format(r![NetPayTK], "##,##0.00")
  If r![HeldUp] = True Then optHeldYes.Value = True Else optHeldNo.Value = True
End If
r.Close

StrRecord = "SELECT Name FROM Employee_Information WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then txtEmpName.Text = " " & r![Name]
r.Close
                    
On Error GoTo ErrorHandler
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
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cboMonthName_Click()
    DaysInMonth = fncTotalDay(cboMonthName.ListIndex + 1)
    txtWorkDays = DaysInMonth
End Sub

Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cboSubDept_LostFocus()
''  If boJRMgt = True And boSRMgt = True Then
''    EmpCodeMonthlyOT cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
''  ElseIf boJRMgt = True Then
''    EmpCodeMonthlyOT cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
''  Else
''    If Mid(cboDept.Text, 1, 5) = "STAFF" Then
''        EmpCodeMonthlyOT cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
''    Else
        EmpCodeMonthlyOT cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
''    End If
''  End If
End Sub
Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub
Private Sub cmdDelete_Click()

StrRecord = "Select OTData From Lock_Data_Editing Where Comid = " & CompanyID & " and LockYear = " & PeriodYear & " and LockMonth = '" & cboMonthName.ListIndex + 1 & "'"
MainComm.CommandText = StrRecord
Set r = MainComm.Execute
If r.EOF = False And r.BOF = False Then
    If r.Fields(0).Value = 1 Then
        MsgBox "Overtime  already locked of this month.", vbCritical, App.Title
        cboMonthName.SetFocus
    Exit Sub
    End If
End If
    
If MsgBox("Are you sure to Delete this Record Permanently", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500


MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM OverTime_Entry WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "'" _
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
Private Sub cmdSave_Click()

Dim TypeHeldUp As Byte
Dim V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One As Byte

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

StrRecord = "Select OTData From Lock_Data_Editing Where Comid = " & CompanyID & " and LockYear = " & PeriodYear & " and LockMonth = '" & cboMonthName.ListIndex + 1 & "'"
MainComm.CommandText = StrRecord
Set r = MainComm.Execute
If r.EOF = False And r.BOF = False Then
    If r.Fields(0).Value = 1 Then
        MsgBox "Overtime  already locked of this month.", vbCritical, App.Title
        cboMonthName.SetFocus
    Exit Sub
    End If
End If
    
If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

If CInt(txtFracD.Text) < 0 Then txtFracD.Text = "0"
txtFracD.Refresh
txtNetPay.Text = Format(NetPayment, "##,##0.00")
txtNetPay.Refresh

NoteCounting CInt(txtNetPay.Text) - CInt(txtFracD.Text), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET OTHours=" & CSng(txtOverTime.Text) & ",FoodDays=" & CByte(txtFoodDays.Text) & "," _
      & " OTPay=" & CInt(txtOTPay.Text) & ",FoodPay=" & CInt(txtFoodPay.Text) & ",FoodAllow=" & CInt(txtFoodAllow.Text) & "," _
      & " OthersE=" & CInt(txtOthers.Text) & ",TransportD=" & CInt(txtTransportD.Text) & ",OthersD=" & CInt(txtOthersD.Text) & "," _
      & " NetPayTK=" & CInt(txtNetPay.Text) - CInt(txtFracD.Text) & ",OneT=" & V_OneT & ",FiveH=" & V_FiveH & ",OneH=" & V_OneH & ",Fifty=" & V_Fifty & "," _
      & " Twenty=" & V_Twenty & ",Ten=" & V_Ten & ",Five=" & V_Five & ",Two=" & V_Two & ",One=" & V_One & ",HeldUp=" & TypeHeldUp & "" _
      & " WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "'AND Month='" & cboMonthName.Text & "'" _
      & " AND Year='" & PeriodYear & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"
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

MDIfrmMain.lblCaption.Caption = "Edit Overtime of Work Force"

DeptName cboDept
prcMonthName cboMonthName

cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
DaysInMonth = fncTotalDay(cboMonthName.ListIndex + 1)
txtWorkDays.Text = DaysInMonth

Set r = New ADODB.Recordset
StrRecord = "SELECT FoodPayM FROM Company_Information WHERE ID=" & CompanyID & ";"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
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
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEditOTWorkForce = Nothing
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
  If KeyCode = 13 Then SendKeys "{TAB}"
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
If Len(txtFoodPay) <> 0 Then txtFoodPay.Text = Format(txtFoodPay, "##,##0.00") Else txtFoodPay.Text = "0.00"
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
If Len(txtOverTime) = 0 Then
  txtOverTime.Text = "0"
Else
  If Val(txtOverTime.Text) > 150 Then
    If MsgBox("Overtime shows excess, Continue...", vbCritical + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then
      txtOverTime.SetFocus
      Exit Sub
    End If
  End If
End If

On Error GoTo ErrorHandler
txtOTPay.Text = Format(CInt(CSng(txtOverTime.Text) * txtRateOT.Text), "##,##0.00")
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
Private Sub txtWorkDays_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub

'//--- Functions ---//'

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
