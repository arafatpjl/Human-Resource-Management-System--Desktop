VERSION 5.00
Begin VB.Form frmMWorkForceEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8606
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   11310
   ControlBox      =   0   'False
   Icon            =   "frmMWorkForceEntry.frx":0000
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
      TabIndex        =   179
      Top             =   2678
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
      TabIndex        =   178
      Top             =   2288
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
      TabIndex        =   176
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
      Left            =   9480
      Locked          =   -1  'True
      TabIndex        =   34
      Top             =   4992
      Width           =   1095
   End
   Begin VB.Frame Frame9 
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
      Left            =   210
      TabIndex        =   159
      Top             =   4440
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
         Left            =   3450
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
         Height          =   255
         Left            =   1800
         TabIndex        =   167
         Top             =   240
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
         Left            =   450
         TabIndex        =   166
         Top             =   510
         Width           =   885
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
         Left            =   1800
         TabIndex        =   165
         Top             =   510
         Width           =   255
      End
      Begin VB.Label Label6 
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
         TabIndex        =   164
         Top             =   234
         Width           =   1248
      End
      Begin VB.Label Label4 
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
         TabIndex        =   163
         Top             =   234
         Width           =   1248
      End
      Begin VB.Label Label5 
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
         TabIndex        =   162
         Top             =   240
         Width           =   1245
      End
      Begin VB.Label Label3 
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
         TabIndex        =   161
         Top             =   240
         Width           =   1245
      End
      Begin VB.Label Label2 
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
         TabIndex        =   160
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
      Top             =   3744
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
      ForeColor       =   &H00800080&
      Height          =   300
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   74
      Top             =   3744
      Width           =   2055
   End
   Begin VB.CheckBox chkDept 
      Caption         =   "Update Full Department"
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
      Left            =   270
      TabIndex        =   152
      Top             =   8010
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.CheckBox chkFraction 
      Caption         =   "Fraction Addition"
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
      Left            =   9510
      TabIndex        =   151
      Top             =   4550
      Value           =   1  'Checked
      Width           =   1035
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
      TabIndex        =   75
      Top             =   4095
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
      TabIndex        =   9
      Top             =   4095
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
      Left            =   6690
      TabIndex        =   40
      Top             =   8040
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
      Left            =   9570
      TabIndex        =   38
      Top             =   8040
      Width           =   1335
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
      Left            =   8130
      TabIndex        =   39
      Top             =   8040
      Width           =   1335
   End
   Begin VB.TextBox txtAttBonusB 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1350
      TabIndex        =   139
      Top             =   3015
      Visible         =   0   'False
      Width           =   615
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
      Left            =   1350
      TabIndex        =   138
      Top             =   2655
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
      Left            =   1350
      TabIndex        =   137
      Top             =   2280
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
      Left            =   1350
      TabIndex        =   136
      Top             =   1890
      Visible         =   0   'False
      Width           =   615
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
      Left            =   -600
      TabIndex        =   135
      Top             =   270
      Width           =   345
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00C0C000&
      Caption         =   "Auto Update Salary"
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
      Left            =   3330
      TabIndex        =   134
      ToolTipText     =   "Update Record"
      Top             =   8040
      Visible         =   0   'False
      Width           =   2745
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
      Left            =   2250
      TabIndex        =   5
      Top             =   2655
      Width           =   2175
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
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   71
      Top             =   2655
      Width           =   2055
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
      Height          =   2295
      Left            =   6315
      TabIndex        =   50
      Top             =   5310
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
      Begin VB.Label Label81 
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
         TabIndex        =   175
         Top             =   1590
         Width           =   1365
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
         Left            =   1440
         TabIndex        =   174
         Top             =   1590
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
         TabIndex        =   114
         Top             =   1260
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
         TabIndex        =   113
         Top             =   1260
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
         TabIndex        =   112
         Top             =   930
         Width           =   855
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
         TabIndex        =   111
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
         TabIndex        =   110
         Top             =   600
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
         TabIndex        =   109
         Top             =   600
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
         TabIndex        =   54
         Top             =   1920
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
         TabIndex        =   53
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
         TabIndex        =   52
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
         TabIndex        =   51
         Top             =   270
         Width           =   975
      End
   End
   Begin VB.Frame Frame7 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   9900
      TabIndex        =   127
      Top             =   2080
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
         Height          =   195
         Left            =   645
         TabIndex        =   46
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
         Height          =   195
         Left            =   0
         TabIndex        =   45
         Top             =   100
         Width           =   615
      End
   End
   Begin VB.Frame Frame6 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   9900
      TabIndex        =   126
      Top             =   1729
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
         Height          =   195
         Left            =   0
         TabIndex        =   43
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
         Height          =   195
         Left            =   645
         TabIndex        =   44
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   615
      End
   End
   Begin VB.Frame Frame5 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   9900
      TabIndex        =   125
      Top             =   1365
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
         Height          =   195
         Left            =   0
         TabIndex        =   41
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
         Height          =   195
         Left            =   645
         TabIndex        =   42
         Top             =   120
         UseMaskColor    =   -1  'True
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
      Left            =   8970
      TabIndex        =   115
      Top             =   2574
      Width           =   2070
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
         TabIndex        =   49
         Top             =   1380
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
         TabIndex        =   47
         Top             =   600
         Width           =   615
      End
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
         TabIndex        =   48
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
         TabIndex        =   122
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
         TabIndex        =   121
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
         TabIndex        =   120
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
         TabIndex        =   119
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
         TabIndex        =   118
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
         TabIndex        =   117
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
         TabIndex        =   116
         Top             =   1380
         Width           =   255
      End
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
      Left            =   2250
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   78
      Top             =   1890
      Width           =   6495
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
      Left            =   6690
      Locked          =   -1  'True
      MaxLength       =   2
      TabIndex        =   77
      Top             =   780
      Width           =   2055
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
      Left            =   2250
      TabIndex        =   4
      Top             =   2280
      Width           =   2175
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
      Left            =   2250
      TabIndex        =   6
      Top             =   3015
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
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   72
      Top             =   3015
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
      Left            =   2250
      TabIndex        =   7
      Top             =   3375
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
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   73
      Top             =   3375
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
      Left            =   2250
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   780
      Width           =   2175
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
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   76
      Top             =   1530
      Width           =   2055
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
      Left            =   6690
      Locked          =   -1  'True
      TabIndex        =   70
      Top             =   2280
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
      Left            =   2250
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1155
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
      Left            =   6690
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1155
      Width           =   2055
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
      Left            =   2250
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1530
      Width           =   2175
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
      Height          =   2295
      Left            =   210
      TabIndex        =   55
      Top             =   5310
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
         TabIndex        =   173
         Top             =   1920
         Width           =   255
      End
      Begin VB.Label Label47 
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
         TabIndex        =   172
         Top             =   1920
         Width           =   1245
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
         Height          =   255
         Left            =   4440
         TabIndex        =   171
         Top             =   1260
         Width           =   255
      End
      Begin VB.Label Label21 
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
         TabIndex        =   170
         Top             =   1260
         Width           =   1065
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
         Left            =   4440
         TabIndex        =   169
         Top             =   930
         Width           =   255
      End
      Begin VB.Label Label19 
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
         TabIndex        =   168
         Top             =   930
         Width           =   1155
      End
      Begin VB.Label Label98 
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
         TabIndex        =   154
         Top             =   1590
         Width           =   1335
      End
      Begin VB.Label Label97 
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
         TabIndex        =   153
         Top             =   1590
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
         Left            =   120
         TabIndex        =   150
         Top             =   1920
         Width           =   1335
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
         Left            =   1440
         TabIndex        =   149
         Top             =   1920
         Width           =   255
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
         TabIndex        =   144
         Top             =   1260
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
         TabIndex        =   143
         Top             =   1260
         Width           =   1335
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
         TabIndex        =   129
         Top             =   600
         Width           =   1275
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
         TabIndex        =   128
         Top             =   600
         Width           =   255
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
         TabIndex        =   65
         Top             =   600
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
         TabIndex        =   64
         Top             =   600
         Width           =   1275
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
         Left            =   120
         TabIndex        =   63
         Top             =   930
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
         Left            =   1440
         TabIndex        =   62
         Top             =   930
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
         TabIndex        =   61
         Top             =   1590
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
         TabIndex        =   60
         Top             =   1590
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
         TabIndex        =   59
         Top             =   270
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
         TabIndex        =   58
         Top             =   270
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
         TabIndex        =   57
         Top             =   270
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
         Left            =   120
         TabIndex        =   56
         Top             =   270
         Width           =   1215
      End
   End
   Begin VB.Frame Frame3 
      Height          =   2295
      Left            =   9375
      TabIndex        =   66
      Top             =   5310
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
         Left            =   150
         TabIndex        =   69
         Top             =   210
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
         Left            =   150
         TabIndex        =   68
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
         TabIndex        =   67
         Top             =   1590
         Width           =   1215
      End
   End
   Begin VB.Label Label83 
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
      TabIndex        =   177
      Top             =   767
      Width           =   2210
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
      Height          =   260
      Left            =   2015
      TabIndex        =   158
      Top             =   3744
      Width           =   260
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
      Height          =   260
      Left            =   208
      TabIndex        =   157
      Top             =   3744
      Width           =   1391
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
      Height          =   260
      Left            =   6448
      TabIndex        =   156
      Top             =   3744
      Width           =   260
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
      Height          =   260
      Left            =   4771
      TabIndex        =   155
      Top             =   3744
      Width           =   1690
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
      TabIndex        =   148
      Top             =   4095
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
      TabIndex        =   147
      Top             =   4095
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
      TabIndex        =   146
      Top             =   4095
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
      TabIndex        =   145
      Top             =   4095
      Width           =   255
   End
   Begin VB.Label Label86 
      BackColor       =   &H8000000D&
      Height          =   855
      Left            =   -30
      TabIndex        =   142
      Top             =   7800
      Width           =   11535
   End
   Begin VB.Label Label85 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Monthly Data Entry - Work Force"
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
      TabIndex        =   141
      Top             =   120
      Width           =   4845
   End
   Begin VB.Label Label84 
      BackColor       =   &H8000000D&
      Height          =   675
      Left            =   0
      TabIndex        =   140
      Top             =   0
      Width           =   12015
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
      TabIndex        =   133
      Top             =   2655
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
      TabIndex        =   132
      Top             =   2655
      Width           =   1245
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
      TabIndex        =   131
      Top             =   2655
      Width           =   255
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
      TabIndex        =   130
      Top             =   2655
      Width           =   1695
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
      Left            =   8940
      TabIndex        =   124
      Top             =   2158
      Width           =   615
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
      Left            =   9660
      TabIndex        =   123
      Top             =   2158
      Width           =   255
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
      Left            =   9660
      TabIndex        =   108
      Top             =   1807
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
      Left            =   8940
      TabIndex        =   107
      Top             =   1807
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
      Left            =   9660
      TabIndex        =   106
      Top             =   1443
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
      Left            =   8940
      TabIndex        =   105
      Top             =   1443
      Width           =   735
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
      TabIndex        =   104
      Top             =   1530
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
      TabIndex        =   103
      Top             =   1530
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
      TabIndex        =   102
      Top             =   1890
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
      TabIndex        =   101
      Top             =   1890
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
      TabIndex        =   100
      Top             =   780
      Width           =   255
   End
   Begin VB.Label Label8 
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
      Height          =   255
      Left            =   4770
      TabIndex        =   99
      Top             =   780
      Width           =   1695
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
      TabIndex        =   98
      Top             =   2280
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
      TabIndex        =   97
      Top             =   2280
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
      TabIndex        =   96
      Top             =   3015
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
      Left            =   210
      TabIndex        =   95
      Top             =   3015
      Width           =   1545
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
      TabIndex        =   94
      Top             =   3015
      Width           =   255
   End
   Begin VB.Label Label24 
      Alignment       =   1  'Right Justify
      Caption         =   "Rate Per Hour "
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
      TabIndex        =   93
      Top             =   3015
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
      TabIndex        =   92
      Top             =   3375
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
      TabIndex        =   91
      Top             =   3375
      Width           =   1395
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
      TabIndex        =   90
      Top             =   3375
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
      TabIndex        =   89
      Top             =   3375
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
      TabIndex        =   88
      Top             =   780
      Width           =   1455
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
      TabIndex        =   87
      Top             =   780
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
      TabIndex        =   86
      Top             =   1530
      Width           =   255
   End
   Begin VB.Label Label31 
      Alignment       =   1  'Right Justify
      Caption         =   "Gross Pay "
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
      TabIndex        =   85
      Top             =   1530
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
      TabIndex        =   84
      Top             =   2280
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
      TabIndex        =   83
      Top             =   2280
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
      TabIndex        =   82
      Top             =   1155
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
      TabIndex        =   81
      Top             =   1155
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
      TabIndex        =   80
      Top             =   1155
      Width           =   1245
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
      TabIndex        =   79
      Top             =   1155
      Width           =   255
   End
End
Attribute VB_Name = "frmMWorkForceEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DaysInMonth As Integer
Dim Attbonussign As Integer, boPFValidity As Boolean
Dim Attbonussign2 As Integer, boPFMember As Boolean
Dim strMonth As String, strYear As String

Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_Click()
If Len(cboEmpCode) = 0 Then Exit Sub

Dim curPFSubs As Currency, bytMonthSL As Byte, bytPFMSL As Byte
    
On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
StrRecord = "SELECT A.RegId,A.Name,A.CurrRate,A.MLeave,A.MLeft,A.Designation,A.DesigAddi,A.FracPay,A.Wstatus,A.BusAvail,B.Accno,B.HeldUp FROM Employee_Information A LEFT JOIN Emp_Account B" _
          & " ON A.ComID = B.Comid AND A.EmployeeCode = B.Empcode WHERE A.ComID = " & CompanyID & " AND A.EmployeeCode = '" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  If r![MLeave] = True Then
    MsgBox "This employee enjoy Maternity Leave", vbInformation, "Warning"
    ''Call TextBoxNull
    ''Screen.MousePointer = vbDefault
    ''cboEmpCode.SetFocus
    ''Exit Sub
  End If
        
  If r![MLeft] = True Then
    MsgBox "This employee already Left", vbInformation, cnstMsgInfo
    Call TextBoxNull
    Screen.MousePointer = vbDefault
    cboEmpCode.SetFocus
    Exit Sub
  End If

  cboEmpCode.Tag = r![RegID]
  txtEmpName.Tag = r("Wstatus").Value
  txtEmpName.Text = " " & r![Name]
  txtRatePay.Text = Format(r![CurrRate], "##,##0.00")
  txtDesig.Text = r![Designation]
  txtDesigAddi.Text = r![DesigAddi]
  txtAttenDays.Text = txtWorkDays.Text
  txtFoodDays.Text = txtAttenDays.Text
  txtAbsDays.Text = "0.0"
  txtOverTime.Text = "0.00"
  txtTransDay.Text = "0.0"
  txtRateTrans.Text = "0.00"
  
  txtRateAtten.Text = Format(txtAttBonus.Text, "##,##0.00")
' txtBasic.Text = Format(CInt(r![CurrRate] * V_rateBasic / 100), "##,##0.00")
  txtBasic.Text = Format(Round(((r![CurrRate] - VW_rateMedical) * VW_rateBasic), 0), "##,##0.00")
  txtRateOT.Text = Format(CSng(txtBasic.Text / 104), "##,##0.000")
  txtRateAbs.Text = Format(CInt((r![CurrRate] - txtBasic.Text) / txtWorkDays.Text), "##,##0.000")
  If r![BusAvail] = "N" Then txtRateTrans.Text = Format(CSng(100 / txtWorkDays.Tag), "##,##0.000")
' txtRateAbs.Text = "0.000"
  txtHouseRent.Text = Format(Round(CInt(txtBasic.Text * VW_rateHRent)), "##,##0.00")
  If r![CurrRate] > 1499 Then
    txtMedical.Text = Format(CInt(VW_rateMedical), "##,##0.00")
'   txtTransport.Text = "100.00"
    txtTransport.Text = "0.00"
  Else
    txtMedical.Text = "0.00"
    txtTransport.Text = "0.00"
  End If
        
  If Format(CCur(txtRatePay.Text - SpecialAllow), "##,##0.00") < 0 Then
    txtHouseRent.Text = Format(CInt(txtHouseRent.Text) - 1, "##,##0.00")
  End If
  
  txtSpAllow.Text = Format(CCur(txtRatePay.Text - SpecialAllow), "##,##0.00")
  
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
  ''txtFrac.Text = IIf(IsNull(r![FracPay]), "0.00", Format(r![FracPay], "##,##0.00"))
  txtFrac.Text = "0.00"
  txtTrAllow.Text = "0.00"
  txtDinAllow.Text = "0.00"
  txtTransPay.Text = "0.00"
  txtOthers.Text = "0.00"
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  txtTransportD.Text = "0.00"
  curPFSubs = Format(CInt(txtBasic.Text * V_ratePF / 100), "##,##0.00")
  txtSubs.Text = "0.00"
  txtSubs.Tag = "0.00"
  txtLoan.Text = "0.00"
  txtInterest.Text = "0.00"
  txtOthersD.Text = "0.00"
  ''txtFracD.Text = "0.00"
  txtFracD.Text = IIf(IsNull(r![FracPay]), "0.00", Format(r![FracPay], "##,##0.00"))
  optHeldNo.Value = True
  optLVNo.Value = True
  optLeftNo.Value = True
  txtCasual.Text = "0"
  txtLeaveMedical.Text = "0"
  txtEarned.Text = "0"
  If IsNull(r![Accno]) Or r![Accno] = "=N/A=" Or Left(r![HeldUp], 1) = "Y" Then
    txtAccNo.Text = "CASH"
  Else
    txtAccNo.Text = r![Accno]
  End If
End If
r.Close

strMonth = FindPrevMonth(cboMonthName.Text)
strYear = PeriodYear

'''''''''''''''''''''''''''''
'''''Bonus Fraction '''''''''
'''''''''''''''''''''''''''''
' StrRecord = "SELECT EmployeeCode, FracPayD FROM Bonus_Entry WHERE (([Month]='" & cboMonthName & "') AND ([Year]='" & strYear & "') AND (EmployeeCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
' r.Open StrRecord, MainConn, adOpenStatic
' If r.EOF = False And r.BOF = False Then
'   txtOthersD.Text = Format(CInt(txtOthersD.Text) + CInt(cnstStamp), "##,##0.00")
' End If
' r.Close

'''''''''''''''''''''''''''''

'''''''''''''''''''''''''''''
'''PIB Rate Added on 29-May-2014'''''''''
'''''''''''''''''''''''''''''
StrRecord = "SELECT RATE FROM Emp_PIB_Rate WHERE (EmployeeCode='" & cboEmpCode.Text & "');"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  TxtPIBRate.Text = Format(r![Rate], "##,##0.00")
End If
r.Close

StrRecord = "SELECT Bonus_Days FROM Emp_PIB_Monthly WHERE (([BMonth]='" & cboMonthName & "') AND ([BYear]='" & strYear & "') AND (EmployeeCode='" & cboEmpCode.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  TxtPIBDays.Text = r![Bonus_Days]
Else
  TxtPIBDays.Text = 0
End If
r.Close
'''''''''''''''''''''''''''''


If Left(cboMonthName, 3) = "JAN" Then strYear = CStr(CInt(strYear) - 1)

If Len(cboMonthName) <> 0 Then
''                StrRecord = "SELECT TransportD FROM Salary_And_Wages WHERE Month='" & strMonth & "'AND Year='" & strYear & "'" _
''                    & " AND EmployeeCode='" & cboEmpCode.Text & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "'AND ComID=" & CompanyID & ";"
''                r.Open StrRecord, MainConn, adOpenStatic
''                If r.EOF = False And r.BOF = False Then
''                      If r![TransportD] > 0 Then txtTransportD.Text = Format(CInt(r![TransportD]), "##,##0.00")
''                End If
''                r.Close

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
End If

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

If boPFValidity = True Then
  txtSubs.Text = Format(curPFSubs, "##0.00")
  txtSubs.Locked = True
Else
  txtSubs.Text = "0.00"
  txtSubs.Locked = False
End If
txtSubs.Tag = txtSubs.Text

a = 1
''txtFracD.Text = FractionD
txtFrac.Text = FractionD
txtNetPay.Text = Format(NetPayment + FractionD, "##,##0")
a = 0

If Len(cboMonthName) <> 0 Then
  StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND ComID=" & CompanyID & ";"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then txtRateD.Text = Format(r![Rate], "##,##0.00") Else txtRateD.Text = "$0.00"
  r.Close
End If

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
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboMonthName_Click()
    If Len(txtWorkDays) = 0 Then Exit Sub
    DaysInMonth = fncTotalDay(cboMonthName.ListIndex + 1)
    txtWorkDays.Text = DaysInMonth
    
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
    
    txtAttBonus.Text = "0"
    txtRateFood.Text = Format(V_rateFoodPay, "##,##0.00")
    txtExtFRate.Text = "5"
    txtTransDRate.Text = "100"
    
   Attbonussign = 0
    Set r = New ADODB.Recordset
        Mysql = "Select FoodAmt,AttnBonusA,AttnBonusB,AttnBonussign,ExtraFoodAmt From FoodAttendRate Where ComID = " & CompanyID & " And Department = '" & cboDept.Text & "' And SubDept = '" & cboSubDept.Text & "' AND WSTATUS='W'"
        r.Open Mysql, MainConn, adOpenDynamic, adLockPessimistic
        If r.EOF = False And r.BOF = False Then

            txtAttBonus.Text = r![AttnBonusA]
            txtRateFood.Text = r![FoodAmt]
            txtAttBonusB.Text = r![AttnBonusB]
            txtExtFRate.Text = r![ExtraFoodAmt]
            
            Attbonussign2 = r![AttnBonussign]
            If Attbonussign2 = 1 Then
            Attbonussign = 1
            End If
            
        End If
    Set r = Nothing
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If cmdUpdate.Visible Then
            cmdUpdate.SetFocus
        Else
            SendKeys "{TAB}"
        End If
    End If
End Sub

Private Sub cboSubDept_LostFocus()
If Len(cboSubDept) = 0 Then Exit Sub
''ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "W"
Screen.MousePointer = vbHourglass
Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
          & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='W') AND (MLeft=0));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    cboEmpCode.AddItem r![EmployeeCode]
    r.MoveNext
  Loop
End If
r.Close
Screen.MousePointer = vbDefault
Set r = Nothing
End Sub

Private Sub chkFraction_Click()
If chkFraction.Value = 0 Then
''txtNetPay.Text = Format(CCur(txtNetPay.Text) + CCur(txtFracD.Text), "##,##0.00")
''txtFracD.Text = "0.00"
txtNetPay.Text = Format(CCur(txtNetPay.Text) - CCur(txtFrac.Text), "##,##0.00")
txtFrac.Text = "0.00"
Else
 a = 1
  ''txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtFrac.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
  a = 0
End If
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

Dim TypeHeldUp As Byte
Dim V_OneT As Byte, V_FiveH As Byte, V_OneH As Byte, V_Fifty As Byte, V_Twenty As Byte, V_Ten As Byte
Dim V_Five As Byte, V_Two As Byte, V_One As Byte

    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
            Exit Sub
    End If

    On Error GoTo ErrorHandler
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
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
        MsgBox "Net Payment must be not equal to '0'", vbCritical, cnstMsgInfo
        txtAttenDays.SetFocus
    Exit Sub
    End If
    
    If Len(txtRateD) = 0 Then
        MsgBox "Type Dollar Rate", vbInformation, cnstMsgInfo
        txtRateD.SetFocus
    Exit Sub
    End If

    If CCur(Replace(txtGrossPayD.Text, "$", "")) < 0 Then
        MsgBox "Dollar must be not equal to '0'", vbInformation, cnstMsgInfo
        txtRateD.SetFocus
    Exit Sub
    End If

    Call chkFraction_Click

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

    StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE ComID=" & CompanyID & "AND EmployeeCode='" & cboEmpCode.Text & "'" _
          & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Salary already Updated", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    r.Close
    
    If MsgBox("Are you sure you want to Save this Record", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    ''If CInt(txtFracD.Text) < 0 Then txtFracD.Text = "0"
    If CInt(txtFrac.Text) < 0 Then txtFrac.Text = "0.00"
    txtFracD.Refresh
    
'    If CDbl(txtNetPay.Text) <= 1000 Then
'        NoteCounting CInt(txtNetPay.Text) - (CInt(txtFracD.Text)), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
'    Else
'        NoteCounting CInt(txtNetPay.Text) - (CInt(txtFracD.Text) + cnstStamp), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
'    End If
    
    ''If CDbl(txtNetPay.Text) <= 1000 Or CompanyID = "5" Or CompanyID = "3" Or CompanyID = "13" Then
    If CDbl(txtNetPay.Text) <= 1000 Or txtAccNo.Text <> "CASH" Then
        NoteCounting CInt(txtNetPay.Text), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
    Else
        NoteCounting CInt(txtNetPay.Text) - cnstStamp, V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
    End If

    Screen.MousePointer = vbHourglass
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
    DeleteRow = 0
    MainConn.BeginTrans
    If CDbl(txtNetPay.Text) <= 1000 Or txtAccNo <> "CASH" Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Salary_And_Wages VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonthName.Text & "','" & PeriodYear & "'," _
            & " " & CInt(txtRatePay.Text) & "," & CSng(txtAttenDays) & "," & CInt(txtRateAtten.Text) & "," & CSng(txtOverTime.Text) & "," & CByte(txtFoodDays.Text) & "," _
            & " " & CInt(txtBasic.Text) & "," & CInt(txtHouseRent.Text) & "," & CInt(txtMedical.Text) & "," & CInt(txtTransport.Text) & "," & CInt(txtSpAllow.Text) & "," _
            & " " & CInt(txtWEarned.Text) & "," & CInt(txtOTPay.Text) & "," & CInt(txtFoodPay.Text) & "," & CInt(txtAttenBonus.Text) & "," & CInt(txtOthers.Text) & "," _
            & " " & CInt(txtTransportD.Text) & "," & CInt(txtOthersD.Text) & "," & CInt(txtNetPay.Text) & "," & CCur(Replace(txtGrossPayD.Text, "$", "")) & "," & CSng(txtCasual.Text) & "," _
            & " " & CSng(txtLeaveMedical.Text) & "," & CSng(txtEarned.Text) & ",0," & TypeHeldUp & ",'" & cboDept.Text & "','" & cboSubDept.Text & "'," & CByte(txtWorkDays.Text) & "," _
            & " " & V_OneT & "," & V_FiveH & "," & V_OneH & "," & V_Fifty & "," & V_Twenty & "," & V_Ten & "," & V_Five & "," & V_Two & "," & V_One & "," & CInt(txtFoodAllow.Text) & "," _
            & " " & CInt(txtSubs.Text) & "," & CInt(txtSubs.Text) & "," & CInt(txtLoan.Text) & "," & CInt(txtInterest.Text) & "," & CSng(txtAbsDays.Text) & "," & CInt(txtAbsAmount.Text) & "," _
            & " " & CSng(TxtPIBDays.Text) & "," & CInt(TxtPIB.Text) & "," & CInt(txtFrac.Text) & "," & CInt(txtFracD.Text) & "," & CInt(txtTrAllow.Text) & "," & CInt(txtDinAllow.Text) & ",0," _
            & " '" & txtEmpName.Tag & "',0," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE(),'M'," & CSng(txtTransDay.Text) & "," & CInt(txtTransPay.Text) & "," _
            & " '" & txtAccNo.Text & "','" & cboEmpCode.Text & "','" & txtDesig.Text & "','" & txtDesigAddi.Text & "'," & CompanyID & "," & cboEmpCode.Tag & ");"
    Else
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Salary_And_Wages VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonthName.Text & "','" & PeriodYear & "'," _
            & " " & CInt(txtRatePay.Text) & "," & CSng(txtAttenDays) & "," & CInt(txtRateAtten.Text) & "," & CSng(txtOverTime.Text) & "," & CByte(txtFoodDays.Text) & "," _
            & " " & CInt(txtBasic.Text) & "," & CInt(txtHouseRent.Text) & "," & CInt(txtMedical.Text) & "," & CInt(txtTransport.Text) & "," & CInt(txtSpAllow.Text) & "," _
            & " " & CInt(txtWEarned.Text) & "," & CInt(txtOTPay.Text) & "," & CInt(txtFoodPay.Text) & "," & CInt(txtAttenBonus.Text) & "," & CInt(txtOthers.Text) & "," _
            & " " & CInt(txtTransportD.Text) & "," & CInt(txtOthersD.Text) & "," & CInt(txtNetPay.Text) & "," & CCur(Replace(txtGrossPayD.Text, "$", "")) & "," & CSng(txtCasual.Text) & "," _
            & " " & CSng(txtLeaveMedical.Text) & "," & CSng(txtEarned.Text) & ",0," & TypeHeldUp & ",'" & cboDept.Text & "','" & cboSubDept.Text & "'," & CByte(txtWorkDays.Text) & "," _
            & " " & V_OneT & "," & V_FiveH & "," & V_OneH & "," & V_Fifty & "," & V_Twenty & "," & V_Ten & "," & V_Five & "," & V_Two & "," & V_One & "," & CInt(txtFoodAllow.Text) & "," _
            & " " & CInt(txtSubs.Text) & "," & CInt(txtSubs.Text) & "," & CInt(txtLoan.Text) & "," & CInt(txtInterest.Text) & "," & CSng(txtAbsDays.Text) & "," & CInt(txtAbsAmount.Text) & "," _
            & " " & CSng(TxtPIBDays.Text) & "," & CInt(TxtPIB.Text) & "," & CInt(txtFrac.Text) & "," & CInt(txtFracD.Text) & "," & CInt(txtTrAllow.Text) & "," & CInt(txtDinAllow.Text) & "," _
            & " " & cnstStamp & ", '" & txtEmpName.Tag & "',0," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE(),'M'," & CSng(txtTransDay.Text) & "," _
            & " " & CInt(txtTransPay.Text) & ",'" & txtAccNo.Text & "','" & cboEmpCode.Text & "','" & txtDesig.Text & "','" & txtDesigAddi.Text & "'," & CompanyID & "," & cboEmpCode.Tag & ");"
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
    
    cmdUpdate.Visible = True
    txtExtFRate.Visible = True
    txtTransDRate.Visible = True
    txtAttBonus.Visible = True
End Sub

Private Sub cmdUpdate_Click()
    
'    If Mid(cboDept.Text, 1, 5) = "STAFF" Or Mid(cboDept.Text, 1, 2) = "JR" Then
'        MsgBox "Invalid department selected", vbCritical, App.Title
'        cboDept.SetFocus
'        Exit Sub
'    End If

    Dim bytOneT As Byte, bytFiveH As Byte, bytOneH As Byte, bytFifty As Byte, bytTwenty As Byte
    Dim bytTen As Byte, bytFive As Byte, bytTwo As Byte, bytOne As Byte
    
    Dim curGross As Currency, curBasic As Currency, curMedical As Currency, curHRent As Currency, curWagesE As Currency, curPFLoan As Currency, curLoanInt As Currency, curOthersE As Currency, curOthersD As Currency
    Dim curOTPay As Currency, curAbsPay As Currency, curPFSubs As Currency, curTransD As Currency, curFracPayD As Currency
    Dim sngRateD As Single, sngGrossD As Single
    Dim bytMonthSL As Byte, bytPFMSL As Byte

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
    If Len(cboSubDept) = 0 Then 'And chkDept.Value = 0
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
    
'    If chkDept.Value = 1 Then
'      StrRecord = "SELECT * FROM Emp_Monthly_Attend WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonthName.Text & "') AND (dtYear='" & PeriodYear & "')" _
'                & " AND (DeptName='" & cboDept.Text & "') AND (AttDay>0)) and Wstatus='W';"
'    Else
      StrRecord = "SELECT * FROM Emp_Monthly_Attend WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonthName.Text & "') AND (dtYear='" & PeriodYear & "')" _
                & " AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "') AND (AttDay>0)) and Wstatus='W';"
'    End If
        
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
  
                '=== Without Rest OT / Food Day ==='
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(DollarRate,[Year],[Month],EmployeeCode,AttenDays,OTHours,FoodDays,FoodAllow,Designation,AttenBonus,CasLeaveDay,MedLeaveDay,EarLeaveDay," _
                    & " AbsentDay,DeptName,SubDeptName,WorkDays,TransAllow,DinnerAllow, Wstatus) VALUES(" & r![ComID] & ",'" & PeriodYear & "','" & cboMonthName.Text & "','" & r![empcode] & "'," & r![AttDay] & "," & r![OTHrs] & "," & r![FoodDay] & "," _
                    & " " & r![ExtFDay] & ",'" & r![AttBonus] & "',0," & r![EmpCL] & "," & r![EmpSL] & "," & r![EmpEL] & "," & r![AbsDay] & ",'" & r![DeptName] & "','" & r![subdept] & "'," & DaysInMonth & "," & r![TransAllow] & "," & r![DinnerAllow] & ", '" & r![WSTATUS] & "');"
                MainComm.Execute
                
                '=== Update Dinner Allowance = 0 ==='
                MainComm.CommandText = "SET NOCOUNT ON Update Temp_Salary_And_Wages Set DinnerAllow = 0"
                MainComm.Execute
                
            r.MoveNext
            Loop
        End If
        r.Close

'        MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Salary_And_Wages FROM Temp_Salary_And_Wages INNER JOIN Employee_Information ON (Temp_Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode)" _
'            & " AND (Temp_Salary_And_Wages.DollarRate = Employee_Information.ComID) WHERE Employee_Information.WStatus = 'S';"
'        MainComm.Execute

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
        
        If Attbonussign = 1 And Attbonussign2 = 1 Then
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET AttenBonus=" & CInt(txtAttBonusB.Text) & " WHERE Designation='B' ;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET AttenBonus=" & CInt(txtAttBonus.Text) & " WHERE Designation='A';"
        MainComm.Execute
        
        End If

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Transport=0 WHERE RatePay<1500;"
        MainComm.Execute

        StrRecord = "SELECT Temp_Salary_And_Wages.EmployeeCode,Employee_Information.DESIGADDI,Employee_Information.CurrRate,Employee_Information.FracPay, Employee_Information.FracPayot,Temp_Salary_And_Wages.AttenDays,Temp_Salary_And_Wages.OTHours," _
            & " Temp_Salary_And_Wages.FoodDays,Temp_Salary_And_Wages.FoodAllow,Temp_Salary_And_Wages.WorkDays,Temp_Salary_And_Wages.AbsentDay FROM Temp_Salary_And_Wages" _
            & " INNER JOIN Employee_Information ON (Temp_Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode) AND (Temp_Salary_And_Wages.DollarRate = Employee_Information.ComID);"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
'                curGross = CInt(r![CurrRate])
'                curBasic = CInt((curGross * V_rateBasic) / 100)
'
'                 curHRent = CInt((curGross * V_rateHRent) / 100)
'                 curMedical = CInt((curGross * V_rateMedical) / 100)
                
                curGross = CInt(r![CurrRate])
                curBasic = CInt((curGross - VW_rateMedical) * VW_rateBasic)
                 curHRent = CInt(curBasic * VW_rateHRent)
                 curMedical = CInt(VW_rateMedical)
             
                If r![AttenDays] = DaysInMonth Then curWagesE = curGross Else curWagesE = CInt((r![AttenDays] * curGross) / DaysInMonth)
                curOTPay = CInt(r![OTHours] * Format(curBasic / 104, "##,##0.000"))
    
                curAbsPay = CInt(r![AbsentDay] * Format(((curGross - curBasic) / DaysInMonth), "##,##0.000"))
                curOthersE = 0
                curOthersD = 0
                
                
        If Attbonussign = 0 Then
        
        If r![DesigAddi] = "HELPER" Then
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET AttenBonus=100 WHERE Designation='B' AND EmployeeCode='" & r![EmployeeCode] & "';"
        MainComm.Execute
       
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET AttenBonus=200 WHERE Designation='A' AND EmployeeCode='" & r![EmployeeCode] & "';"
        MainComm.Execute
        
        Else
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET AttenBonus=100 WHERE Designation='B'AND EmployeeCode='" & r![EmployeeCode] & "';"
        MainComm.Execute
       
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET AttenBonus=350 WHERE Designation='A' AND EmployeeCode='" & r![EmployeeCode] & "';"
        MainComm.Execute
        
        
        End If
                
        End If
        
        Set R1 = New ADODB.Recordset
        StrRecord = "SELECT AMOUNT FROM Security_othersrate WHERE ((EmployeeCode='" & r![EmployeeCode] & "') AND (ComID=" & CompanyID & "));"
        R1.Open StrRecord, MainConn, adOpenStatic
        If R1.EOF = False And R1.BOF = False Then curOthersE = R1![Amount]
        R1.Close

        curPFLoan = 0
        curLoanInt = 0
        ''StrRecord = "SELECT Monthly_Payment FROM PF_loan_report1 WHERE (([MonthName]='" & cboMonthName.Text & "') AND ([YearName]=" & PeriodYear & ") AND (EmpCode='" & r![EmployeeCode] & "') AND (ComID=" & CompanyID & ") AND (Sign_FnlStlmnt=0));"
        StrRecord = "SELECT Principal_paid_PerMonth,Interest_paid_PerMonth FROM PF_loan_report1 WHERE (([MonthName]='" & cboMonthName.Text & "') AND ([YearName]=" & PeriodYear & ") AND (EmpCode='" & r![EmployeeCode] & "') AND (ComID=" & CompanyID & ") AND (Sign_FnlStlmnt=0));"
        R1.Open StrRecord, MainConn, adOpenStatic
        If R1.EOF = False And R1.BOF = False Then
          curPFLoan = R1![Principal_paid_PerMonth]
          curLoanInt = R1![Interest_paid_PerMonth]
        End If
        R1.Close
        
'        Set R1 = New ADODB.Recordset
'        StrRecord = "SELECT FracPayEL FROM Emp_EL_Payment WHERE (([Year]='2013') AND (EmpCode='" & r![EmployeeCode] & "') AND (ComID=" & CompanyID & "));"
'        R1.Open StrRecord, MainConn, adOpenStatic
'        If R1.EOF = False And R1.BOF = False Then curOthersE = CInt(R1![FracPayEL])
'        R1.Close
'
'               Set R1 = New ADODB.Recordset
''                    StrRecord = "SELECT FracPayD FROM Bonus_Entry WHERE (([Month]='JULY') AND ([Year]='2013') AND (EmployeeCode='" & r![EmployeeCode] & "') AND (ComID=" & CompanyID & ")) AND PAID=1;"
''                    R1.Open StrRecord, MainConn, adOpenStatic
'
'
'                    StrRecord = "SELECT FracPayD FROM Bonus_Entry WHERE (([Month]='SEPTEMBER') AND ([Year]='2013') AND (EmployeeCode='" & r![EmployeeCode] & "') AND (ComID=" & CompanyID & ")) ;"
'                    R1.Open StrRecord, MainConn, adOpenStatic
'
'
'               If R1.EOF = False And R1.BOF = False Then
'                    curOthersE = CInt(R1![FracPayD]) + curOthersE
'
'              End If
''
'              R1.Close

              Set R1 = New ADODB.Recordset
              StrRecord = "SELECT Amount FROM Monthly_Adjust WHERE (([Adjust_Month]='" & cboMonthName.Text & "') AND ([Adjust_Year]='" & PeriodYear & "') AND (EMPCODE='" & r![EmployeeCode] & "'));"
              R1.Open StrRecord, MainConn, adOpenStatic
              If R1.EOF = False And R1.BOF = False Then curOthersE = curOthersE + CInt(R1![Amount])
              R1.Close

'              Set R1 = New ADODB.Recordset
'                    StrRecord = "SELECT Amount FROM BUSTED_SCRAPPING  WHERE ( (EmpCode='" & r![EmployeeCode] & "'));"
'                    R1.Open StrRecord, MainConn, adOpenStatic
'
'               If R1.EOF = False And R1.BOF = False Then
'                    curOthersE = CInt(R1![Amount])
'
'              End If
'
'              R1.Close

               '---------------------------
                   
                Set R1 = New ADODB.Recordset
    
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET RatePay=" & curGross & ", Basic=" & curBasic & ", HouseRent=" & curHRent & ", WEarned=" & curWagesE & "," _
                    & " Medical=" & curMedical & ", Transport=0, OTPay=" & curOTPay & ", FoodPay=" & CInt(r![FoodDays] * CSng(txtRateFood.Text)) & ", FoodAllow=" & CInt(r![FoodAllow] * CSng(txtExtFRate.Text)) & "," _
                    & " FracPay=" & CInt(r![FracPay]) & ", OthersE=" & curOthersE & ", TransportD=0, OthersD=" & curOthersD & ", Subs=0, Cont=0, Loan=" & curPFLoan & ", Interest=" & curLoanInt & ", AbsAmount=" & curAbsPay & ",FracPayD=0 WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                MainComm.Execute

            r.MoveNext
            Loop
        End If
        r.Close

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET SpAllow=0;"
        MainComm.Execute

        strMonth = FindPrevMonth(cboMonthName.Text)
        strYear = PeriodYear

        If Left(cboMonthName, 3) = "JAN" Then strYear = CStr(CInt(strYear) - 1)

        StrRecord = "SELECT EmployeeCode, Basic,ATTENDAYS FROM Temp_Salary_And_Wages;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                curTransD = 0
                If R1.State = 1 Then R1.Close
                     
                StrRecord = "SELECT BusAvail FROM Employee_Information WHERE ((EmployeeCode='" & r![EmployeeCode] & "') AND (ComID=" & CompanyID & "));"
                R1.Open StrRecord, MainConn, adOpenStatic
                If R1.EOF = False And R1.BOF = False Then
                   
                    If UCase(R1![BusAvail]) = "Y" Then curTransD = CInt(txtTransDRate.Text)
                End If
                R1.Close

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
    
                If boPFValidity = True Then curPFSubs = CInt(((r![BASIC] / txtWorkDays) * r![AttenDays]) * V_ratePF / 100) Else curPFSubs = 0
                ''If boPFValidity = True Then curPFSubs = CInt(r![BASIC] * V_ratePF / 100) Else curPFSubs = 0

                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET TransportD=" & curTransD & ",Subs=" & curPFSubs & ",Cont=" & curPFSubs & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                MainComm.Execute
                
                
                ' ===  DELETE emp from Salary_And_Wages
                
                If chkDept.Value = 1 Then
                  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Salary_And_Wages WHERE ((Month='" & cboMonthName.Text & "') AND (Year='" & PeriodYear & "')" _
                        & " AND (EmployeeCode='" & r![EmployeeCode] & "') AND (DeptName='" & cboDept.Text & "') AND ( EntryStatus='A' ) AND (ComID=" & CompanyID & "));"
                Else
                  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Salary_And_Wages WHERE ((Month='" & cboMonthName.Text & "') AND (Year='" & PeriodYear & "')" _
                        & " AND (EmployeeCode='" & r![EmployeeCode] & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "') AND ( EntryStatus='A' ) AND (ComID=" & CompanyID & "));"
                End If
                MainComm.Execute

            r.MoveNext
            Loop
        End If
        r.Close

' ===  Newly Added for Production Insentive Bonus
        MainComm.CommandText = "SET NOCOUNT ON EXEC PIB_MONTHLY '" & cboMonthName.Text & "','" & PeriodYear & "','W';"
        MainComm.Execute
' End New Add

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET NetPayTK=([WEarned]+[OTPay]+[FoodPay]+[AttenBonus]+[FoodAllow]+[FracPay]+[OthersE]+[TransAllow]+[DinnerAllow]+[AbsAmount]+[PIB])-([TransportD]+[OthersD]+[Subs]+[Loan]+[Interest]+[FracPayD]);"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET NetPayTK = 0 WHERE NetPayTK < 0;"
        MainComm.Execute

        StrRecord = "SELECT EmployeeCode, NetPayTK,DeptName,Wstatus FROM Temp_Salary_And_Wages;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                curFracPayD = 0
               
'  If CompanyID <> 5 Then
               
            If r![DeptName] <> "TRANSPORT" Then
                
                If r![NetPayTK] <= 1000 Then
                    curFracPayD = CDbl(r![NetPayTK]) Mod 50
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ", NetPayTK=[NetPayTK]-" & curFracPayD & ",Stamp = 0 WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                Else
                    curFracPayD = CDbl(r![NetPayTK] - cnstStamp) Mod 50
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ", NetPayTK=[NetPayTK]-" & curFracPayD & ", Stamp = " & cnstStamp & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                End If
               
               ElseIf r![DeptName] = "TRANSPORT" And r![WSTATUS] = "W" Then
               
               If r![NetPayTK] <= 1000 Then
                    curFracPayD = CDbl(r![NetPayTK]) Mod 50
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ", NetPayTK=[NetPayTK]-" & curFracPayD & ",Stamp = 0 WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                Else
                    curFracPayD = CDbl(r![NetPayTK] - cnstStamp) Mod 50
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ", NetPayTK=[NetPayTK]-" & curFracPayD & ", Stamp = " & cnstStamp & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                End If
                
            End If
            
'    Else
'        StrRecord = "SELECT Accno FROM Emp_Account WHERE Empcode='" & r![EmployeeCode] & "' and HeldUp='NO';"
'        R1.Open StrRecord, MainConn, adOpenStatic
'        If R1.EOF = False And R1.BOF = False Then
'            curFracPayD = CDbl(r![NetPayTK]) Mod 50
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ", NetPayTK=[NetPayTK]-" & curFracPayD & ",Stamp = 0 WHERE EmployeeCode='" & r![EmployeeCode] & "';"
'        Else
'            curFracPayD = CDbl(r![NetPayTK] - cnstStamp) Mod 50
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FracPayD=" & curFracPayD & ", NetPayTK=[NetPayTK]-" & curFracPayD & ", Stamp = " & cnstStamp & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
'        End If
'    End If

                MainComm.Execute
            r.MoveNext
            Loop
        End If
        r.Close

        StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE ((Month='" & cboMonthName.Text & "') AND (Year='" & PeriodYear & "') AND (ComID=" & CompanyID & "));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then sngRateD = r![Rate] Else sngRateD = 0
        r.Close

        StrRecord = "SELECT EmployeeCode,RatePay,NetPayTK,DeptName,WSTATUS FROM Temp_Salary_And_Wages;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                If sngRateD > 0 Then sngGrossD = CSng(r![RatePay] / sngRateD) Else sngGrossD = 0
        
    If r![DeptName] <> "TRANSPORT" Then
                If r![NetPayTK] > 0 Then
                    If r![NetPayTK] <= 1000 Then
                        curGross = CDbl(r![NetPayTK])
                    Else
                        curGross = CDbl(r![NetPayTK] - cnstStamp)
                    End If
                Else
                    curGross = 0
                End If
           
     Else
           If r![DeptName] = "TRANSPORT" And r![WSTATUS] = "W" Then
                If r![NetPayTK] > 0 Then
                    If r![NetPayTK] <= 1000 Then
                        curGross = CDbl(r![NetPayTK])
                    Else
                        curGross = CDbl(r![NetPayTK] - cnstStamp)
                    End If
                Else
                    curGross = 0
                End If
           Else
               NOTESTAFF = 1
               curGross = CDbl(r![NetPayTK])
           End If

    End If
                
                NoteCounting CDbl(curGross), bytOneT, bytFiveH, bytOneH, bytFifty, bytTwenty, bytTen, bytFive, bytTwo, bytOne

                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET GrossPayD=" & sngGrossD & ",OneT=" & bytOneT & ",FiveH=" & bytFiveH & "," _
                    & " OneH=" & bytOneH & ",Fifty=" & bytFifty & ",Twenty=" & bytTwenty & ",Ten=" & bytTen & "," _
                    & " Five=" & bytFive & ",Two=" & bytTwo & ",One=" & bytOne & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                MainComm.Execute
            r.MoveNext
            Loop
        End If
            r.Close

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Salary_And_Wages(ComID,[Year],[Month],EmployeeCode,RatePay,AttenDays,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD," _
            & " NetPayTK,CasLeaveDay,MedLeaveDay,EarLeaveDay,GrossPayD,DeptName,SubDeptName,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,PIB_DAYS,PIB,WorkDays,MonthRate,Paid,HeldUp,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,WSTATUS)" _
            & " SELECT DollarRate,[Year],[Month],EmployeeCode,RatePay,AttenDays,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,CasLeaveDay,MedLeaveDay,EarLeaveDay,GrossPayD," _
            & " DeptName,SubDeptName,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,PIB_DAYS,PIB,WorkDays,100 AS MonthRate,0 AS Paid,0 AS HeldUp,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,WSTATUS FROM Temp_Salary_And_Wages;"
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
    chkDept.Value = 0
    Set r = Nothing
    Set R1 = Nothing
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
    MainComm.Execute
    cboSubDept.SetFocus
End Sub

Private Sub Form_Load()

a = 0

Top = (frmMWorkForceEntry.Height - Height) / 2
Left = (frmMWorkForceEntry.width - width) / 2 + 1600

MDIfrmMain.lblCaption.Caption = Me.Caption

DeptName cboDept
Call prcMonthName(cboMonthName)
cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))

DaysInMonth = fncTotalDay(cboMonthName.ListIndex + 1)
txtWorkDays.Text = DaysInMonth

Set r = New ADODB.Recordset
Mysql = "SELECT COUNT(A.prDate) AS OpenDay FROM Daily_Process_Status A INNER JOIN New_Month_Name B ON A.prMonth = B.MonthSL AND A.prYear = B.YearName" _
      & " WHERE B.[MonthName] = '" & cboMonthName.Text & "' AND A.prYear = '" & PeriodYear & "' AND A.[Status] IN ('R','S');"
r.Open Mysql, MainConn, adOpenDynamic, adLockPessimistic
If r.EOF = False And r.BOF = False Then txtWorkDays.Tag = r![OpenDay]
Set r = Nothing

''Set r = New ADODB.Recordset
''StrRecord = "SELECT BasicM,HRentM,FoodPayM,PFund,PFundM FROM Company_Information WHERE ID=" & CompanyID & ";"
''r.Open StrRecord, MainConn, adOpenStatic
''If r.EOF = False And r.BOF = False Then
''  If r![BasicM] = 0 Then
''    txtBasic.Locked = True
''    txtBasic.BackColor = &H8000000F
''  Else
''    txtBasic.Locked = False
''    txtBasic.BackColor = &H80000016
''  End If
''  If r![HRentM] = 0 Then
''    txtHouseRent.Locked = True
''    txtHouseRent.BackColor = &H8000000F
''  Else
''    txtHouseRent.Locked = False
''    txtHouseRent.BackColor = &H80000016
''  End If
''  If r![PFundM] = 0 Then
'''    txtSubs.Locked = True
'''    txtSubs.BackColor = &H8000000F
''  Else
''    txtSubs.Locked = False
''    txtSubs.BackColor = &H80000016
''  End If
''  If r![FoodPayM] = 0 Then
''    txtFoodPay.Locked = True
''    txtFoodPay.BackColor = &H8000000F
''  Else
''    txtFoodPay.Locked = False
''    txtFoodPay.BackColor = &H80000016
''  End If
''End If
''r.Close
''Set r = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmMWorkForceEntry = Nothing
End Sub
Private Sub txtAbsAmount_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtAbsAmount_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtAbsAmount_LostFocus()

If txtAbsAmount.Text <> "" Then
  txtAbsAmount.Text = Format(txtAbsAmount.Text, "##,##0.00")
Else
  txtAbsAmount.Text = "0.00"
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
a = 1
''txtFracD.Text = FractionD
txtFrac.Text = FractionD
txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
a = 0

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
'  If Len(txtAttenDays) = 0 Then txtAttenDays.Text = "0"
'  If Len(txtAbsDays) = 0 Then txtAbsDays.Text = "0"
'  txtAbsAmount.Text = "0.00"
On Error Resume Next
  If Len(txtAbsDays) = 0 Then
    txtAbsDays.Text = "0.0"
  Else
    If Val(txtAbsDays.Text) > 31 Then
      If MsgBox("Absent days shows excess, Continue...", vbCritical + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then
        txtAbsDays.SetFocus
        Exit Sub
      End If
    End If
  End If
  txtAbsAmount.Text = Format((CSng(txtAbsDays.Text) * CCur(txtRateAbs.Text)), "##,##0.00")
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  a = 1
  ''txtFracD.Text = FractionD
  txtFrac.Text = FractionD
  txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
  a = 0
End Sub
Private Sub txtAttenBonus_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtAttenBonus_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtAttenBonus_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtAttenBonus_LostFocus()
If Len(txtAttenBonus) <> 0 Then
  txtAttenBonus.Text = Format(txtAttenBonus.Text, "##,##0.00")
Else
  txtAttenBonus.Text = "0.00"
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
a = 1
''txtFracD.Text = FractionD
txtFrac.Text = FractionD
txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
a = 0
End Sub
Private Sub txtAttenDays_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtAttenDays_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtAttenDays_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub

Private Sub txtAttenDays_LostFocus()
On Error Resume Next
  txtAbsDays.Text = "0.0"
    
    If Len(txtAttenDays) <> 0 Then
        
        If (CSng(txtAttenDays.Text) + CSng(txtAbsDays.Text)) > CSng(txtWorkDays.Text) Then
            MsgBox "Days of Attend with Absent not more than Total Working Days", vbInformation, cnstMsgInfo
            txtAttenDays.Text = "0.0"
            txtAttenDays.SetFocus
        Exit Sub
        End If
    End If
    
    If CSng(txtWorkDays.Text) - CSng(txtAttenDays.Text) < 1 Then
      If Left(cboDept.Text, 3) = "WET" Or txtDesigAddi.Text <> "HELPER" Then txtAttenBonus.Text = "350.00" Else txtAttenBonus.Text = "200.00"
    ElseIf CSng(txtWorkDays.Text) - CSng(txtAttenDays.Text) < 2 Then
      If Left(cboDept.Text, 3) = "WET" Then txtAttenBonus.Text = "200.00" Else txtAttenBonus.Text = "100.00"
    Else
      txtAttenBonus.Text = "0.00"
    End If
    
    txtFoodDays.Text = txtAttenDays.Text
    txtFoodPay.Text = Format((CSng(txtFoodDays.Text) * CCur(txtRateFood.Text)), "##,##0.00")
    txtWEarned.Text = Format(WagesEarned, "##,##0.00")
    txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
    If CSng(txtAttenDays.Text) < 3 Then txtSubs.Locked = False Else txtSubs.Locked = True
    txtSubs.Text = txtSubs.Tag

'    If CSng(txtAttenDays.Text) <> CSng(txtWorkDays.Text) Then
'      txtSubs.Text = Format(Round((CCur(txtSubs.Tag) / CSng(txtWorkDays.Text)) * CSng(txtAttenDays.Text)), "##,##0.00")
'    End If
 a = 1
  ''txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtFrac.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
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
If Len(txtBasic) <> 0 Then
  txtBasic.Text = Format(txtBasic, "##,##0.00")
Else
  txtBasic.Text = "0.00"
End If
If Len(txtRatePay) <> 0 Then
  txtSpAllow.Text = Format(CCur(txtRatePay) - SpecialAllow, "##,##0.00")
End If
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
a = 1
  ''txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtFrac.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  ''txtNetPay.Text = Format(NetPayment - FractionD, "##,##0.00")
  txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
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
If txtFoodAllow.Text <> "" Then
  txtFoodAllow.Text = Format(txtFoodAllow.Text, "##,##0.00")
Else
  txtFoodAllow.Text = "0.00"
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
a = 1
''txtFracD.Text = FractionD
txtFrac.Text = FractionD
txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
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
  txtFoodPay.Text = Format((CSng(txtFoodDays.Text) * CCur(txtRateFood.Text)), "##,##0.00")
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
a = 1
  ''txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtFrac.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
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
If Len(txtFoodPay) <> 0 Then
  txtFoodPay.Text = Format(txtFoodPay, "##,##0.00")
Else
  txtFoodPay.Text = "0.00"
End If
If Len(txtRatePay) <> 0 Then
  txtSpAllow.Text = Format(CCur(txtRatePay) - SpecialAllow, "##,##0.00")
End If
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
  If txtFrac.Text <> "" Then
    txtFrac.Text = Format(txtFrac.Text, "##,##0.00")
  Else
    txtFrac.Text = "0.00"
  End If
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  a = 1
  ''txtFracD.Text = FractionD
  txtFrac.Text = FractionD
  txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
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
Private Sub txtGrossPay_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtGrossPayD_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtGrossPayD_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
  Call prcMoveTab(KeyCode)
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
a = 1
''txtFracD.Text = FractionD
txtFrac.Text = FractionD
txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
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
If txtLoan.Text <> "" Then
  txtLoan.Text = Format(txtLoan.Text, "##,##0.00")
Else
  txtLoan.Text = "0.00"
End If
a = 1
''txtFracD.Text = FractionD
txtFrac.Text = FractionD
txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
a = 0
End Sub
Private Sub txtMedical_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtMedical_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtMedical_LostFocus()
If Len(txtMedical) <> 0 Then
  txtMedical.Text = Format(txtMedical, "##,##0.00")
Else
  txtMedical.Text = "0.00"
End If
If Len(txtRatePay) <> 0 Then
  txtSpAllow.Text = Format(CCur(txtRatePay) - SpecialAllow, "##,##0.00")
End If
End Sub
Private Sub txtMedical_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtNetPay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtNetPay_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
If Len(txtOthers) <> 0 Then
  txtOthers.Text = Format(txtOthers.Text, "##,##0.00")
Else
  txtOthers.Text = "0.00"
End If
txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
a = 1
''txtFracD.Text = FractionD
txtFrac.Text = FractionD
txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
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
If Len(txtOthersD) <> 0 Then
  txtOthersD.Text = Format(txtOthersD.Text, "##,##0.00")
Else
  txtOthersD.Text = "0.00"
End If
a = 1
''txtFracD.Text = FractionD
txtFrac.Text = FractionD
txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
a = 0
End Sub
Private Sub txtOTPay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOTPay_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
  If Len(txtOverTime) = 0 Then
    txtOverTime.Text = "0"
  Else
    If Val(txtOverTime.Text) > 200 Then
      If MsgBox("Overtime shows excess, Continue...", vbCritical + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then
        txtOverTime.SetFocus
        Exit Sub
      End If
    End If
  End If
  txtOTPay.Text = Format(CInt(CSng(txtOverTime.Text) * txtRateOT.Text), "##,##0.00")
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
a = 1
  ''txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtFrac.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
  a = 0
End Sub
Private Sub TxtPIB_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub TxtPIB_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub

Private Sub TxtPIB_LostFocus()
  If Len(TxtPIB.Text) > 0 Then
    TxtPIB.Text = Format(TxtPIB.Text, "##,##0.00")
  Else
    TxtPIB.Text = "0.00"
  End If
  txtTotalAmount.Text = Format(TotalAmount, "##,##0.00")
  a = 1
  ''txtFracD.Text = FractionD
  txtFrac.Text = FractionD
  txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
  a = 0
End Sub

Private Sub TxtPIBDays_Change()
  If Len(TxtPIBDays.Text) > 0 And Len(TxtPIBRate.Text) > 0 Then
     TxtPIB.Text = Format((TxtPIBDays * TxtPIBRate), "##,##0.00")
  Else
    TxtPIB.Text = "0.00"
  End If
  TxtPIB_LostFocus
End Sub
Private Sub TxtPIBDays_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub TxtPIBDays_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub TxtPIBRate_Change()
  If Len(TxtPIBDays.Text) > 0 And Len(TxtPIBRate.Text) > 0 Then
    TxtPIB.Text = Format((TxtPIBDays * TxtPIBRate), "##,##0.00")
    TxtPIB_LostFocus
  End If
End Sub
Private Sub txtRateD_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtSpAllow_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
If Len(txtSubs) <> 0 Then
  txtSubs.Text = Format(txtSubs.Text, "##,##0.00")
Else
  txtSubs.Text = "0.00"
End If
a = 1
''txtFracD.Text = FractionD
txtFrac.Text = FractionD
txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
a = 0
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
Private Sub txtSpAllow_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTotalAmount_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTotalAmount_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
a = 1
  ''txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtFrac.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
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
  ''txtFracD.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtFrac.Text = FractionD 'Format((NetPayment - cnstStamp) Mod 100, "##,##0")
  txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
  a = 0
End Sub
Private Sub txtTransPay_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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
If Len(txtTransport) <> 0 Then
  txtTransport.Text = Format(txtTransport.Text, "##,##0.00")
Else
  txtTransport.Text = "0.00"
End If
If Len(txtRatePay) <> 0 Then
  txtSpAllow.Text = Format(CCur(txtRatePay) - SpecialAllow, "##,##0.00")
End If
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
If txtTransportD.Text <> "" Then
  txtTransportD.Text = Format(txtTransportD.Text, "##,##0.00")
Else
  txtTransportD.Text = "0.00"
End If
a = 1
''txtFracD.Text = FractionD
txtFrac.Text = FractionD
txtNetPay.Text = Format(NetPayment + FractionD, "##,##0.00")
a = 0
End Sub
Private Sub txtWEarned_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtWEarned_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtWorkDays_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtWorkDays_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub

'//---  Functions ---//'

Function SpecialAllow() As Long
  Dim fBasic As Currency, fHouseRent As Currency, fMedical As Currency, fTransport As Currency
  
  If Len(txtBasic) <> 0 Then fBasic = CCur(txtBasic.Text) Else fBasic = 0#
  If Len(txtHouseRent) <> 0 Then fHouseRent = CCur(txtHouseRent.Text) Else fHouseRent = 0#
  If Len(txtMedical) <> 0 Then fMedical = CCur(txtMedical.Text) Else fMedical = 0#
  If Len(txtTransport) <> 0 Then fTransport = CCur(txtTransport.Text) Else fTransport = 0#
  
  SpecialAllow = fBasic + fHouseRent + fMedical + fTransport
End Function
Function TotalAmount() As Long
  Dim fWagesEarned As Integer, fOverTime As Integer, fabs As Integer, fFoodPay As Integer, fFoodAllow As Integer, fAttenBonus As Integer, fFraction As Integer, fTrAllow As Integer, fDinAllow As Integer, fOthers As Integer, fTrans As Integer, fPIB As Integer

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
  If Len(txtTransPay) <> 0 Then fTrans = CInt(txtTransPay) Else fTrans = 0#
  If Len(TxtPIB) <> 0 Then fPIB = CInt(TxtPIB) Else fPIB = 0#
  
  TotalAmount = fabs + fWagesEarned + fOverTime + fFoodPay + fFoodAllow + fAttenBonus + fFraction + fTrAllow + fDinAllow + fOthers + fTrans + fPIB
End Function

Function NetPayment() As Long
  Dim fTotalAmount As Integer, fAbsAmountD As Integer, fTransportD As Integer, fSubscription As Integer, fLoan As Integer, fInterest As Integer, fFractionD As Integer, fOthersD As Integer

  If Len(txtTotalAmount.Text) <> 0 Then fTotalAmount = CInt(txtTotalAmount.Text) Else fTotalAmount = 0#
  'If Len(txtAbsAmount.Text) <> 0 Then fAbsAmountD = CInt(txtAbsAmount.Text) Else fAbsAmountD = 0#
  If Len(txtTransportD.Text) <> 0 Then fTransportD = CInt(txtTransportD.Text) Else fTransportD = 0#
  If Len(txtSubs.Text) <> 0 Then fSubscription = CInt(txtSubs.Text) Else fSubscription = 0#
  If Len(txtLoan.Text) <> 0 Then fLoan = CInt(txtLoan.Text) Else fLoan = 0#
  If Len(txtInterest.Text) <> 0 Then fInterest = CInt(txtInterest.Text) Else fInterest = 0#
  fFractionD = 0#
  If Len(txtFracD.Text) <> 0 Then fFractionD = CInt(txtFracD.Text) Else fFractionD = 0#
  If Len(txtOthersD.Text) <> 0 Then fOthersD = CInt(txtOthersD.Text) Else fOthersD = 0#
'  If a = 1 Then
'  NetPayment = fTotalAmount - (fAbsAmountD + fTransportD + fSubscription + fLoan + fInterest + fOthersD)
'  Else
'  NetPayment = fTotalAmount - (fAbsAmountD + fTransportD + fSubscription + fLoan + fInterest + fFractionD + fOthersD)
'  End If

'  If a = 1 Then
'    NetPayment = fTotalAmount - (fTransportD + fSubscription + fLoan + fInterest + fOthersD)
'  Else
    NetPayment = fTotalAmount - (fTransportD + fSubscription + fLoan + fInterest + fFractionD + fOthersD)
'  End If

End Function

Function WagesEarned() As Long
  Dim fRatePay As Integer, fTotalWDays As Integer, fAttenDays As Single, fAbsentDays As Single

  If Len(txtRatePay) <> 0 Then fRatePay = CInt(txtRatePay.Text) Else fRatePay = 0#
  If Len(txtWorkDays) <> 0 Then fTotalWDays = CInt(txtWorkDays.Text) Else fTotalWDays = 0#
  ''If Len(txtAttenDays) <> 0 Then fAttenDays = CSng(txtAttenDays.Text) + CSng(txtAbsDays.Text) Else fAttenDays = 0#
  If Len(txtAttenDays) <> 0 Then fAttenDays = CSng(txtAttenDays.Text)
  If fAttenDays <> fTotalWDays Then WagesEarned = (fRatePay / fTotalWDays * fAttenDays) Else WagesEarned = fRatePay
End Function

Function FractionD() As Long
    Dim NetValue As Long
    NetValue = NetPayment
    
    If (NetValue - cnstStamp) Mod 10 > 0 Then
      If NetValue <= 1000 Or txtAccNo.Text <> "CASH" Then
        ''FractionD = Format((NetValue) Mod 10, "##,##0")
        FractionD = Format(10 - (NetValue Mod 10), "##,##0.00")
      Else
        ''FractionD = Format((NetValue - cnstStamp) Mod 10, "##,##0")
        FractionD = Format(10 - ((NetValue - cnstStamp) Mod 10), "##,##0.00")
      End If
    End If

''    If (NetValue - cnstStamp) Mod 50 > 0 Then
''      If NetValue <= 1000 Or txtAccNo.Text <> "CASH" Then
''        ''FractionD = Format((NetValue) Mod 50, "##,##0")
''        FractionD = Format(50 - (NetValue Mod 50), "##,##0.00")
''      Else
''        ''FractionD = Format((NetValue - cnstStamp) Mod 50, "##,##0")
''        FractionD = Format(50 - ((NetValue - cnstStamp) Mod 50), "##,##0.00")
''      End If
''    End If
End Function

Sub TextBoxNull()
  cboEmpCode.Tag = ""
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
