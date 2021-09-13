VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmMaternityLeave 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   9997
   ClientLeft      =   2509
   ClientTop       =   1677
   ClientWidth     =   11570
   ControlBox      =   0   'False
   Icon            =   "frmMaternityLeave.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9997
   ScaleWidth      =   11570
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtPFDeduc 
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
      Height          =   286
      Left            =   9840
      TabIndex        =   20
      Text            =   "0.00"
      Top             =   3900
      Width           =   1515
   End
   Begin VB.CheckBox chkCurrentSalaryEL 
      Caption         =   "Use Current Salary"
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
      Height          =   225
      Left            =   180
      TabIndex        =   61
      Top             =   2610
      Width           =   2175
   End
   Begin VB.TextBox txtstamp 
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
      ForeColor       =   &H000000C0&
      Height          =   286
      Left            =   180
      TabIndex        =   21
      TabStop         =   0   'False
      Text            =   "0.00"
      Top             =   4590
      Width           =   1515
   End
   Begin VB.ComboBox cmbCalBasedOn 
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
      Left            =   6360
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   3240
      Width           =   1770
   End
   Begin VB.CheckBox chkLocked 
      Caption         =   "Locked "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   285
      Left            =   8505
      TabIndex        =   28
      Top             =   5310
      Width           =   1095
   End
   Begin VB.CheckBox chkPaid 
      Caption         =   "Paid"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   375
      Left            =   8505
      TabIndex        =   27
      Top             =   4920
      Width           =   1095
   End
   Begin VB.TextBox txtRatePerDay 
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
      ForeColor       =   &H000000C0&
      Height          =   286
      Left            =   9630
      Locked          =   -1  'True
      TabIndex        =   12
      TabStop         =   0   'False
      Text            =   "0.00"
      Top             =   3240
      Width           =   1710
   End
   Begin VB.TextBox txtCalDays 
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
      ForeColor       =   &H000000C0&
      Height          =   286
      Left            =   8205
      Locked          =   -1  'True
      TabIndex        =   11
      TabStop         =   0   'False
      Text            =   "0.0"
      Top             =   3240
      Width           =   1380
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add"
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
      Left            =   9945
      TabIndex        =   29
      ToolTipText     =   "Form Close"
      Top             =   5100
      Width           =   1335
   End
   Begin VB.TextBox txtPreDay 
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
      ForeColor       =   &H000000C0&
      Height          =   286
      Left            =   4950
      Locked          =   -1  'True
      TabIndex        =   16
      TabStop         =   0   'False
      Text            =   "0"
      Top             =   3900
      Width           =   645
   End
   Begin VB.TextBox txtPreFrom 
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
      Height          =   286
      Left            =   2250
      TabIndex        =   14
      Top             =   3900
      Width           =   1245
   End
   Begin VB.TextBox txtPreTo 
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
      Height          =   286
      Left            =   3540
      TabIndex        =   15
      Top             =   3900
      Width           =   1365
   End
   Begin VB.TextBox txtPreAmount 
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
      ForeColor       =   &H000000C0&
      Height          =   286
      Left            =   5640
      Locked          =   -1  'True
      TabIndex        =   17
      TabStop         =   0   'False
      Text            =   "0.00"
      Top             =   3900
      Width           =   1305
   End
   Begin VB.ComboBox cmbCategory 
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
      ItemData        =   "frmMaternityLeave.frx":000C
      Left            =   180
      List            =   "frmMaternityLeave.frx":000E
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   3900
      Width           =   2055
   End
   Begin VB.TextBox txtDesignation 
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
      ForeColor       =   &H00C00000&
      Height          =   315
      Left            =   8445
      Locked          =   -1  'True
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   2250
      Width           =   2475
   End
   Begin VB.TextBox txtGrossSalary 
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
      ForeColor       =   &H000000C0&
      Height          =   286
      Left            =   4650
      Locked          =   -1  'True
      TabIndex        =   9
      TabStop         =   0   'False
      Text            =   "0.00"
      Top             =   3225
      Width           =   1635
   End
   Begin VB.TextBox txtDeduc 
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
      Height          =   286
      Left            =   8280
      TabIndex        =   19
      Text            =   "0.00"
      Top             =   3900
      Width           =   1515
   End
   Begin VB.TextBox txtRemarks 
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
      Height          =   615
      Left            =   1140
      MaxLength       =   255
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   26
      Top             =   4980
      Width           =   7260
   End
   Begin VB.TextBox txtTotal 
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
      ForeColor       =   &H000000C0&
      Height          =   286
      Left            =   1740
      Locked          =   -1  'True
      TabIndex        =   22
      TabStop         =   0   'False
      Text            =   "0.00"
      Top             =   4590
      Width           =   1755
   End
   Begin VB.TextBox txtYear 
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
      Left            =   180
      MaxLength       =   4
      TabIndex        =   6
      Top             =   3240
      Width           =   765
   End
   Begin VB.TextBox txtPaymentDate 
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
      Height          =   286
      Left            =   3540
      TabIndex        =   23
      Top             =   4590
      Width           =   1395
   End
   Begin VB.TextBox txtMemoDate 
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
      Height          =   286
      Left            =   9720
      TabIndex        =   25
      Top             =   4590
      Width           =   1545
   End
   Begin VB.TextBox txtMemoNo 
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
      Height          =   286
      Left            =   5010
      MaxLength       =   50
      TabIndex        =   24
      Top             =   4590
      Width           =   4665
   End
   Begin VB.TextBox txtJoinDate 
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
      ForeColor       =   &H00C00000&
      Height          =   315
      Left            =   6165
      Locked          =   -1  'True
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   2250
      Width           =   2145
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
      Height          =   405
      Left            =   2010
      TabIndex        =   32
      ToolTipText     =   "Delete Record"
      Top             =   9240
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtOthers 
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
      Height          =   286
      Left            =   6990
      TabIndex        =   18
      Text            =   "0.00"
      Top             =   3900
      Width           =   1185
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
      Height          =   405
      Left            =   630
      TabIndex        =   33
      ToolTipText     =   "Form Close"
      Top             =   9240
      Width           =   1215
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
      Height          =   405
      Left            =   8160
      TabIndex        =   31
      ToolTipText     =   "Save Record"
      Top             =   9240
      Width           =   1425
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
      ForeColor       =   &H00C00000&
      Height          =   315
      Left            =   6165
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   1650
      Width           =   4755
   End
   Begin VB.ComboBox cmbMonth 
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
      Left            =   1035
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   3240
      Width           =   1875
   End
   Begin VB.TextBox txtBasicSalary 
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
      ForeColor       =   &H000000C0&
      Height          =   286
      Left            =   2955
      Locked          =   -1  'True
      TabIndex        =   8
      TabStop         =   0   'False
      Text            =   "0.00"
      Top             =   3240
      Width           =   1620
   End
   Begin VB.ComboBox cmbDepartment 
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1485
      Width           =   3720
   End
   Begin VB.ComboBox cmbSection 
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1885
      Width           =   3720
   End
   Begin VB.ComboBox cmbEmployeeCode 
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2285
      Width           =   3720
   End
   Begin MSFlexGridLib.MSFlexGrid flexDetails 
      Height          =   3195
      Left            =   60
      TabIndex        =   30
      Top             =   5730
      Width           =   11430
      _ExtentX        =   21063
      _ExtentY        =   5895
      _Version        =   393216
      Rows            =   1
      FixedCols       =   0
      RowHeightMin    =   300
      AllowUserResizing=   3
   End
   Begin VB.Frame FrameCategory 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   2100
      TabIndex        =   66
      Tag             =   "W"
      Top             =   810
      Width           =   6915
      Begin VB.CheckBox chkLeft 
         Caption         =   "Left Employee"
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
         Left            =   5130
         TabIndex        =   71
         Top             =   180
         Width           =   1575
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Workers"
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
         Left            =   420
         TabIndex        =   70
         Top             =   210
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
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
         Left            =   2670
         TabIndex        =   69
         Top             =   210
         Width           =   1035
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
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
         Left            =   3810
         TabIndex        =   68
         Top             =   210
         Width           =   1035
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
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
         Left            =   1680
         TabIndex        =   67
         Top             =   210
         Width           =   885
      End
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Maternity Leave New"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   18.34
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Index           =   1
      Left            =   240
      TabIndex        =   65
      Top             =   240
      Width           =   6615
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   2
      Left            =   -360
      TabIndex        =   64
      Top             =   9000
      Width           =   12135
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H8000000E&
      Height          =   3015
      Left            =   120
      Top             =   2880
      Width           =   11295
   End
   Begin VB.Label Label19 
      Caption         =   "PF (Deduct) :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   9840
      TabIndex        =   62
      Top             =   3660
      Width           =   1515
   End
   Begin VB.Label Label18 
      Caption         =   "Stamp :"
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
      Left            =   180
      TabIndex        =   60
      Top             =   4350
      Width           =   1515
   End
   Begin VB.Label Label16 
      Caption         =   "Calc. Based On :"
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
      Left            =   6360
      TabIndex        =   59
      Top             =   3000
      Width           =   1650
   End
   Begin VB.Label Label13 
      Caption         =   "Rate Per Day :"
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
      Left            =   9630
      TabIndex        =   58
      Top             =   3000
      Width           =   1500
   End
   Begin VB.Label Label11 
      Caption         =   "Calc. Days :"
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
      Left            =   8205
      TabIndex        =   57
      Top             =   3000
      Width           =   1140
   End
   Begin VB.Label Label4 
      Caption         =   "Year :"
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
      Left            =   180
      TabIndex        =   56
      Top             =   3000
      Width           =   735
   End
   Begin VB.Label Label29 
      Caption         =   "Month :"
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
      Left            =   1065
      TabIndex        =   55
      Top             =   3000
      Width           =   855
   End
   Begin VB.Label Label3 
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   0
      TabIndex        =   54
      Top             =   8970
      Width           =   11430
   End
   Begin VB.Label Label14 
      Caption         =   "Days :"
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
      Left            =   4980
      TabIndex        =   53
      Top             =   3660
      Width           =   645
   End
   Begin VB.Label Label27 
      Caption         =   "From Date  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   234
      Left            =   2275
      TabIndex        =   52
      Top             =   3666
      Width           =   1066
   End
   Begin VB.Label Label28 
      Caption         =   "To Date :"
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
      Left            =   3570
      TabIndex        =   51
      Top             =   3660
      Width           =   885
   End
   Begin VB.Label Label10 
      Caption         =   "Amount :"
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
      Left            =   5640
      TabIndex        =   50
      Top             =   3660
      Width           =   1095
   End
   Begin VB.Label Label7 
      Caption         =   "Category/Period Type :"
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
      Height          =   225
      Left            =   180
      TabIndex        =   49
      Top             =   3660
      Width           =   2145
   End
   Begin VB.Label Label8 
      Caption         =   "Designation :"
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
      Left            =   8445
      TabIndex        =   48
      Top             =   2010
      Width           =   2145
   End
   Begin VB.Label Label5 
      Caption         =   "Gross Of Month : "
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
      Left            =   4650
      TabIndex        =   47
      Top             =   2985
      Width           =   1605
   End
   Begin VB.Label Label1 
      Caption         =   "Others (Deduct) :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   8280
      TabIndex        =   46
      Top             =   3660
      Width           =   1515
   End
   Begin VB.Label Label24 
      Caption         =   "Remarks :"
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
      Left            =   180
      TabIndex        =   45
      Top             =   5010
      Width           =   855
   End
   Begin VB.Label Label22 
      Caption         =   "Net Amount :"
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
      Left            =   1770
      TabIndex        =   44
      Top             =   4350
      Width           =   1515
   End
   Begin VB.Label Label2 
      Caption         =   "Payment Date :"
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
      Left            =   3575
      TabIndex        =   43
      Top             =   4355
      Width           =   1352
   End
   Begin VB.Label Label20 
      Caption         =   "HRD Memo Date :"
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
      Left            =   9720
      TabIndex        =   42
      Top             =   4350
      Width           =   1545
   End
   Begin VB.Label Label15 
      Caption         =   "HRD Memo No :"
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
      Left            =   5010
      TabIndex        =   41
      Top             =   4350
      Width           =   1605
   End
   Begin VB.Label Label12 
      Caption         =   "Date Of Joining :"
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
      Left            =   6165
      TabIndex        =   40
      Top             =   2040
      Width           =   1425
   End
   Begin VB.Label Label6 
      Caption         =   "Others (Add) :"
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
      Left            =   6990
      TabIndex        =   39
      Top             =   3660
      Width           =   1185
   End
   Begin VB.Label Label9 
      Alignment       =   1  'Right Justify
      Caption         =   "Employee Code  :"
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
      Left            =   30
      TabIndex        =   38
      Top             =   2300
      Width           =   1665
   End
   Begin VB.Label Label17 
      Caption         =   "Employee Name  :"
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
      Left            =   6165
      TabIndex        =   37
      Top             =   1395
      Width           =   1665
   End
   Begin VB.Label Label31 
      Caption         =   "Basic Of Month : "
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
      Left            =   2955
      TabIndex        =   36
      Top             =   3000
      Width           =   1365
   End
   Begin VB.Label Label59 
      Alignment       =   1  'Right Justify
      Caption         =   "Sub Department  :"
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
      Left            =   30
      TabIndex        =   35
      Top             =   1935
      Width           =   1665
   End
   Begin VB.Label Label58 
      Alignment       =   1  'Right Justify
      Caption         =   "Department  :"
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
      Left            =   30
      TabIndex        =   34
      Top             =   1485
      Width           =   1665
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   795
      Index           =   1
      Left            =   0
      TabIndex        =   63
      Top             =   0
      Width           =   12135
   End
End
Attribute VB_Name = "frmMaternityLeave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RowNo As Integer

Private Sub chkCurrentSalaryEL_Click()
    If Len(cmbEmployeeCode.Text) = 0 Then Exit Sub
    If Len(txtYear.Text) = 0 Then Exit Sub
    If Len(cmbMonth.Text) = 0 Then Exit Sub
    
    txtBasicSalary.Text = "0.00"
    txtGrossSalary.Text = "0.00"

    If chkCurrentSalaryEL.Value = 1 Then
        Set r = New Recordset
        Mysql = "Select CurrRate, Wstatus From Employee_Information where COMID = " & CompanyID & " AND  Employeecode = '" & cmbEmployeeCode.Text & "'"
        MainComm.CommandText = Mysql
        Set r = MainComm.Execute
        
            If r.EOF = False And r.BOF = False Then
                txtGrossSalary.Text = FormatNumber(r("CurrRate").Value, 2)
                'txtBasicSalary.Text = FormatNumber(((r("CurrRate").Value) * 0.6), 2)
'                txtBasicSalary.Text = FormatNumber((((r("CurrRate").Value) * 60) \ 100), 2)
                curGross = CInt(r![CurrRate])
                
               If FrameCategory.Tag = "W" Then
                  txtBasicSalary.Text = CInt((curGross - VW_rateMedical) * VW_rateBasic)
                Else
                  txtBasicSalary.Text = Format(CInt(((r("CurrRate").Value) * 60) / 100), "##,##0.00")
                End If
                
                txtCalDays.Text = "30" 'FormatNumber(r("WorkDays").Value, 1)
            End If
        Set r = Nothing
        Call prcCalculateRatePerDay
    Else
        Call prcDisplaySalary
    End If
End Sub

Private Sub chkLeft_Click()
  cmbSection.ListIndex = -1
  cmbEmployeeCode.ListIndex = -1
  txtEmpName.Text = ""
  txtDesignation.Text = ""
  txtJoinDate.Text = ""
  flexDetails.Rows = 1
  Call prcClearData(2)
End Sub

Private Sub chkLocked_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkPaid_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbCalBasedOn_Click()
    Call prcCalculateRatePerDay
    Call prcCaluculateAmount
End Sub

Private Sub cmbCalBasedOn_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbCategory_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbDepartment_Click()
    cmbEmployeeCode.Clear
    Call SubDeptName(cmbSection, cmbDepartment)
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbEmployeeCode_Click()
    cmdAdd.Caption = "&Add"
    Call prcClearData(2)
    
    Call prcEmployeeDetails
    Call prcDisplayData
End Sub

Private Sub cmbEmployeeCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub CmbMonth_Click()
    Call prcDisplaySalary
End Sub

Private Sub cmbMonth_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbSection_Click()
cmbEmployeeCode.Clear
    If Len(cmbSection) = 0 Then Exit Sub
'    If boJRMgt = True And boSRMgt = True Then
'        Call empcode(cmbEmployeeCode, cmbDepartment.Text, cmbSection.Text, "", 1)
'    ElseIf boJRMgt = True Then
'        Call empcode(cmbEmployeeCode, cmbDepartment.Text, cmbSection.Text, "J", 1)
'    Else
'        If Mid(cmbDepartment.Text, 1, 5) = "STAFF" Then
'            Call empcode(cmbEmployeeCode, cmbDepartment.Text, cmbSection.Text, "F", 1)
'        Else
'            Call empcode(cmbEmployeeCode, cmbDepartment.Text, cmbSection.Text, "W", 1)
'        End If
'    End If

    Set r = New ADODB.Recordset
        If chkLeft.Value = Checked Then
          StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cmbDepartment.Text & "')" _
                   & " AND ([Section]='" & cmbSection.Text & "') AND (MLeft = 1) AND (WStatus = '" & FrameCategory.Tag & "'));"
        Else
          StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cmbDepartment.Text & "')" _
                   & " AND ([Section]='" & cmbSection.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
        End If
        
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cmbEmployeeCode.AddItem r![EmployeeCode]
          r.MoveNext
        Loop
        End If
        r.Close
    Set r = Nothing
End Sub

Private Sub cmbSection_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdAdd_Click()
On Error GoTo x
    If fncBlank = True Then Exit Sub
    
    If chkLocked.Value = 1 Then
        If chkPaid.Value = 0 Then
            MsgBox "You can not locked this data before paid.", vbCritical, App.Title
            chkPaid.SetFocus
        Exit Sub
        End If
        
        If MsgBox("Please check data locking. After Saved you can't change or delete locked data. " & vbCrLf & " Do you want to continue?", vbQuestion + vbYesNo, App.Title) = vbNo Then Exit Sub
    End If
    
    If fncDuplicate = True Then Exit Sub
    
    With flexDetails
        If cmdAdd.Caption = "&Add" Then
            .Rows = .Rows + 1
            .row = .Rows - 1
        Else
            .row = RowNo
        End If
        
        .col = 0:   .Text = txtYear.Text
        .col = 1:   .Text = cmbMonth.Text
        .col = 2:   .Text = txtBasicSalary.Text
        .col = 3:   .Text = txtGrossSalary.Text
        .col = 4:   .Text = cmbCalBasedOn.Text
        .col = 5:   .Text = txtCalDays.Text
        .col = 6:   .Text = txtRatePerDay.Text
        .col = 7:   .Text = cmbCategory.Text
        .col = 8:   .Text = txtPreFrom.Text
        .col = 9:   .Text = txtPreTo.Text
        .col = 10:   .Text = txtPreDay.Text
        .col = 11:   .Text = txtPreAmount.Text
        .col = 12:   .Text = txtOthers.Text
        .col = 13:   .Text = txtDeduc.Text
        .col = 14:   .Text = txtPFDeduc.Text
        .col = 15:   .Text = txtTotal.Text
        .col = 16:   .Text = txtPaymentDate.Text
        .col = 17:   .Text = txtMemoNo.Text
        .col = 18:   .Text = txtMemoDate.Text
        .col = 19:   .Text = txtRemarks.Text
        .col = 20:   .Text = chkPaid.Value
        .col = 21:   .Text = chkLocked.Value
        .col = 22:   .Text = .row
        .col = 23:   .Text = 0
        .col = 24:   .Text = txtstamp.Text
    End With
    Call prcClearData(2)
    
    RowNo = 0
    cmdAdd.Caption = "&Add"
    txtYear.SetFocus
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
On Error GoTo x
    If MsgBox("Do you want to delete maternity information for employee [" & cmbEmployeeCode.Text & "]", vbQuestion + vbYesNo, App.Title) = vbNo Then Exit Sub
    MainConn.BeginTrans
    
    MainComm.CommandText = "INSERT INTO Maternity_Leave_Main_DelEdit SELECT * FROM Maternity_Leave_Main Where RelationalId = " & flexDetails.Tag & ""
    MainComm.Execute
    
    MainComm.CommandText = "Delete From Maternity_Leave_Main Where RelationalId = " & flexDetails.Tag & ""
    MainComm.Execute
    
    MainConn.CommitTrans
    
    MsgBox "Data deleted successfully.", vbInformation
    Call prcClearData(2)
    flexDetails.Rows = 1
Exit Sub
x:
MainConn.RollbackTrans
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmdSave_Click()
On Error GoTo x
    '' Checking Data Fill or not
        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
    If Len(cmbDepartment.Text) = 0 Then
        MsgBox "You should select department name.", vbCritical, App.Title
        cmbDepartment.SetFocus
    Exit Sub
    End If
    If Len(cmbSection.Text) = 0 Then
        MsgBox "You should select sub-department name.", vbCritical, App.Title
        cmbSection.SetFocus
    Exit Sub
    End If
    If Len(cmbEmployeeCode.Text) = 0 Then
        MsgBox "You should select employee code.", vbCritical, App.Title
        cmbEmployeeCode.SetFocus
    Exit Sub
    End If
    
    If flexDetails.Rows = 1 Then
        MsgBox "Record not found in grid to save/update ", vbCritical, App.Title
        cmbEmployeeCode.SetFocus
    Exit Sub
    End If
    
''  ====================================
    Dim intRelationalId As Integer
    If cmdSave.Caption = "&Save" Then
        
        
        If MsgBox("Do you want to save data?", vbQuestion + vbYesNo, App.Title) = vbNo Then Exit Sub
        intRelationalId = fncNewID
        DeleteRow = 0
        MainConn.BeginTrans
            ''Save Main Table Data
            Mysql = "Insert Maternity_Leave_Main (RelationalId, ComId, Department, SubDepartment, EmployeeCode, EmployeeName, Designation, JoiningDate, EntryDate, ComputerName, UserName,DeleteRow,EntryTime)"
            Mysql = Mysql + " Values (" & intRelationalId & ", " & CompanyID & ", '" & cmbDepartment.Text & "', '" & cmbSection.Text & "', '" & cmbEmployeeCode.Text & "', '" & txtEmpName.Text & "', '" & txtDesignation.Text & "', '" & txtJoinDate.Text & "','" & Date & "', '" & fncComputerName & "', '" & strUserlogvar & "'," & DeleteRow & ",GETDATE() )"
            MainComm.CommandText = Mysql
            MainComm.Execute
            
            ''Save Sub Table Data
            Call prcSaveGridData(intRelationalId)
        MainConn.CommitTrans
        
        MsgBox "Data Saved Successfully."
    Else
        If MsgBox("Do you want to update data?", vbQuestion + vbYesNo, App.Title) = vbNo Then Exit Sub
        intRelationalId = flexDetails.Tag
        DeleteRow = 2
        ''Delete Sub Table Data
        Mysql = "Delete From Maternity_Leave_sub Where RelationalId = " & intRelationalId & ""
        MainComm.CommandText = Mysql
        MainComm.Execute
        
        Mysql = " Insert Into Maternity_Leave_Main_DelEdit Select RelationalId,ComId,Department,SubDepartment,EmployeeCode,EmployeeName,Designation,JoiningDate,'" & Date & "','" & getComName & "','" & strUser & "'," & DeleteRow & ",GETDATE() from Maternity_Leave_Main Where RelationalId = " & intRelationalId & ""
        MainComm.CommandText = Mysql
        MainComm.Execute
        ''Update Main Table Data
        Mysql = " Update Maternity_Leave_Main Set EntryDate = '" & Date & "', ComputerName = '" & fncComputerName & "', UserName = '" & strUserlogvar & "',DeleteRow=2,EntryTime=GETDATE() Where RelationalId = " & intRelationalId & ""
        MainComm.CommandText = Mysql
        MainComm.Execute
        
        
        ''Save Sub Table Data
        Call prcSaveGridData(intRelationalId)
        
        MsgBox "Data updated Successfully."
    End If
    
    flexDetails.Rows = 1
    Call prcClearData(2)
    
    RowNo = 0
    cmdAdd.Caption = "&Add"
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub flexDetails_DblClick()
    Call flexDetails_KeyDown(13, 0)
End Sub

Private Sub flexDetails_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim isLock As Integer, isFromDB As Integer
    
    With flexDetails
        .col = 20: isLock = CInt(.Text)
        .col = 22: isFromDB = CInt(.Text)
    End With
            
    'If isLock = 1 And isFromDB = 1 And cmdSave.Caption = "&Update" Then
        
        If isLock = 1 And cmdSave.Caption = "&Update" Then
      
        MsgBox "Data already locked. You can't do anything with this Record.", vbCritical, App.Title
    Exit Sub
    End If
    
    If KeyCode = 13 Then
        With flexDetails
            RowNo = .row
            
'            .col = 0:   txtYear.Text = .Text
'            .col = 1:   cmbMonth.Text = .Text
'            .col = 2:   txtBasicSalary.Text = .Text
'            .col = 3:   txtGrossSalary.Text = .Text
'            .col = 4:   cmbCalBasedOn.Text = .Text
'            .col = 5:   txtCalDays.Text = .Text
'            .col = 6:   txtRatePerDay.Text = .Text
'            .col = 7:   cmbCategory.Text = .Text
'            .col = 8:   txtPreFrom.Text = .Text
'            .col = 9:   txtPreTo.Text = .Text
'            .col = 10:   txtPreDay.Text = .Text
'            .col = 11:   txtPreAmount.Text = .Text
'            .col = 12:   txtOthers.Text = .Text
'            .col = 13:   txtDeduc.Text = .Text
'            .col = 14:   txtTotal.Text = .Text
'            .col = 15:   txtPaymentDate.Text = .Text
'            .col = 16:   txtMemoNo.Text = .Text
'            .col = 17:   txtMemoDate.Text = .Text
'            .col = 18:   txtRemarks.Text = .Text
'            .col = 19:   chkPaid.Value = .Text
'            .col = 20:   chkLocked.Value = .Text
'            .col = 23:   txtstamp.Text = .Text
            
            .col = 0:   txtYear.Text = .Text
            .col = 1:   cmbMonth.Text = .Text
            .col = 2:   txtBasicSalary.Text = .Text
            .col = 3:   txtGrossSalary.Text = .Text
            .col = 4:   cmbCalBasedOn.Text = .Text
            .col = 5:   txtCalDays.Text = .Text
            .col = 6:   txtRatePerDay.Text = .Text
            .col = 7:   cmbCategory.Text = .Text
            .col = 8:   txtPreFrom.Text = .Text
            .col = 9:   txtPreTo.Text = .Text
            .col = 10:   txtPreDay.Text = .Text
            .col = 11:   txtPreAmount.Text = .Text
            .col = 12:   txtOthers.Text = .Text
            .col = 13:   txtDeduc.Text = .Text
            .col = 14:   txtPFDeduc.Text = .Text
            .col = 15:   txtTotal.Text = .Text
            .col = 16:   txtPaymentDate.Text = .Text
            .col = 17:   txtMemoNo.Text = .Text
            .col = 18:   txtMemoDate.Text = .Text
            .col = 19:   txtRemarks.Text = .Text
            .col = 20:   chkPaid.Value = .Text
            .col = 21:   chkLocked.Value = .Text
            .col = 24:   txtstamp.Text = .Text
            
            
        End With
        cmdAdd.Caption = "&Replace"
    End If
    
    If KeyCode = 46 Then
        With flexDetails
            If .RowSel = 0 Then
                Beep
            Else
                If MsgBox("Are you sure to Delete", vbYesNo + vbQuestion + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
                If (.RowSel = 1) And (.Rows = 2) Then .Rows = 1 Else .RemoveItem .RowSel
            End If
        End With
    End If
End Sub

Private Sub Form_Load()
    Call prcMakeCenter(Me)
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
    Call DeptName(cmbDepartment)
    Call prcMonthName(cmbMonth)
    Call prcGridInitialize
    
    txtYear.Text = PeriodYear
    
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJrMgt.Enabled = True
    Else
    optJrMgt.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSrMgt.Enabled = True
    Else
    optSrMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
   
   
    
    cmbCategory.AddItem "Pre-Natal Period"
    cmbCategory.AddItem "Post-Natal Period"
    cmbCategory.AddItem "Pre & Post-Natal Period"

    cmbCalBasedOn.AddItem "Basic Salary"
    ''cmbCalBasedOn.AddItem "Gross Salary"

    cmbCalBasedOn.ListIndex = 0
    txtstamp.Text = cnstStamp
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmMaternityLeave = Nothing
End Sub

Private Sub optJrMgt_Click()
FrameCategory.Tag = "J"
End Sub

Private Sub optSrMgt_Click()
FrameCategory.Tag = "S"
End Sub

Private Sub optStaff_Click()
FrameCategory.Tag = "F"
End Sub

Private Sub optWorker_Click()
FrameCategory.Tag = "W"
End Sub

Private Sub txtDeduc_GotFocus()
    Call fncGotFocus(txtDeduc)
End Sub

Private Sub txtDeduc_LostFocus()
    Call prcNetCalculation
End Sub

Private Sub txtGrossSalary_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDesignation_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDeduc_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDeduc_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtEmpName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtJoinDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtMemoDate_GotFocus()
    Call fncGotFocus(txtMemoDate)
End Sub

Private Sub txtMemoDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtMemoDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtMemoDate_LostFocus()
    Call FormatDate(txtMemoDate)
End Sub

Private Sub txtMemoNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtOTHERS_GotFocus()
    Call fncGotFocus(txtOthers)
End Sub

Private Sub txtOTHERS_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtOTHERS_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtOTHERS_LostFocus()
    Call prcNetCalculation
End Sub

Private Sub txtPaymentDate_GotFocus()
    Call fncGotFocus(txtPaymentDate)
End Sub

Private Sub txtPaymentDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPaymentDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtPaymentDate_LostFocus()
    Call FormatDate(txtPaymentDate)
End Sub

Private Sub txtPFDeduc_GotFocus()
  Call fncGotFocus(txtDeduc)
End Sub

Private Sub txtPFDeduc_LostFocus()
    Call prcNetCalculation
End Sub

Private Sub txtPFDeduc_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPFDeduc_KeyPress(KeyAscii As Integer)
  Call CurrFunc(KeyAscii)
End Sub

Private Sub txtPreAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPreDay_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPreFrom_GotFocus()
    Call fncGotFocus(txtPreFrom)
End Sub

Private Sub txtPreFrom_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPreFrom_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtPreFrom_LostFocus()
    Call FormatDate(txtPreFrom)
    txtPreTo.Text = Format(DateAdd("d", "55", CDate(txtPreFrom.Text)), cnstDtFrmtD)
    Call prcCaluculateDays
End Sub

Private Sub txtPreTo_GotFocus()
    Call fncGotFocus(txtPreTo)
End Sub

Private Sub txtPreTo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPreTo_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtBasicSalary_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPreTo_LostFocus()
    Call FormatDate(txtPreTo)
    Call prcCaluculateDays
End Sub

Private Sub txtRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtRemarks_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtstamp_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtstamp_LostFocus()
    Call prcNetCalculation
End Sub

Private Sub txtTotal_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub prcBlank(param As Integer)
    If param = 1 Then   '' Employee Information
        txtEmpName.Text = ""
        txtJoinDate.Text = ""
        txtDesignation.Text = ""
    ElseIf param = 2 Then   '' Salary Information
        txtBasicSalary.Text = ""
        txtGrossSalary.Text = ""
    End If
End Sub

Private Sub prcEmployeeDetails()
On Error GoTo x
    Call prcBlank(1)
    
    Set r = New Recordset
        ''Mysql = "Select Name AS EmployeeName,Designation,JoiningDate,CurrRate From Employee_Information Where Comid = " & CompanyID & " and Department = '" & cmbDepartment.Text & "'  and Section = '" & cmbSection.Text & "'  and EmployeeCode = '" & cmbEmployeeCode.Text & "'"
        Mysql = "SELECT A.Name AS EmployeeName,A.Designation,A.JoiningDate,A.CurrRate,CASE WHEN B.PFMember = 1 THEN 1 ELSE 0 END AS PFMember FROM Employee_Information A LEFT JOIN New_Emp_PF_Member B ON A.ComID = B.ComID AND A.EmployeeCode = B.EmpCode WHERE A.Comid = " & CompanyID & " AND A.EmployeeCode = '" & cmbEmployeeCode.Text & "';"
        MainComm.CommandText = Mysql
        Set r = MainComm.Execute
        
        If r.EOF = False And r.BOF = False Then
            txtEmpName.Text = r("EmployeeName").Value
            txtJoinDate.Text = r("JoiningDate").Value
            txtDesignation.Text = r("Designation").Value
            txtPFDeduc.Tag = "0"
            txtPFDeduc.Text = "0.00"
            
            If r![PFMember] = 1 Then
              txtPFDeduc.Tag = "1"
              ''If optWorker.Value = True Or optStaff.Value = True Then
              ''  txtPFDeduc.Text = Format(CInt(r![CurrRate] / 100 * V_ratePF), "##,##0.00")
              ''End If
            End If
        End If
    Set r = Nothing
Exit Sub
x:
Set r = Nothing
  MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub txtYear_LostFocus()
    Call prcDisplaySalary
End Sub

Private Sub prcDisplaySalary()
On Error GoTo x
    Call prcBlank(2)
    
    If Len(cmbEmployeeCode.Text) = 0 Then Exit Sub
    If Len(txtYear.Text) = 0 Then Exit Sub
    If Len(cmbMonth.Text) = 0 Then Exit Sub
    

    txtBasicSalary.Text = "0.00"
    txtGrossSalary.Text = "0.00"
    txtCalDays.Text = "0.0"


    Set r = New Recordset
        Mysql = "Select Basic, Ratepay, WorkDays From Salary_and_Wages Where Comid = " & CompanyID & " and DeptName = '" & cmbDepartment.Text & "'  and SubDeptName = '" & cmbSection.Text & "'  and EmployeeCode = '" & cmbEmployeeCode.Text & "' and Year = '" & txtYear.Text & "' and Month = '" & cmbMonth.Text & "' "
        MainComm.CommandText = Mysql
        Set r = MainComm.Execute
        
        If r.EOF = False And r.BOF = False Then
            txtBasicSalary.Text = FormatNumber(r("Basic").Value, 2)
            txtGrossSalary.Text = FormatNumber(r("Ratepay").Value, 2)
            txtCalDays.Text = "30" 'FormatNumber(r("WorkDays").Value, 1)
        End If
    Set r = Nothing
    Call prcCalculateRatePerDay
Exit Sub
x:
Set r = Nothing
MsgBox Err.Description, vbCritical, App.Title
    
End Sub

Private Sub prcCalculateRatePerDay()
    txtRatePerDay.Text = "0.0000"
    
    
    If Len(txtBasicSalary.Text) = 0 Or CDbl(txtBasicSalary.Text) = 0 Then Exit Sub
    If Len(txtGrossSalary.Text) = 0 Or CDbl(txtGrossSalary.Text) = 0 Then Exit Sub
    If Len(txtCalDays.Text) = 0 Or CDbl(txtCalDays.Text) = 0 Then Exit Sub
    
'    txtRatePerDay.Text = "0.00"
    
    If Len(txtYear.Text) = 0 Then Exit Sub
    If Len(cmbMonth.Text) = 0 Then Exit Sub
    
    If cmbCalBasedOn.ListIndex = 0 Then
        txtRatePerDay.Text = FormatNumber((CDbl(txtBasicSalary.Text) / CDbl(txtCalDays.Text)), 4)
    Else
        txtRatePerDay.Text = FormatNumber((CDbl(txtGrossSalary.Text) / CDbl(txtCalDays.Text)), 4)
    End If
End Sub

Private Function fncBlank() As Boolean
    fncBlank = True
    ''  Check Basic Data for employee
        If Len(cmbDepartment.Text) = 0 Then
            MsgBox "You should select department.", vbCritical, App.Title
            cmbDepartment.SetFocus
        Exit Function
        End If
        If Len(cmbSection.Text) = 0 Then
            MsgBox "You should select sub-department.", vbCritical, App.Title
            cmbSection.SetFocus
        Exit Function
        End If
        If Len(cmbEmployeeCode.Text) = 0 Then
            MsgBox "You should select employee code.", vbCritical, App.Title
            cmbEmployeeCode.SetFocus
        Exit Function
        End If
        
    ''  Select Data for salary details
        If Len(txtYear.Text) = 0 Then
            MsgBox "You should provide year.", vbCritical, App.Title
            txtYear.SetFocus
        Exit Function
        End If
        If Len(cmbMonth.Text) = 0 Then
            MsgBox "You should select month .", vbCritical, App.Title
            txtYear.SetFocus
        Exit Function
        End If
        
''      Select Data For maternity payment category
        If Len(cmbCategory.Text) = 0 Then
            MsgBox "You should select category/Period Type.", vbCritical, App.Title
            cmbCategory.SetFocus
        Exit Function
        End If
        
''      Primary Data For ML
        If Len(txtPreFrom.Text) = 0 Then
            MsgBox "You should provide from date.", vbCritical, App.Title
            txtPreFrom.SetFocus
        Exit Function
        End If
        If Len(txtPreTo.Text) = 0 Then
            MsgBox "You should provide to date.", vbCritical, App.Title
            txtPreTo.SetFocus
        Exit Function
        End If
        
        If Len(txtPaymentDate.Text) = 0 Then
            MsgBox "You should provide payment date.", vbCritical, App.Title
            txtPaymentDate.SetFocus
        Exit Function
        End If
        If Len(txtMemoNo.Text) = 0 Then
            MsgBox "You should provide memo no.", vbCritical, App.Title
            txtMemoNo.SetFocus
        Exit Function
        End If
        If Len(txtMemoDate.Text) = 0 Then
            MsgBox "You should memo date.", vbCritical, App.Title
            txtMemoDate.SetFocus
        Exit Function
        End If
    
    fncBlank = False
End Function

Private Sub prcCalculateNetPayment()
    txtPreAmount.Text = "0.00"
    
    If Len(txtPreFrom.Text) = 0 Then Exit Sub
    If Len(txtPreTo.Text) = 0 Then Exit Sub
    
    txtPreAmount.Text = CDbl(txtPreDay.Text) * CDbl(txtRatePerDay.Text)
    txtTotal.Text = (CDbl(txtPreAmount.Text) + CDbl(txtOthers.Text)) - CDbl(txtDeduc.Text)
    
End Sub

Private Sub prcGridInitialize()
    With flexDetails
        .Rows = 1
        .Cols = 25
        
        .HighLight = flexHighlightWithFocus
        
        .row = 0
        .col = 0:       .Text = "Year"
        .col = 1:       .Text = "Month"
        .col = 2:       .Text = "Basic"
        .col = 3:       .Text = "Gross"
        .col = 4:       .Text = "Calc. Based"
        .col = 5:       .Text = "Calc. Day"
        .col = 6:       .Text = "Rate Per Day"
        .col = 7:       .Text = "Category"
        .col = 8:       .Text = "From Date"
        .col = 9:       .Text = "To Date"
        .col = 10:       .Text = "Days"
        .col = 11:       .Text = "Amount"
        .col = 12:       .Text = "Others (Add)"
        .col = 13:       .Text = "Other (Deduct)"
        .col = 14:       .Text = "PF (Deduct)"
        .col = 15:       .Text = "Net Amount"
        .col = 16:       .Text = "Pay Date"
        .col = 17:       .Text = "HRD Memo No"
        .col = 18:       .Text = "HRD Memo Date"
        .col = 19:       .Text = "Remarks"
        .col = 20:       .Text = "Paid"
        .col = 21:       .Text = "Locked"
        .col = 22:       .Text = "RowNo"
        .col = 23:       .Text = "Status"
        .col = 24:       .Text = "Stamp"
        
        .ColWidth(0) = 1000
        .ColWidth(1) = 1200
        .ColWidth(2) = 1200
        .ColWidth(3) = 1200
        .ColWidth(4) = 1200
        .ColWidth(5) = 1200
        .ColWidth(6) = 1200
        .ColWidth(7) = 1800
        .ColWidth(8) = 1200
        .ColWidth(9) = 1200
        .ColWidth(10) = 800
        .ColWidth(11) = 1200
        .ColWidth(12) = 1500
        .ColWidth(13) = 1500
        .ColWidth(14) = 1500
        .ColWidth(15) = 1500
        .ColWidth(16) = 1800
        .ColWidth(17) = 2500
        .ColWidth(18) = 1800
        .ColWidth(19) = 2500
        .ColWidth(20) = 800
        .ColWidth(21) = 800
        .ColWidth(22) = 500
        .ColWidth(23) = 0
        .ColWidth(24) = 0
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .ColAlignment(8) = flexAlignCenterCenter
        .ColAlignment(9) = flexAlignCenterCenter
        .ColAlignment(10) = flexAlignCenterCenter
        .ColAlignment(11) = flexAlignCenterCenter
        .ColAlignment(12) = flexAlignCenterCenter
        .ColAlignment(13) = flexAlignCenterCenter
        .ColAlignment(14) = flexAlignCenterCenter
        .ColAlignment(15) = flexAlignCenterCenter
        .ColAlignment(16) = flexAlignCenterCenter
        .ColAlignment(17) = flexAlignCenterCenter
        .ColAlignment(18) = flexAlignCenterCenter
        .ColAlignment(19) = flexAlignCenterCenter
        .ColAlignment(20) = flexAlignCenterCenter
        .ColAlignment(21) = flexAlignCenterCenter
        .ColAlignment(22) = flexAlignCenterCenter
        .ColAlignment(23) = flexAlignCenterCenter
        .ColAlignment(24) = flexAlignRightCenter
    End With
End Sub

Private Sub prcCaluculateDays()
    txtPreDay.Text = "0"
   
    If Len(txtPreFrom.Text) = 0 Then Exit Sub
    If Len(txtPreTo.Text) = 0 Then Exit Sub
    
    txtPreDay.Text = FormatNumber(DateDiff("d", txtPreFrom.Text, txtPreTo.Text) + 1, 0)
    If txtPFDeduc.Tag = "1" Then
      If CSng(txtCalDays.Text) > 0 Then txtPFDeduc.Text = Format(Round(((CCur(txtBasicSalary.Text) / CSng(txtCalDays.Text)) * CSng(txtPreDay.Text)) * V_ratePF / 100), "##,##0.00")
    End If
    Call prcCaluculateAmount
End Sub

Private Sub prcCaluculateAmount()
    txtPreAmount.Text = "0"
   
    If CDbl(txtPreDay.Text) = 0 Then Exit Sub
    txtPreAmount.Text = FormatNumber(Round((CDbl(txtRatePerDay.Text) * CDbl(txtPreDay.Text)), 0), 2)
    'txtPreAmount.Text = FormatNumber(CDbl(txtRatePerDay.Text) * CDbl(txtPreDay.Text), 4)
    
    Call prcNetCalculation
End Sub

Private Sub prcNetCalculation()
    If Len(txtOthers.Text) = 0 Then
        txtOthers.Text = "0.00"
    Else
        txtOthers.Text = FormatNumber(txtOthers.Text, 4)
    End If
    
    If Len(txtDeduc.Text) = 0 Then
        txtDeduc.Text = "0.00"
    Else
        txtDeduc.Text = FormatNumber(txtDeduc.Text, 4)
    End If
    
    
    If Len(txtPFDeduc.Text) = 0 Then
        txtPFDeduc.Text = "0.00"
    Else
        txtPFDeduc.Text = FormatNumber(txtPFDeduc.Text, 4)
    End If
    

    
    If Len(txtstamp.Text) = 0 Then
        txtstamp.Text = "0.00"
    Else
        txtstamp.Text = FormatNumber(txtstamp.Text, 4)
    End If
    
    txtTotal.Text = FormatNumber(Round(((CDbl(txtPreAmount.Text) + CDbl(txtOthers.Text)) - (CDbl(txtDeduc.Text) + CDbl(txtPFDeduc.Text) + CDbl(txtstamp.Text))), 0), 2)
    'txtTotal.Text = FormatNumber(((CDbl(txtPreAmount.Text) + CDbl(txtOthers.Text)) - (CDbl(txtDeduc.Text) + CDbl(txtstamp.Text))), 4)
End Sub

Private Sub prcDisplayData()
On Error GoTo x
    flexDetails.Rows = 1
    cmdSave.Caption = "&Save"
    
    Set r = New Recordset
        Mysql = "Select RelationalId, SYear, SMonth, BasicSalary, GrossSalary, SalaryBased, CalDays, RatePerDay, PaymentType, FromDate, ToDate, Days, Amount, OthersAdd, OthersDeduct, PFDeduct, PaymentDate, HrdMemoNo, HrdMemoDate, Remarks, isPaid, isLocked, Stamp, RowNo FROM viewMaternityLeave Where Comid = " & CompanyID & " and Department = '" & cmbDepartment.Text & "'  and SubDepartment = '" & cmbSection.Text & "'  and EmployeeCode = '" & cmbEmployeeCode.Text & "' ORDER BY PaymentDate DESC"
        MainComm.CommandText = Mysql
        Set r = MainComm.Execute
        
        i = 1
        If r.EOF = False And r.BOF = False Then
             cmdSave.Caption = "&Update"
             Do While Not r.EOF
                With flexDetails
                    .Tag = r("RelationalId").Value
                    
                    .Rows = .Rows + 1
                    .row = i
                    
                    .col = 0: .Text = r("SYear").Value
                    .col = 1: .Text = r("SMonth").Value
                    .col = 2: .Text = r("BasicSalary").Value
                    .col = 3: .Text = r("GrossSalary").Value
                    .col = 4: .Text = r("SalaryBased").Value
                    .col = 5: .Text = r("CalDays").Value 'Cal Days
                    .col = 6: .Text = r("RatePerDay").Value
                    .col = 7: .Text = r("PaymentType").Value
                    .col = 8: .Text = Format(r("FromDate").Value, cnstDtFrmtD)
                    .col = 9: .Text = Format(r("ToDate").Value, cnstDtFrmtD)
                    .col = 10: .Text = r("Days").Value
                    .col = 11: .Text = r("Amount").Value
                    .col = 12: .Text = r("OthersAdd").Value
                    .col = 13: .Text = r("OthersDeduct").Value
                    .col = 14: .Text = r("PFDeduct").Value
                    .col = 15: .Text = (r("Amount").Value + r("OthersAdd").Value) - (r("OthersDeduct").Value + r("PFDeduct").Value + r("Stamp").Value) '(((r("Days").Value * r("Amount").Value) + r("OthersAdd").Value) - r("OthersDeduct").Value) 'Net Amount
                    .col = 16: .Text = r("PaymentDate").Value
                    .col = 17: .Text = r("HrdMemoNo").Value
                    .col = 18: .Text = Format(r("HrdMemoDate").Value, cnstDtFrmtD)
                    .col = 19: .Text = r("Remarks").Value
                    .col = 20: .Text = r("IsPaid").Value
                    .col = 21: .Text = r("IsLocked").Value
                    .col = 22: .Text = r("RowNo").Value
                    .col = 23: .Text = 1 'Status - 1 means Data From DB
                    .col = 24: .Text = r("Stamp").Value
                End With
                i = i + 1
             r.MoveNext
             Loop
        End If
    Set r = Nothing
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Function fncNewID() As Integer
    Set r = New Recordset
        Mysql = "Select Isnull(Max(RelationalId), 0)+ 1 From Maternity_Leave_Main"
        MainComm.CommandText = Mysql
        Set r = MainComm.Execute
        
        fncNewID = r.Fields(0).Value
    Set r = Nothing
End Function

Private Sub prcSaveGridData(param As Integer)
    Dim SYear As Integer, sMonth As String, BasicSalary As Currency, GrossSalary As Currency, CalBased As String, CalDay As String, RatePerDay As Currency
    Dim LCategory As String, FromDate As String, ToDate As String, Days As Integer, Amount As Currency, OTHERSAdd As Currency, OTHERSDeduct As Currency, PFDeduct As Currency, NetAmount As Currency
    Dim PaymentDate As String, HrdMemoNo As String, HrdMemoDate As String, Remarks As String
    Dim Stamp As Integer, IsPaid As Integer, IsLocked As Integer
    
    With flexDetails
        For i = 1 To .Rows - 1
            .row = i
            
            .col = 0:   SYear = CInt(.Text)
            .col = 1:   sMonth = .Text
            .col = 2:   BasicSalary = CCur(.Text)
            .col = 3:   GrossSalary = CCur(.Text)
            .col = 4:   CalBased = .Text
            .col = 5:   CalDay = CCur(.Text)
            .col = 6:   RatePerDay = CCur(.Text)
            .col = 7:   LCategory = .Text
            .col = 8:   FromDate = .Text
            .col = 9:   ToDate = .Text
            .col = 10:   Days = CInt(.Text)
            .col = 11:   Amount = CInt(.Text)
            .col = 12:   OTHERSAdd = CInt(.Text)
            .col = 13:   OTHERSDeduct = CInt(.Text)
            .col = 14:   PFDeduct = CInt(.Text)
            .col = 15:   NetAmount = CDbl(.Text)
            .col = 16:   PaymentDate = .Text
            .col = 17:   HrdMemoNo = .Text
            .col = 18:   HrdMemoDate = .Text
            .col = 19:   Remarks = .Text
            .col = 20:   IsPaid = CInt(.Text)
            .col = 21:   IsLocked = CInt(.Text)
            '.col = 22:    RowNo = CInt(.Text)
            '.col = 23:    Status = CInt(.Text)
            .col = 24:    Stamp = CInt(.Text)
            
            Mysql = " Insert Maternity_Leave_sub (RelationalId, SYear, SMonth, BasicSalary, GrossSalary, SalaryBased, CalDays, RatePerDay, PaymentType, FromDate, ToDate, Days, Amount, OthersAdd, OthersDeduct,PFDeduct, PaymentDate, HrdMemoNo, HrdMemoDate,  Remarks, Stamp, IsPaid, IsLocked, RowNo)"
            Mysql = Mysql + " Values (" & param & ", " & SYear & ", '" & sMonth & "', " & BasicSalary & ", " & GrossSalary & ", '" & CalBased & "', " & CalDay & ", " & RatePerDay & ", '" & LCategory & "', '" & FromDate & "', '" & ToDate & "', " & Days & ", " & Amount & ", " & OTHERSAdd & ", " & OTHERSDeduct & ", " & PFDeduct & ",'" & PaymentDate & "', '" & HrdMemoNo & "', '" & HrdMemoDate & "', '" & Remarks & "', " & Stamp & ", " & IsPaid & ", " & IsLocked & " ,  " & .row & ")"
            MainComm.CommandText = Mysql
            MainComm.Execute
        Next
    End With
End Sub

Private Sub prcClearData(param As Integer)
If param = 1 Then
''      Param 1 Means = Clear Employee Information
    txtEmpName.Text = ""
    txtDesignation.Text = ""
    txtJoinDate.Text = ""
ElseIf param = 2 Then
''      Param 2 Means = Click on Add/Replace Button
    cmbMonth.ListIndex = -1
    txtBasicSalary.Text = "0"
    txtGrossSalary.Text = "0"
    
    ''cmbCalBasedOn.ListIndex = -1
    txtCalDays.Text = "0"
    txtRatePerDay.Text = "0"
    
    cmbCategory.ListIndex = -1
    txtPreFrom.Text = ""
    txtPreTo.Text = ""
    txtPreDay.Text = "0"
    txtPreAmount.Text = "0.00"
    
    txtOthers.Text = "0.00"
    txtDeduc.Text = "0.00"
    txtPFDeduc.Text = "0.00"
    txtPFDeduc.Tag = "0.00"
    txtstamp.Text = FormatNumber(cnstStamp, 2)
    txtTotal.Text = "0.00"
    
    txtPaymentDate.Text = ""
    If CompanyID = 1 Then
        txtMemoNo.Text = "PJL/HRD/Maternity# "
    ElseIf CompanyID = 5 Then
        txtMemoNo.Text = "J2L/HRD/Maternity# "
    ElseIf CompanyID = 7 Then
        txtMemoNo.Text = "UJL/HRD/ML/ "
    End If
    
    txtMemoDate.Text = ""
    
    txtRemarks.Text = ""
    
    chkPaid.Value = 0
    chkLocked.Value = 0
End If

Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Function fncDuplicate() As Boolean
fncDuplicate = True
    '' Payment Date
    '' memo No (Table-Except Current Employee)
    Dim PayDate As Date, MemoNo As String
    With flexDetails
        If .Rows > 1 Then
            For i = 1 To .Rows - 1
                .row = i

                .col = 15: PayDate = .Text
                If (PayDate = txtPaymentDate.Text) And (.row <> RowNo) Then
                    MsgBox "Duplicate Entry.", vbCritical, App.Title
                    txtPaymentDate.SetFocus
                    Exit Function
                End If
                
                .col = 16: MemoNo = .Text
                If (Trim(MemoNo) = Trim(txtMemoNo.Text)) And (.row <> RowNo) Then
                    MsgBox "Duplicate Entry.", vbCritical, App.Title
                    txtMemoNo.SetFocus
                    Exit Function
                End If
            Next
        End If
    End With
fncDuplicate = False
End Function
