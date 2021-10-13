VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmResignation 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   9256
   ClientLeft      =   39
   ClientTop       =   -65
   ClientWidth     =   11167
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.15
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmResignation.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9256
   ScaleWidth      =   11167
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00D8E9EC&
      Caption         =   " Prime Information "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2655
      Left            =   0
      TabIndex        =   71
      Top             =   720
      Width           =   11265
      Begin VB.Frame Frame7 
         Caption         =   "      Show Left Employee "
         Height          =   580
         Left            =   7560
         TabIndex        =   187
         Top             =   600
         Width           =   3435
         Begin VB.CheckBox chkLeftEmp 
            Height          =   195
            Left            =   120
            TabIndex        =   191
            Top             =   30
            Width           =   255
         End
         Begin VB.TextBox txtDateToLeftEmp 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   2160
            TabIndex        =   189
            Top             =   240
            Width           =   1155
         End
         Begin VB.TextBox txtDateFromLeftEmp 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   780
            TabIndex        =   188
            Top             =   240
            Width           =   1035
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Date Fr."
            Height          =   165
            Index           =   63
            Left            =   120
            TabIndex        =   192
            Top             =   270
            Width           =   645
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "To"
            Height          =   195
            Index           =   62
            Left            =   1860
            TabIndex        =   190
            Top             =   270
            Width           =   285
         End
      End
      Begin VB.OptionButton optDismiss 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Dismiss"
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   9570
         TabIndex        =   165
         Top             =   1470
         Width           =   1125
      End
      Begin VB.OptionButton optSubsistence 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Subsistence"
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   7920
         TabIndex        =   11
         Top             =   1470
         Width           =   1605
      End
      Begin VB.OptionButton optRetrenchment 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Retrenchment"
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   6270
         TabIndex        =   10
         Top             =   1440
         Width           =   1605
      End
      Begin VB.OptionButton optDeath 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Death"
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   9570
         TabIndex        =   9
         Top             =   1200
         Width           =   1125
      End
      Begin VB.OptionButton optTermination 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Termination"
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   7920
         TabIndex        =   8
         Top             =   1200
         Width           =   1545
      End
      Begin VB.OptionButton optResignation 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Resignation"
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   6270
         TabIndex        =   7
         Top             =   1170
         Value           =   -1  'True
         Width           =   1485
      End
      Begin VB.TextBox txtRemarks 
         Appearance      =   0  'Flat
         Height          =   405
         Left            =   4110
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   16
         Top             =   2190
         Width           =   6855
      End
      Begin VB.TextBox txtHRDMemoDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1530
         TabIndex        =   15
         Top             =   2160
         Width           =   1515
      End
      Begin VB.TextBox txtHRDMemoNo 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   7890
         MaxLength       =   50
         TabIndex        =   14
         Top             =   1800
         Width           =   3075
      End
      Begin VB.TextBox txtBRDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   4650
         TabIndex        =   13
         Top             =   1800
         Width           =   1545
      End
      Begin VB.TextBox txtBRNo 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   960
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   12
         Top             =   1785
         Width           =   2655
      End
      Begin VB.TextBox txtName 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1470
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   720
         Width           =   2715
      End
      Begin VB.TextBox txtDesignation 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   5640
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   720
         Width           =   1845
      End
      Begin VB.TextBox txtJoiningDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1590
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   1215
         Width           =   1275
      End
      Begin VB.TextBox txtResignationDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   4800
         TabIndex        =   6
         Top             =   1200
         Width           =   1245
      End
      Begin VB.ComboBox cmbEmployeeCode 
         Height          =   315
         Left            =   9090
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   1935
      End
      Begin VB.ComboBox cmbSubDepartment 
         Height          =   315
         Left            =   5040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   2415
      End
      Begin VB.ComboBox cmbDepartment 
         Height          =   315
         Left            =   1290
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   2145
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "REMARKS  :"
         Height          =   195
         Index           =   27
         Left            =   3180
         TabIndex        =   84
         Top             =   2220
         Width           =   885
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "HRD MEMO NO.  :"
         Height          =   195
         Index           =   29
         Left            =   6450
         TabIndex        =   83
         Top             =   1830
         Width           =   1335
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "HRD MEMO DATE  :"
         Height          =   195
         Index           =   28
         Left            =   60
         TabIndex        =   82
         Top             =   2190
         Width           =   1425
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "BILL REF.  :"
         Height          =   195
         Index           =   31
         Left            =   90
         TabIndex        =   81
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "PAY DATE :"
         Height          =   195
         Index           =   30
         Left            =   3750
         TabIndex        =   80
         Top             =   1830
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Index           =   32
         Left            =   30
         TabIndex        =   79
         Top             =   1710
         Width           =   11115
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "DATE OF RESIGNATION / TERMINATION/ DEATH :"
         Height          =   405
         Index           =   6
         Left            =   2910
         TabIndex        =   78
         Top             =   1170
         Width           =   1845
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "DATE OF JOINING  :"
         Height          =   165
         Index           =   5
         Left            =   90
         TabIndex        =   77
         Top             =   1275
         Width           =   1485
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "DESIGNATION  :"
         Height          =   195
         Index           =   4
         Left            =   3990
         TabIndex        =   76
         Top             =   780
         Width           =   1515
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "EMPLOYEE NAME :"
         Height          =   165
         Index           =   3
         Left            =   90
         TabIndex        =   75
         Top             =   750
         Width           =   1395
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "EMPLOYEE CODE  :"
         Height          =   195
         Index           =   2
         Left            =   7530
         TabIndex        =   74
         Top             =   240
         Width           =   1425
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "SUB-DEPARTMENT  :"
         Height          =   165
         Index           =   1
         Left            =   3480
         TabIndex        =   73
         Top             =   240
         Width           =   1485
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "DEPARTMENT  :"
         Height          =   195
         Index           =   0
         Left            =   90
         TabIndex        =   72
         Top             =   240
         Width           =   1155
      End
   End
   Begin VB.PictureBox picWagesInfo 
      Appearance      =   0  'Flat
      BackColor       =   &H00D8E9EC&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   4575
      Left            =   -90
      ScaleHeight     =   4576
      ScaleWidth      =   11141
      TabIndex        =   85
      Top             =   3780
      Width           =   11145
      Begin VB.CheckBox chkJun16 
         BackColor       =   &H00D8E9EC&
         Caption         =   "June 2016"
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
         Left            =   6162
         TabIndex        =   193
         Top             =   30
         Width           =   1495
      End
      Begin VB.CheckBox chkCurrentSalaryWages 
         BackColor       =   &H00D8E9EC&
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
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   3840
         TabIndex        =   166
         Top             =   30
         Width           =   2175
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00D8E9EC&
         Height          =   2625
         Left            =   105
         TabIndex        =   86
         Top             =   240
         Width           =   10995
         Begin VB.TextBox txtAmountPIV 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   9000
            TabIndex        =   186
            Top             =   1200
            Width           =   1365
         End
         Begin VB.TextBox txtDaysPIV 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   6600
            TabIndex        =   185
            Text            =   "0"
            Top             =   1200
            Width           =   855
         End
         Begin VB.TextBox txtAmountAbsent 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   3030
            TabIndex        =   182
            Top             =   1200
            Width           =   1365
         End
         Begin VB.TextBox txtDaysAbsent 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   1470
            TabIndex        =   181
            Text            =   "0"
            Top             =   1200
            Width           =   675
         End
         Begin VB.CheckBox chkCashWages 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00D8E9EC&
            Caption         =   "CASH :"
            ForeColor       =   &H00800080&
            Height          =   285
            Left            =   8640
            TabIndex        =   34
            Top             =   2190
            Width           =   945
         End
         Begin VB.CheckBox ChkWRequisition 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00D8E9EC&
            Caption         =   "REQUISITION :"
            ForeColor       =   &H00800080&
            Height          =   285
            Left            =   6900
            TabIndex        =   33
            Top             =   2190
            Width           =   1515
         End
         Begin VB.ComboBox cmbWagesMonth 
            Height          =   315
            Left            =   8790
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   330
            Width           =   1995
         End
         Begin VB.CommandButton cmdAddWages 
            Caption         =   "&Add"
            Height          =   345
            Left            =   9990
            MaskColor       =   &H000000FF&
            Style           =   1  'Graphical
            TabIndex        =   35
            Top             =   2160
            Width           =   855
         End
         Begin VB.TextBox txtWagesSYear 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   2160
            MaxLength       =   4
            TabIndex        =   18
            Top             =   375
            Width           =   825
         End
         Begin VB.ComboBox cmbWagesSMonth 
            Height          =   315
            Left            =   3060
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   375
            Width           =   1995
         End
         Begin VB.TextBox txtGrossSalary 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   7020
            Locked          =   -1  'True
            TabIndex        =   20
            Top             =   330
            Width           =   1395
         End
         Begin VB.TextBox txtDaysAttend 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   1470
            TabIndex        =   22
            Top             =   720
            Width           =   675
         End
         Begin VB.TextBox txtAmountAttend 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   3030
            Locked          =   -1  'True
            TabIndex        =   23
            Top             =   720
            Width           =   1365
         End
         Begin VB.TextBox txtOTHours 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   6630
            TabIndex        =   24
            Top             =   750
            Width           =   825
         End
         Begin VB.TextBox txtOTAmount 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   8970
            Locked          =   -1  'True
            TabIndex        =   25
            Top             =   720
            Width           =   1395
         End
         Begin VB.TextBox txtFoodSubDays 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   1470
            TabIndex        =   26
            Text            =   "0"
            Top             =   1605
            Width           =   675
         End
         Begin VB.TextBox txtFoodSubAmount 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   3030
            Locked          =   -1  'True
            TabIndex        =   27
            Top             =   1605
            Width           =   1365
         End
         Begin VB.TextBox txtAttBonus 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   5640
            TabIndex        =   28
            Top             =   1605
            Width           =   1215
         End
         Begin VB.TextBox txtOthers 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   7710
            TabIndex        =   29
            ToolTipText     =   "OthersA = (OthersA + FractionA + ConvAllow + DinnerAllow + TransPay)"
            Top             =   1605
            Width           =   1035
         End
         Begin VB.TextBox txtDeduct 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   2190
            TabIndex        =   31
            ToolTipText     =   "OthersD = (OthersD + FractionD + Stamp)"
            Top             =   2160
            Width           =   1365
         End
         Begin VB.TextBox txtTotal 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   9510
            Locked          =   -1  'True
            TabIndex        =   30
            Top             =   1590
            Width           =   1335
         End
         Begin VB.TextBox txtNetAmount 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   5160
            Locked          =   -1  'True
            TabIndex        =   32
            Top             =   2160
            Width           =   1605
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT  :"
            Height          =   225
            Index           =   61
            Left            =   8070
            TabIndex        =   184
            Top             =   1260
            Width           =   825
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "PIB DAYS :"
            Height          =   225
            Index           =   58
            Left            =   5280
            TabIndex        =   183
            Top             =   1260
            Width           =   1155
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT :"
            Height          =   225
            Index           =   57
            Left            =   2190
            TabIndex        =   180
            Top             =   1260
            Width           =   825
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ABSENT DAYS :"
            Height          =   225
            Index           =   56
            Left            =   30
            TabIndex        =   179
            Top             =   1260
            Width           =   1155
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "WAGES OF MONTH"
            Height          =   195
            Index           =   16
            Left            =   8820
            TabIndex        =   140
            Top             =   120
            Width           =   1785
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "SELECTED YEAR/MONTH FOR WAGES  :"
            Height          =   375
            Index           =   7
            Left            =   150
            TabIndex        =   101
            Top             =   240
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "GROSS OF THE MONTH  :"
            Height          =   195
            Index           =   8
            Left            =   5070
            TabIndex        =   100
            Top             =   375
            Width           =   1905
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "DAYS   ATTEND  :"
            Height          =   225
            Index           =   9
            Left            =   30
            TabIndex        =   99
            Top             =   780
            Width           =   1275
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT :"
            Height          =   225
            Index           =   10
            Left            =   2220
            TabIndex        =   98
            Top             =   780
            Width           =   825
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "OT HRS/ EXTRA DAYS :"
            Height          =   225
            Index           =   11
            Left            =   4830
            TabIndex        =   97
            Top             =   780
            Width           =   1695
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT  :"
            Height          =   195
            Index           =   12
            Left            =   8040
            TabIndex        =   96
            Top             =   780
            Width           =   795
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "FOOD SUB DAYS  :"
            Height          =   195
            Index           =   13
            Left            =   30
            TabIndex        =   95
            Top             =   1680
            Width           =   1395
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ATTN. BONUS  :"
            Height          =   225
            Index           =   14
            Left            =   4470
            TabIndex        =   94
            Top             =   1665
            Width           =   1155
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "OTHERS  :"
            Height          =   195
            Index           =   15
            Left            =   6870
            TabIndex        =   93
            Top             =   1680
            Width           =   795
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "TOTAL  :"
            Height          =   285
            Index           =   17
            Left            =   8730
            TabIndex        =   92
            Top             =   1650
            Width           =   705
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "DEDUCTION   (OTHERS)  :"
            Height          =   255
            Index           =   18
            Left            =   180
            TabIndex        =   91
            Top             =   2220
            Width           =   1905
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "NET AMOUNT  :"
            Height          =   195
            Index           =   19
            Left            =   3870
            TabIndex        =   90
            Top             =   2220
            Width           =   1155
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "YEAR"
            Height          =   195
            Index           =   20
            Left            =   2190
            TabIndex        =   89
            Top             =   120
            Width           =   765
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "MONTH"
            Height          =   195
            Index           =   21
            Left            =   3120
            TabIndex        =   88
            Top             =   120
            Width           =   1785
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT :"
            Height          =   225
            Index           =   23
            Left            =   2190
            TabIndex        =   87
            Top             =   1665
            Width           =   825
         End
      End
      Begin MSFlexGridLib.MSFlexGrid flexWages 
         Height          =   1455
         Left            =   60
         TabIndex        =   36
         Top             =   2970
         Width           =   10995
         _ExtentX        =   20248
         _ExtentY        =   2684
         _Version        =   393216
         Rows            =   1
         FixedCols       =   0
         RowHeightMin    =   300
         AllowUserResizing=   3
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "WAGES INFORMATION :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   102
         Top             =   0
         Width           =   2025
      End
   End
   Begin VB.PictureBox picAddition 
      BackColor       =   &H00D8E9EC&
      BorderStyle     =   0  'None
      Height          =   4455
      Left            =   3510
      ScaleHeight     =   4459
      ScaleWidth      =   11141
      TabIndex        =   155
      Top             =   3930
      Width           =   11145
      Begin VB.Frame Frame6 
         BackColor       =   &H00D8E9EC&
         Height          =   1425
         Left            =   60
         TabIndex        =   156
         Top             =   210
         Width           =   10995
         Begin VB.CheckBox chkCashAdd 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00D8E9EC&
            Caption         =   "CASH :"
            Height          =   225
            Left            =   3660
            TabIndex        =   159
            Top             =   1020
            Width           =   1065
         End
         Begin VB.ComboBox cmbAdditionName 
            Height          =   315
            Left            =   3630
            TabIndex        =   157
            Top             =   300
            Width           =   4965
         End
         Begin VB.TextBox txtAdditionAmount 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   3630
            TabIndex        =   158
            Top             =   660
            Width           =   2025
         End
         Begin VB.CommandButton cmdAddAddition 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&Add"
            Height          =   345
            Left            =   6150
            MaskColor       =   &H000000FF&
            Style           =   1  'Graphical
            TabIndex        =   160
            Top             =   660
            Width           =   1005
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT  :"
            Height          =   195
            Index           =   55
            Left            =   2670
            TabIndex        =   163
            Top             =   690
            Width           =   885
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "NAME OF ADDITION :"
            Height          =   195
            Index           =   45
            Left            =   1770
            TabIndex        =   162
            Top             =   300
            Width           =   1785
         End
      End
      Begin MSFlexGridLib.MSFlexGrid flexAddition 
         Height          =   2775
         Left            =   60
         TabIndex        =   161
         Top             =   1680
         Width           =   10995
         _ExtentX        =   20248
         _ExtentY        =   5128
         _Version        =   393216
         Rows            =   1
         FixedCols       =   0
         RowHeightMin    =   300
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "ADDITION INFORMATION :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   90
         TabIndex        =   164
         Top             =   0
         Width           =   2415
      End
   End
   Begin VB.CheckBox ChkBangla 
      BackColor       =   &H8000000D&
      Caption         =   "BANGLA"
      Height          =   255
      Left            =   360
      TabIndex        =   178
      Top             =   8610
      Width           =   975
   End
   Begin VB.PictureBox picOthersInfo 
      BackColor       =   &H00D8E9EC&
      BorderStyle     =   0  'None
      Height          =   4455
      Left            =   1680
      ScaleHeight     =   4459
      ScaleWidth      =   11232
      TabIndex        =   110
      Top             =   3960
      Width           =   11235
      Begin VB.CheckBox chkCurrentSalaryOthers 
         BackColor       =   &H00D8E9EC&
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
         ForeColor       =   &H00808000&
         Height          =   225
         Left            =   3360
         TabIndex        =   167
         Top             =   30
         Width           =   2175
      End
      Begin MSFlexGridLib.MSFlexGrid flexOthers 
         Height          =   2265
         Left            =   60
         TabIndex        =   63
         Top             =   2160
         Width           =   10995
         _ExtentX        =   20248
         _ExtentY        =   4169
         _Version        =   393216
         Rows            =   1
         FixedCols       =   0
         RowHeightMin    =   300
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00D8E9EC&
         Height          =   1935
         Left            =   60
         TabIndex        =   111
         Top             =   210
         Width           =   10995
         Begin VB.CheckBox chkReqOthers 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00D8E9EC&
            Caption         =   "REQUIS :"
            Height          =   225
            Left            =   7950
            TabIndex        =   60
            Top             =   1590
            Width           =   1005
         End
         Begin VB.CheckBox chkCashOthers 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00D8E9EC&
            Caption         =   "CASH :"
            Height          =   225
            Left            =   9030
            TabIndex        =   61
            Top             =   1590
            Width           =   825
         End
         Begin VB.TextBox txtSpecialBasicNo 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1470
            TabIndex        =   52
            Top             =   930
            Width           =   855
         End
         Begin VB.TextBox txtSpecialBasicAmount 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   3270
            Locked          =   -1  'True
            TabIndex        =   53
            Top             =   930
            Width           =   1515
         End
         Begin VB.TextBox txtNoticeBasicNo 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   6420
            TabIndex        =   54
            Top             =   930
            Width           =   975
         End
         Begin VB.TextBox txtNoticeBasicAmount 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   8340
            Locked          =   -1  'True
            TabIndex        =   55
            Top             =   930
            Width           =   1635
         End
         Begin VB.TextBox txtServiceBasicNo 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1440
            TabIndex        =   56
            Top             =   1530
            Width           =   525
         End
         Begin VB.TextBox txtServiceBasicAmount 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   2910
            Locked          =   -1  'True
            TabIndex        =   57
            Top             =   1530
            Width           =   1035
         End
         Begin VB.TextBox txtFestivalBasicNo 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   5340
            TabIndex        =   58
            Top             =   1560
            Width           =   525
         End
         Begin VB.TextBox txtFestivalAmount 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   6780
            TabIndex        =   59
            Top             =   1530
            Width           =   1065
         End
         Begin VB.CommandButton cmdAddOthers 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&Add"
            Height          =   345
            Left            =   9900
            MaskColor       =   &H000000FF&
            Style           =   1  'Graphical
            TabIndex        =   62
            Top             =   1500
            Width           =   1005
         End
         Begin VB.TextBox txtOtherBasicSalary 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   8490
            Locked          =   -1  'True
            TabIndex        =   51
            Top             =   375
            Width           =   1485
         End
         Begin VB.TextBox txtOtherSYear 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   3300
            TabIndex        =   49
            Top             =   375
            Width           =   825
         End
         Begin VB.ComboBox cmbOtherSMonth 
            Height          =   315
            Left            =   4200
            Style           =   2  'Dropdown List
            TabIndex        =   50
            Top             =   375
            Width           =   2265
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT  :"
            Height          =   195
            Index           =   26
            Left            =   2340
            TabIndex        =   136
            Top             =   990
            Width           =   885
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "SPECIAL GRANT  :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.15
               Charset         =   0
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   35
            Left            =   120
            TabIndex        =   135
            Top             =   720
            Width           =   1485
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "NO. OF BASIC  :"
            Height          =   195
            Index           =   33
            Left            =   120
            TabIndex        =   134
            Top             =   990
            Width           =   1185
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT  :"
            Height          =   195
            Index           =   46
            Left            =   7470
            TabIndex        =   133
            Top             =   990
            Width           =   795
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "NO. OF BASIC  :"
            Height          =   195
            Index           =   47
            Left            =   5100
            TabIndex        =   132
            Top             =   990
            Width           =   1275
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT  :"
            Height          =   195
            Index           =   48
            Left            =   2040
            TabIndex        =   131
            Top             =   1590
            Width           =   825
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "NO. OF BASIC  :"
            Height          =   195
            Index           =   49
            Left            =   120
            TabIndex        =   130
            Top             =   1590
            Width           =   1275
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "NOTICE PAY  :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.15
               Charset         =   0
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   50
            Left            =   5100
            TabIndex        =   129
            Top             =   720
            Width           =   1485
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "SERVICE COMPENSATION  :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.15
               Charset         =   0
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   51
            Left            =   120
            TabIndex        =   128
            Top             =   1290
            Width           =   2265
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT  :"
            Height          =   195
            Index           =   52
            Left            =   5940
            TabIndex        =   127
            Top             =   1590
            Width           =   795
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "NO. OF BASIC  :"
            Height          =   195
            Index           =   53
            Left            =   4020
            TabIndex        =   126
            Top             =   1590
            Width           =   1275
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "FESTIVAL BONUS  :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.15
               Charset         =   0
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   54
            Left            =   4020
            TabIndex        =   125
            Top             =   1290
            Width           =   2265
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "BASIC PAY  :"
            Height          =   225
            Index           =   41
            Left            =   6540
            TabIndex        =   115
            Top             =   420
            Width           =   1845
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "MONTH"
            Height          =   195
            Index           =   40
            Left            =   4260
            TabIndex        =   114
            Top             =   150
            Width           =   1725
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "YEAR"
            Height          =   195
            Index           =   39
            Left            =   3330
            TabIndex        =   113
            Top             =   150
            Width           =   765
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "SELECTED YEAR/   MONTH FOR WAGES  :"
            Height          =   255
            Index           =   38
            Left            =   120
            TabIndex        =   112
            Top             =   405
            Width           =   3015
         End
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "OTHERS INFORMATION :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   116
         Top             =   0
         Width           =   2235
      End
   End
   Begin VB.Frame FrameCategory 
      BackColor       =   &H8000000D&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   555
      Left            =   6000
      TabIndex        =   173
      Tag             =   "W"
      Top             =   0
      Width           =   5055
      Begin VB.OptionButton optStaff 
         BackColor       =   &H8000000D&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1770
         TabIndex        =   177
         Top             =   240
         Width           =   885
      End
      Begin VB.OptionButton optSrMgt 
         BackColor       =   &H8000000D&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   3930
         TabIndex        =   176
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optJrMgt 
         BackColor       =   &H8000000D&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2790
         TabIndex        =   175
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optWorker 
         BackColor       =   &H8000000D&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   540
         TabIndex        =   174
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.PictureBox picELInfo 
      Appearance      =   0  'Flat
      BackColor       =   &H00D8E9EC&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   4575
      Left            =   0
      ScaleHeight     =   4576
      ScaleWidth      =   11141
      TabIndex        =   103
      Top             =   1800
      Width           =   11145
      Begin VB.CheckBox chkDCEL 
         BackColor       =   &H00D8E9EC&
         Caption         =   "EL DATA COLLECT "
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
         Left            =   5400
         TabIndex        =   169
         Top             =   60
         Width           =   2355
      End
      Begin VB.CheckBox chkCurrentSalaryEL 
         BackColor       =   &H00D8E9EC&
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
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   3120
         TabIndex        =   168
         Top             =   60
         Width           =   2175
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00D8E9EC&
         Height          =   1395
         Left            =   0
         TabIndex        =   104
         Top             =   600
         Width           =   10995
         Begin VB.CheckBox chkCashEL 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00D8E9EC&
            Caption         =   "CASH :"
            ForeColor       =   &H00800080&
            Height          =   225
            Left            =   8100
            TabIndex        =   45
            Top             =   930
            Width           =   945
         End
         Begin VB.CheckBox ChkERequisition 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00D8E9EC&
            Caption         =   "REQUISITION"
            ForeColor       =   &H00800080&
            Height          =   225
            Left            =   6540
            TabIndex        =   44
            Top             =   930
            Width           =   1425
         End
         Begin VB.TextBox txtELYear 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   1170
            TabIndex        =   41
            Top             =   870
            Width           =   945
         End
         Begin VB.TextBox txtELDay 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   3060
            TabIndex        =   42
            Top             =   870
            Width           =   825
         End
         Begin VB.TextBox txtELAmount 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   5010
            Locked          =   -1  'True
            TabIndex        =   43
            Top             =   885
            Width           =   1185
         End
         Begin VB.CommandButton cmdAddEL 
            Caption         =   "&Add"
            Height          =   345
            Left            =   9270
            MaskColor       =   &H000000FF&
            Style           =   1  'Graphical
            TabIndex        =   46
            Top             =   840
            Width           =   945
         End
         Begin VB.TextBox txtELBasicPay 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   7800
            Locked          =   -1  'True
            TabIndex        =   40
            Top             =   390
            Width           =   1965
         End
         Begin VB.ComboBox cmbELSMonth 
            Height          =   315
            Left            =   3570
            Style           =   2  'Dropdown List
            TabIndex        =   39
            Top             =   405
            Width           =   2625
         End
         Begin VB.TextBox txtELSYear 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   2580
            TabIndex        =   38
            Top             =   405
            Width           =   915
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT  :"
            Height          =   195
            Index           =   34
            Left            =   3900
            TabIndex        =   139
            Top             =   945
            Width           =   1005
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "DAYS  :"
            Height          =   195
            Index           =   36
            Left            =   2310
            TabIndex        =   138
            Top             =   945
            Width           =   675
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "YEAR  :"
            Height          =   195
            Index           =   37
            Left            =   540
            TabIndex        =   137
            Top             =   945
            Width           =   645
         End
         Begin VB.Label lblELCaption 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "BASIC PAY :"
            Height          =   225
            Left            =   6360
            TabIndex        =   108
            Top             =   450
            Width           =   1275
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "SELECTED YEAR/   MONTH  :"
            Height          =   225
            Index           =   42
            Left            =   150
            TabIndex        =   107
            Top             =   450
            Width           =   2085
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "MONTH"
            Height          =   195
            Index           =   44
            Left            =   3600
            TabIndex        =   106
            Top             =   180
            Width           =   1905
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "YEAR"
            Height          =   195
            Index           =   43
            Left            =   2670
            TabIndex        =   105
            Top             =   180
            Width           =   765
         End
      End
      Begin MSFlexGridLib.MSFlexGrid flexEL 
         Height          =   2805
         Left            =   90
         TabIndex        =   47
         Top             =   1620
         Width           =   10995
         _ExtentX        =   20272
         _ExtentY        =   5152
         _Version        =   393216
         Rows            =   1
         FixedCols       =   0
         RowHeightMin    =   300
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "EARNING LEAVE INFORMATION :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   90
         TabIndex        =   109
         Top             =   0
         Width           =   2655
      End
   End
   Begin VB.CommandButton cmdAddition 
      BackColor       =   &H00D8E9EC&
      Caption         =   "ADDITION I&NFORMATION"
      Height          =   495
      Left            =   4860
      Style           =   1  'Graphical
      TabIndex        =   154
      Top             =   3390
      Width           =   1185
   End
   Begin VB.CheckBox chkAccounts 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   "FOR ACCOUNTS"
      Height          =   285
      Left            =   3240
      TabIndex        =   153
      Top             =   8730
      Width           =   1545
   End
   Begin VB.CommandButton cmdDeduction 
      BackColor       =   &H00D8E9EC&
      Caption         =   "DEDUCTION I&NFORMATION"
      Height          =   495
      Left            =   3660
      Style           =   1  'Graphical
      TabIndex        =   69
      Top             =   3390
      Width           =   1185
   End
   Begin VB.TextBox txtFractionOT 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000D&
      ForeColor       =   &H80000005&
      Height          =   285
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   146
      Top             =   8640
      Width           =   525
   End
   Begin VB.TextBox txtFractionSalary 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000D&
      ForeColor       =   &H80000005&
      Height          =   285
      Left            =   1500
      Locked          =   -1  'True
      TabIndex        =   144
      Top             =   8640
      Width           =   525
   End
   Begin VB.CheckBox CheckAUTO 
      Caption         =   "DATA COLLECT"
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
      Left            =   6150
      TabIndex        =   142
      Top             =   3540
      Width           =   1515
   End
   Begin VB.TextBox txtLess 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   5340
      TabIndex        =   118
      Top             =   9120
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.TextBox txtLessDetails 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   780
      MaxLength       =   100
      TabIndex        =   117
      Top             =   9120
      Visible         =   0   'False
      Width           =   4965
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00D8E9EC&
      Caption         =   "&Preview"
      Height          =   405
      Left            =   5370
      Style           =   1  'Graphical
      TabIndex        =   122
      Top             =   8640
      Width           =   1365
   End
   Begin VB.CheckBox Check1 
      Caption         =   "30 Days"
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
      Left            =   10020
      TabIndex        =   123
      Top             =   3540
      Width           =   975
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00D8E9EC&
      Cancel          =   -1  'True
      Caption         =   "E&xit"
      Height          =   405
      Left            =   9660
      Style           =   1  'Graphical
      TabIndex        =   121
      Top             =   8640
      Width           =   1365
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00D8E9EC&
      Caption         =   "&Update"
      Height          =   405
      Left            =   6810
      Style           =   1  'Graphical
      TabIndex        =   119
      Top             =   8640
      Width           =   1365
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00D8E9EC&
      Caption         =   "&Delete"
      Height          =   405
      Left            =   8250
      Style           =   1  'Graphical
      TabIndex        =   120
      Top             =   8640
      Width           =   1365
   End
   Begin VB.CommandButton cmdOthers 
      BackColor       =   &H00D8E9EC&
      Caption         =   "&OTHERS INFORMATION"
      Height          =   495
      Left            =   2460
      Style           =   1  'Graphical
      TabIndex        =   48
      Top             =   3390
      Width           =   1185
   End
   Begin VB.CommandButton cmdEL 
      BackColor       =   &H00D8E9EC&
      Caption         =   "E/L &INFORMATION"
      Height          =   495
      Left            =   1260
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   3390
      Width           =   1185
   End
   Begin VB.CommandButton cmdWages 
      BackColor       =   &H00D8E9EC&
      Caption         =   "&WAGES INFORMATION"
      Height          =   495
      Left            =   30
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   3390
      Width           =   1215
   End
   Begin VB.PictureBox picDeduction 
      BackColor       =   &H00D8E9EC&
      BorderStyle     =   0  'None
      Height          =   4455
      Left            =   2610
      ScaleHeight     =   4459
      ScaleWidth      =   11141
      TabIndex        =   148
      Top             =   3915
      Width           =   11145
      Begin VB.Frame Frame5 
         BackColor       =   &H00D8E9EC&
         Height          =   1425
         Left            =   60
         TabIndex        =   149
         Top             =   210
         Width           =   10995
         Begin VB.CheckBox chkCashDeduct 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00D8E9EC&
            Caption         =   "CASH :"
            Height          =   225
            Left            =   4200
            TabIndex        =   67
            Top             =   1080
            Width           =   945
         End
         Begin VB.ComboBox cmbDeductionName 
            Height          =   315
            Left            =   3630
            TabIndex        =   64
            Top             =   270
            Width           =   5625
         End
         Begin VB.CheckBox chkWorker 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00D8E9EC&
            Caption         =   "WORKER :"
            Height          =   285
            Left            =   2790
            TabIndex        =   66
            Top             =   1050
            Width           =   1065
         End
         Begin VB.CommandButton cmdAddDeduction 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&Add"
            Height          =   345
            Left            =   6150
            MaskColor       =   &H000000FF&
            Style           =   1  'Graphical
            TabIndex        =   68
            Top             =   660
            Width           =   1005
         End
         Begin VB.TextBox txtDeductionAmount 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   3630
            TabIndex        =   65
            Top             =   660
            Width           =   2025
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "NAME OF DEDUCTION :"
            Height          =   195
            Index           =   60
            Left            =   1770
            TabIndex        =   151
            Top             =   300
            Width           =   1785
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "AMOUNT  :"
            Height          =   195
            Index           =   59
            Left            =   2670
            TabIndex        =   150
            Top             =   690
            Width           =   885
         End
      End
      Begin MSFlexGridLib.MSFlexGrid flexDeduction 
         Height          =   2775
         Left            =   60
         TabIndex        =   70
         Top             =   1680
         Width           =   10995
         _ExtentX        =   20248
         _ExtentY        =   5128
         _Version        =   393216
         Rows            =   1
         FixedCols       =   0
         RowHeightMin    =   300
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "DEDUCTION INFORMATION :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   90
         TabIndex        =   152
         Top             =   0
         Width           =   2415
      End
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Resignation / Discharge Information"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   480
      TabIndex        =   172
      Top             =   120
      Width           =   6375
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Height          =   615
      Left            =   0
      TabIndex        =   170
      Top             =   0
      Width           =   11295
   End
   Begin VB.Label Label10 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   171
      Top             =   8280
      Width           =   11295
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Fraction OT :"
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
      Index           =   25
      Left            =   1500
      TabIndex        =   147
      Top             =   8490
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Fraction Salary :"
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
      Index           =   24
      Left            =   60
      TabIndex        =   145
      Top             =   8580
      Width           =   765
   End
   Begin VB.Label Label6 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   0
      TabIndex        =   143
      Top             =   8490
      Width           =   11265
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Less  :"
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
      Index           =   22
      Left            =   150
      TabIndex        =   141
      Top             =   9120
      Visible         =   0   'False
      Width           =   555
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00D8E9EC&
      BackStyle       =   0  'Transparent
      Caption         =   "BASIS OF CALCULATION :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404000&
      Height          =   225
      Left            =   7920
      TabIndex        =   124
      Top             =   3540
      Width           =   2055
   End
End
Attribute VB_Name = "frmResignation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SLNO As Integer
Dim DAbsAmount As Currency
Dim DAbsAmount2 As Currency
Dim flagOrder As String
Dim flag As String
Dim flagUpdate As Integer, flagStatus As Integer
Dim RowNoWAGES As Integer, RowNoEL As Integer, RowNoOTHERS As Integer, RowNoDeduct As Integer, RowNoAdd As Integer

Dim GROSS_SALARY As Integer
Dim BASIC_SALARY As Integer

Private Sub Check1_Click()
    If CheckAUTO.Value = 0 Then
        Call prcWAGESNetAmount
        Call txtELDay_LostFocus
    End If
End Sub

Private Sub CheckAUTO_Click()
    If CheckAUTO.Value = 1 Then
        Call prcDataCollect
        
        txtDaysAttend.Locked = True
        txtAmountAttend.Locked = True
        txtOTHours.Locked = True
        txtOTAmount.Locked = True
        txtFoodSubDays.Locked = True
        txtFoodSubAmount.Locked = True
        txtAttBonus.Locked = True
        txtOthers.Locked = True
        txtTotal.Locked = True
        txtDeduct.Locked = True
        txtNetAmount.Locked = True
    Else
        Call prcAddAutoClear
        
        txtDaysAttend.Locked = False
        txtAmountAttend.Locked = False
        txtOTHours.Locked = False
        txtOTAmount.Locked = False
        txtFoodSubDays.Locked = False
        txtFoodSubAmount.Locked = False
        txtAttBonus.Locked = False
        txtOthers.Locked = False
        txtTotal.Locked = False
        txtDeduct.Locked = False
        txtNetAmount.Locked = False
    End If
End Sub

Private Sub chkCashAdd_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


Private Sub chkCashDeduct_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkCashEL_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkCashOthers_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkCashWages_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkCurrentSalaryEL_Click()
    txtELBasicPay.Text = "0.00"
    
    ChkERequisition.Value = 0
    ChkERequisition.Enabled = False
    
    If chkCurrentSalaryEL.Value = 1 Then
        Call prcCurrentSalary("EL")
    Else
        ChkERequisition.Enabled = True
    End If
End Sub

Private Sub chkCurrentSalaryOthers_Click()
    txtOtherBasicSalary.Text = "0.00"
    
    chkReqOthers.Value = 0
    chkReqOthers.Enabled = False
    
    If chkCurrentSalaryOthers.Value = 1 Then
        Call prcCurrentSalary("OTHERS")
    Else
        chkReqOthers.Enabled = True
    End If
End Sub

Private Sub chkCurrentSalaryWages_Click()
    txtGrossSalary.Text = "0.00"
    
    ChkWRequisition.Value = 0
    ChkWRequisition.Enabled = False
    
    If chkCurrentSalaryWages.Value = 1 Then
        Call prcCurrentSalary("WAGES")
    Else
        ChkWRequisition.Enabled = True
    End If
End Sub

Private Sub chkDCEL_Click()
''    If Len(txtELYear.Text) = 0 Then
''        MsgBox "You should provide EL Year", vbCritical, App.Title
''        txtELYear.SetFocus
''    Exit Sub
''    End If
''    If Len(cmbELSMonth.Text) = 0 Then
''        MsgBox "You should provide EL Month", vbCritical, App.Title
''        cmbELSMonth.SetFocus
''    Exit Sub
''    End If

    If Len(txtELYear.Text) = 0 Then
        MsgBox "You should provide EL Year", vbCritical, App.Title
        txtELYear.SetFocus
        Exit Sub
    End If
    
    If chkDCEL.Value = 1 Then
        Call prcDataCollectEL
        
        txtELSYear.Locked = True
        cmbELSMonth.Locked = True
        txtELDay.Locked = True
        txtELAmount.Locked = True
    ElseIf chkDCEL.Value = 0 Then
        Call prcAddAutoClearEL
        
        txtELSYear.Locked = False
        cmbELSMonth.Locked = False
        txtELDay.Locked = False
        txtELAmount.Locked = False
    End If
End Sub

Private Sub ChkERequisition_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub ChkLeftEmp_Click()
Call cmbSubDepartment_Click
End Sub

Private Sub chkReqOthers_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub ChkWRequisition_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbAdditionName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbAdditionName_LostFocus()
    cmbAdditionName.Text = Trim(UCase(cmbAdditionName.Text))
End Sub

Private Sub cmbDeductionName_LostFocus()
    cmbDeductionName.Text = Trim(UCase(cmbDeductionName.Text))
End Sub

Private Sub cmbDepartment_Click()
On Error Resume Next
    If cmbDepartment.ListIndex >= 0 Then
        cmbSubDepartment.Clear
        cmbEmployeeCode.Clear
        
        Call prcBlank
        Call prcClearControl("WAGES"):  Call prcClearControl("EL"):   Call prcClearControl("OTHERS")
        Call prcClearControl("DEDUCT"):  Call prcClearControl("ADD")
        
        flexWages.Rows = 1:  flexEL.Rows = 1:  flexOthers.Rows = 1
        cmdAddWages.Caption = "&Add": cmdAddEL.Caption = "&Add": cmdAddOthers.Caption = "&Add"
        RowNoWAGES = 0: RowNoEL = 0: RowNoOTHERS = 0
        
        Call prcAddSubDepartment
        
    End If
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbELSMonth_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbELSMonth_LostFocus()
On Error Resume Next
    If Len(Trim(txtELSYear.Text)) <> 4 Then Exit Sub
    If Len(Trim(cmbELSMonth.Text)) = 0 Then Exit Sub
    
    If chkCurrentSalaryEL.Value = 0 Then Call prcFindSalary("EL")
End Sub

Private Sub cmbEmployeeCode_Click()
On Error GoTo x
    CheckAUTO.Value = 0
    
    Dim tmprst As New Recordset
    
    cmbEmployeeCode.Tag = ""
    txtName.Text = ""
    txtDesignation.Text = ""
    txtJoiningDate.Text = ""
    Check1.Value = 0
    optResignation.Value = True
    optTermination.Value = False
    optDeath.Value = False
    
    txtFractionSalary.Text = ""
    txtFractionOT.Text = ""
    
    SLNO = 0
    optResignation.Value = True
    txtResignationDate.Text = ""
    txtBRNo.Text = "RESIGNATION - *" 'fncBRNO("R")
    txtBRDate.Text = ""
    'txtHRDMemoNo.Text = ""
    txtHRDMemoDate.Text = ""
    txtRemarks.Text = ""

    txtLess.Text = ""
    txtLessDetails.Text = ""

    flagUpdate = 1
    If cmbEmployeeCode.ListIndex >= 0 Then
        Mysql = "Select Name, Designation, JoiningDate, WStatus, FracPay, FracPayOT,CurrRate from Employee_Information  Where ComID = " & CompanyID & " and EmployeeCode='" & Trim(cmbEmployeeCode.Text) & "' and Section='" & Trim(cmbSubDepartment.Text) & "' and Department='" & Trim(cmbDepartment.Text) & "'"
        MainComm.CommandText = Mysql
        Set tmprst = MainComm.Execute
    
        If tmprst.EOF = False And tmprst.BOF = False Then
            txtName.Text = tmprst.Fields("Name").Value
            txtDesignation.Text = tmprst.Fields("Designation").Value
            txtJoiningDate.Text = Format(tmprst.Fields("JoiningDate").Value, cnstDtFrmtI)
            cmbEmployeeCode.Tag = tmprst("WStatus")
            
            txtFractionSalary.Text = tmprst("FracPay")
            txtFractionOT.Text = tmprst("FracPayOT")
            
            If tmprst("Wstatus") = "W" Or tmprst("Wstatus") = "F" Then
                lblELCaption.Caption = "Basic pay : "
            Else
                lblELCaption.Caption = "Gross pay : "
            End If
            
    
             GROSS_SALARY = FormatNumber(tmprst("CurrRate").Value, 2)
                If tmprst![WSTATUS] = "W" Then
               BASIC_SALARY = CInt((GROSS_SALARY - VW_rateMedical) * VW_rateBasic)
                ElseIf tmprst![WSTATUS] = "F" Then
               BASIC_SALARY = FormatNumber(((tmprst("CurrRate").Value) * 0.6), 2)
                Else
                BASIC_SALARY = FormatNumber(((tmprst("CurrRate").Value) * 0.5), 2)
                End If
                
        End If
                
        Mysql = "Select SLNO, Date, BRNo, BRDate, HRDMemoNo, HRDMemoDate, Remarks, BasisOfCal, Status, Less, LessDetails from ResignationMain  Where ComID = " & CompanyID & " and EmpCode='" & Trim(cmbEmployeeCode.Text) & "'"
        MainComm.CommandText = Mysql
        Set tmprst = MainComm.Execute
    
        If tmprst.EOF = False And tmprst.BOF = False Then
            SLNO = tmprst("SLNO").Value
            txtResignationDate.Text = Format(tmprst.Fields("Date").Value, cnstDtFrmtI)
            txtBRNo.Tag = tmprst.Fields("BRNO").Value
            txtBRNo.Text = tmprst.Fields("BRNO").Value
            txtBRDate.Text = Format(tmprst.Fields("BRDate").Value, cnstDtFrmtI)
            txtHRDMemoNo.Text = tmprst.Fields("HRDMemoNo").Value
            txtHRDMemoDate.Text = Format(tmprst.Fields("HRDMemoDate").Value, cnstDtFrmtI)
            txtRemarks.Text = tmprst.Fields("Remarks").Value
            Check1.Value = tmprst("BasisOfCal")
            
            flagStatus = 1
                If tmprst("Status") = 0 Then
                    optResignation.Value = True
                ElseIf tmprst("Status") = 1 Then
                    optTermination.Value = True
                ElseIf tmprst("Status") = 2 Then
                    optDeath.Value = True
                ElseIf tmprst("Status") = 3 Then
                    optRetrenchment.Value = True
                ElseIf tmprst("Status") = 4 Then
                    optSubsistence.Value = True
                ElseIf tmprst("Status") = 5 Then
                    optDismiss.Value = True
                End If
            flagStatus = 0
            
            txtLess.Text = tmprst("Less")
            txtLessDetails.Text = tmprst("LessDetails")
            
            flagUpdate = 2
        End If
    End If
    Set tmprst = Nothing
    
    Call prcDBToGrid
    
    ''Call prcCheckPaid
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmbEmployeeCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbOTHERSMonth_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbOTHERSMonth_LostFocus()
On Error Resume Next
    If Len(Trim(txtOtherSYear.Text)) <> 4 Then Exit Sub
    If Len(Trim(cmbOtherSMonth.Text)) = 0 Then Exit Sub
    
    If chkCurrentSalaryOthers.Value = 0 Then Call prcFindSalary("OTHERS")
End Sub

Private Sub cmbSubDepartment_Click()
On Error Resume Next
    If cmbSubDepartment.ListIndex >= 0 Then
        cmbEmployeeCode.Clear
        Call prcBlank
        
        Call prcClearControl("WAGES"): Call prcClearControl("EL"): Call prcClearControl("OTHERS")
        Call prcClearControl("DEDUCT"): Call prcClearControl("ADD")
        
        flexWages.Rows = 1:        flexEL.Rows = 1:        flexOthers.Rows = 1
        cmdAddWages.Caption = "&Add": cmdAddEL.Caption = "&Add": cmdAddOthers.Caption = "&Add"
        
    
    Set r = New ADODB.Recordset
    If chkLeftEmp = 0 Then
             StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cmbDepartment.Text & "')" _
             & " AND ([Section]='" & cmbSubDepartment.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
        Else
            StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cmbDepartment.Text & "')" _
             & " AND ([Section]='" & cmbSubDepartment.Text & "')  AND (MLeft = 1) AND (LeftDate Between  '" & txtDateFromLeftEmp.Text & "' and '" & txtDateToLeftEmp.Text & "') AND (WStatus = '" & FrameCategory.Tag & "'));"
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
        
        
'        Call prcAddEmployeCode
    End If
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbWagesMonth_Click()
    cmbWagesMonth.Tag = fncTotalDay(cmbWagesMonth.ListIndex + 1)
    If cmbWagesMonth.Text = cmbWagesSMonth.Text Then
      DAbsAmount = DAbsAmount2
    Else
      DAbsAmount = 0
    End If
    Call prcWAGESNetAmount
End Sub

Private Sub cmbWAGESMonth_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbWAGESSMonth_Click()
    Call CheckAUTO_Click
End Sub

Private Sub cmbWAGESSMonth_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbWAGESSMonth_LostFocus()
On Error Resume Next
    If Len(Trim(txtWagesSYear.Text)) <> 4 Then Exit Sub
    If Len(Trim(cmbWagesSMonth.Text)) = 0 Then Exit Sub
    
    If chkCurrentSalaryWages.Value = 0 Then Call prcFindSalary("WAGES")
    If CheckAUTO.Value = 1 Then
        Call prcDataCollect
        'Call prcWAGESNetAmount
    Else
        Call prcAddAutoClear
    End If
End Sub

Private Sub cmdAddAddition_Click()
On Error Resume Next
    If fncBlank(6) = True Then Exit Sub
    If fncDuplicate("ADD") = True Then Exit Sub
    
    Call prcAddToGrid("ADD")
    
    Call prcClearControl("ADD")
    RowNoAdd = 0
    cmdAddAddition.Caption = "&Add"
    cmbAdditionName.SetFocus
End Sub

Private Sub cmdAddDeduction_Click()
On Error Resume Next
    If fncBlank(5) = True Then Exit Sub
    If fncDuplicate("DEDUCT") = True Then Exit Sub
    Call prcAddToGrid("DEDUCT")
    
    Call prcClearControl("DEDUCT")
    RowNoDeduct = 0
    cmdAddDeduction.Caption = "&Add"
    cmbDeductionName.SetFocus
End Sub

Private Sub cmdAddEL_Click()
On Error Resume Next
    If fncBlank(3) = True Then Exit Sub
    If fncDuplicate("EL") = True Then Exit Sub
    Call prcAddToGrid("EL")
    
    Call prcClearControl("EL")
    RowNoEL = 0
    cmdAddEL.Caption = "&Add"
    txtELSYear.SetFocus
End Sub

Private Sub cmdAddition_Click()
On Error GoTo x
    picAddition.ZOrder 0
    
    flagOrder = "ADD"
    cmbAdditionName.SetFocus
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmdAddOTHERS_Click()
On Error GoTo x
    If fncBlank(4) = True Then Exit Sub
    If fncDuplicate("OTHERS") = True Then Exit Sub
    Call prcAddToGrid("OTHERS")
    
    Call prcClearControl("OTHERS")
    RowNoOTHERS = 0
    cmdAddOthers.Caption = "&Add"
    txtOtherSYear.SetFocus
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmdAddWAGES_Click()
On Error Resume Next
    If fncBlank(2) = True Then Exit Sub
    If fncDuplicate("WAGES") = True Then Exit Sub
    Call prcAddToGrid("WAGES")
    
    Call prcClearControl("WAGES")
    RowNoWAGES = 0
    cmdAddWages.Caption = "&Add"
    DAbsAmount = 0
    txtWagesSYear.SetFocus
End Sub

Private Sub cmdDeduction_Click()
On Error GoTo x
    picDeduction.ZOrder 0
    
    flagOrder = "DEDUCT"
    cmbDeductionName.SetFocus
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmdDelete_Click()
On Error GoTo x
    If Len(Trim(cmbEmployeeCode.Text)) = 0 Then
        MsgBox "You should be provide employee code.", vbCritical, App.Title
        cmbEmployeeCode.SetFocus
    Exit Sub
    End If
    
    If MsgBox("Do you want to delete.", vbQuestion + vbYesNo, App.Title) = vbNo Then Exit Sub
    MainConn.BeginTrans
        SLNO = fncFindID
        
        Mysql = "Delete ResignationWAGES Where SLNO = " & SLNO & " "
        Mysql = Mysql + " Delete ResignationEL Where SLNO = " & SLNO & " "
        Mysql = Mysql + " Delete ResignationOTHERS Where SLNO = " & SLNO & " "
        Mysql = Mysql + " Delete ResignationDeduct Where SLNO = " & SLNO & " "
        Mysql = Mysql + " Delete ResignationMain Where SLNO = " & SLNO & " "
        
        MainComm.CommandText = Mysql
        MainComm.Execute
    MainConn.CommitTrans
    
    Call prcBlank
    Call prcClearControl("WAGES"): Call prcClearControl("EL")
    Call prcClearControl("OTHERS"): Call prcClearControl("DEDUCT")
    Call prcClearControl("ADD")
    
    flexWages.Rows = 1: flexEL.Rows = 1: flexOthers.Rows = 1
    flexDeduction.Rows = 1:: flexAddition.Rows = 1
    
    Call prcAddDucductionName(cmbDeductionName)
    Call prcAddAdditionName(cmbAdditionName)
    
    cmbEmployeeCode.ListIndex = -1
    cmbEmployeeCode.SetFocus
Exit Sub
x:
MainConn.RollbackTrans
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmdEL_Click()
On Error GoTo x
    picELInfo.ZOrder 0
    
    flagOrder = "EL"
    txtELSYear.SetFocus
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdOTHERS_Click()
On Error GoTo x
    picOthersInfo.ZOrder 0
    
    flagOrder = "OTHERS"
    txtOtherSYear.SetFocus
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmdPreview_Click()
On Error GoTo x
    If Len(Trim(cmbEmployeeCode.Text)) = 0 Then
        MsgBox "You should provide employee Code.", vbCritical, App.Title
        cmbEmployeeCode.SetFocus
        Exit Sub
    End If
    Set Rs_rpt = New ADODB.Recordset
    MousePointer = 11
        
    Mysql = "Exec prcResignation '" & Trim(cmbEmployeeCode.Text) & "', " & CompanyID & ", " & chkAccounts.Value & ""
    MainComm.CommandText = Mysql
    MainComm.Execute
    
'    With CrystalReport1
'        Report.FormulaFields(0).Text = "''"
'        .WindowTitle = "Resignation/Discharge Information"
'-----Dim Appl As New CRAXDRT.Application
'-----Dim Report As New CRAXDRT.Report

If ChkBangla.Value = 0 Then

Set Report = Appl.OpenReport(ReportPath & "\rptResignationInd.rpt")
Else

Set Report = Appl.OpenReport(ReportPath & "\rptResignationInd_bangla.rpt")
End If

'        .ReportFileName = ReportPath & "rptResignationInd.rpt"
'        .PrintFileName = ReportPath & "rptResignationInd.rpt"
        
        Report.FormulaFields(32).Text = "'" & chkAccounts.Value & "'"
''        MainComm.CommandText = "DELETE FROM Temp_Resignation_2"
''         MainComm.Execute --off

         Mysql = "Select * from viewResignation Where EmpCode = '" & Trim(cmbEmployeeCode.Text) & "' and ComID = " & CompanyID & " ORDER BY AddDeductStatus"
         Rs_rpt.Open Mysql, MainConn, 3, 3
''         MainComm.CommandText = "Insert into Temp_Resignation_2 " & Mysql & ""
''         MainComm.Execute --off
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'        .Destination = crptToWindow
'        .PrintReport
                
        ''FOR PAYSLIP
        If chkAccounts.Value = 0 Then
        
        If ChkBangla.Value = 0 Then
        Set Report = Appl.OpenReport(ReportPath & "rptResignationPayslip.rpt")
        Else
        
        Set Report = Appl.OpenReport(ReportPath & "rptResignationPayslip_bangla.rpt")
        End If
'            .ReportFileName = ReportPath & "rptResignationPayslip.rpt"
'            .PrintFileName = ReportPath & "rptResignationPayslip.rpt"
        
            Report.FormulaFields(12).Text = "0"
''            MainComm.CommandText = "DELETE FROM Temp_Resignation_2"
''         MainComm.Execute --off
            Set Rs_rpt = New ADODB.Recordset
            Mysql = "Select * from viewResignation Where EmpCode = '" & Trim(cmbEmployeeCode.Text) & "' and ComID = " & CompanyID & " ORDER BY AddDeductStatus"
            Rs_rpt.Open Mysql, MainConn, 3, 3
''            MainComm.CommandText = "Insert into Temp_Resignation_2 " & Mysql & ""
''         MainComm.Execute --off
         
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
            
'            .Destination = crptToWindow
'            .PrintReport
        End If

'        Report.FormulaFields(1).Text = ""
'    End With
MousePointer = 0
Exit Sub
x:
MousePointer = 0
MsgBox Err.Description, vbCritical, App.Title
End Sub


Private Sub cmdSave_Click()
On Error GoTo x
    If fncBlank(1) = True Then Exit Sub
    
    If MsgBox("Do you want to update.", vbQuestion + vbYesNo, App.Title) = vbNo Then Exit Sub
    
    If flagUpdate = 1 Then
        Call prcSaveData
    ElseIf flagUpdate = 2 Then
        Call prcUpdateData
    End If
    
    Call prcBlank
    Call prcClearControl("WAGES"): Call prcClearControl("EL")
    Call prcClearControl("OTHERS"): Call prcClearControl("DEDUCT")
    Call prcClearControl("ADD")
    Call prcAddDucductionName(cmbDeductionName)
    Call prcAddAdditionName(cmbAdditionName)
    
    flexWages.Rows = 1: flexEL.Rows = 1: flexOthers.Rows = 1: flexDeduction.Rows = 1: flexAddition.Rows = 1

    cmbEmployeeCode.SetFocus
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmdWAGES_Click()
On Error GoTo x
    picWagesInfo.ZOrder 0
   
    flagOrder = "WAGES"
    txtWagesSYear.SetFocus
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub flexaddition_DblClick()
    flexAddition_KeyDown 13, 0
End Sub

Private Sub flexAddition_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then
        RowNoAdd = flexAddition.row
        If RowNoAdd = 0 Then Exit Sub
        Call prcGridToControls("ADD")
        
        cmdAddAddition.Caption = "&Replace"
    End If
    If KeyCode = 46 Then
        With flexAddition
            If .RowSel = 0 Then
              Beep
            Else
              If MsgBox("Are you sure to Delete", vbYesNo + vbQuestion + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
              If (.RowSel = 1) And (.Rows = 2) Then .Rows = 1 Else .RemoveItem .RowSel
            End If
        End With
    End If
End Sub

Private Sub flexDeduction_DblClick()
    flexDeduction_KeyDown 13, 0
End Sub

Private Sub flexDeduction_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then
        RowNoDeduct = flexDeduction.row
        If RowNoDeduct = 0 Then Exit Sub
        Call prcGridToControls("DEDUCT")
        
        cmdAddDeduction.Caption = "&Replace"
    End If
    If KeyCode = 46 Then
        With flexDeduction
            If .RowSel = 0 Then
              Beep
            Else
              If MsgBox("Are you sure to Delete", vbYesNo + vbQuestion + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
              If (.RowSel = 1) And (.Rows = 2) Then .Rows = 1 Else .RemoveItem .RowSel
            End If
        End With
    End If
End Sub

Private Sub flexEL_DblClick()
    flexEL_KeyDown 13, 0
End Sub

Private Sub flexEL_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then
        RowNoEL = flexEL.row
        If RowNoEL = 0 Then Exit Sub
        Call prcGridToControls("EL")
        
        cmdAddEL.Caption = "&Replace"
    End If
    
    If KeyCode = 46 Then
        With flexEL
            If .RowSel = 0 Then
              Beep
            Else
              If MsgBox("Are you sure to Delete", vbYesNo + vbQuestion + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
              If (.RowSel = 1) And (.Rows = 2) Then .Rows = 1 Else .RemoveItem .RowSel
            End If
        End With
    End If
End Sub

Private Sub flexOTHERS_DblClick()
    flexOTHERS_KeyDown 13, 0
End Sub

Private Sub flexOTHERS_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then
        RowNoOTHERS = flexOthers.row
        If RowNoOTHERS = 0 Then Exit Sub
        Call prcGridToControls("OTHERS")
        
        cmdAddOthers.Caption = "&Replace"
    End If
    
    If KeyCode = 46 Then
        With flexOthers
            If .RowSel = 0 Then
              Beep
            Else
              If MsgBox("Are you sure to Delete", vbYesNo + vbQuestion + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
              If (.RowSel = 1) And (.Rows = 2) Then .Rows = 1 Else .RemoveItem .RowSel
            End If
        End With
    End If
End Sub

Private Sub flexWAGES_DblClick()
    flexWAGES_KeyDown 13, 0
End Sub

Private Sub flexWAGES_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then
        RowNoWAGES = flexWages.row
        If RowNoWAGES = 0 Then Exit Sub
        
        Call prcGridToControls("WAGES")
        cmdAddWages.Caption = "&Replace"
        
        CheckAUTO.Value = 0
    End If
    
    If KeyCode = 46 Then
        With flexWages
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
On Error GoTo x
    'Move (Screen.width - width) / 2, (Screen.Height - Height) / 2
    Top = (frmResignation.Height - Height) / 2
    Left = (frmResignation.width - width) / 2 + 1600
    ' Call prcConReport(CrystalReport1)
    DAbsAmount = 0
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    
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
    
   Call prcAddDepartment
    
    Call prcMonthName(cmbWagesSMonth)
    Call prcMonthName(cmbELSMonth)
    Call prcMonthName(cmbOtherSMonth)
    Call prcMonthName(cmbWagesMonth)
    
    Call prcAddDucductionName(cmbDeductionName)
    Call prcAddAdditionName(cmbAdditionName)
    
    Call prcGridSetting
    flagOrder = "WAGES"
    picWagesInfo.Left = 0:      picWagesInfo.Top = 3900
    picELInfo.Left = 0:         picELInfo.Top = 3900
    picOthersInfo.Left = 0:     picOthersInfo.Top = 3900
    picDeduction.Left = 0:      picDeduction.Top = 3900
    picAddition.Left = 0:       picAddition.Top = 3900
'    picWagesInfo.Left = 0:      picWagesInfo.Top = 3100
'    picELInfo.Left = 0:         picELInfo.Top = 3100
'    picOthersInfo.Left = 0:     picOthersInfo.Top = 3100
'    picDeduction.Left = 0:      picDeduction.Top = 3100
'    picAddition.Left = 0:       picAddition.Top = 3100
    
    picWagesInfo.ZOrder 0
 
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Public Sub prcAddDepartment()
    Dim tmprst As New Recordset
    Mysql = "Select DeptName from Dept_Name Where ComID = " & CompanyID & " Order By DeptName"
    
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmbDepartment.Clear
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmbDepartment.AddItem tmprst.Fields(0).Value
        tmprst.MoveNext
        Loop
    End If
    Set tmprst = Nothing
End Sub

Public Sub prcAddSubDepartment()
    Dim tmprst As New Recordset
    Mysql = "Select SubDeptName from Sub_Dept_Name Where DeptName = '" & cmbDepartment.Text & "' and ComID=" & CompanyID & " Order By DeptName"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmbSubDepartment.Clear
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmbSubDepartment.AddItem tmprst.Fields(0).Value
        tmprst.MoveNext
        Loop
    End If
    Set tmprst = Nothing
End Sub

Public Sub prcAddEmployeCode()
    Dim tmprst As New Recordset
    Mysql = "Select EmployeeCode from Employee_Information Where ComID = " & CompanyID & " and  Department = '" & cmbDepartment.Text & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' Order By EmployeeCode"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmbEmployeeCode.Clear
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmbEmployeeCode.AddItem tmprst.Fields(0).Value
        tmprst.MoveNext
        Loop
    End If
    Set tmprst = Nothing
End Sub

Private Sub optDeath_Click()
    optResignation.FontBold = False
    optTermination.FontBold = False
    optRetrenchment.FontBold = False
    optSubsistence.FontBold = False
    optDeath.FontBold = True
    optDismiss.FontBold = False
    
    If flagStatus = 0 Then txtBRNo.Text = "DEATH-*" 'fncBRNO("D")
End Sub

Private Sub optDeath_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optDismiss_Click()
    optResignation.FontBold = False
    optTermination.FontBold = False
    optDeath.FontBold = False
    optRetrenchment.FontBold = False
    optSubsistence.FontBold = False
    optDismiss.FontBold = True
    
    If flagStatus = 0 Then txtBRNo.Text = "DISMISS-*" ' fncBRNO("R")
End Sub

Private Sub optJrMgt_Click()
  FrameCategory.Tag = "J"
  cmbEmployeeCode.Clear
End Sub

Private Sub optResignation_Click()
    optResignation.FontBold = True
    optTermination.FontBold = False
    optDeath.FontBold = False
    optRetrenchment.FontBold = False
    optSubsistence.FontBold = False
    optDismiss.FontBold = False
    
    If flagStatus = 0 Then txtBRNo.Text = "RESIGNATION-*" ' fncBRNO("R")
End Sub

Private Sub optResignation_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optRetrenchment_Click()
    optResignation.FontBold = False
    optTermination.FontBold = False
    optDeath.FontBold = False
    optRetrenchment.FontBold = True
    optSubsistence.FontBold = False
    optDismiss.FontBold = False
    
    If flagStatus = 0 Then txtBRNo.Text = "RETRENCEMENT-*" 'fncBRNO("E")
End Sub
Private Sub optSrMgt_Click()
  FrameCategory.Tag = "S"
  cmbEmployeeCode.Clear
End Sub
Private Sub optStaff_Click()
  FrameCategory.Tag = "F"
  cmbEmployeeCode.Clear
End Sub
Private Sub optSubsistence_Click()
    optResignation.FontBold = False
    optTermination.FontBold = False
    optDeath.FontBold = False
    optRetrenchment.FontBold = False
    optSubsistence.FontBold = True
    optDismiss.FontBold = False
    
    If flagStatus = 0 Then txtBRNo.Text = "SUBSISTENCE-*" ' fncBRNO("R")
End Sub

Private Sub optTermination_Click()
    optResignation.FontBold = False
    optTermination.FontBold = True
    optDeath.FontBold = False
    optRetrenchment.FontBold = False
    optSubsistence.FontBold = False
    optDismiss.FontBold = False
    
    If flagStatus = 0 Then txtBRNo.Text = "TERMINATION-*"  'fncBRNO("T")
End Sub

Private Sub optTermination_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorker_Click()
  FrameCategory.Tag = "W"
  cmbEmployeeCode.Clear
End Sub

Private Sub txtAdditionAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtAdditionAmount_KeyPress(KeyAscii As Integer)
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtAmountAbsent_LostFocus()
On Error Resume Next
    If Len(Trim(txtAmountAbsent.Text)) = 0 Then txtAmountAbsent.Text = "0"
    Call prcWAGESNetAmount

End Sub

Private Sub txtAmountAttend_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtAmountAttend)
End Sub

Private Sub txtAmountAttend_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtAmountAttend_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtAmountPIV_LostFocus()
On Error Resume Next
    If Len(Trim(txtAmountPIV.Text)) = 0 Then txtAmountPIV.Text = "0"
    Call prcWAGESNetAmount
End Sub

Private Sub txtAttBonus_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtAttBonus)
End Sub

Private Sub txtAttBonus_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtAttBonus_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtAttBonus_LostFocus()
On Error Resume Next
    If Len(Trim(txtAttBonus.Text)) = 0 Then
        txtAttBonus.Text = "0"
    Else
        txtAttBonus.Text = FormatNumber(Round(txtAttBonus.Text, 0), 2)
    End If
    Call prcWAGESNetAmount
End Sub

Private Sub txtBRDate_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtBRDate)
End Sub

Private Sub txtBRDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtBRDate_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtBRDate_LostFocus()
On Error Resume Next
    Call FormatDate(txtBRDate)
End Sub

Private Sub txtBRNo_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtBRNo)
End Sub

Private Sub txtBRNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub



Private Sub txtDateFromLeftEmp_LostFocus()
On Error Resume Next
    Call FormatDate(txtDateFromLeftEmp)
End Sub



Private Sub txtDateToLeftEmp_LostFocus()
On Error Resume Next
    Call FormatDate(txtDateToLeftEmp)
End Sub

Private Sub txtDaysAbsent_LostFocus()
On Error Resume Next
    If Len(Trim(txtDaysAbsent.Text)) = 0 Then txtDaysAbsent.Text = "0"
    If Len(cmbWagesMonth.Tag) = 0 Then TotalDayMonth = 30
    txtAmountAbsent.Text = Format(CInt((GROSS_SALARY - BASIC_SALARY) * txtDaysAbsent.Text / CDbl(cmbWagesMonth.Tag)), "##,##0.000")
    Call prcWAGESNetAmount
End Sub

Private Sub txtDaysAttend_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtDaysAttend)
End Sub

Private Sub txtDaysAttend_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDaysAttend_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtDaysAttend_LostFocus()
On Error Resume Next
    If Len(Trim(txtDaysAttend.Text)) = 0 Then txtDaysAttend.Text = "0"
    Call prcWAGESNetAmount
End Sub

Private Sub txtDaysPIV_LostFocus()
On Error Resume Next



    If Len(Trim(txtDaysPIV.Text)) = 0 Then txtDaysPIV.Text = "0"
    
    Mysql = "SELECT RATE FROM Emp_PIB_Rate WHERE (EmployeeCode='" & cmbEmployeeCode.Text & "');"

 MainComm.CommandText = Mysql
        Set r = MainComm.Execute
        
            If r.EOF = False And r.BOF = False Then
                txtAmountPIV.Text = Format(CInt(r![Rate] * txtDaysPIV.Text), "##,##0.00")
            End If
            r.Close
            
    Call prcWAGESNetAmount
End Sub

Private Sub txtDeduct_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtDeduct)
End Sub

Private Sub txtDeduct_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDeduct_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtDeduct_LostFocus()
On Error Resume Next
    If Len(Trim(txtDeduct.Text)) = 0 Then
        txtDeduct.Text = "0"
    Else
        txtDeduct.Text = FormatNumber(Round(txtDeduct.Text, 0), 2)
    End If
    
    Call prcWAGESNetAmount
End Sub

Private Sub txtDeductionAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDeductionAmount_KeyPress(KeyAscii As Integer)
    If KeyAscii = 45 Then Exit Sub
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub cmbDeductionName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDesignation_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtDesignation)
End Sub

Private Sub txtDesignation_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtELAmount_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtELAmount)
End Sub

Private Sub txtELDay_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtELDay)
End Sub

Private Sub txtELDay_LostFocus()
On Error Resume Next
    Dim BASIC As Currency, Gross As Currency
    Dim ELDay As Double, ELAmount As Currency
        
    If Len(Trim(txtELBasicPay.Text)) = 0 Then
        BASIC = "0.00"
        Gross = "0.00"
    Else
        If cmbEmployeeCode.Tag = "W" Or cmbEmployeeCode.Tag = "F" Then
            BASIC = CDbl(txtELBasicPay.Text)
            Gross = CDbl(txtELBasicPay.Tag)
        Else
            BASIC = CDbl(txtELBasicPay.Tag)
            Gross = CDbl(txtELBasicPay.Text)
        End If
    End If
    
    If Len(Trim(txtELDay.Text)) = 0 Then
        ELDay = "0.00"
    Else
        ELDay = CDbl(txtELDay.Text)
    End If
    
    If cmbEmployeeCode.Tag = "W" Or cmbEmployeeCode.Tag = "F" Then
'        If Check1.Value = 0 Then
'            ELAmount = Round(CCur((BASIC / 26) * ELDay), 0)
'        Else
            ELAmount = Round(CCur((BASIC / 30) * ELDay), 0)
'        End If
    Else
        ELAmount = Round(CCur((Gross / 30) * ELDay), 0)
    End If
    
    txtELAmount.Text = FormatNumber(ELAmount, 2)
End Sub

Private Sub txtELBasicPay_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtELBasicPay)
End Sub

Private Sub txtELBasicPay_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtELSYear_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtELSYear)
End Sub

Private Sub txtELSYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtELSYear_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtELSYear_LostFocus()
On Error Resume Next
    If Len(Trim(txtELSYear.Text)) <> 4 Then Exit Sub
'    If Len(Trim(cmbELSMonth.Text)) = 0 Then Exit Sub
    
    'If Len(Trim(txtELSYear.Text)) = 0 Then txtELSYear.Text = "0"
    
    If Len(Trim(txtELSYear.Text)) = 0 Then
        txtELYear.Text = "0"
    Else
        txtELYear.Text = txtELSYear.Text
    End If
    If chkCurrentSalaryEL.Value = 0 Then Call prcFindSalary("EL")
End Sub

Private Sub txtELYear_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtELYear)
End Sub

Private Sub txtFestivalAmount_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtFestivalAmount)
End Sub

Private Sub txtFestivalAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFestivalBasicNo_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtFestivalBasicNo)
End Sub

Private Sub txtFestivalBasicNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFestivalBasicNo_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtFestivalBasicNo_LostFocus()
On Error Resume Next
    If Len(Trim(txtFestivalBasicNo.Text)) = 0 Then txtFestivalBasicNo.Text = "0"
    Call prcOTHERSCalculation
End Sub

Private Sub txtFoodSubAmount_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtFoodSubAmount)
End Sub

Private Sub txtFoodSubAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFoodSubDays_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtFoodSubDays)
End Sub

Private Sub txtFoodSubDays_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFoodSubDays_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtFoodSubDays_LostFocus()
On Error Resume Next
    If Len(Trim(txtFoodSubDays.Text)) = 0 Then txtFoodSubDays.Text = "0"
    
    FSDay = 0:  FSDAmount = 0
'    If Len(Trim(txtFoodSubDays.Text)) > 0 And (cmbEmployeeCode.Tag = "W" Or cmbEmployeeCode.Tag = "F") Then
        FSDay = CDbl(txtFoodSubDays.Text)
        FSDAmount = Round(CCur(FSDay * 5), 0)
'
'        If Trim(UCase(cmbDepartment.Text)) = "WET PROCESSING" Then
'''            If CompanyID = 1 Then
'                FSDAmount = Round(CCur(FSDay * 10), 0)
'''            Else
'''                FSDAmount = Round(CCur(FSDay * 10), 0)
'''            End If
'        End If
'    End If
    Set r = New ADODB.Recordset
        Mysql = "Select FoodAmt,AttnBonusA,ExtraFoodAmt From FoodAttendRate Where ComID = " & CompanyID & " And Department = '" & cmbDepartment.Text & "' And SubDept = '" & cmbSubDepartment.Text & "'"
        r.Open Mysql, MainConn, adOpenDynamic, adLockPessimistic
        If r.EOF = False And r.BOF = False Then
            FSDAmount = Round(CCur(FSDay * r![FoodAmt]), 0)
        End If
    Set r = Nothing
    txtFoodSubAmount.Text = CStr(FSDAmount)
    Call prcWAGESNetAmount
End Sub

Private Sub txtGrossSalary_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtGrossSalary)
End Sub

Private Sub txtGrossSalary_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtHRDMemoDate_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtHRDMemoDate)
End Sub

Private Sub txtHRDMemoDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtHRDMemoDate_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtHRDMemoDate_LostFocus()
On Error Resume Next
    Call FormatDate(txtHRDMemoDate)
End Sub

Private Sub txtHRDMemoNo_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtHRDMemoNo)
End Sub

Private Sub txtHRDMemoNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtJoiningDate_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtJoiningDate)
End Sub

Private Sub txtJoiningDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtJoiningDate_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub


Private Sub txtLess_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtLess)
End Sub

Private Sub txtLess_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtLess_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtLess_LostFocus()
On Error Resume Next
    If Len(txtLess.Text) = 0 Then
        txtLess.Text = "0.00"
    Else
        txtLess.Text = FormatNumber(txtLess.Text, 2)
    End If
End Sub

Private Sub txtLessDetails_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtName_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtName)
End Sub

Private Sub txtName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtNetAmount_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtNetAmount)
End Sub

Private Sub txtNetAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtNoticeBasicAmount_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtNoticeBasicAmount)
End Sub

Private Sub txtNoticeBasicAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtNoticeBasicNo_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtNoticeBasicNo)
End Sub

Private Sub txtNoticeBasicNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtNoticeBasicNo_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtNoticeBasicNo_LostFocus()
On Error Resume Next
    If Len(Trim(txtNoticeBasicNo.Text)) = 0 Then txtNoticeBasicNo.Text = "0"
    Call prcOTHERSCalculation
End Sub

Private Sub txtOTAmount_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtOTAmount)
End Sub

Private Sub txtOTAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtOTAmount_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtELAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtELAmount_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtELDay_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtELDay_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtOtherBasicSalary_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtOtherBasicSalary)
End Sub

Private Sub txtOtherBasicSalary_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtOtherBasicSalary_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtOTHERS_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtOthers)
End Sub

Private Sub txtOTHERS_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtOTHERS_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtOTHERS_LostFocus()
On Error Resume Next
    If Len(Trim(txtOthers.Text)) = 0 Then
        txtOthers.Text = "0"
    Else
        txtOthers.Text = FormatNumber(Round(txtOthers.Text, 0), 2)
    End If
    Call prcWAGESNetAmount
End Sub

Private Sub txtOTHERSYear_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtOtherSYear)
End Sub

Private Sub txtOTHERSYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtOTHERSYear_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtOTHERSYear_LostFocus()
On Error Resume Next
    If Len(Trim(txtOtherSYear.Text)) <> 4 Then Exit Sub
    'If Len(Trim(cmbOTHERSMonth.Text)) = 0 Then Exit Sub
    
    If Len(Trim(txtOtherSYear.Text)) = 0 Then txtOtherSYear.Text = "0"
    If chkCurrentSalaryOthers.Value = 0 Then Call prcFindSalary("OTHERS")
End Sub

Private Sub txtELYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtELYear_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtOTHours_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtOTHours)
End Sub

Private Sub txtOTHours_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtOTHours_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtOTHours_LostFocus()
On Error Resume Next
    If Len(Trim(txtOTHours.Text)) = 0 Then txtOTHours.Text = "0"
    Call prcWAGESNetAmount
End Sub

Private Sub txtRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then
        If flagOrder = "WAGES" Then
            txtWagesSYear.SetFocus
        ElseIf flagOrder = "EL" Then
            txtELSYear.SetFocus
        ElseIf flagOrder = "OTHERS" Then
            txtOtherSYear.SetFocus
        End If
    End If
End Sub

Private Sub txtRemarks_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtResignationDate_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtResignationDate)
End Sub

Private Sub txtResignationDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtResignationDate_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtResignationDate_LostFocus()
On Error Resume Next
    Call FormatDate(txtResignationDate)
End Sub

Private Sub txtServiceBasicAmount_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtServiceBasicAmount)
End Sub

Private Sub txtServiceBasicAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtServiceBasicNo_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtServiceBasicNo)
End Sub

Private Sub txtServiceBasicNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtServiceBasicNo_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtServiceBasicNo_LostFocus()
On Error Resume Next
    If Len(Trim(txtServiceBasicNo.Text)) = 0 Then txtServiceBasicNo.Text = "0"
    Call prcOTHERSCalculation
End Sub

Private Sub txtSpecialBasicAmount_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtSpecialBasicAmount)
End Sub

Private Sub txtSpecialBasicAmount_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtSpecialBasicNo_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtSpecialBasicNo)
End Sub

Private Sub txtSpecialBasicNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtSpecialBasicNo_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtSpecialBasicNo_LostFocus()
On Error Resume Next
    If Len(Trim(txtSpecialBasicNo.Text)) = 0 Then txtSpecialBasicNo.Text = "0"
    Call prcOTHERSCalculation
End Sub

Private Sub txtTotal_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtTotal)
End Sub

Private Sub txtTotal_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtWAGESSYear_GotFocus()
On Error Resume Next
    Call prcGotFocus(txtWagesSYear)
End Sub

Private Sub txtWAGESSYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtWAGESSYear_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Function fncBlank(flag As Integer) As Boolean
fncBlank = True
    If flag = 1 Then
        If Len(Trim(cmbDepartment.Text)) = 0 Then
            MsgBox "You Should Provide Department Name.", vbCritical, App.Title
            cmbDepartment.SetFocus
        Exit Function
        End If
        If Len(Trim(cmbSubDepartment.Text)) = 0 Then
            MsgBox "You Should Provide Sub-Department Name.", vbCritical, App.Title
            cmbSubDepartment.SetFocus
        Exit Function
        End If
        If Len(Trim(cmbEmployeeCode.Text)) = 0 Then
            MsgBox "You Should Provide Employee Code.", vbCritical, App.Title
            cmbEmployeeCode.SetFocus
        Exit Function
        End If
        If Len(Trim(txtResignationDate.Text)) = 0 Then
            MsgBox "You Should Provide Resignation Date.", vbCritical, App.Title
            txtResignationDate.SetFocus
        Exit Function
        End If
        If Len(Trim(txtBRNo.Text)) = 0 Then
            MsgBox "You Should Provide Bill Ref. No.", vbCritical, App.Title
            txtBRNo.SetFocus
        Exit Function
        End If
        If Len(Trim(txtBRDate.Text)) = 0 Then
            MsgBox "You Should Provide Bill Ref. Date.", vbCritical, App.Title
            txtBRDate.SetFocus
        Exit Function
        End If
        If Len(Trim(txtHRDMemoNo.Text)) = 0 Then
            MsgBox "You Should Provide HRD Memo No.", vbCritical, App.Title
            txtHRDMemoNo.SetFocus
        Exit Function
        End If
        If Len(Trim(txtHRDMemoDate.Text)) = 0 Then
            MsgBox "You Should Provide HRD Memo Date.", vbCritical, App.Title
            txtHRDMemoDate.SetFocus
        Exit Function
        End If
    ElseIf flag = 2 Then
        If Len(Trim(txtWagesSYear.Text)) = 0 Then
            MsgBox "You Should Provide Year .", vbCritical, App.Title
            txtWagesSYear.SetFocus
        Exit Function
        End If
        If Len(Trim(cmbWagesSMonth.Text)) = 0 Then
            MsgBox "You Should Provide Month.", vbCritical, App.Title
            cmbWagesSMonth.SetFocus
        Exit Function
        End If
        
        If Len(Trim(cmbWagesMonth.Text)) = 0 Then
            MsgBox "You Should Provide WAGES of Month.", vbCritical, App.Title
            cmbWagesMonth.SetFocus
        Exit Function
        End If
        
        If Len(Trim(txtDaysAttend.Text)) = 0 Then
            MsgBox "You Should Provide Days Attend.", vbCritical, App.Title
            txtDaysAttend.SetFocus
        Exit Function
        End If
        If Len(Trim(txtOTHours.Text)) = 0 Then
            MsgBox "You Should Provide OT Hours/ Extra Days.", vbCritical, App.Title
            txtOTHours.SetFocus
        Exit Function
        End If
        If Len(Trim(txtFoodSubDays.Text)) = 0 Then
            MsgBox "You Should Provide Food Sub Day.", vbCritical, App.Title
            txtFoodSubDays.SetFocus
        Exit Function
        End If
        If Len(Trim(txtAttBonus.Text)) = 0 Then
            MsgBox "You Should Provide Attend Bonus.", vbCritical, App.Title
            txtAttBonus.SetFocus
        Exit Function
        End If
        If Len(Trim(txtOthers.Text)) = 0 Then
            MsgBox "You Should Provide OTHERS WAGES Amount.", vbCritical, App.Title
            txtOthers.SetFocus
        Exit Function
        End If
        If Len(Trim(txtDeduct.Text)) = 0 Then
            MsgBox "You Should Provide Deduct WAGES Amount.", vbCritical, App.Title
            txtDeduct.SetFocus
        Exit Function
        End If
    ElseIf flag = 3 Then
        If Len(Trim(txtELSYear.Text)) = 0 Then
            MsgBox "You Should Provide WAGES Year .", vbCritical, App.Title
            txtELSYear.SetFocus
        Exit Function
        End If
        If Len(Trim(cmbELSMonth.Text)) = 0 Then
            MsgBox "You Should Provide WAGES Month.", vbCritical, App.Title
            cmbELSMonth.SetFocus
        Exit Function
        End If
        If Len(Trim(txtELYear.Text)) = 0 Then
            MsgBox "You Should Provide Year.", vbCritical, App.Title
            txtELYear.SetFocus
        Exit Function
        End If
        If Len(Trim(txtELDay.Text)) = 0 Then
            MsgBox "You Should Provide Day.", vbCritical, App.Title
            txtELDay.SetFocus
        Exit Function
        End If
        
''        If Len(Trim(txtServiceBasicNo.Text)) = 0 Then
''            MsgBox "You Should Provide No Of Basic (Service Compensation).", vbCritical, App.Title
''            txtServiceBasicNo.SetFocus
''        Exit Function
''        End If
''        If Len(Trim(txtFestivalBasicNo.Text)) = 0 Then
''            MsgBox "You Should Provide No Of Basic (Festival Bonus).", vbCritical, App.Title
''            txtFestivalBasicNo.SetFocus
''        Exit Function
''        End If
    ElseIf flag = 4 Then
        If Len(Trim(txtOtherSYear.Text)) = 0 Then
            MsgBox "You Should Provide Year .", vbCritical, App.Title
            txtOtherSYear.SetFocus
        Exit Function
        End If
        If Len(Trim(cmbOtherSMonth.Text)) = 0 Then
            MsgBox "You Should Provide Month.", vbCritical, App.Title
            cmbOtherSMonth.SetFocus
        Exit Function
        End If
        If Len(Trim(txtSpecialBasicNo.Text)) = 0 Then
            MsgBox "You Should Provide No Of Basic (Special Grant).", vbCritical, App.Title
            txtSpecialBasicNo.SetFocus
        Exit Function
        End If
        If Len(Trim(txtNoticeBasicNo.Text)) = 0 Then
            MsgBox "You Should Provide No Of Basic (Notice Pay).", vbCritical, App.Title
            txtNoticeBasicNo.SetFocus
        Exit Function
        End If
        If Len(Trim(txtServiceBasicNo.Text)) = 0 Then
            MsgBox "You Should Provide No Of Basic (Service Compensation).", vbCritical, App.Title
            txtServiceBasicNo.SetFocus
        Exit Function
        End If
        If Len(Trim(txtFestivalBasicNo.Text)) = 0 Then
            MsgBox "You Should Provide No Of Basic (Festival Bonus).", vbCritical, App.Title
            txtFestivalBasicNo.SetFocus
        Exit Function
        End If
    ElseIf flag = 5 Then
        If Len(Trim(cmbDeductionName.Text)) = 0 Then
            MsgBox "You Should Provide Deduction Name.", vbCritical, App.Title
            cmbDeductionName.SetFocus
        Exit Function
        End If
        If Len(Trim(txtDeductionAmount.Text)) = 0 Then
            MsgBox "You Should Provide Deduction Amount.", vbCritical, App.Title
            txtDeductionAmount.SetFocus
        Exit Function
        End If
    ElseIf flag = 6 Then
        If Len(Trim(cmbAdditionName.Text)) = 0 Then
            MsgBox "You Should Provide Addition Name.", vbCritical, App.Title
            cmbAdditionName.SetFocus
        Exit Function
        End If
        If Len(Trim(txtAdditionAmount.Text)) = 0 Then
            MsgBox "You Should Provide Addition Amount.", vbCritical, App.Title
            txtAdditionAmount.SetFocus
        Exit Function
        End If
    
    End If
fncBlank = False
End Function

Public Sub prcGridSetting()
    With flexWages
        .Cols = 23
        .Rows = 1
        
        .row = 0
        .col = 0:       .Text = "sel. Wages Year"
        .col = 1:       .Text = "sel. Wages Month"
        .col = 2:       .Text = "Gross Wages"
        .col = 3:       .Text = "Attend Days"
        .col = 4:       .Text = "Amount"
        .col = 5:       .Text = "OT HRS/Extra Wages"
        .col = 6:       .Text = "Amount"
        .col = 7:       .Text = "Absent Days"
        .col = 8:       .Text = "Amount"
        .col = 9:       .Text = "PIB Days"
        .col = 10:      .Text = "Amount"
        .col = 11:       .Text = "Food Sub Day"
        .col = 12:       .Text = "Amount"
        .col = 13:       .Text = "Att. Bonus"
        .col = 14:      .Text = "Others(Add)"
        .col = 15:      .Text = "Total"
        .col = 16:      .Text = "Others(Deduct)"
        .col = 17:      .Text = "Net Amount"
        .col = 18:      .Text = "Wages Month"
        .col = 19:      .Text = "Basic Wages"
        .col = 20:      .Text = "Requisition"
        .col = 21:      .Text = "Cash"
        .col = 22:      .Text = "Curr Salary"
        
        .ColWidth(0) = 1200:        .ColWidth(1) = 1400
        .ColWidth(2) = 1500:        .ColWidth(3) = 1500
        .ColWidth(4) = 1800:        .ColWidth(5) = 2000
        .ColWidth(6) = 1800:        .ColWidth(7) = 1500
        .ColWidth(8) = 1800:        .ColWidth(9) = 1800
        .ColWidth(10) = 1800:       .ColWidth(11) = 1800
        .ColWidth(12) = 1800:       .ColWidth(14) = 2200
        .ColWidth(15) = 1500:       .ColWidth(16) = 1000
        .ColWidth(17) = 1500:       .ColWidth(18) = 1500
        .ColWidth(19) = 1500:       .ColWidth(20) = 1000
        .ColWidth(21) = 1500:       .ColWidth(22) = 1500
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignRightCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignRightCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .ColAlignment(8) = flexAlignRightCenter
        .ColAlignment(9) = flexAlignRightCenter
        .ColAlignment(10) = flexAlignRightCenter
        .ColAlignment(11) = flexAlignRightCenter
        .ColAlignment(12) = flexAlignRightCenter
        .ColAlignment(13) = flexAlignRightCenter
        .ColAlignment(14) = flexAlignCenterCenter
        .ColAlignment(15) = flexAlignRightCenter
        .ColAlignment(16) = flexAlignRightCenter
        .ColAlignment(17) = flexAlignRightCenter
        .ColAlignment(18) = flexAlignRightCenter
        .ColAlignment(19) = flexAlignRightCenter
        .ColAlignment(20) = flexAlignRightCenter
        .ColAlignment(21) = flexAlignRightCenter
        .ColAlignment(22) = flexAlignRightCenter
    End With

    With flexEL
        .Cols = 10
        .Rows = 1
        
        .row = 0
        .col = 0:    .Text = "Base Year"
        .col = 1:    .Text = "Base Month"
        .col = 2:    .Text = "Basic "
        .col = 3:    .Text = "EL Year"
        .col = 4:    .Text = "Days"
        .col = 5:    .Text = "Amount"
        .col = 6:    .Text = "Gross WAGES"
        .col = 7:    .Text = "Requisition"
        .col = 8:    .Text = "Cash"
        .col = 9:      .Text = "Curr Salary"
        
        .ColWidth(0) = 2000:        .ColWidth(1) = 2000
        .ColWidth(2) = 2000:        .ColWidth(3) = 1500
        .ColWidth(4) = 1500:        .ColWidth(5) = 1800
        .ColWidth(6) = 1800:        .ColWidth(7) = 1000
        .ColWidth(8) = 800: .ColWidth(9) = 800
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignRightCenter
        .ColAlignment(6) = flexAlignRightCenter
        .ColAlignment(7) = flexAlignRightCenter
        .ColAlignment(8) = flexAlignRightCenter
        .ColAlignment(9) = flexAlignRightCenter
    End With

    With flexOthers
        .Cols = 15
        .Rows = 1
        
        .row = 0
        .col = 0:    .Text = "WAGES Year"
        .col = 1:    .Text = "WAGES Month"
        .col = 2:    .Text = "Basic Pay"
        .col = 3:    .Text = "No Of Basic(Special Grant)"
        .col = 4:    .Text = "Amount"
        .col = 5:    .Text = "No Of Basic(Notice Pay)"
        .col = 6:    .Text = "Amount"
        .col = 7:    .Text = "No Of Basic(Service Com.)"
        .col = 8:    .Text = "Amount"
        .col = 9:    .Text = "No Of Basic(Festival Bonus)"
        .col = 10:    .Text = "Amount"
        .col = 11:    .Text = "Gross Pay"
        .col = 12:    .Text = "Requistion"
        .col = 13:    .Text = "Cash"
        .col = 14:    .Text = "Curr Salary"
        
        .ColWidth(0) = 1200:        .ColWidth(1) = 1400
        .ColWidth(2) = 1500:        .ColWidth(3) = 2200
        .ColWidth(4) = 1800:        .ColWidth(5) = 2200
        .ColWidth(6) = 1800:        .ColWidth(7) = 2200
        .ColWidth(8) = 1800:        .ColWidth(9) = 2200
        .ColWidth(10) = 1800:       .ColWidth(11) = 1500
        .ColWidth(12) = 1400:       .ColWidth(13) = 1200
        .ColWidth(14) = 1400
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignRightCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignRightCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .ColAlignment(8) = flexAlignRightCenter
        .ColAlignment(9) = flexAlignCenterCenter
        .ColAlignment(10) = flexAlignRightCenter
        .ColAlignment(11) = flexAlignCenterCenter
        .ColAlignment(12) = flexAlignCenterCenter
        .ColAlignment(13) = flexAlignCenterCenter
        .ColAlignment(14) = flexAlignCenterCenter
     End With
     
     With flexDeduction
        .Cols = 4
        .Rows = 1
        
        .ColAlignment(0) = flexAlignLeftCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
       
        .ColWidth(0) = 7000:    .ColWidth(1) = 2000
        .ColWidth(2) = 2000:    .ColWidth(3) = 2000
   
        .row = 0
        .col = 0:    .Text = "Name Of Deduction"
        .col = 1:    .Text = "Deduction Amount"
        .col = 2:    .Text = "For Worker"
        .col = 3:    .Text = "Cash"
    End With

     With flexAddition
        .Cols = 3
        .Rows = 1
        
        .ColAlignment(0) = flexAlignLeftCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
       
        .ColWidth(0) = 7000:  .ColWidth(1) = 2000
        .ColWidth(2) = 2000
   
        .row = 0
        .col = 0:    .Text = "Name Of Addition"
        .col = 1:    .Text = "Additional Amount"
        .col = 2:    .Text = "Cash"
    End With

End Sub

Private Sub txtWAGESSYear_LostFocus()
On Error Resume Next
    If Len(Trim(txtWagesSYear.Text)) <> 4 Then Exit Sub
    If Len(Trim(cmbWagesSMonth.Text)) = 0 Then Exit Sub
    
    If Len(Trim(txtWagesSYear.Text)) = 0 Then txtWagesSYear.Text = "0"
    
    If chkCurrentSalaryWages.Value = 0 Then Call prcFindSalary("WAGES")
    
End Sub

Public Sub prcFindSalary(str As String)
On Local Error GoTo x
    Dim tmprst As New Recordset
    If str = "WAGES" Then
      ''If chkJun16.Value = 1 Then
      ''  Mysql = "Select RatePay, Basic from Salary_And_WAGES_June16 where ComID = " & CompanyID & " and EmployeeCode = '" & cmbEmployeeCode & "' and Month = '" & Trim(cmbWagesSMonth.Text) & "' and Year = '" & Trim(txtWagesSYear.Text) & "'"
      ''Else
        Mysql = "Select RatePay, Basic from Salary_And_WAGES where ComID = " & CompanyID & " and EmployeeCode = '" & cmbEmployeeCode & "' and Month = '" & Trim(cmbWagesSMonth.Text) & "' and Year = '" & Trim(txtWagesSYear.Text) & "'"
      ''End If
    ElseIf str = "EL" Then
        If CompanyID = 5 Then
            Mysql = "Select RatePay, Basic from Salary_And_WAGES where ComID = " & CompanyID & " and EmployeeCode = '" & cmbEmployeeCode & "' and Month = '" & Trim(cmbELSMonth.Text) & "' and Year = '" & Trim(txtELSYear.Text) & "'"
        Else
            If CDbl(txtELSYear.Text) >= 2006 Then
                Mysql = "Select RatePay, Basic from Salary_And_WAGES where ComID = " & CompanyID & " and EmployeeCode = '" & cmbEmployeeCode & "' and Month = '" & Trim(cmbELSMonth.Text) & "' and Year = '" & Trim(txtELSYear.Text) & "'"
            Else
                Mysql = "Select RatePay, Basic from Back_Salary_And_Wages  where ComID = " & CompanyID & " and EmployeeCode = '" & cmbEmployeeCode & "' and Month = '" & Trim(cmbELSMonth.Text) & "' and Year = '" & Trim(txtELSYear.Text) & "'"
            End If
        End If
        
    ElseIf str = "OTHERS" Then
        Mysql = "Select RatePay, Basic from Salary_And_WAGES where ComID = " & CompanyID & " and EmployeeCode = '" & cmbEmployeeCode & "' and Month = '" & Trim(cmbOtherSMonth.Text) & "' and Year = '" & Trim(txtOtherSYear.Text) & "'"
    End If
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    If tmprst.EOF = False And tmprst.BOF = False Then
        If str = "WAGES" Then
            txtGrossSalary.Text = FormatNumber(tmprst.Fields("RatePay"), 2)
            txtGrossSalary.Tag = FormatNumber(tmprst.Fields("Basic"), 2)
        ElseIf str = "EL" Then
            If cmbEmployeeCode.Tag = "W" Or cmbEmployeeCode.Tag = "F" Then
                txtELBasicPay.Text = FormatNumber(tmprst.Fields("Basic"), 2)
                txtELBasicPay.Tag = FormatNumber(tmprst.Fields("RatePay"), 2)
            Else
                txtELBasicPay.Tag = FormatNumber(tmprst.Fields("Basic"), 2)
                txtELBasicPay.Text = FormatNumber(tmprst.Fields("RatePay"), 2)
            End If
        ElseIf str = "OTHERS" Then
            txtOtherBasicSalary.Text = FormatNumber(tmprst.Fields("Basic"), 2)
            txtOtherBasicSalary.Tag = FormatNumber(tmprst.Fields("RatePay"), 2)
        End If
    Else
        If str = "WAGES" Then
            txtGrossSalary.Text = "0.00"
            txtGrossSalary.Tag = "0.00"
        ElseIf str = "EL" Then
            txtELBasicPay.Text = "0.00"
            txtELBasicPay.Tag = "0.00"
        ElseIf str = "OTHERS" Then
            txtOtherBasicSalary.Text = "0.00"
            txtOtherBasicSalary.Tag = "0.00"
        End If
    End If
    
    Set tmprst = Nothing
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Public Sub prcWAGESNetAmount()
    Dim Gross As Currency, BASIC As Currency
    Dim DADay As Double, DAAmount As Currency, OTHours As Double, OTAmount As Currency, EDAmount As Currency
    Dim AbsentDays As Double, AbsentAmount As Currency, PIVDays As Double, PIVAmount As Currency
    Dim FSDay As Double, FSDAmount As Currency, AttBonus As Currency, OTHERSAdd As Currency
    Dim Total As Currency, OTHERSDeduct As Currency, NetAmount As Currency
    
    If Len(cmbWagesMonth.Tag) = 0 Then
        TotalDayMonth = 30
    Else
        TotalDayMonth = CDbl(cmbWagesMonth.Tag)
    End If
    
    If Len(Trim(txtGrossSalary.Text)) = 0 Then
        Gross = 0
        BASIC = 0
    Else
        Gross = CCur(txtGrossSalary.Text)
        BASIC = CCur(txtGrossSalary.Tag)
    End If
   
    If Len(Trim(txtDaysAttend.Text)) = 0 Then
        DADay = 0
        DAAmount = 0
    Else
        DADay = CDbl(txtDaysAttend.Text)
        DAAmount = Round((Gross / TotalDayMonth) * DADay, 0)
    End If
    
    If Len(Trim(txtDaysAbsent.Text)) = 0 Then
        AbsentDays = 0
        AbsentAmount = 0
    Else
        AbsentDays = CDbl(txtDaysAbsent.Text)
        AbsentAmount = FormatNumber(Round(CCur(txtAmountAbsent.Text), 0), 2)
    End If
    
    If Len(Trim(txtDaysPIV.Text)) = 0 Then
        PIVDays = 0
        PIVAmount = 0
    Else
        PIVDays = CDbl(txtDaysPIV.Text)
        PIVAmount = FormatNumber(Round(CCur(txtAmountPIV.Text), 0), 2)
    End If
        
'        If Trim(cmbEmployeeCode.Tag) = "W" Then
'            DAAmount = Round((Gross / 26) * DADay, 0)
'        End If
 
    If Len(Trim(txtOTHours.Text)) = 0 Then
        OTHours = 0
    Else
        OTHours = CDbl(txtOTHours.Text)
    End If
    
    OTAmount = Round(CCur((Gross / TotalDayMonth) * OTHours), 0)
    If Trim(cmbEmployeeCode.Tag) = "W" Then
        OTAmount = Round(CCur((BASIC / 104) * OTHours), 0)
    End If
        
    FSDay = 0:  FSDAmount = 0
    
    If Len(txtFoodSubDays.Text) = 0 Then txtFoodSubDays.Text = "0.00"
    If Len(txtFoodSubAmount.Text) = 0 Then txtFoodSubAmount.Text = "0.00"
    
    FSDay = CDbl(txtFoodSubDays.Text)
    FSDAmount = FormatNumber(Round(CCur(txtFoodSubAmount.Text), 0), 2)
    
    If Len(Trim(txtAttBonus.Text)) = 0 Then
        AttBonus = 0
    Else
        AttBonus = CCur(txtAttBonus.Text)
    End If
    
    If Len(Trim(txtELAmount.Text)) = 0 Then
        OTHERSAdd = 0
    Else
        OTHERSAdd = CCur(txtELAmount.Text)
    End If
       
    If Len(Trim(txtOthers.Text)) = 0 Then
        OTHERSAdd = 0
    Else
        OTHERSAdd = CCur(txtOthers.Text)
    End If
    
    If Len(Trim(txtDeduct.Text)) = 0 Then
        OTHERSDeduct = 0
    Else
        OTHERSDeduct = CCur(txtDeduct.Text)
    End If
    
    Total = DAAmount + OTAmount + AbsentAmount + PIVAmount + FSDAmount + AttBonus + OTHERSAdd ''+ CCur(txtOthers.Tag)
    NetAmount = Total - OTHERSDeduct
    
    ' Fill the Controls
    txtAmountAttend.Text = FormatNumber(DAAmount, 2)
    txtOTAmount.Text = FormatNumber(OTAmount, 2)
    txtFoodSubAmount.Text = FormatNumber(FSDAmount, 2)
    txtAttBonus.Text = FormatNumber(AttBonus, 2)
    txtOthers.Text = FormatNumber(OTHERSAdd, 2)
    
    txtAmountAbsent.Text = FormatNumber(AbsentAmount, 2)
    txtAmountPIV.Text = FormatNumber(PIVAmount, 2)
    
    txtTotal.Text = FormatNumber(Total, 2)
    txtDeduct.Text = FormatNumber(OTHERSDeduct, 2)
    txtNetAmount.Text = FormatNumber(NetAmount, 2)

End Sub

Public Sub prcGotFocus(txt As TextBox)
    txt.SelStart = 0
    txt.SelLength = Len(txt.Text)
End Sub

Public Sub prcOTHERSCalculation()
    Dim Gross As Currency, BASIC As Currency
    Dim SGNoBasic As Double, SGAmount As Currency
    Dim NPNOBasic As Double, NPAmount As Currency
    Dim SCNoBasic As Double, SCAmount As Currency
    Dim FBNoBasic As Double, FBAcount As Currency
    
    If Len(Trim(txtOtherBasicSalary.Text)) = 0 Then
        BASIC = 0
    Else
        BASIC = Round(CCur(txtOtherBasicSalary.Text), 0)
    End If
    
    If Len(Trim(txtSpecialBasicNo.Text)) = 0 Then
        SGNoBasic = 0
        SGAmount = 0
    Else
        SGNoBasic = Round(CDbl(txtSpecialBasicNo.Text), 0)
        SGAmount = Round(CCur(BASIC * SGNoBasic), 0)
    End If

    If Len(Trim(txtNoticeBasicNo.Text)) = 0 Then
        NPNOBasic = 0
        NPAmount = 0
    Else
        NPNOBasic = Round(CDbl(txtNoticeBasicNo.Text), 0)
        NPAmount = Round(CCur(BASIC * NPNOBasic), 0)
    End If
    
    If Len(Trim(txtServiceBasicNo.Text)) = 0 Then
        SCNoBasic = 0
        SCAmount = 0
    Else
        SCNoBasic = Round(CDbl(txtServiceBasicNo.Text), 0)
        SCAmount = Round(CCur(BASIC * SCNoBasic), 0)
    End If

    If Len(Trim(txtFestivalBasicNo.Text)) = 0 Then
        FBNoBasic = 0
        FBAcount = 0
    Else
        FBNoBasic = Round(CDbl(txtFestivalBasicNo.Text) Mod 50, 0)
        FBAcount = Round(CCur(BASIC * FBNoBasic), 0)
    End If
    
    txtSpecialBasicAmount.Text = FormatNumber(SGAmount, 2)
    txtNoticeBasicAmount.Text = FormatNumber(NPAmount, 2)
    txtServiceBasicAmount.Text = FormatNumber(SCAmount, 2)
    txtFestivalAmount.Text = FormatNumber(FBAcount, 2)

End Sub

Public Sub prcClearAllControls()
''    Dim ctl As Control
''    For Each ctl In Me
''        if Type of ctl is textbox
''
''        End If
''    End If
End Sub

Public Sub prcAddToGrid(str As String)
    If str = "WAGES" Then
        With flexWages
            If cmdAddWages.Caption = "&Add" Then
                .Rows = .Rows + 1
                .row = .Rows - 1
            Else
                .row = RowNoWAGES
            End If
            
            .col = 0:   .Text = txtWagesSYear.Text
            .col = 1:   .Text = cmbWagesSMonth.Text
            .col = 2:   .Text = txtGrossSalary.Text
            .col = 3:   .Text = txtDaysAttend.Text
            .col = 4:   .Text = txtAmountAttend.Text
            .col = 5:   .Text = txtOTHours.Text
            .col = 6:   .Text = txtOTAmount.Text
            .col = 7:   .Text = txtDaysAbsent.Text
            .col = 8:   .Text = txtAmountAbsent.Text
            .col = 9:   .Text = txtDaysPIV.Text
            .col = 10:   .Text = txtAmountPIV.Text
            .col = 11:   .Text = txtFoodSubDays.Text
            .col = 12:   .Text = txtFoodSubAmount.Text
            .col = 13:   .Text = txtAttBonus.Text
            .col = 14:   .Text = txtOthers.Text
            .col = 15:   .Text = txtTotal.Text
            .col = 16:   .Text = txtDeduct.Text
            .col = 17:   .Text = txtNetAmount.Text
            .col = 18:   .Text = cmbWagesMonth.Text
            .col = 19:  .Text = txtGrossSalary.Tag
            .col = 20:  .Text = ChkWRequisition.Value
            .col = 21:  .Text = chkCashWages.Value
            .col = 22:  .Text = chkCurrentSalaryWages.Value
            
        End With
    ElseIf str = "EL" Then
        With flexEL
            If cmdAddEL.Caption = "&Add" Then
                .Rows = .Rows + 1
                .row = .Rows - 1
            Else
                .row = RowNoEL
            End If
            
            .col = 0:   .Text = txtELSYear.Text
            .col = 1:   .Text = cmbELSMonth.Text
            .col = 3:   .Text = txtELYear.Text
            .col = 4:   .Text = txtELDay.Text
            .col = 5:   .Text = txtELAmount.Text
            If cmbEmployeeCode.Tag = "W" Or cmbEmployeeCode.Tag = "F" Then
                .col = 2:   .Text = txtELBasicPay.Text
                .col = 6:   .Text = txtELBasicPay.Tag
            Else
                .col = 6:   .Text = txtELBasicPay.Text
                .col = 2:   .Text = txtELBasicPay.Tag
            End If
            .col = 7:  .Text = ChkERequisition.Value
            .col = 8:  .Text = chkCashEL.Value
            .col = 9:  .Text = chkCurrentSalaryEL.Value
        End With
    ElseIf str = "OTHERS" Then
        With flexOthers
            If cmdAddOthers.Caption = "&Add" Then
                .Rows = .Rows + 1
                .row = .Rows - 1
            Else
                .row = RowNoOTHERS
            End If
            
            .col = 0:   .Text = txtOtherSYear.Text
            .col = 1:   .Text = cmbOtherSMonth.Text
            .col = 2:   .Text = txtOtherBasicSalary.Text
            .col = 3:   .Text = txtSpecialBasicNo.Text
            .col = 4:   .Text = txtSpecialBasicAmount.Text
            .col = 5:   .Text = txtNoticeBasicNo.Text
            .col = 6:   .Text = txtNoticeBasicAmount.Text
            .col = 7:   .Text = txtServiceBasicNo.Text
            .col = 8:   .Text = txtServiceBasicAmount.Text
            .col = 9:   .Text = txtFestivalBasicNo.Text
            .col = 10:   .Text = txtFestivalAmount.Text
            .col = 11:   .Text = txtOtherBasicSalary.Tag
            .col = 12:  .Text = chkReqOthers.Value
            .col = 13:  .Text = chkCashOthers.Value
            .col = 14:  .Text = chkCurrentSalaryOthers.Value
        End With
    ElseIf str = "DEDUCT" Then
        With flexDeduction
            If cmdAddDeduction.Caption = "&Add" Then
                .Rows = .Rows + 1
                .row = .Rows - 1
            Else
                .row = RowNoDeduct
            End If
            
            .col = 0:   .Text = cmbDeductionName.Text
            .col = 1:   .Text = txtDeductionAmount.Text
            .col = 2:   .Text = chkWorker.Value
            .col = 3:  .Text = chkCashDeduct.Value
        End With
    ElseIf str = "ADD" Then
        With flexAddition
            If cmdAddAddition.Caption = "&Add" Then
                .Rows = .Rows + 1
                .row = .Rows - 1
            Else
                .row = RowNoAdd
            End If
            
            .col = 0:   .Text = cmbAdditionName.Text
            .col = 1:   .Text = txtAdditionAmount.Text
            .col = 2:  .Text = chkCashAdd.Value
        End With
    End If
End Sub

Public Sub prcGridToControls(str As String)
    If str = "WAGES" Then
        With flexWages
            .row = RowNoWAGES
            
            .col = 0: txtWagesSYear.Text = .Text
            .col = 1: cmbWagesSMonth.Text = .Text
            '.Col = 2: txtGrossSalary.Text = .Text
            Call cmbWAGESSMonth_LostFocus
            
            .col = 3: txtDaysAttend.Text = .Text
            .col = 4: txtAmountAttend.Text = .Text
            .col = 5: txtOTHours.Text = .Text
            .col = 6: txtOTAmount.Text = .Text
            .col = 7: txtDaysAbsent.Text = .Text
            .col = 8: txtAmountAbsent.Text = .Text
            .col = 9: txtDaysPIV.Text = .Text
            .col = 10: txtAmountPIV.Text = .Text
            .col = 11: txtFoodSubDays.Text = .Text
            .col = 12: txtFoodSubAmount.Text = .Text
            .col = 13: txtAttBonus.Text = .Text
            .col = 14: txtOthers.Text = .Text
            .col = 15: txtTotal.Text = .Text
            .col = 16: txtDeduct.Text = .Text
            .col = 17: txtNetAmount.Text = .Text
            .col = 18: cmbWagesMonth.Text = .Text
            .col = 20: If Len(.Text) = 1 Then ChkWRequisition.Value = .Text Else ChkWRequisition.Value = 0
            .col = 21: If Len(.Text) = 1 Then chkCashWages.Value = .Text Else chkCashWages.Value = 0
            .col = 22: If Len(.Text) = 1 Then chkCurrentSalaryWages.Value = .Text Else chkCurrentSalaryWages.Value = 0
        End With
    ElseIf str = "EL" Then
        With flexEL
            .row = RowNoEL
            
            .col = 0: txtELSYear.Text = .Text
            .col = 1: cmbELSMonth.Text = .Text
            .col = 3: txtELYear.Text = .Text
            .col = 4: txtELDay.Text = .Text
            .col = 5: txtELAmount.Text = .Text
            If cmbEmployeeCode.Tag = "W" Or cmbEmployeeCode.Tag = "F" Then
                .col = 2: txtELBasicPay.Text = .Text
                .col = 6: txtELBasicPay.Tag = .Text
            Else
                .col = 6: txtELBasicPay.Text = .Text
                .col = 2: txtELBasicPay.Tag = .Text
            End If
            .col = 7: If Len(.Text) = 1 Then ChkERequisition.Value = .Text Else ChkERequisition.Value = 0
            .col = 8: If Len(.Text) = 1 Then chkCashEL.Value = .Text Else chkCashEL.Value = 0
            .col = 9: If Len(.Text) = 1 Then chkCurrentSalaryEL.Value = .Text Else chkCurrentSalaryEL.Value = 0
        End With
    ElseIf str = "OTHERS" Then
        With flexOthers
            .row = RowNoOTHERS
            
            .col = 0: txtOtherSYear.Text = .Text
            .col = 1: cmbOtherSMonth.Text = .Text
            .col = 2: txtOtherBasicSalary.Text = .Text
            
            .col = 3: txtSpecialBasicNo.Text = .Text
            .col = 4: txtSpecialBasicAmount.Text = .Text
            .col = 5: txtNoticeBasicNo.Text = .Text
            .col = 6: txtNoticeBasicAmount.Text = .Text
            .col = 7: txtServiceBasicNo.Text = .Text
            .col = 8: txtServiceBasicAmount.Text = .Text
            .col = 9: txtFestivalBasicNo.Text = .Text
            .col = 10: txtFestivalAmount.Text = .Text
            .col = 11: txtOtherBasicSalary.Tag = .Text
            .col = 12: If Len(.Text) = 1 Then chkReqOthers.Value = .Text Else chkReqOthers.Value = 0
            .col = 13: If Len(.Text) = 1 Then chkCashOthers.Value = .Text Else chkCashOthers.Value = 0
            .col = 14: If Len(.Text) = 1 Then chkCurrentSalaryOthers.Value = .Text Else chkCurrentSalaryOthers.Value = 0
        End With
    ElseIf str = "DEDUCT" Then
        With flexDeduction
            .row = RowNoDeduct
            
            .col = 0: cmbDeductionName.Text = .Text
            .col = 1: txtDeductionAmount.Text = .Text
            .col = 2: chkWorker.Value = .Text
            .col = 3: If Len(.Text) = 1 Then chkCashDeduct.Value = .Text Else chkCashDeduct.Value = 0
        End With
    ElseIf str = "ADD" Then
        With flexAddition
            .row = RowNoAdd
            
            .col = 0: cmbAdditionName.Text = .Text
            .col = 1: txtAdditionAmount.Text = .Text
            .col = 2: If Len(.Text) = 1 Then chkCashAdd.Value = .Text Else chkCashAdd.Value = 0
        End With
    End If
End Sub

Public Function fncDuplicate(str As String) As Boolean
fncDuplicate = True
    Dim SYear As Integer, sMonth As String
    If str = "WAGES" Then
        With flexWages
            If .Rows > 1 Then
                For i = 1 To .Rows - 1
                    .row = i

                    .col = 0: SYear = .Text
                    .col = 14: sMonth = .Text
                    If SYear = txtWagesSYear.Text And sMonth = cmbWagesMonth.Text And .row <> RowNoWAGES Then
                        MsgBox "Duplicate Entry.", vbCritical, App.Title
                        txtWagesSYear.SetFocus
                        Exit Function
                    End If
                Next
            End If
        End With
    ElseIf str = "EL" Then
        With flexEL
            If .Rows > 1 Then
                For i = 1 To .Rows - 1
                    .row = i
                   
                    .col = 3: SYear = .Text
'                    .Col = 1: sMonth = .Text
                    If SYear = txtELYear.Text And .row <> RowNoEL Then
                        MsgBox "Duplicate Entry.", vbCritical, App.Title
                        txtELYear.SetFocus
                        Exit Function
                    End If
                Next
            End If
        End With
    ElseIf str = "OTHERS" Then
        With flexOthers
            If .Rows > 1 Then
                For i = 1 To .Rows - 1
                    .row = i
                    
                    .col = 0: SYear = .Text
                    .col = 1: sMonth = .Text
                    If SYear = txtOtherSYear.Text And sMonth = cmbOtherSMonth.Text And .row <> RowNoOTHERS Then
                        MsgBox "Duplicate Entry.", vbCritical, App.Title
                        txtOtherSYear.SetFocus
                        Exit Function
                    End If
                Next
            End If
        End With
    ElseIf str = "DEDUCT" Then
        With flexDeduction
            If .Rows > 1 Then
                For i = 1 To .Rows - 1
                    .row = i
                    
                    .col = 0: str = .Text
                    If str = cmbDeductionName.Text And .row <> RowNoDeduct Then
                        MsgBox "Duplicate Entry.", vbCritical, App.Title
                        cmbDeductionName.SetFocus
                        Exit Function
                    End If
                Next
            End If
        End With
    ElseIf str = "ADD" Then
        With flexAddition
            If .Rows > 1 Then
                For i = 1 To .Rows - 1
                    .row = i
                    
                    .col = 0: str = .Text
                    If str = cmbDeductionName.Text And .row <> RowNoAdd Then
                        MsgBox "Duplicate Entry.", vbCritical, App.Title
                        cmbAdditionName.SetFocus
                        Exit Function
                    End If
                Next
            End If
        End With
    End If
fncDuplicate = False
End Function

Public Sub prcSaveData()
On Local Error GoTo x
''  If fncDuplicateData = True Then Exit Sub
    Dim SLNO As Integer, RTD As Integer, iCash As Integer
    
    Dim GrossW As Currency, GrossEL As Currency, GrossO As Currency
    Dim BasicW As Currency, BasicEL As Currency, BasicO As Currency
    
    Dim SYearW As Integer, SMonthW As String, MonthW As String, AttDays As Double, attAmount As Currency, OThour As Double, OTAmount As Currency, FSD As Double, FSA As Currency, AttBonus As Currency, OTHERS As Currency, Deduct As Currency, WRequsition As Integer
    Dim AbsentDays As Double, AbsentAmount As Currency, PIVDays As Double, PIVAmount As Currency
    Dim SYearEL As Integer, sMonthEL As String, EYear As Integer, EDay As Double, EAmount As Currency, ERequsition As Integer
    Dim SYearO As Integer, SMonthO As String, SpBN As Double, SpBA As Currency, NBN As Double, NBA As Currency, SBN As Double, SBA As Currency, FBN As Double, FBA As Currency
    Dim DeductionName As String, DeductionAmount As Currency, STATUSWORKER As Integer
    Dim AdditionName As String, AdditionAmount As Currency
    Dim chkCurrSalary As Integer, chkCurrEL As Integer, chkCurrOthers As Integer
    
    MainConn.BeginTrans
        If Len(Trim(txtLess.Text)) = 0 Then txtLess.Text = "0.00"
        
        If optResignation.Value = True Then RTD = 0: txtBRNo.Tag = fncBRNO("R")
        If optTermination.Value = True Then RTD = 1: txtBRNo.Tag = fncBRNO("T")
        If optDeath.Value = True Then RTD = 2: txtBRNo.Tag = fncBRNO("D")
        If optRetrenchment.Value = True Then RTD = 3: txtBRNo.Tag = fncBRNO("E")
        If optSubsistence.Value = True Then RTD = 4: txtBRNo.Tag = fncBRNO("S")
        If optDismiss.Value = True Then RTD = 5: txtBRNo.Tag = fncBRNO("M")
        
        SLNO = fncNewID
        Mysql = " Insert Into ResignationMain (SLNO, EmpCode, Date, BRNO, BRDate, HRDMemoNo, HRDMemoDate, Remarks, ComID, BasisOfCal, Status, FractionSalary, FractionOT)"
        Mysql = Mysql + " Values( " & SLNO & ", '" & Trim(cmbEmployeeCode.Text) & "', '" & Format(txtResignationDate.Text, cnstDtFrmtQ) & "', '" & txtBRNo.Tag & "', '" & Format(txtBRDate.Text, cnstDtFrmtQ) & "', '" & Trim(txtHRDMemoNo.Text) & "', '" & Format(txtHRDMemoDate.Text, cnstDtFrmtQ) & "', '" & Trim(txtRemarks.Text) & "', " & CompanyID & ", " & Check1.Value & ", " & RTD & ", 0,0)"
        MainComm.CommandText = Mysql
        MainComm.Execute
        
        If flexWages.Rows > 1 Then
            With flexWages
                For i = 1 To .Rows - 1
                    .row = i:   iCash = 0
                    
                    .col = 0: SYearW = .Text
                    .col = 1: SMonthW = .Text
                    .col = 2: GrossW = .Text
                    .col = 3: AttDays = .Text
                    .col = 4: attAmount = .Text
                    .col = 5: OThour = .Text
                    .col = 6: OTAmount = .Text
                    .col = 7: AbsentDays = .Text
                    .col = 8: AbsentAmount = .Text
                    .col = 9: PIVDays = .Text
                    .col = 10: PIVAmount = .Text
                    .col = 11: FSD = .Text
                    .col = 12: FSA = .Text
                    .col = 13: AttBonus = .Text
                    .col = 14: OTHERS = .Text
                    '.col = 15: TOTAL = .Text
                    .col = 16: Deduct = .Text
                   ' .col = 17: NET AMOUNT = .Text
                    .col = 18: MonthW = .Text
                    .col = 19: BasicW = .Text
                    .col = 20: If Len(.Text) = 0 Then WRequsition = 0 Else WRequsition = CInt(.Text)
                    .col = 21: If Len(.Text) = 0 Then iCash = 0 Else iCash = CInt(.Text)
                    .col = 22: If Len(.Text) = 0 Then chkCurrSalary = 0 Else chkCurrSalary = CInt(.Text)
                    
                    Mysql = " Insert Into ResignationWAGES (SLNO, SYear, SMonth, Gross, Basic, AttDays, AttAmount, OTHours, OTAmount,AbsentDay,AbsAmount,PIBDays,PIBAmount, FoodSubDay, FoodSubAmount, AttBonus, OTHERS, Deduct, WAGESMonthly, Requisition, Cash, IsCurrentSalary)"
                    Mysql = Mysql + " Values (" & SLNO & ", " & SYearW & ", '" & SMonthW & "', " & GrossW & ", " & BasicW & ", " & AttDays & ", " & attAmount & ", " & OThour & ", " & OTAmount & ", " & AbsentDays & ", " & AbsentAmount & ", " & PIVDays & ", " & PIVAmount & ", " & FSD & ", " & FSA & ", " & AttBonus & ", " & OTHERS & ", " & Deduct & ", '" & MonthW & "', " & WRequsition & ", " & iCash & ", " & chkCurrSalary & ")"
                    MainComm.CommandText = Mysql
                    MainComm.Execute
                Next
            End With
        End If
        
        If flexEL.Rows > 1 Then
            With flexEL
                For i = 1 To .Rows - 1
                    .row = i:   iCash = 0
                    
                    .col = 0: SYearEL = .Text
                    .col = 1: sMonthEL = .Text
                    .col = 2: BasicEL = .Text
                    .col = 3: EYear = .Text
                    .col = 4: EDay = .Text
                    .col = 5: EAmount = .Text
                    .col = 6: GrossEL = .Text
                    .col = 7: If Len(.Text) = 0 Then ERequsition = 0 Else ERequsition = CInt(.Text)
                    .col = 8: If Len(.Text) = 0 Then iCash = 0 Else iCash = CInt(.Text)
                    .col = 9: If Len(.Text) = 0 Then chkCurrEL = 0 Else chkCurrEL = CInt(.Text)
                    
                    Mysql = " Insert into ResignationEL (SlNO, SYear, SMonth, Gross, Basic, Year, Days, Amount, Requisition, Cash, IsCurrentSalary)"
                    Mysql = Mysql + " Values (" & SLNO & ", " & SYearEL & ", '" & SMonthW & "', " & GrossEL & ", " & BasicEL & ", " & EYear & ", " & EDay & ", " & EAmount & ", " & ERequsition & ", " & iCash & " , " & chkCurrEL & " )"
                MainComm.CommandText = Mysql
                MainComm.Execute
                Next
            End With
        End If
        
        If flexOthers.Rows > 1 Then
            With flexOthers
                For i = 1 To .Rows - 1
                    .row = i:   iCash = 0:  WRequsition = 0
                    
                    .col = 0: SYearO = .Text
                    .col = 1: SMonthO = .Text
                    .col = 2: BasicO = .Text
                    .col = 3: SpBN = .Text
                    .col = 4: SpBA = .Text
                    .col = 5: NBN = .Text
                    .col = 6: NBA = .Text
                    .col = 7: SBN = .Text
                    .col = 8: SBA = .Text
                    .col = 9: FBN = .Text
                    .col = 10: FBA = .Text
                    .col = 11: GrossO = .Text
                    .col = 12: If Len(.Text) = 0 Then WRequsition = 0 Else WRequsition = CInt(.Text)
                    .col = 13: If Len(.Text) = 0 Then iCash = 0 Else iCash = CInt(.Text)
                    .col = 14: If Len(.Text) = 0 Then chkCurrOthers = 0 Else chkCurrOthers = CInt(.Text)
                    
                    Mysql = " Insert Into ResignationOTHERS (SLNO, SYear, SMOnth, Gross, Basic, SpecialBasicNO, SpecialBasicAmount, NoticeBasicNo, NoticeBasicAmount, ServiceBasicNo, ServiceBasicAmount, FestivalBasicNo, FestivalBasicAmount, Cash, Requisition, IsCurrentSalary)"
                    Mysql = Mysql + " Values (" & SLNO & ", " & SYearO & ", '" & SMonthO & "', " & GrossO & ", " & BasicO & ", " & SpBN & ", " & SpBA & ", " & NBN & ", " & NBA & ", " & SBN & ", " & SBA & ", " & FBN & ", " & FBA & ", " & iCash & ", " & WRequsition & ", " & chkCurrOthers & " )"
                    MainComm.CommandText = Mysql
                    MainComm.Execute
                Next
            End With
        End If
    
        If flexDeduction.Rows > 1 Then
            With flexDeduction
                For i = 1 To .Rows - 1
                    .row = i:   iCash = 0
                    
                    .col = 0: DeductionName = .Text
                    .col = 1: DeductionAmount = .Text
                    .col = 2: STATUSWORKER = .Text
                    .col = 3: If Len(.Text) = 0 Then iCash = 0 Else iCash = CInt(.Text)
                   
                    Mysql = " Insert Into ResignationDeduct (SLNO, DeductionName, DeductionAmount, STATUSWORKER, CASH)"
                    Mysql = Mysql + " Values (" & SLNO & ", '" & DeductionName & "', " & DeductionAmount & ", " & STATUSWORKER & ", " & iCash & " )"
                    MainComm.CommandText = Mysql
                    MainComm.Execute
                Next
            End With
        End If
        
        If flexAddition.Rows > 1 Then
            With flexAddition
                For i = 1 To .Rows - 1
                    .row = i:   iCash = 0
                    
                    .col = 0: AdditionName = .Text
                    .col = 1: AdditionAmount = .Text
                    .col = 2: If Len(.Text) = 0 Then iCash = 0 Else iCash = CInt(.Text)
                   
                    Mysql = " Insert Into ResignationAdd (SLNO, AdditionName, AdditionAmount, Cash)"
                    Mysql = Mysql + " Values (" & SLNO & ", '" & AdditionName & "', " & AdditionAmount & ", " & iCash & " )"
                    MainComm.CommandText = Mysql
                    MainComm.Execute
                Next
            End With
        End If
    MainConn.CommitTrans
Exit Sub
x:
MainConn.RollbackTrans
MsgBox Err.Description, vbCritical, App.Title
End Sub

Public Sub prcUpdateData()
On Local Error GoTo x
    Dim SLNO As Integer, RTD As Integer, iCash As Integer
    
    Dim SYearW As Integer, SMonthW As String, AttDays As Double, attAmount As Currency, OThour As Double, OTAmount As Currency, FSD As Double, FSA As Currency, AttBonus As Currency, OTHERS As Currency, Deduct As Currency, WRequsition As Integer
    Dim AbsentDays As Double, AbsentAmount As Currency, PIVDays As Double, PIVAmount As Currency
    Dim SYearEL As Integer, sMonthEL As String, EYear As Integer, EDay As Integer, EAmount As Currency, ERequsition As Integer
    Dim SYearO As Integer, SMonthO As String, SpBN As Double, SpBA As Currency, NBN As Double, NBA As Currency, SBN As Double, SBA As Currency, FBN As Double, FBA As Currency
    Dim DeductionName As String, DeductionAmount As Currency, STATUSWORKER As Integer
    Dim AdditionName As String, AdditionAmount As Currency
    
    Dim GrossW As Currency, GrossEL As Currency, GrossO As Currency
    Dim BasicW As Currency, BasicEL As Currency, BasicO As Currency
    Dim chkCurrSalary As Integer, chkCurrEL As Integer, chkCurrOthers As Integer
    
    MainConn.BeginTrans
        SLNO = fncFindID
        
        If optResignation.Value = True Then RTD = 0: txtBRNo.Tag = fncBRNO("R")
        If optTermination.Value = True Then RTD = 1: txtBRNo.Tag = fncBRNO("T")
        If optDeath.Value = True Then RTD = 2: txtBRNo.Tag = fncBRNO("D")
        If optRetrenchment.Value = True Then RTD = 3: txtBRNo.Tag = fncBRNO("E")
        If optSubsistence.Value = True Then RTD = 4: txtBRNo.Tag = fncBRNO("S")
        If optDismiss.Value = True Then RTD = 5: txtBRNo.Tag = fncBRNO("M")
        
        Mysql = "Delete ResignationWAGES Where SLNO = " & SLNO
        Mysql = Mysql + " Delete ResignationEL Where SLNO = " & SLNO
        Mysql = Mysql + " Delete ResignationOTHERS Where SLNO = " & SLNO
        Mysql = Mysql + " Delete ResignationDeduct Where SLNO = " & SLNO
        Mysql = Mysql + " Delete ResignationAdd Where SLNO = " & SLNO
        MainComm.CommandText = Mysql
        MainComm.Execute
        
        If Len(Trim(txtLess.Text)) = 0 Then txtLess.Text = "0.00"
        If Len(Trim(txtFractionSalary.Text)) = 0 Then txtFractionSalary.Text = "0.00"
        If Len(Trim(txtFractionOT.Text)) = 0 Then txtFractionOT.Text = "0.00"
        
        Mysql = " Update ResignationMain Set Date = '" & Format(txtResignationDate.Text, cnstDtFrmtQ) & "', BRNO = '" & txtBRNo.Tag & "', BRDate = '" & Format(txtBRDate.Text, cnstDtFrmtQ) & "', "
        Mysql = Mysql + " HRDMemoNO = '" & Trim(txtHRDMemoNo.Text) & "', HRDMemoDate = '" & Format(txtHRDMemoDate.Text, cnstDtFrmtQ) & "', Remarks = '" & Trim(txtRemarks.Text) & "', "
        Mysql = Mysql + " BasisOfCal =" & Check1.Value & " , Status = " & RTD & ", Less=" & CCur(txtLess.Text) & ", LessDetails = '" & Trim(txtLessDetails.Text) & "', FractionSalary = 0, FractionOT=0 "
        Mysql = Mysql + " Where SLNO = " & SLNO
        MainComm.CommandText = Mysql
        MainComm.Execute
        
        If flexWages.Rows > 1 Then
            With flexWages
                For i = 1 To .Rows - 1
                    .row = i:   iCash = 0
                    
                   
                   .col = 0: SYearW = .Text
                    .col = 1: SMonthW = .Text
                    .col = 2: GrossW = .Text
                    .col = 3: AttDays = .Text
                    .col = 4: attAmount = .Text
                    .col = 5: OThour = .Text
                    .col = 6: OTAmount = .Text
                    .col = 7: AbsentDays = .Text
                    .col = 8: AbsentAmount = .Text
                    .col = 9: PIVDays = .Text
                    .col = 10: PIVAmount = .Text
                    .col = 11: FSD = .Text
                    .col = 12: FSA = .Text
                    .col = 13: AttBonus = .Text
                    .col = 14: OTHERS = .Text
                    '.col = 15: TOTAL = .Text
                    .col = 16: Deduct = .Text
                   ' .col = 17: NET AMOUNT = .Text
                    .col = 18: MonthW = .Text
                    .col = 19: BasicW = .Text
                    .col = 20: If Len(.Text) = 0 Then WRequsition = 0 Else WRequsition = CInt(.Text)
                    .col = 21: If Len(.Text) = 0 Then iCash = 0 Else iCash = CInt(.Text)
                    .col = 22: If Len(.Text) = 0 Then chkCurrSalary = 0 Else chkCurrSalary = CInt(.Text)
                    
                    Mysql = " Insert Into ResignationWAGES (SLNO,SYear,SMonth,Gross,Basic,AttDays,AttAmount,OTHours,OTAmount,AbsentDay,AbsAmount,PIBDays,PIBAmount,FoodSubDay,FoodSubAmount,AttBonus,OTHERS,Deduct,WAGESMonthly,Requisition,Cash,IsCurrentSalary)"
                    Mysql = Mysql + " Values (" & SLNO & ", " & SYearW & ", '" & SMonthW & "', " & GrossW & ", " & BasicW & ", " & AttDays & ", " & attAmount & ", " & OThour & ", " & OTAmount & ", " & AbsentDays & ", " & AbsentAmount & ", " & PIVDays & ", " & PIVAmount & ", " & FSD & ", " & FSA & ", " & AttBonus & ", " & OTHERS & ", " & Deduct & ", '" & MonthW & "', " & WRequsition & ", " & iCash & ", " & chkCurrSalary & "  )"
                    
                    MainComm.CommandText = Mysql
                    MainComm.Execute
                Next
            End With
        End If
        If flexEL.Rows > 1 Then
            With flexEL
                For i = 1 To .Rows - 1
                    .row = i:   iCash = 0
                    
                    .col = 0: SYearEL = .Text
                    .col = 1: sMonthEL = .Text
                    .col = 2: BasicEL = .Text
                    .col = 3: EYear = .Text
                    .col = 4: EDay = .Text
                    .col = 5: EAmount = .Text
                    .col = 6: GrossEL = .Text
                    .col = 7: If Len(.Text) = 0 Then ERequsition = 0 Else ERequsition = CInt(.Text)
                    .col = 8: If Len(.Text) = 0 Then iCash = 0 Else iCash = CInt(.Text)
                    .col = 9: If Len(.Text) = 0 Then chkCurrEL = 0 Else chkCurrEL = CInt(.Text)
                   
                    Mysql = " Insert into ResignationEL (SlNO, SYear, SMonth, Gross, Basic, Year, Days, Amount, Requisition, Cash, IsCurrentSalary)"
                    Mysql = Mysql + " Values (" & SLNO & ", " & SYearEL & ", '" & sMonthEL & "', " & GrossEL & ", " & BasicEL & ", " & EYear & ", " & EDay & ", " & EAmount & ", " & ERequsition & ", " & iCash & ", " & chkCurrEL & "  )"
                MainComm.CommandText = Mysql
                MainComm.Execute
                Next
            End With
        End If
        If flexOthers.Rows > 1 Then
            With flexOthers
                For i = 1 To .Rows - 1
                    .row = i:   iCash = 0:   ERequsition = 0
                    
                    .col = 0: SYearO = .Text
                    .col = 1: SMonthO = .Text
                    .col = 2: BasicO = .Text
                    .col = 3: SpBN = .Text
                    .col = 4: SpBA = .Text
                    .col = 5: NBN = .Text
                    .col = 6: NBA = .Text
                    .col = 7: SBN = .Text
                    .col = 8: SBA = .Text
                    .col = 9: FBN = .Text
                    .col = 10: FBA = .Text
                    .col = 11: GrossO = .Text
                    .col = 12: If Len(.Text) = 0 Then ERequsition = 0 Else ERequsition = CInt(.Text)
                    .col = 13: If Len(.Text) = 0 Then iCash = 0 Else iCash = CInt(.Text)
                    .col = 14: If Len(.Text) = 0 Then chkCurrOthers = 0 Else chkCurrOthers = CInt(.Text)
                    
                    Mysql = " Insert Into ResignationOTHERS (SLNO, SYear, SMOnth, Gross, Basic, SpecialBasicNO, SpecialBasicAmount, NoticeBasicNo, NoticeBasicAmount, ServiceBasicNo, ServiceBasicAmount, FestivalBasicNo, FestivalBasicAmount, Cash, Requisition, IsCurrentSalary)"
                    Mysql = Mysql + " Values (" & SLNO & ", " & SYearO & ", '" & SMonthO & "', " & GrossO & ", " & BasicO & ", " & SpBN & ", " & SpBA & ", " & NBN & ", " & NBA & ", " & SBN & ", " & SBA & ", " & FBN & ", " & FBA & ", " & iCash & ", " & ERequsition & ", " & chkCurrSalary & ")"
                    MainComm.CommandText = Mysql
                    MainComm.Execute
                Next
            End With
        End If
    
        If flexDeduction.Rows > 1 Then
            With flexDeduction
                For i = 1 To .Rows - 1
                    .row = i:   iCash = 0
                    
                    .col = 0: DeductionName = .Text
                    .col = 1: DeductionAmount = .Text
                    .col = 2: STATUSWORKER = .Text
                    .col = 3: If Len(.Text) = 0 Then iCash = 0 Else iCash = CInt(.Text)
                   
                    Mysql = " Insert Into ResignationDeduct (SLNO, DeductionName, DeductionAmount, STATUSWORKER, CASH)"
                    Mysql = Mysql + " Values (" & SLNO & ", '" & DeductionName & "', " & DeductionAmount & ", " & STATUSWORKER & ", " & iCash & " )"
                    MainComm.CommandText = Mysql
                    MainComm.Execute
                Next
            End With
        End If
        If flexAddition.Rows > 1 Then
            With flexAddition
                For i = 1 To .Rows - 1
                    .row = i:   iCash = 0
                    
                    .col = 0: AdditionName = .Text
                    .col = 1: AdditionAmount = .Text
                    .col = 2: If Len(.Text) = 0 Then iCash = 0 Else iCash = CInt(.Text)
                   
                    Mysql = " Insert Into ResignationAdd (SLNO, AdditionName, AdditionAmount, Cash)"
                    Mysql = Mysql + " Values (" & SLNO & ", '" & AdditionName & "', " & AdditionAmount & ", " & iCash & " )"
                    MainComm.CommandText = Mysql
                    MainComm.Execute
                Next
            End With
        End If
    MainConn.CommitTrans
Exit Sub
x:
MainConn.RollbackTrans
MsgBox Err.Description, vbCritical, App.Title
End Sub

Public Function fncNewID() As String
    Dim tmprst As New Recordset
    Mysql = "Select isnull(Max(SLNO), 0)+1 as 'NewID' From ResignationMain"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    fncNewID = 1
    If tmprst.EOF = False And tmprst.BOF = False Then fncNewID = tmprst("NewID")
    
    Set tmprst = Nothing
End Function

Public Function fncFindID()
    Dim tmprst As New Recordset
    Mysql = "Select SLNO as 'FindID' From ResignationMain Where EmpCode= '" & Trim(cmbEmployeeCode.Text) & "' and comid = " & CompanyID
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    fncFindID = 0
    If tmprst.EOF = False And tmprst.BOF = False Then fncFindID = tmprst("FindID")
    
    Set tmprst = Nothing
End Function

Public Function fncDuplicateData() As Boolean
    fncDuplicateData = True
        Dim tmprst As New Recordset
        Mysql = "Select SLNO From ResignationMain Where EmpCode= '" & Trim(cmbEmployeeCode.Text) & "'"
        MainComm.CommandText = Mysql
        Set tmprst = MainComm.Execute
    
        If tmprst.EOF = False And tmprst.BOF = False Then
            MsgBox "Duplicate Entry.", vbCritical, App.Title
            cmbEmployeeCode.SetFocus
            Exit Function
        End If
        
        Set tmprst = Nothing
    fncDuplicateData = False
End Function

Public Sub prcDBToGrid()
On Local Error GoTo x
    Dim tmprst As New Recordset
    Dim tmprst2 As New Recordset
    
    flexWages.Rows = 1:    flexEL.Rows = 1:  flexOthers.Rows = 1:  flexDeduction.Rows = 1:  flexAddition.Rows = 1
    
    'WAGES Details
    Mysql = "Select SLNO, SYear, SMonth, Gross, Basic, AttDays, AttAmount, OTHours, OTAmount,AbsentDay,AbsAmount,PIBDays,PIBAmount, FoodSubDay, FoodSubAmount, AttBonus, OTHERS, Deduct, WAGESMonthly, Requisition, Cash, IsCurrentSalary from ResignationWAGES Where SLNO = " & Val(SLNO) & ""
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            With flexWages
                .Rows = .Rows + 1
                .row = .Rows - 1
                
                .col = 0: .Text = tmprst("SYear").Value
                .col = 1: .Text = tmprst("SMonth").Value
                .col = 2: .Text = tmprst("Gross").Value
                .col = 3: .Text = tmprst("AttDays").Value
                .col = 4: .Text = tmprst("AttAmount").Value
                .col = 5: .Text = tmprst("OTHours").Value
                .col = 6: .Text = tmprst("OTAmount").Value
                .col = 7: .Text = tmprst("AbsentDay").Value
                .col = 8: .Text = tmprst("AbsAmount").Value
                .col = 9: .Text = tmprst("PIBDays").Value
                .col = 10: .Text = tmprst("PIBAmount").Value
                .col = 11: .Text = tmprst("FoodSubDay").Value
                .col = 12: .Text = tmprst("FoodSubAmount").Value
                .col = 13: .Text = tmprst("AttBonus").Value
                .col = 14: .Text = tmprst("OTHERS").Value
                .col = 15: .Text = tmprst("AttAmount").Value + tmprst("OTAmount").Value + tmprst("AbsAmount").Value + tmprst("PIBAmount").Value + tmprst("FoodSubAmount").Value + tmprst("AttBonus").Value + tmprst("OTHERS").Value
                .col = 16: .Text = tmprst("Deduct").Value
                .col = 17: .Text = (tmprst("AttAmount").Value + tmprst("OTAmount") + tmprst("AbsAmount").Value + tmprst("PIBAmount").Value + tmprst("FoodSubAmount").Value + tmprst("AttBonus").Value + tmprst("OTHERS").Value) - tmprst("Deduct").Value
                .col = 18: .Text = tmprst("WAGESMonthly").Value
                .col = 19: .Text = tmprst("Basic").Value
                .col = 20: .Text = tmprst("Requisition").Value
                .col = 21: .Text = tmprst("Cash").Value
                .col = 22: .Text = tmprst("IsCurrentSalary").Value
            End With
        tmprst.MoveNext
        Loop
    End If
    
    'EL Details
    Mysql = "Select SLNO, SYear, SMOnth, Gross, Basic, Year, Days, Amount, Requisition, Cash, IsCurrentSalary from ResignationEL Where SLNO = " & Val(SLNO) & ""
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            With flexEL
                .Rows = .Rows + 1
                .row = .Rows - 1
                
                .col = 0: .Text = tmprst("SYear").Value
                .col = 1: .Text = tmprst("SMonth").Value
                .col = 2: .Text = tmprst("Basic").Value
                .col = 3: .Text = tmprst("Year").Value
                .col = 4: .Text = tmprst("Days").Value
                .col = 5: .Text = tmprst("Amount").Value
                .col = 6: .Text = tmprst("Gross").Value
                .col = 7: .Text = tmprst("Requisition").Value
                .col = 8: .Text = tmprst("Cash").Value
                .col = 9: .Text = tmprst("IsCurrentSalary").Value
            End With
        tmprst.MoveNext
        Loop
    End If
   
    'OTHERS Information
    Mysql = "Select SLNO, SYear, SMonth, Gross, Basic, SpecialBasicNo, SpecialBasicAmount, NoticeBasicNo, NoticeBasicAmount, ServiceBasicNo, ServiceBasicAmount, FestivalBasicNo, FestivalBasicAmount, Cash, Requisition, IsCurrentSalary from ResignationOTHERS Where SLNO = " & Val(SLNO) & " "
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            With flexOthers
                .Rows = .Rows + 1
                .row = .Rows - 1
 
                .col = 0: .Text = tmprst("SYear").Value
                .col = 1: .Text = tmprst("SMonth").Value
                .col = 2: .Text = tmprst("Basic").Value
                .col = 3: .Text = tmprst("SpecialBasicNo").Value
                .col = 4: .Text = tmprst("SpecialBasicAmount").Value
                .col = 5: .Text = tmprst("NoticeBasicNo").Value
                .col = 6: .Text = tmprst("NoticeBasicAmount").Value
                .col = 7: .Text = tmprst("ServiceBasicNo").Value
                .col = 8: .Text = tmprst("ServiceBasicAmount").Value
                .col = 9: .Text = tmprst("FestivalBasicNo").Value
                .col = 10: .Text = tmprst("FestivalBasicAmount").Value
                .col = 11: .Text = tmprst("Gross").Value
                .col = 12: .Text = tmprst("Requisition").Value
                .col = 13: .Text = tmprst("Cash").Value
                .col = 14: .Text = tmprst("IsCurrentSalary").Value
            End With
        tmprst.MoveNext
        Loop
    End If
    
    'DEDUCTION Details
    Mysql = "Select SLNO, DEDUCTIONNAME, DEDUCTIONAMOUNT, STATUSWORKER, Cash from ResignationDEDUCT Where SLNO = " & Val(SLNO) & ""
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            With flexDeduction
                .Rows = .Rows + 1
                .row = .Rows - 1
                
                .col = 0: .Text = tmprst("DEDUCTIONNAME").Value
                .col = 1: .Text = tmprst("DEDUCTIONAMOUNT").Value
                .col = 2: .Text = tmprst("STATUSWORKER").Value
                .col = 3: .Text = tmprst("Cash").Value
            End With
        tmprst.MoveNext
        Loop
    End If
    
    'Addition Details
    Mysql = "Select SLNO, ADDITIONNAME, ADDITIONAMOUNT, Cash from ResignationAdd Where SLNO = " & Val(SLNO) & ""
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            With flexAddition
                .Rows = .Rows + 1
                .row = .Rows - 1
                
                .col = 0: .Text = tmprst("ADDITIONNAME").Value
                .col = 1: .Text = tmprst("ADDITIONAMOUNT").Value
                .col = 2: .Text = tmprst("Cash").Value
            End With
        tmprst.MoveNext
        Loop
    End If
    
    
    Set tmprst = Nothing
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Public Sub prcClearControl(str As String)
    If str = "WAGES" Then
        txtWagesSYear.Text = ""
        cmbWagesSMonth.ListIndex = -1
        txtGrossSalary.Text = ""
        
        txtDaysAttend.Text = ""
        txtOTHours.Text = ""
        
        txtDaysAbsent.Text = ""
        txtAmountAbsent.Text = ""
        
        txtDaysPIV.Text = ""
        txtAmountPIV.Text = ""
        
        
        txtFoodSubDays.Text = ""
        
        txtAmountAttend.Text = ""
        txtOTAmount.Text = ""
        txtFoodSubAmount.Text = ""
        txtAttBonus.Text = ""
        txtOthers.Text = ""
        txtOthers.Tag = ""
        txtDeduct.Text = ""
        
        txtTotal.Text = ""
        txtNetAmount.Text = ""
        
        ChkWRequisition.Value = 0
        chkCashWages.Value = 0
        chkCurrentSalaryWages.Value = 0
    ElseIf str = "EL" Then
        txtELSYear.Text = ""
        cmbELSMonth.ListIndex = -1
        txtELBasicPay.Text = ""
        
        txtELYear.Text = ""
        txtELDay.Text = ""
        txtELAmount.Text = ""
        
        ChkERequisition.Value = 0
        chkCashEL.Value = 0
    ElseIf str = "OTHERS" Then
        txtOtherSYear.Text = ""
        cmbOtherSMonth.ListIndex = -1
        txtOtherBasicSalary.Text = ""
        
        txtSpecialBasicNo.Text = ""
        txtSpecialBasicAmount.Text = ""
        txtNoticeBasicNo.Text = ""
        txtNoticeBasicAmount.Text = ""
        txtServiceBasicNo.Text = ""
        txtServiceBasicAmount.Text = ""
        txtFestivalBasicNo.Text = ""
        txtFestivalAmount.Text = ""
        
        chkReqOthers.Value = 0
        chkCashOthers.Value = 0
        chkCurrentSalaryOthers.Value = 0
    ElseIf str = "DEDUCT" Then
        cmbDeductionName.Text = ""
        txtDeductionAmount.Text = ""
        
        chkWorker.Value = 0
        chkCashDeduct.Value = 0
    ElseIf str = "ADD" Then
        cmbAdditionName.Text = ""
        txtAdditionAmount.Text = ""
        
        chkCashAdd.Value = 0
    End If
End Sub

Public Sub prcBlank()
    txtName.Text = ""
    txtDesignation.Text = ""
    txtJoiningDate.Text = ""
    Check1.Value = 0
    optResignation.Value = True
    optTermination.Value = False
    optDeath.Value = False
    
    SLNO = 0
    txtResignationDate.Text = ""
    txtBRNo.Text = ""
    txtBRDate.Text = ""
    'txtHRDMemoNo.Text = ""
    txtHRDMemoDate.Text = ""
    txtRemarks.Text = ""
    
    txtLess.Text = ""
    txtLessDetails.Text = ""
End Sub

Public Function fncBRNO(str As String)
    Dim tmprst As New Recordset
    If str = "R" Then
        Mysql = "SELECT 'Resignation - ' + Cast( isnull(Max( Cast( Substring(BRNO, Charindex('-', BRNO) + 1, 20) AS Int )), 0) + 1  as Varchar(5)) AS 'NewID' FROM ResignationMain where Comid = " & CompanyID & " and Status = 0 "
    ElseIf str = "T" Then
        Mysql = "SELECT 'Termination - ' + Cast( isnull(Max( Cast( Substring(BRNO, Charindex('-', BRNO) + 1, 20) AS Int )), 0) + 1  as Varchar(5)) AS 'NewID' FROM ResignationMain where Comid = " & CompanyID & " and Status = 1 "
    ElseIf str = "D" Then
        Mysql = "SELECT 'Death - ' + Cast( isnull(Max( Cast( Substring(BRNO, Charindex('-', BRNO) + 1, 20) AS Int )), 0) + 1  as Varchar(5)) AS 'NewID' FROM ResignationMain where Comid = " & CompanyID & " and Status = 2 "
    ElseIf str = "E" Then
        Mysql = "SELECT 'Retrenchment - ' + Cast( isnull(Max( Cast( Substring(BRNO, Charindex('-', BRNO) + 1, 20) AS Int )), 0) + 1  as Varchar(5)) AS 'NewID' FROM ResignationMain where Comid = " & CompanyID & " and Status = 3"
    ElseIf str = "S" Then
        Mysql = "SELECT 'Subsistence - ' + Cast( isnull(Max( Cast( Substring(BRNO, Charindex('-', BRNO) + 1, 20) AS Int )), 0) + 1  as Varchar(5)) AS 'NewID' FROM ResignationMain where Comid = " & CompanyID & " and Status = 4"
    ElseIf str = "M" Then
        Mysql = "SELECT 'Dismiss - ' + Cast( isnull(Max( Cast( Substring(BRNO, Charindex('-', BRNO) + 1, 20) AS Int )), 0) + 1  as Varchar(5)) AS 'NewID' FROM ResignationMain where Comid = " & CompanyID & " and Status = 5"
    End If
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    fncBRNO = ""
    If tmprst.EOF = False And tmprst.BOF = False Then fncBRNO = tmprst.Fields("NewID")
    
    Set tmprst = Nothing
End Function

Public Sub prcDataCollect()

Dim tmprst As New Recordset

SLNO = 0
StrRecord = "SELECT MonthID FROM New_Month_Name WHERE ((MonthName='" & cmbWagesSMonth.Text & "') AND (YearName='" & txtWagesSYear.Text & "'));"
tmprst.Open StrRecord, MainConn, adOpenStatic
If tmprst.EOF = False And tmprst.BOF = False Then
  If tmprst![monthid] > 44 Then SLNO = 1
End If
tmprst.Close

DAbsAmount = 0
DAbsAmount2 = 0
    'Mysql = "Select S.RatePay, S.AttenDays, S.WEarned - S.AbsAmount As 'AttenAmount', S.OTHours, S.OTPay, S.FoodDays, S.FoodPay, S.AttenBonus, S.FoodAllow + S.OTHERSE AS 'OTHERSAdd', S.TransportD + S.Subs + S.Loan + S.Interest + S.OTHERSD AS 'OTHERSD' from Salary_And_WAGES AS S Inner Join  where ComID = " & Val(CompanyID) & " and EmployeeCode = '" & Trim(cmbEmployeeCode.Text) & "' and Month = '" & Trim(cmbWAGESSMonth) & "' and Year='" & Trim(txtWAGESSYear.Text) & "'"
    If chkJun16.Value = 1 Then
      Mysql = "Select S.RatePay, S.AttenDays, S.WEarned As 'AttenAmount', S.AbsentDay,S.AbsAmount,S.PIB_Days,S.PIB, S.OTHours + isnull(O.OTHours, 0) As 'OTHours', S.OTPay + isnull(O.OTPay, 0) AS 'OTPay', S.FoodDays + Isnull(O.FoodDays, 0) as 'FoodDays', S.FoodPay + isnull(O.FoodPay, 0) AS 'FoodPay', S.AttenBonus, S.FoodAllow + isnull(O.FoodAllow, 0)+ S.OTHERSE + isnull(O.OTHERSE, 0) AS 'OTHERSAdd', S.TransportD + S.Subs + S.Loan + S.Interest + S.OTHERSD + Isnull(O.OTHERSD, 0) AS 'OTHERSD', S.NetPayTK + Isnull(O.NetPayTK,0) As 'NetPay', S.FracPay+isnull(O.FracPayOT,0)  as FracAmount, S.FracPayD+isnull(O.FracPayOTD,0)  as FracAmountD, S.Paid, S.TransAllow, S.DinnerAllow, S.Stamp,S.TransPay " _
            + " from Salary_And_WAGES_June16 AS S Left Outer Join  OverTime_Entry AS O On O.DeptName = S.DeptName and O.SubDeptName = S.SubDeptName and O.EmployeeCode = S.EmployeeCode and O.Month = S.Month and O.Year = S.Year and O.Comid = S.ComID where S.ComID = " & Val(CompanyID) & " and S.EmployeeCode = '" & Trim(cmbEmployeeCode.Text) & "' and S.Month = '" & Trim(cmbWagesSMonth) & "' and S.Year='" & Trim(txtWagesSYear.Text) & "'"
    Else
      Mysql = "Select S.RatePay, S.AttenDays, S.WEarned As 'AttenAmount', S.AbsentDay,S.AbsAmount,S.PIB_Days,S.PIB, S.OTHours + isnull(O.OTHours, 0) As 'OTHours', S.OTPay + isnull(O.OTPay, 0) AS 'OTPay', S.FoodDays + Isnull(O.FoodDays, 0) as 'FoodDays', S.FoodPay + isnull(O.FoodPay, 0) AS 'FoodPay', S.AttenBonus, S.FoodAllow + isnull(O.FoodAllow, 0)+ S.OTHERSE + isnull(O.OTHERSE, 0) AS 'OTHERSAdd', S.TransportD + S.Subs + S.Loan + S.Interest + S.OTHERSD + Isnull(O.OTHERSD, 0) AS 'OTHERSD', S.NetPayTK + Isnull(O.NetPayTK,0) As 'NetPay', S.FracPay+isnull(O.FracPayOT,0)  as FracAmount, S.FracPayD+isnull(O.FracPayOTD,0)  as FracAmountD, S.Paid, S.TransAllow, S.DinnerAllow, S.Stamp,S.TransPay " _
            + " from Salary_And_WAGES AS S Left Outer Join  OverTime_Entry AS O On O.DeptName = S.DeptName and O.SubDeptName = S.SubDeptName and O.EmployeeCode = S.EmployeeCode and O.Month = S.Month and O.Year = S.Year and O.Comid = S.ComID where S.ComID = " & Val(CompanyID) & " and S.EmployeeCode = '" & Trim(cmbEmployeeCode.Text) & "' and S.Month = '" & Trim(cmbWagesSMonth) & "' and S.Year='" & Trim(txtWagesSYear.Text) & "'"
    End If
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute

    If tmprst.EOF = False And tmprst.BOF = False Then
        If tmprst("PAID") = True Then
            MsgBox "Salary already paid.", vbInformation, App.Title
            Call prcAddAutoClear
            Exit Sub
        End If
     
        txtGrossSalary.Text = tmprst("RatePay").Value
        txtDaysAttend.Text = tmprst("Attendays").Value
        txtAmountAttend.Text = tmprst("AttenAmount").Value
        txtOTHours.Text = tmprst("OTHours").Value
        txtOTAmount.Text = tmprst("OTPay").Value
        
        txtDaysAbsent = tmprst("AbsentDay").Value
        txtAmountAbsent = tmprst("AbsAmount").Value
        
        txtDaysPIV = tmprst("PIB_Days").Value
        txtAmountPIV = tmprst("PIB").Value
        
        txtFoodSubDays.Text = tmprst("FoodDays").Value
        txtFoodSubAmount.Text = tmprst("FoodPay").Value
        txtAttBonus.Text = tmprst("AttenBonus").Value
        
''        If SLNO = 0 Then
''          txtOthers.Text = tmprst("OTHERSAdd") + tmprst("FracAmount") + tmprst("TransAllow") + tmprst("DinnerAllow") + tmprst("TransPay")
''          ''txtOthers.Text = tmprst("OTHERSAdd") + tmprst("TransAllow") + tmprst("DinnerAllow") + tmprst("TransPay")
''          txtOthers.Tag = "0.00"
''        Else
''          txtOthers.Text = tmprst("OTHERSAdd") + tmprst("FracAmount") + tmprst("TransAllow") + tmprst("DinnerAllow") + tmprst("TransPay")
''          txtOthers.Tag = tmprst("FracAmount")
''        End If
        
        txtOthers.Text = tmprst("OTHERSAdd") + tmprst("FracAmount") + tmprst("TransAllow") + tmprst("DinnerAllow") + tmprst("TransPay")
        
        If SLNO = 0 Then txtOthers.Tag = "0.00" Else txtOthers.Tag = tmprst("FracAmount")
        
        txtTotal.Text = tmprst("AttenAmount") + tmprst("OTPay") + tmprst("FoodPay") + tmprst("AttenBonus") + tmprst("OTHERSAdd") + tmprst("TransAllow") + tmprst("DinnerAllow") + txtAmountAbsent + txtAmountPIV + tmprst("TransPay") + tmprst("FracAmount")
        
        If SLNO = 0 Then
          txtDeduct.Text = tmprst("OTHERSD") + tmprst("FRACAMOUNTD") + tmprst("Stamp")
        Else
          txtDeduct.Text = tmprst("OTHERSD") + tmprst("Stamp")
        End If
        
        txtDeduct.Text = tmprst("OTHERSD") + tmprst("FRACAMOUNTD") + tmprst("Stamp")
        txtNetAmount.Text = txtTotal.Text - txtDeduct.Text
    Else
        Call prcAddAutoClear
    End If
Set tmprst = Nothing
SLNO = 0
End Sub

Public Sub prcLoadFraction()
Dim tmprst As New Recordset
    'Mysql = "Select S.RatePay, S.AttenDays, S.WEarned - S.AbsAmount As 'AttenAmount', S.OTHours, S.OTPay, S.FoodDays, S.FoodPay, S.AttenBonus, S.FoodAllow + S.OTHERSE AS 'OTHERSAdd', S.TransportD + S.Subs + S.Loan + S.Interest + S.OTHERSD AS 'OTHERSD' from Salary_And_WAGES AS S Inner Join  where ComID = " & Val(CompanyID) & " and EmployeeCode = '" & Trim(cmbEmployeeCode.Text) & "' and Month = '" & Trim(cmbWAGESSMonth) & "' and Year='" & Trim(txtWAGESSYear.Text) & "'"
    Mysql = "Select FracPay, FracPayOT from Employee_Information where ComID = " & Val(CompanyID) & " and S.EmployeeCode = '" & Trim(cmbEmployeeCode.Text) & "'"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute

    If tmprst.EOF = False And tmprst.BOF = False Then
        txtFractionSalary.Text = tmprst("FracPay")
        txtFractionOT.Text = tmprst("FracPayOT")
    End If
Set tmprst = Nothing
End Sub
Public Sub prcAddAutoClear()
    txtDaysAttend.Text = "0.00"
    txtOTHours.Text = "0.00"
    txtFoodSubDays.Text = "0.00"
    
    txtAmountAttend.Text = "0.00"
    txtOTAmount.Text = "0.00"
    
     txtDaysAbsent.Text = "0.00"
     txtAmountAbsent.Text = "0.00"
     
     txtDaysPIV.Text = "0.00"
     txtAmountPIV.Text = "0.00"
     
    txtFoodSubAmount.Text = "0.00"
    txtAttBonus.Text = "0.00"
    txtOthers.Text = "0.00"
    txtOthers.Tag = "0.00"
    txtDeduct.Text = "0.00"
    
    txtTotal.Text = "0.00"
    txtNetAmount.Text = "0.00"
End Sub

Public Sub prcAddAutoClearEL()
    txtELSYear.Text = ""
    cmbELSMonth.ListIndex = -1
    txtELBasicPay.Text = "0.00"

    txtELDay.Text = "0"
    txtELAmount.Text = "0.00"
End Sub


Private Sub SHOWREPORT_NEW()
    If Len(Trim(cmbDepartment.Text)) = 0 Then
        MsgBox "You should provide Department.", vbCritical, App.Title
        cmbDepartment.SetFocus
        Exit Sub
    End If

    If Len(Trim(cmbSubDepartment.Text)) = 0 Then
        MsgBox "You should provide Sub Department.", vbCritical, App.Title
        cmbSubDepartment.SetFocus
        Exit Sub
    End If
    
    If Len(Trim(cmbEmployeeCode.Text)) = 0 Then
        MsgBox "You should provide Employee Code.", vbCritical, App.Title
        cmbEmployeeCode.SetFocus
        Exit Sub
    End If
End Sub

Private Sub prcAddDucductionName(cmb As ComboBox)
    Dim tmprst As New Recordset
    Mysql = "Select distinct DeductionName from ResignationDeduct "
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmb.Clear
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmb.AddItem tmprst.Fields(0).Value
        tmprst.MoveNext
        Loop
    End If
    Set tmprst = Nothing
End Sub

Private Sub prcAddAdditionName(cmb As ComboBox)
    Dim tmprst As New Recordset
    Mysql = "Select distinct AdditionName from ResignationAdd "
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmb.Clear
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmb.AddItem tmprst.Fields(0).Value
        tmprst.MoveNext
        Loop
    End If
    Set tmprst = Nothing
End Sub

Private Sub prcCheckPaid()
    If Len(cmbEmployeeCode.Text) = 0 Then Exit Sub
    
    Mysql = "Select Status From ResignationMain Where Comid = " & CompanyID & " and EmpCode = '" & cmbEmployeeCode.Text & "'"
    MainComm.CommandText = Mysql
    Set r = MainComm.Execute
    
    cmdSave.Enabled = True
    cmdDelete.Enabled = True
    If r.EOF = False And r.BOF = False Then
        cmdSave.Enabled = False
        cmdDelete.Enabled = False
    End If
End Sub

Private Sub prcCurrentSalary(str As String)
    If Len(cmbEmployeeCode.Text) = 0 Then Exit Sub
    Dim CurrGross As Double, CurrBasic As Double
    
    CurrGross = 0:      CurrBasic = 0
    
    Mysql = "Select CurrRate, Wstatus From Employee_Information where COMID = " & CompanyID & " AND  Employeecode = '" & cmbEmployeeCode.Text & "'"
    MainComm.CommandText = Mysql
    Set r = MainComm.Execute
    
    If r.EOF = False And r.BOF = False Then
        CurrGross = FormatNumber(r("currRate").Value, 2)
        If r("Wstatus").Value = "F" Then
            CurrBasic = FormatNumber(Round(r("currRate").Value * 0.6, 0), 2)
        ElseIf r("Wstatus").Value = "W" Then
            CurrBasic = CInt(((CurrGross - VW_rateMedical) * VW_rateBasic))
        Else
            CurrBasic = FormatNumber(r("currRate").Value, 2)
        End If
    End If
        
    If str = "WAGES" Then
        txtGrossSalary.Text = FormatNumber(CurrGross, 2)
        txtGrossSalary.Tag = FormatNumber(CurrBasic, 2)
    ElseIf str = "EL" Then
        If cmbEmployeeCode.Tag = "W" Or cmbEmployeeCode.Tag = "F" Then
            txtELBasicPay.Text = FormatNumber(CurrBasic, 2)
            txtELBasicPay.Tag = FormatNumber(CurrGross, 2)
        Else
            txtELBasicPay.Tag = FormatNumber(CurrGross, 2)
            txtELBasicPay.Text = FormatNumber(CurrBasic, 2)
        End If
    ElseIf str = "OTHERS" Then
        txtOtherBasicSalary.Text = FormatNumber(CurrBasic, 2)
        txtOtherBasicSalary.Tag = FormatNumber(CurrGross, 2)
    End If
End Sub

Private Sub prcDataCollectEL()
Dim tmprst As New Recordset
    Mysql = "Select Year AS ELYear, Month AS ELMonth, GrossSalary, ELDay, NetAmount, Paid From Emp_el_Payment " & _
        " Where Year = " & txtELYear.Text & " and Dept = '" & cmbDepartment.Text & "' and SubDept = '" & cmbSubDepartment.Text & "' and EmpCode = '" & cmbEmployeeCode.Text & "'"

    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute

    If tmprst.EOF = False And tmprst.BOF = False Then
        If tmprst("PAID") = True Then
            MsgBox "EL Already Paid.", vbInformation, App.Title
            Call prcAddAutoClearEL
            Exit Sub
        End If
        
        txtELSYear.Text = tmprst("ELYear").Value
        cmbELSMonth.Text = tmprst("ELMonth").Value
        txtELBasicPay.Text = tmprst("GrossSalary").Value
        txtELDay.Text = tmprst("ELDay").Value
        txtELAmount.Text = tmprst("NetAmount").Value
    Else
        Call prcAddAutoClearEL
    End If
Set tmprst = Nothing
End Sub
