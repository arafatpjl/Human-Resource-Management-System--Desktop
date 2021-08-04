VERSION 5.00
Begin VB.Form frmEditLeftWorkerPay 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8515
   ClientLeft      =   2041
   ClientTop       =   2431
   ClientWidth     =   7436
   ControlBox      =   0   'False
   Icon            =   "frmEditLeftWorkerPay.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8515
   ScaleWidth      =   7436
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame5 
      Height          =   585
      Left            =   3744
      TabIndex        =   54
      Top             =   960
      Width           =   3380
      Begin VB.CheckBox chkJun16 
         Caption         =   "June 16"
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
         Left            =   2392
         TabIndex        =   61
         Top             =   240
         Width           =   962
      End
      Begin VB.CheckBox ChkLeft 
         Caption         =   "Left Employee "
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
         Left            =   858
         TabIndex        =   58
         Top             =   240
         Width           =   1482
      End
      Begin VB.CheckBox chkPaid 
         Caption         =   "Paid"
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
         Left            =   130
         TabIndex        =   55
         Top             =   240
         Width           =   675
      End
   End
   Begin VB.Frame Frame4 
      Height          =   3015
      Left            =   270
      TabIndex        =   37
      Top             =   1560
      Width           =   6855
      Begin VB.ComboBox cboPayDate 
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
         Left            =   2610
         Style           =   2  'Dropdown List
         TabIndex        =   0
         ToolTipText     =   "Select Date of Payment"
         Top             =   240
         Width           =   2025
      End
      Begin VB.TextBox txtDept 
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
         Left            =   2610
         Locked          =   -1  'True
         TabIndex        =   3
         ToolTipText     =   "Department"
         Top             =   1410
         Width           =   3375
      End
      Begin VB.TextBox txtSubDept 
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
         Left            =   2610
         Locked          =   -1  'True
         TabIndex        =   4
         ToolTipText     =   "Sub Department"
         Top             =   1800
         Width           =   3375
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
         Left            =   2610
         Locked          =   -1  'True
         TabIndex        =   2
         ToolTipText     =   "Employee Name"
         Top             =   1020
         Width           =   3375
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
         Left            =   2610
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         ToolTipText     =   "Select Employee Code No."
         Top             =   630
         Width           =   3375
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
         Left            =   2610
         MaxLength       =   4
         TabIndex        =   5
         Top             =   2190
         Width           =   885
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
         Left            =   3570
         Style           =   2  'Dropdown List
         TabIndex        =   6
         ToolTipText     =   "Select Name of Month"
         Top             =   2190
         Width           =   2415
      End
      Begin VB.TextBox txtDate 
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
         Left            =   2610
         TabIndex        =   7
         Top             =   2580
         Width           =   2085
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
         Left            =   960
         TabIndex        =   51
         Top             =   1410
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
         Left            =   2370
         TabIndex        =   50
         Top             =   1410
         Width           =   255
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   2370
         TabIndex        =   49
         Top             =   1800
         Width           =   255
      End
      Begin VB.Label Label59 
         Caption         =   "Section"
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
         Left            =   960
         TabIndex        =   48
         Top             =   1800
         Width           =   1425
      End
      Begin VB.Label Label27 
         Caption         =   "Payment Date"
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
         Left            =   960
         TabIndex        =   47
         Top             =   240
         Width           =   1335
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
         Index           =   18
         Left            =   2370
         TabIndex        =   46
         Top             =   240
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
         Left            =   960
         TabIndex        =   45
         Top             =   1020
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
         Left            =   2370
         TabIndex        =   44
         Top             =   1020
         Width           =   255
      End
      Begin VB.Label lblFrom1 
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
         Left            =   2370
         TabIndex        =   43
         Top             =   630
         Width           =   255
      End
      Begin VB.Label lblFrom 
         Caption         =   "Emp Code"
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
         TabIndex        =   42
         Top             =   630
         Width           =   1095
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
         Left            =   2370
         TabIndex        =   41
         Top             =   2190
         Width           =   255
      End
      Begin VB.Label Label29 
         Caption         =   "Drawing Month"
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
         Left            =   960
         TabIndex        =   40
         Top             =   2190
         Width           =   1335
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
         Index           =   3
         Left            =   2370
         TabIndex        =   39
         Top             =   2580
         Width           =   255
      End
      Begin VB.Label Label3 
         Caption         =   "New Pay Date"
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
         Left            =   960
         TabIndex        =   38
         Top             =   2580
         Width           =   1335
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Addition"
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
      Height          =   1695
      Left            =   270
      TabIndex        =   35
      Top             =   4560
      Width           =   6855
      Begin VB.CheckBox chkFracD 
         Caption         =   "Add Last Month Fraction Deduction"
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
         Left            =   120
         TabIndex        =   60
         Top             =   1380
         Width           =   3915
      End
      Begin VB.TextBox txtoth 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Left            =   1080
         TabIndex        =   16
         Top             =   960
         Width           =   1785
      End
      Begin VB.CheckBox chkSalary 
         Caption         =   "Salary"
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
         Left            =   120
         TabIndex        =   12
         Top             =   600
         Width           =   855
      End
      Begin VB.CheckBox chkOT 
         Caption         =   "OT"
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
         Left            =   3600
         TabIndex        =   10
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox txtEmpSalary 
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
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   600
         Width           =   1785
      End
      Begin VB.TextBox txtEmpOT 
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
         Left            =   4800
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   240
         Width           =   1935
      End
      Begin VB.CheckBox chkBonus 
         Caption         =   "Bonus"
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
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox txtBonus 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   240
         Width           =   1785
      End
      Begin VB.CheckBox chkEL 
         Caption         =   "EL Year  "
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
         Left            =   3600
         TabIndex        =   14
         Top             =   600
         Width           =   1065
      End
      Begin VB.TextBox txtEL 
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
         Left            =   4800
         Locked          =   -1  'True
         TabIndex        =   17
         Top             =   960
         Width           =   1935
      End
      Begin VB.TextBox Text1 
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
         Left            =   4800
         MaxLength       =   4
         TabIndex        =   15
         Top             =   600
         Width           =   1935
      End
      Begin VB.Label Label10 
         Caption         =   "Other"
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
         TabIndex        =   59
         Top             =   960
         Width           =   735
      End
      Begin VB.Line Line5 
         X1              =   3240
         X2              =   3240
         Y1              =   180
         Y2              =   1290
      End
      Begin VB.Line Line4 
         X1              =   3120
         X2              =   3120
         Y1              =   180
         Y2              =   1290
      End
      Begin VB.Label Label6 
         Caption         =   "EL Amount"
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
         Left            =   3600
         TabIndex        =   36
         Top             =   960
         Width           =   1065
      End
   End
   Begin VB.CommandButton cmdDelete 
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
      Left            =   4320
      TabIndex        =   24
      Top             =   7920
      Width           =   1365
   End
   Begin VB.Frame Frame1 
      Caption         =   "Deduction"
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
      Height          =   1425
      Left            =   270
      TabIndex        =   25
      Top             =   6240
      Width           =   6855
      Begin VB.TextBox txtOthersD 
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
         Left            =   5130
         TabIndex        =   21
         Top             =   510
         Width           =   1395
      End
      Begin VB.CheckBox chkDedPaid 
         Caption         =   "Deduction after Paid"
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
         Left            =   120
         TabIndex        =   29
         Top             =   1080
         Width           =   2895
      End
      Begin VB.TextBox txtNoticePay 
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
         Left            =   3570
         TabIndex        =   20
         Top             =   510
         Width           =   1515
      End
      Begin VB.TextBox txtUniform 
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
         Left            =   1950
         TabIndex        =   19
         Top             =   510
         Width           =   1575
      End
      Begin VB.TextBox txtIDCard 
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
         Left            =   420
         TabIndex        =   18
         Top             =   510
         Width           =   1485
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   6840
         Y1              =   960
         Y2              =   960
      End
      Begin VB.Label Label5 
         Caption         =   "Others :"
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
         Left            =   5130
         TabIndex        =   33
         Top             =   240
         Width           =   795
      End
      Begin VB.Label Label2 
         Caption         =   "Notice Pay :"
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
         Left            =   3570
         TabIndex        =   28
         Top             =   270
         Width           =   1005
      End
      Begin VB.Label Label1 
         Caption         =   "Uniform :"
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
         Left            =   1980
         TabIndex        =   27
         Top             =   270
         Width           =   795
      End
      Begin VB.Label Label52 
         Caption         =   "Fraction Add : "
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
         Left            =   420
         TabIndex        =   26
         Top             =   270
         Width           =   1245
      End
   End
   Begin VB.CommandButton cmdClose 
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
      Left            =   5760
      TabIndex        =   23
      Top             =   7920
      Width           =   1365
   End
   Begin VB.CommandButton cmdUpdate 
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
      Left            =   2880
      TabIndex        =   22
      Top             =   7920
      Width           =   1365
   End
   Begin VB.Frame Frame2 
      Height          =   585
      Left            =   270
      TabIndex        =   30
      Top             =   960
      Width           =   3495
      Begin VB.OptionButton optPkt 
         Caption         =   "Packet"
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
         Left            =   1560
         TabIndex        =   32
         Top             =   240
         Width           =   885
      End
      Begin VB.OptionButton optCash 
         Caption         =   "Cash"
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
         Left            =   2520
         TabIndex        =   31
         Top             =   240
         Width           =   705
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
         Index           =   4
         Left            =   1200
         TabIndex        =   53
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label4 
         Caption         =   "Mode of Pay"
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
         TabIndex        =   52
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Edit Left / Absent Payment"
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
      Left            =   300
      TabIndex        =   57
      Top             =   240
      Width           =   6615
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   7440
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   855
      Left            =   0
      TabIndex        =   34
      Top             =   7680
      Width           =   7455
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   56
      Top             =   0
      Width           =   7455
   End
End
Attribute VB_Name = "frmEditLeftWorkerPay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Dim chkLeft1 As Integer
Private Sub cboMonthName_Click()
    If Len(TxtYear) = 0 Or Len(cboMonthName) = 0 Then Exit Sub
    
    chkSalary.Value = 0
    chkOT.Value = 0
    chkBonus.Value = 0
    chkEL.Value = 0
    chkPaid.Value = 0
    chkFracD.Value = 0
    chkBonus.Enabled = False
    txtBonus.Enabled = False
    txtEL.Enabled = False
    txtEL.Enabled = False
    txtBonus.Text = "0.00"
    txtEL.Text = "0.00"
    txtIDCard.Text = "0.00"
    txtUniform.Text = "0.00"
    txtNoticePay.Text = "0.00"
    txtOthersD.Text = "0.00"

    Set r = New ADODB.Recordset
        If chkJun16.Value = 1 Then
          StrRecord = "SELECT NetPayTK,FracPay FROM Salary_And_Wages_June16 WHERE ((EmployeeCode='" & cboEmpCode.Text & "')" _
                    & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
        Else
          StrRecord = "SELECT NetPayTK,FracPay FROM Salary_And_Wages WHERE ((EmployeeCode='" & cboEmpCode.Text & "')" _
                    & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
        End If
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
          txtEmpSalary.Text = Format(r![NetPayTK], "##0.00")
          txtIDCard.Text = Format(r![FracPay], "##0.00")
        Else
          txtEmpSalary.Text = "0.00"
        End If
        r.Close
          
        StrRecord = "SELECT MonthID FROM New_Month_Name WHERE ((MonthName='" & cboMonthName.Text & "') AND (YearName='" & TxtYear.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
          If r![monthid] > 45 Then txtIDCard.Text = "0.00"
        End If
        r.Close
        
        StrRecord = "SELECT NetPayTK FROM Overtime_Entry WHERE ((EmployeeCode='" & cboEmpCode.Text & "')" _
                  & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then txtEmpOT.Text = Format(r![NetPayTK], "##0.00") Else txtEmpOT.Text = "0.00"
        r.Close
        
        StrRecord = "SELECT Basic FROM Bonus_Entry WHERE ((EmployeeCode='" & cboEmpCode.Text & "')" _
                  & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            chkBonus.Enabled = True
            txtBonus.Enabled = True
            txtBonus.Text = Format(r![BASIC], "##0.00")
        End If
        r.Close
        
        StrRecord = "SELECT (NetAmount + Stamp) As NetAmount FROM Emp_EL_Payment WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ") AND (Year='" & TxtYear.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            chkEL.Enabled = True
            txtEL.Enabled = True
            txtEL.Text = Format(r![NetAmount], "##0.00")
        End If
        r.Close
        
        StrRecord = "SELECT PayDate,Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD FROM Left_Absent_Payment WHERE ((EmpCode='" & cboEmpCode.Text & "')" _
                  & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            txtDate.Text = Format(r![PayDate], cnstDtFrmtD)
            If r![Salary] = True Then chkSalary.Value = 1
            If r![OT] = True Then chkOT.Value = 1
            If r![Bonus] = True Then chkBonus.Value = 1
            If r![ELPay] = True Then chkEL.Value = 1
            If r![AddFracD] = True Then chkFracD.Value = 1
            txtIDCard.Text = Format(r![IDCardD], "##0.00")
            txtUniform.Text = Format(r![UniformD], "##0.00")
            txtNoticePay.Text = Format(r![NoticePayD], "##0.00")
            txtOthersD.Text = Format(r![OthersD], "##0.00")
        Else
            MsgBox "Record not found", vbInformation, cnstMsgInfo
        End If
        r.Close
    Set r = Nothing
End Sub
Private Sub cboPayDate_Click()
    If Len(cboPayDate) = 0 Then Exit Sub
    Dim strPayDate As String
    strPayDate = Format(cboPayDate.Text, cnstDtFrmtD)
    Set r = New ADODB.Recordset
        If optCash.Value = True Then
            StrRecord = "SELECT EmpCode FROM Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "') AND (CashPay='Y')) GROUP BY EmpCode;"
        Else
            StrRecord = "SELECT EmpCode FROM Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "') AND (CashPay='N')) GROUP BY EmpCode;"
        End If
        r.Open StrRecord, MainConn, adOpenStatic
        cboEmpCode.Clear
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                cboEmpCode.AddItem r![empcode]
                r.MoveNext
            Loop
        End If
        r.Close
    Set r = Nothing
End Sub
Private Sub chkEL_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmdDelete_Click()

       If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
       End If

    If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
    
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    DeleteRow = 1
    MainConn.BeginTrans
    If chkSalary.Value = 1 Then
      If chkJun16.Value = 1 Then
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages_June16 SET Paid=0 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "')" _
              & " AND (Month ='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1));"
      Else
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET Paid=0 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "')" _
              & " AND (Month ='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1));"
      End If
      MainComm.Execute
    End If
    If chkOT.Value = 1 Then
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Overtime_Entry SET Paid=0 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "')" _
              & " AND (Month ='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1));"
        MainComm.Execute
    End If
    If chkBonus.Value = 1 Then
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET Paid=0 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "')" _
              & " AND (Month ='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1));"
        MainComm.Execute
    End If
    If chkEL.Value = 1 Then
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_EL_Payment SET Paid=0 WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
              & " AND (Year='" & TxtYear.Text & "') AND (Paid=1));"
        MainComm.Execute
    End If
    MainComm.CommandText = "SET NOCOUNT ON Insert Into Left_Absent_Payment_DelEdit Select ComID,EmpCode,[Month],[Year],Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD,DeptName,SubDeptName,PayDate,CashPay,Absent,Othadd," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() FROM Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
          & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtD) & "'));"
    MainComm.Execute
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
          & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtD) & "'));"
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
    
    cboMonthName.ListIndex = -1
    chkSalary.Value = 0
    chkOT.Value = 0
    chkBonus.Value = 0
    chkEL.Value = 0
    chkFracD.Value = 0
    chkPaid.Value = 0
    txtIDCard.Text = "0.00"
    txtUniform.Text = "0.00"
    txtNoticePay.Text = "0.00"
    txtOthersD.Text = "0.00"
    cboEmpCode.SetFocus
    Screen.MousePointer = vbDefault
End Sub

Private Sub optCash_Click()
    cboPayDate.Clear
    Set r = New ADODB.Recordset
        If optCash.Value = True Then
            StrRecord = "SELECT PayDate FROM Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (Year(PayDate)='" & PeriodYear & "') AND (CashPay='Y')) GROUP BY PayDate ORDER BY PayDate;"
        Else
            StrRecord = "SELECT PayDate FROM Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (Year(PayDate)='" & PeriodYear & "') AND (CashPay='N')) GROUP BY PayDate ORDER BY PayDate;"
        End If
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                cboPayDate.AddItem Format(r![PayDate], "DD-MMM-YYYY")
                r.MoveNext
            Loop
        End If
        r.Close
    Set r = Nothing
End Sub
Private Sub optPkt_Click()
    optCash_Click
End Sub
Private Sub txtDate_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtDate_KeyPress(KeyAscii As Integer)
    DateFunc KeyAscii
End Sub
Private Sub txtDate_LostFocus()
    If Len(txtDate) = 0 Then Exit Sub
    txtDate.Text = FormatDate(txtDate)
End Sub
Private Sub txtDept_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboEmpCode_Click()

    
    If Len(cboEmpCode) = 0 Then Exit Sub
    Set r = New ADODB.Recordset
        StrRecord = "SELECT Name,Department,Section FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            txtEmpName.Text = r![Name]
            txtDept.Text = r![Department]
            txtSubDept.Text = r![Section]
             
        End If
        r.Close
        
        Dim strPayDate As String
        strPayDate = Format(cboPayDate.Text, cnstDtFrmtQ)
        
        StrRecord = "SELECT Month,Absent,Othadd FROM Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "') AND (EmpCode='" & cboEmpCode.Text & "')) GROUP BY Month,absent,Othadd ;"
        r.Open StrRecord, MainConn, adOpenStatic
        cboMonthName.Clear
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                cboMonthName.AddItem r![Month]
                txtOth.Text = r![Othadd]
                
                If r![Absent] = 1 Then
                chkLeft.Value = 1
                chkLeft1 = 1
               
                Else
                chkLeft.Value = 0
                chkLeft1 = 0
                End If
                r.MoveNext
            Loop
        End If
        r.Close
    Set r = Nothing
    
    txtEmpSalary.Text = ""
    txtEmpOT.Text = ""
    txtBonus.Text = ""
    txtEL.Text = ""
    txtDate.Text = ""
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtOthersD_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtOthersD_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtOthersD_LostFocus()
    If Len(txtOthersD) = 0 Then txtOthersD.Text = "0.00"
End Sub
Private Sub txtSubDept_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub chkOT_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub chkSalary_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cmdClose_Click()
    If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    Unload Me
End Sub
Private Sub cmdUpdate_Click()
Dim bytSalary As Byte, bytOT As Byte, bytBonus As Byte, bytEL As Byte, bytFracD As Byte, strPayDate As String
        DeleteRow = 2
        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
If chkLeft.Value = chkLeft1 Then


    If Len(cboPayDate) = 0 Then
        MsgBox "Select Payment Date", vbInformation, cnstMsgInfo
        cboPayDate.SetFocus
        Exit Sub
    End If
    If Len(txtDate) = 0 Then txtDate.Text = cboPayDate.Text
    
    If chkPaid.Value = 0 Then
        If Len(TxtYear) = 0 Then
            MsgBox "Enter Year", vbInformation, cnstMsgInfo
            TxtYear.SetFocus
            Exit Sub
        End If
        If Len(cboMonthName) = 0 Then
            MsgBox "Select Month Name", vbInformation, cnstMsgInfo
            cboMonthName.SetFocus
            Exit Sub
        End If
        If Len(cboEmpCode) = 0 Then
            MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
            cboEmpCode.SetFocus
            Exit Sub
        End If
        If chkSalary.Value = 0 And chkOT.Value = 0 And chkBonus.Value = 0 And chkEL.Value = 0 Then
            MsgBox "Check Salary, OT, Bonus or EL", vbInformation, cnstMsgInfo
            Exit Sub
        End If
    End If
    If chkSalary.Value = 0 And chkOT.Value = 0 And chkFracD.Value = 1 Then chkFracD.Value = 0
    
    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    bytSalary = 0
    bytOT = 0
    bytBonus = 0
    bytEL = 0
    bytFracD = 0
    If chkFracD.Value = 1 Then bytFracD = 1
    
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set r = New ADODB.Recordset
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500
        
'           MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET othadd = " & CInt(txtoth.Text) & "  WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
'                & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & txtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
'           MainComm.Execute
'
        
        
        
        If chkDedPaid.Value = 1 Then GoTo gotoStart
        
        If chkPaid.Value = 0 Then
            If chkSalary.Value = 1 Then
                bytSalary = 1
                If chkJun16.Value = 1 Then
                  StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages_June16 WHERE ((EmployeeCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
                            & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1)) GROUP BY EmployeeCode;"
                Else
                  StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE ((EmployeeCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
                            & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1)) GROUP BY EmployeeCode;"
                End If
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    MsgBox "Salary already Paid", vbInformation, cnstMsgInfo
                    Screen.MousePointer = vbDefault
                    Exit Sub
                End If
                r.Close
            End If
            If chkOT.Value = 1 Then
                bytOT = 1
                StrRecord = "SELECT EmployeeCode FROM Overtime_Entry WHERE ((EmployeeCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
                          & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1)) GROUP BY EmployeeCode;"
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    MsgBox "Overtime already Paid", vbInformation, cnstMsgInfo
                    Screen.MousePointer = vbDefault
                    Exit Sub
                End If
                r.Close
            End If
            If chkBonus.Value = 1 Then
                bytBonus = 1
                StrRecord = "SELECT EmployeeCode FROM Bonus_Entry WHERE ((EmployeeCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
                          & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1)) GROUP BY EmployeeCode;"
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    MsgBox "Bonus already Paid", vbInformation, cnstMsgInfo
                    Screen.MousePointer = vbDefault
                    Exit Sub
                End If
                r.Close
            End If
            If chkEL.Value = 1 Then
                bytEL = 1
                StrRecord = "SELECT EmpCode FROM Emp_EL_Payment WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
                          & " AND (Year='" & TxtYear.Text & "') AND (Paid=1)) GROUP BY EmpCode;"
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    MsgBox "EL already Paid", vbInformation, cnstMsgInfo
                    Screen.MousePointer = vbDefault
                    Exit Sub
                End If
                r.Close
            End If
        End If
gotoStart:
        MainConn.BeginTrans
        
        If chkDedPaid.Value = 1 Then GoTo gotoUpdateDeduction
        If chkPaid.Value = 0 Then
               
            MainComm.CommandText = "SET NOCOUNT ON Insert Into Left_Absent_Payment_DelEdit Select ComID,EmpCode,[Month],[Year],Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD,DeptName,SubDeptName,PayDate,CashPay,Absent,Othadd," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() from Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "') AND (Month='" & cboMonthName.Text & "')" _
                & " AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET Salary=" & bytSalary & ",OT=" & bytOT & ",Bonus=" & bytBonus & ",ELPay=" & bytEL & ",AddFracD=" & bytFracD & "," _
                & " IDCardD=" & CInt(txtIDCard.Text) & ",UniformD=" & CInt(txtUniform.Text) & ",NoticePayD=" & CInt(txtNoticePay.Text) & ",OthersD=" & CInt(txtOthersD.Text) & "," _
                & " PayDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "',othadd = " & CInt(txtOth.Text) & ",DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE()  WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "') AND (Month='" & cboMonthName.Text & "')" _
                & " AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
            MainComm.Execute
        
        
        Else
            strPayDate = Format(cboPayDate.Text, cnstDtFrmtQ)
            If optCash.Value = True Then
                StrRecord = "SELECT EmpCode,Month,Year,Salary,OT,Bonus,ELPay FROM Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "') AND (CashPay='Y'));"
            Else
                StrRecord = "SELECT EmpCode,Month,Year,Salary,OT,Bonus,ELPay FROM Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "') AND (CashPay='N'));"
            End If
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    If r![Salary] = True Then
                      If chkJun16.Value = 1 Then
                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages_June16 SET Paid=1 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & r![empcode] & "')" _
                              & " AND (Month ='" & r![Month] & "') AND (Year='" & r![Year] & "') AND (Paid=0));"
                      Else
                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET Paid=1 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & r![empcode] & "')" _
                              & " AND (Month ='" & r![Month] & "') AND (Year='" & r![Year] & "') AND (Paid=0));"
                      End If
                      MainComm.Execute
                    End If
                    If r![OT] = True Then
                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Overtime_Entry SET Paid=1 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & r![empcode] & "')" _
                            & " AND (Month ='" & r![Month] & "') AND (Year='" & r![Year] & "') AND (Paid=0));"
                        MainComm.Execute
                    End If
                    If r![Bonus] = True Then
                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET Paid=1 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & r![empcode] & "')" _
                            & " AND (Month ='" & r![Month] & "') AND (Year='" & r![Year] & "') AND (Paid=0));"
                        MainComm.Execute
                    End If
                    If r![ELPay] = True Then
                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_EL_Payment SET Paid=1 WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & r![empcode] & "')" _
                            & " AND (Year='" & r![Year] & "') AND (Paid=0));"
                        MainComm.Execute
                    End If
                    r.MoveNext
                Loop
            End If
            r.Close
        End If
gotoUpdateDeduction:
        If chkDedPaid.Value = 1 Then
            MainComm.CommandText = "SET NOCOUNT ON Insert Into Left_Absent_Payment_DelEdit Select ComID,EmpCode,[Month],[Year],Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD,DeptName,SubDeptName,PayDate,CashPay,Absent,Othadd," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() from Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
                & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET IDCardD=" & CInt(txtIDCard.Text) & ",UniformD=" & CInt(txtUniform.Text) & "," _
                & " NoticePayD=" & CInt(txtNoticePay.Text) & ",OthersD=" & CInt(txtOthersD.Text) & ",DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
                & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
            MainComm.Execute
        End If
        MainConn.CommitTrans

Else

  chkLeft1 = chkLeft.Value

      Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500
        
            MainComm.CommandText = "SET NOCOUNT ON Insert Into Left_Absent_Payment_DelEdit Select ComID,EmpCode,[Month],[Year],Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD,DeptName,SubDeptName,PayDate,CashPay,Absent,Othadd," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() from Left_Absent_Payment WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
                & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET absent = " & CInt(chkLeft1) & ",DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE()  WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
                & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
            MainComm.Execute
    
     
End If




ErrorHandler:
        If Err.Number <> 0 Then
            MsgBox Err.Description, vbCritical, cnstMsgErDB
            Screen.MousePointer = vbDefault
            MainConn.RollbackTrans
            Err.Number = 0
            Exit Sub
        End If
        cboMonthName.ListIndex = -1
        chkSalary.Value = 0
        chkOT.Value = 0
        chkPaid.Value = 0
        chkBonus.Value = 0
        chkEL.Value = 0
        chkFracD.Value = 0
        chkDedPaid.Value = 0
        txtIDCard.Text = "0.00"
        txtUniform.Text = "0.00"
        txtNoticePay.Text = "0.00"
        txtOthersD.Text = "0.00"
        cboEmpCode.SetFocus
        Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub
Private Sub Form_Load()
    
    MDIfrmMain.lblCaption.Caption = "Edit - Left && Absent Worker Payment"
    optPkt.Value = True
Set r = New ADODB.Recordset
StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r![Editstatus] = 1 Then
  cmdUpdate.Enabled = True
  Else
   cmdUpdate.Enabled = False
End If
If r![DelStatus] = 1 Then
  cmdDelete.Enabled = True
  Else
   cmdDelete.Enabled = False
End If
r.Close
Set r = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmEditLeftWorkerPay = Nothing
End Sub
Private Sub cboPayDate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtEmpName_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtIDCard_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtIDCard_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtIDCard_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub
Private Sub txtIDCard_LostFocus()
    If Len(txtIDCard) = 0 Then txtIDCard.Text = "0.00"
End Sub
Private Sub txtNoticePay_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtNoticePay_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtNoticePay_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub
Private Sub txtNoticePay_LostFocus()
    If Len(txtNoticePay) = 0 Then txtNoticePay.Text = "0.00"
End Sub
Private Sub txtUniform_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtUniform_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtUniform_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub
Private Sub txtUniform_LostFocus()
    If Len(txtUniform) = 0 Then txtUniform.Text = "0.00"
End Sub
Private Sub txtYear_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtYear_KeyPress(KeyAscii As Integer)
    DateFunc KeyAscii
End Sub
Private Sub txtYear_LostFocus()
    If Len(TxtYear) = 0 Then Exit Sub
    TxtYear.Text = Trim(TxtYear.Text)
''    If CInt(txtYear.Text) < 2001 Or CInt(txtYear.Text) > 2015 Then
''        MsgBox "Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''        txtYear.SetFocus
''    End If
End Sub


