VERSION 5.00
Begin VB.Form frmLeftWorkerPayment 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8697
   ClientLeft      =   2041
   ClientTop       =   2431
   ClientWidth     =   6903
   ControlBox      =   0   'False
   Icon            =   "frmLeftWorkerPayment.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8697
   ScaleWidth      =   6903
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameCategory 
      Caption         =   " Employee Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   720
      TabIndex        =   58
      Tag             =   "W"
      Top             =   1200
      Width           =   5385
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
         Left            =   1560
         TabIndex        =   62
         Top             =   360
         Width           =   735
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
         Left            =   4080
         TabIndex        =   61
         Top             =   360
         Width           =   1005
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
         Left            =   2640
         TabIndex        =   60
         Top             =   360
         Width           =   1035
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
         Left            =   169
         TabIndex        =   59
         Top             =   360
         Value           =   -1  'True
         Width           =   1065
      End
   End
   Begin VB.Frame Frame5 
      Height          =   585
      Left            =   3809
      TabIndex        =   50
      Top             =   570
      Width           =   2951
      Begin VB.CheckBox chkJun16 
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
         Height          =   255
         Left            =   1742
         TabIndex        =   67
         Top             =   234
         Width           =   1170
      End
      Begin VB.CheckBox Chkleft 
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
         Height          =   255
         Left            =   143
         TabIndex        =   51
         Top             =   240
         Width           =   1482
      End
   End
   Begin VB.Frame Frame4 
      Height          =   3075
      Left            =   143
      TabIndex        =   35
      Top             =   2010
      Width           =   6615
      Begin VB.TextBox txtBasic 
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
         TabIndex        =   63
         Top             =   2640
         Width           =   1665
      End
      Begin VB.TextBox txtGross 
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   2640
         Width           =   1545
      End
      Begin VB.CheckBox Chkpaid 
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
         Height          =   375
         Left            =   5876
         TabIndex        =   55
         Top             =   1380
         Width           =   663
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
         Left            =   2400
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   3
         ToolTipText     =   "Select Name of Department"
         Top             =   1020
         Width           =   3375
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
         Left            =   2400
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         ToolTipText     =   "Select Sub Department"
         Top             =   1410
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
         Left            =   2400
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         ToolTipText     =   "Select Employee Code No."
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
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   2190
         Width           =   3375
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
         Left            =   2400
         TabIndex        =   0
         Top             =   240
         Width           =   2025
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
         Left            =   3360
         Style           =   2  'Dropdown List
         TabIndex        =   2
         ToolTipText     =   "Select Name of Month"
         Top             =   630
         Width           =   2415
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
         Left            =   2400
         MaxLength       =   4
         TabIndex        =   1
         Top             =   630
         Width           =   885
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
         Index           =   5
         Left            =   4530
         TabIndex        =   65
         Top             =   2640
         Width           =   255
      End
      Begin VB.Label Label10 
         Caption         =   "Current Basic"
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
         Height          =   260
         Left            =   3380
         TabIndex        =   64
         Top             =   2639
         Width           =   1170
      End
      Begin VB.Label Label9 
         Caption         =   "Current Gross"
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
         Height          =   260
         Left            =   247
         TabIndex        =   57
         Top             =   2639
         Width           =   1183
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
         Left            =   1410
         TabIndex        =   56
         Top             =   2640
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
         Left            =   720
         TabIndex        =   47
         Top             =   1020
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
         Left            =   2130
         TabIndex        =   46
         Top             =   1020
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
         Left            =   2130
         TabIndex        =   45
         Top             =   1410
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
         Left            =   720
         TabIndex        =   44
         Top             =   1410
         Width           =   1425
      End
      Begin VB.Label lblFrom 
         Caption         =   "Emp. Code"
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
         Left            =   720
         TabIndex        =   43
         Top             =   1800
         Width           =   1095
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
         Left            =   2130
         TabIndex        =   42
         Top             =   1800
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
         Left            =   2130
         TabIndex        =   41
         Top             =   2190
         Width           =   255
      End
      Begin VB.Label Label17 
         Caption         =   "Emp. Name"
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
         Left            =   720
         TabIndex        =   40
         Top             =   2190
         Width           =   1095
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
         Left            =   720
         TabIndex        =   39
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
         Left            =   2130
         TabIndex        =   38
         Top             =   240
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
         Left            =   720
         TabIndex        =   37
         Top             =   630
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
         Index           =   0
         Left            =   2130
         TabIndex        =   36
         Top             =   630
         Width           =   255
      End
   End
   Begin VB.Frame Frame3 
      Height          =   1425
      Left            =   143
      TabIndex        =   34
      Top             =   5070
      Width           =   6615
      Begin VB.TextBox txtFraction 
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
         Left            =   4440
         TabIndex        =   17
         ToolTipText     =   "Fraction Addition"
         Top             =   960
         Width           =   1815
      End
      Begin VB.TextBox txtOth 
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
         Left            =   1080
         TabIndex        =   16
         Top             =   960
         Width           =   1665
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
         TabIndex        =   8
         Top             =   240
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
         Left            =   3480
         TabIndex        =   10
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox txtEmpSalary 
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
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   240
         Width           =   1664
      End
      Begin VB.TextBox txtEmpOT 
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
         Left            =   4440
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtBonus 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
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
         TabIndex        =   13
         Top             =   600
         Width           =   1665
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
         TabIndex        =   12
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox txtEL 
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
         Left            =   4440
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   600
         Width           =   1815
      End
      Begin VB.CheckBox chkEL 
         Caption         =   "EL"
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
         Left            =   3480
         TabIndex        =   14
         Top             =   600
         Width           =   795
      End
      Begin VB.Label Label11 
         Caption         =   "Fraction"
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
         Left            =   3480
         TabIndex        =   66
         Top             =   960
         Width           =   765
      End
      Begin VB.Label Label8 
         Caption         =   "Others"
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
         TabIndex        =   54
         Top             =   960
         Width           =   645
      End
      Begin VB.Line Line5 
         X1              =   3120
         X2              =   3120
         Y1              =   240
         Y2              =   1200
      End
      Begin VB.Line Line2 
         X1              =   3000
         X2              =   3000
         Y1              =   240
         Y2              =   1200
      End
   End
   Begin VB.CommandButton cmdSave 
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
      Left            =   4320
      TabIndex        =   22
      Top             =   8160
      Width           =   1365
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
      Left            =   2760
      TabIndex        =   23
      Top             =   8160
      Width           =   1365
   End
   Begin VB.Frame Frame2 
      Height          =   585
      Left            =   143
      TabIndex        =   28
      Top             =   570
      Width           =   3705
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
         Left            =   2580
         TabIndex        =   30
         Top             =   240
         Width           =   705
      End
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
         TabIndex        =   29
         Top             =   240
         Value           =   -1  'True
         Width           =   885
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
         Left            =   1290
         TabIndex        =   49
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label3 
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
         TabIndex        =   48
         Top             =   240
         Width           =   1335
      End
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
      Height          =   1365
      Left            =   143
      TabIndex        =   24
      Top             =   6510
      Width           =   6615
      Begin VB.CheckBox chkFracD 
         Caption         =   "Add Last Months Fraction Deduction."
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
         Height          =   375
         Left            =   143
         TabIndex        =   33
         Top             =   960
         Visible         =   0   'False
         Width           =   3675
      End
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
         Left            =   4650
         TabIndex        =   21
         Top             =   510
         Width           =   1155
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
         Left            =   3120
         TabIndex        =   20
         Top             =   510
         Width           =   1155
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
         Left            =   1560
         TabIndex        =   19
         Top             =   510
         Width           =   1095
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
         Left            =   150
         TabIndex        =   18
         ToolTipText     =   "Fraction Deduction"
         Top             =   510
         Width           =   1005
      End
      Begin VB.Line Line1 
         X1              =   120
         X2              =   6600
         Y1              =   930
         Y2              =   930
      End
      Begin VB.Label Label4 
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
         Left            =   4650
         TabIndex        =   31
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
         Left            =   3120
         TabIndex        =   27
         Top             =   240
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
         Left            =   1590
         TabIndex        =   26
         Top             =   240
         Width           =   795
      End
      Begin VB.Label Label52 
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
         Left            =   150
         TabIndex        =   25
         Top             =   240
         Width           =   795
      End
   End
   Begin VB.Line Line4 
      X1              =   0
      X2              =   6960
      Y1              =   8010
      Y2              =   8010
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Caption         =   "Left && Absent Payment "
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
      Height          =   525
      Left            =   180
      TabIndex        =   53
      Top             =   30
      Width           =   6435
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Height          =   555
      Left            =   0
      TabIndex        =   52
      Top             =   0
      Width           =   7335
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   705
      Left            =   0
      TabIndex        =   32
      Top             =   8010
      Width           =   6975
   End
End
Attribute VB_Name = "frmLeftWorkerPayment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboEmpCode_Click()
If Len(cboEmpCode) = 0 Then Exit Sub

Set r = New ADODB.Recordset
StrRecord = "SELECT Name,CurrRate FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtEmpName.Text = r![Name]
  txtGross.Text = Format(r![CurrRate], "##0.00")
  
 If FrameCategory.Tag = "W" Then
 txtBasic.Text = Format(Round(((r![CurrRate] - VW_rateMedical) * VW_rateBasic), 0), "##,##0.00")
 Else
 txtBasic.Text = Format(CInt(r![CurrRate] * V_rateBasic / 100), "##,##0.00")
 End If
 
End If
r.Close

If chkJun16.Value = 1 Then
  StrRecord = "SELECT NetPayTK,FracPay,FracPayD FROM Salary_And_Wages_June16 WHERE ((EmployeeCode='" & cboEmpCode.Text & "')" _
            & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
Else
  StrRecord = "SELECT NetPayTK,FracPay,FracPayD FROM Salary_And_Wages WHERE ((EmployeeCode='" & cboEmpCode.Text & "')" _
            & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
End If
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtEmpSalary.Text = Format(r![NetPayTK], "##0.00")
  txtFraction.Text = "0.00" ''Format(r![FracPayD], "##0.00")
  txtIDCard.Text = Format(r![FracPay], "##0.00")
Else
  txtEmpSalary.Text = "0.00"
  txtFraction.Text = "0.00"
  txtIDCard.Text = "0.00"
End If
r.Close

StrRecord = "SELECT MonthID FROM New_Month_Name WHERE ((MonthName='" & cboMonthName.Text & "') AND (YearName='" & TxtYear.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  ''If r![monthid] > 45 Then txtIDCard.Text = "0.00"
  If r![monthid] < 45 Then txtIDCard.Text = "0.00"
End If
r.Close

StrRecord = "SELECT NetPayTK FROM Overtime_Entry WHERE ((EmployeeCode='" & cboEmpCode.Text & "')" _
          & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then txtEmpOT.Text = Format(r![NetPayTK], "##0.00") Else txtEmpOT.Text = "0.00"
r.Close

txtBonus.Text = "0.00"
chkBonus.Value = 0
chkBonus.Enabled = False
txtBonus.Enabled = False
StrRecord = "SELECT Basic FROM Bonus_Entry WHERE ((EmployeeCode='" & cboEmpCode.Text & "')" _
          & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  chkBonus.Enabled = True
  txtBonus.Enabled = True
  txtBonus.Text = Format(r![BASIC], "##0.00")
End If
r.Close
txtOth = "0.00"
txtEL.Text = "0.00"
chkEL.Value = 0
chkEL.Enabled = False
txtEL.Enabled = False
StrRecord = "SELECT NetAmount FROM Emp_EL_Payment WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ") AND (Year='" & TxtYear.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  chkEL.Enabled = True
  txtEL.Enabled = True
  txtEL.Text = Format(r![NetAmount], "##0.00")
End If
r.Close

txtUniform.Text = "0.00"
txtNoticePay.Text = "0.00"
txtOthersD.Text = "0.00"
Set r = Nothing
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboMonthName_Click()
  ''If Len(cboMonthName) = 0 Then Exit Sub
  ''cboMonthName.Tag = cboMonthName.ItemData(cboMonthName.ListIndex)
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
  If Len(cboSubDept) = 0 Then Exit Sub
  Screen.MousePointer = vbHourglass
  
  Set MainComm = New ADODB.Command
  MainComm.ActiveConnection = MainConn
  MainComm.CommandTimeout = 500

  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Information;"
  MainComm.Execute
  If chkPaid.Value = 1 Then
  
  If chkJun16.Value = 1 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Salary_And_Wages_June16.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages_June16" _
          & " ON (Employee_Information.EmployeeCode = Salary_And_Wages_June16.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages_June16.ComID)" _
          & " WHERE (((Salary_And_Wages_June16.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages_June16.Year)='" & TxtYear.Text & "') AND ((Salary_And_Wages_June16.DeptName)='" & cboDept.Text & "')" _
          & " AND ((Salary_And_Wages_June16.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_Wages_June16.Paid)=1) AND ((Salary_And_Wages_June16.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus)='" & FrameCategory.Tag & "'))" _
          & " GROUP BY Salary_And_Wages_June16.EmployeeCode;"
  Else
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Salary_And_Wages.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages" _
          & " ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages.ComID)" _
          & " WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & TxtYear.Text & "') AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "')" _
          & " AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_Wages.Paid)=1) AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus)='" & FrameCategory.Tag & "'))" _
          & " GROUP BY Salary_And_Wages.EmployeeCode;"
  End If
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Overtime_Entry.EmployeeCode FROM Employee_Information INNER JOIN Overtime_Entry" _
        & " ON (Employee_Information.EmployeeCode = Overtime_Entry.EmployeeCode) AND (Employee_Information.ComID = Overtime_Entry.ComID)" _
        & " WHERE (((Overtime_Entry.Month)='" & cboMonthName.Text & "') AND ((Overtime_Entry.Year)='" & TxtYear.Text & "') AND ((Overtime_Entry.DeptName)='" & cboDept.Text & "')" _
        & " AND ((Overtime_Entry.SubDeptName)='" & cboSubDept.Text & "') AND ((Overtime_Entry.Paid)=1) AND ((Overtime_Entry.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus) ='" & FrameCategory.Tag & "'))" _
        & " GROUP BY Overtime_Entry.EmployeeCode;"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Bonus_Entry.EmployeeCode FROM Employee_Information INNER JOIN Bonus_Entry" _
        & " ON (Employee_Information.EmployeeCode = Bonus_Entry.EmployeeCode) AND (Employee_Information.ComID = Bonus_Entry.ComID)" _
        & " WHERE (((Bonus_Entry.Month)='" & cboMonthName.Text & "') AND ((Bonus_Entry.Year)='" & TxtYear.Text & "') AND ((Bonus_Entry.DeptName)='" & cboDept.Text & "')" _
        & " AND ((Bonus_Entry.SubDeptName)='" & cboSubDept.Text & "') AND ((Bonus_Entry.Paid)=1) AND ((Bonus_Entry.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus) ='" & FrameCategory.Tag & "'))" _
        & " GROUP BY Bonus_Entry.EmployeeCode;"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Emp_EL_Payment.EmpCode FROM Employee_Information INNER JOIN Emp_EL_Payment" _
        & " ON (Employee_Information.EmployeeCode = Emp_EL_Payment.EmpCode) AND (Employee_Information.ComID = Emp_EL_Payment.ComID) WHERE (((Emp_EL_Payment.Year)='" & TxtYear.Text & "')" _
        & " AND ((Emp_EL_Payment.Dept)='" & cboDept.Text & "') AND ((Emp_EL_Payment.SubDept)='" & cboSubDept.Text & "') AND ((Emp_EL_Payment.Paid)=1)" _
        & " AND ((Emp_EL_Payment.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus) ='" & FrameCategory.Tag & "' )) GROUP BY Emp_EL_Payment.EmpCode;"
        '& " AND ((Emp_EL_Payment.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus)='W')) GROUP BY Emp_EL_Payment.EmpCode;"
  MainComm.Execute
Else
  If chkJun16.Value = 1 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Salary_And_Wages_June16.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages_June16" _
          & " ON (Employee_Information.EmployeeCode = Salary_And_Wages_June16.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages_June16.ComID)" _
          & " WHERE (((Salary_And_Wages_June16.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages_June16.Year)='" & TxtYear.Text & "') AND ((Salary_And_Wages_June16.DeptName)='" & cboDept.Text & "')" _
          & " AND ((Salary_And_Wages_June16.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_Wages_June16.Paid)=0 OR ((Salary_And_Wages_June16.Paid)=1 AND (Salary_And_Wages_June16.NetPayTk)=0)) AND ((Salary_And_Wages_June16.ComID)=" & CompanyID & ")" _
          & " AND ((Employee_Information.WStatus)='" & FrameCategory.Tag & "')) GROUP BY Salary_And_Wages_June16.EmployeeCode;"
  Else
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Salary_And_Wages.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages" _
          & " ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages.ComID)" _
          & " WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & TxtYear.Text & "') AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "')" _
          & " AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_Wages.Paid)=0 OR ((Salary_And_Wages.Paid)=1 AND (Salary_And_Wages.NetPayTk)=0)) AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus)='" & FrameCategory.Tag & "'))" _
          & " GROUP BY Salary_And_Wages.EmployeeCode;"
  End If
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Overtime_Entry.EmployeeCode FROM Employee_Information INNER JOIN Overtime_Entry" _
        & " ON (Employee_Information.EmployeeCode = Overtime_Entry.EmployeeCode) AND (Employee_Information.ComID = Overtime_Entry.ComID)" _
        & " WHERE (((Overtime_Entry.Month)='" & cboMonthName.Text & "') AND ((Overtime_Entry.Year)='" & TxtYear.Text & "') AND ((Overtime_Entry.DeptName)='" & cboDept.Text & "')" _
        & " AND ((Overtime_Entry.SubDeptName)='" & cboSubDept.Text & "') AND ((Overtime_Entry.Paid)=0 OR ((Overtime_Entry.Paid)=1 AND (Overtime_Entry.NetPayTk)=0)) AND ((Overtime_Entry.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus) ='" & FrameCategory.Tag & "'))" _
        & " GROUP BY Overtime_Entry.EmployeeCode;"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Bonus_Entry.EmployeeCode FROM Employee_Information INNER JOIN Bonus_Entry" _
        & " ON (Employee_Information.EmployeeCode = Bonus_Entry.EmployeeCode) AND (Employee_Information.ComID = Bonus_Entry.ComID)" _
        & " WHERE (((Bonus_Entry.Month)='" & cboMonthName.Text & "') AND ((Bonus_Entry.Year)='" & TxtYear.Text & "') AND ((Bonus_Entry.DeptName)='" & cboDept.Text & "')" _
        & " AND ((Bonus_Entry.SubDeptName)='" & cboSubDept.Text & "') AND ((Bonus_Entry.Paid)=0 OR ((Bonus_Entry.Paid)=1 AND (Bonus_Entry.RATEPAY)=0)) AND ((Bonus_Entry.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus) ='" & FrameCategory.Tag & "'))" _
        & " GROUP BY Bonus_Entry.EmployeeCode;"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Emp_EL_Payment.EmpCode FROM Employee_Information INNER JOIN Emp_EL_Payment" _
        & " ON (Employee_Information.EmployeeCode = Emp_EL_Payment.EmpCode) AND (Employee_Information.ComID = Emp_EL_Payment.ComID) WHERE (((Emp_EL_Payment.Year)='" & TxtYear.Text & "')" _
        & " AND ((Emp_EL_Payment.Dept)='" & cboDept.Text & "') AND ((Emp_EL_Payment.SubDept)='" & cboSubDept.Text & "') AND ((Emp_EL_Payment.Paid)=0 OR ((Emp_EL_Payment.Paid)=1 AND (Emp_EL_Payment.NetAmount)=0))" _
        & " AND ((Emp_EL_Payment.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus) ='" & FrameCategory.Tag & "')) GROUP BY Emp_EL_Payment.EmpCode;"
        '& " AND ((Emp_EL_Payment.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus)='W')) GROUP BY Emp_EL_Payment.EmpCode;"
  MainComm.Execute
End If
  cboEmpCode.Clear
  Set r = New ADODB.Recordset
  StrRecord = "SELECT EmpCode FROM Temp_Emp_Information GROUP BY EmpCode;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      cboEmpCode.AddItem r![empcode]
      r.MoveNext
    Loop
  End If
  r.Close
  Set r = Nothing
  Screen.MousePointer = vbDefault
End Sub


Private Sub chkEL_KeyDown(KeyCode As Integer, Shift As Integer)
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
Private Sub cmdSave_Click()
Dim bytSalary As Byte, bytOT As Byte, bytBonus As Byte, bytEL As Byte, bytFracD As Byte
Dim chkLeft1 As Integer
    Txtothadd = "0.00"
    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
    
    If chkLeft.Value = 1 Then
    chkLeft1 = 1
    Else
    chkLeft1 = 0
    End If
    
    If Len(txtDate) = 0 Then
      MsgBox "Enter Payment Date", vbInformation, cnstMsgInfo
      txtDate.SetFocus
      Exit Sub
    End If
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
    If chkSalary.Value = 0 And chkOT.Value = 0 And chkFracD.Value = 1 Then chkFracD.Value = 0

    If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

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

    If chkSalary.Value = 1 Then
        If CInt(txtEmpSalary.Text) = 0 Then
            MsgBox "Invalid Salary Amount", vbInformation, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        
        bytSalary = 1
        StrRecord = "SELECT EmpCode,PayDate FROM Left_Absent_Payment WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
                  & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Salary=1)) GROUP BY EmpCode,PayDate;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Salary already in requisition (Date - " & Format(r![PayDate], cnstDtFrmtI) & ")", vbInformation, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        r.Close
        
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
        If CInt(txtEmpOT.Text) = 0 Then
          MsgBox "Invalid OT Amount", vbInformation, cnstMsgInfo
          Screen.MousePointer = vbDefault
          Exit Sub
        End If
        
        bytOT = 1
        StrRecord = "SELECT EmpCode,PayDate FROM Left_Absent_Payment WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
                  & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (OT=1)) GROUP BY EmpCode,PayDate;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
          MsgBox "Overtime already in requisition (Date - " & Format(r![PayDate], cnstDtFrmtI) & ")", vbInformation, cnstMsgInfo
          Screen.MousePointer = vbDefault
          Exit Sub
        End If
        r.Close
        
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
        If CInt(txtBonus.Text) = 0 Then
          MsgBox "Invalid Bonus Amount", vbInformation, cnstMsgInfo
          Screen.MousePointer = vbDefault
          Exit Sub
        End If
        
        bytBonus = 1
        StrRecord = "SELECT EmpCode,PayDate FROM Left_Absent_Payment WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
                  & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Bonus=1)) GROUP BY EmpCode,PayDate;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
          MsgBox "Bonus already in requisition (Date - " & Format(r![PayDate], cnstDtFrmtI) & ")", vbInformation, cnstMsgInfo
          Screen.MousePointer = vbDefault
          Exit Sub
        End If
        r.Close
        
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
        If CInt(txtEL.Text) = 0 Then
            MsgBox "Invalid EL Amount", vbInformation, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        
        bytEL = 1
        StrRecord = "SELECT EmpCode,PayDate FROM Left_Absent_Payment WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
                  & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (ELPay=1)) GROUP BY EmpCode,PayDate;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "EL already in requisition (Date - " & Format(r![PayDate], cnstDtFrmtI) & ")", vbInformation, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        r.Close
        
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
     DeleteRow = 0
    MainConn.BeginTrans
        If optCash.Value = True Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Left_Absent_Payment(ComID,EmpCode,Month,Year,Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD,DeptName,SubDeptName,PayDate,CashPay,absent,Othadd,DeleteRow,UserID,IDNo,EntryDate,EntryTime)" _
                & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonthName.Text & "','" & TxtYear.Text & "'," & bytSalary & "," & bytOT & "," & bytBonus & "," & bytEL & "," & bytFracD & "," & CInt(txtIDCard.Text) & "," _
                & " " & CInt(txtUniform.Text) & "," & CInt(txtNoticePay.Text) & "," & CInt(txtOthersD.Text) & ",'" & cboDept.Text & "','" & cboSubDept.Text & "','" & Format(txtDate.Text, cnstDtFrmtQ) & "','Y'," & chkLeft1 & "," & txtOth.Text & "  ," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
        Else
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Left_Absent_Payment(ComID,EmpCode,Month,Year,Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD,DeptName,SubDeptName,PayDate,CashPay,absent,othadd,DeleteRow,UserID,IDNo,EntryDate,EntryTime)" _
                & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonthName.Text & "','" & TxtYear.Text & "'," & bytSalary & "," & bytOT & "," & bytBonus & "," & bytEL & "," & bytFracD & "," & CInt(txtIDCard.Text) & "," _
                & " " & CInt(txtUniform.Text) & "," & CInt(txtNoticePay.Text) & "," & CInt(txtOthersD.Text) & ",'" & cboDept.Text & "','" & cboSubDept.Text & "','" & Format(txtDate.Text, cnstDtFrmtQ) & "','N'," & chkLeft1 & "," & CInt(txtOth.Text) & " ," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() );"
        End If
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

txtEmpName.Text = ""
chkSalary.Value = 0
chkOT.Value = 0
chkBonus.Value = 0
chkEL.Value = 0
chkFracD.Value = 0
txtOth = "0.00"
txtIDCard.Text = "0.00"
txtUniform.Text = "0.00"
txtNoticePay.Text = "0.00"
txtOthersD.Text = "0.00"
cboEmpCode.SetFocus
Screen.MousePointer = vbDefault
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Left && Absent Worker Payment"
  prcMonthName cboMonthName
  TxtYear.Text = PeriodYear
  DeptName cboDept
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
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmLeftWorkerPayment = Nothing
End Sub
Private Sub txtBonus_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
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
Private Sub txtEL_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtEmpName_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtEmpName_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtEmpOT_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtEmpSalary_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtGross_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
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
Private Sub txtOth_KeyDown(KeyCode As Integer, Shift As Integer)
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
''  If CInt(txtYear.Text) < 2001 Or CInt(txtYear.Text) > 2015 Then
''    MsgBox "Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''    txtYear.SetFocus
''  End If
End Sub


