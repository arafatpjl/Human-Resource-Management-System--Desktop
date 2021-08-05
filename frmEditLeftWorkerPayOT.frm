VERSION 5.00
Begin VB.Form frmEditLeftWorkerPayOT 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8892
   ClientLeft      =   2041
   ClientTop       =   2431
   ClientWidth     =   6643
   ControlBox      =   0   'False
   Icon            =   "frmEditLeftWorkerPayOT.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8892
   ScaleWidth      =   6643
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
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
      Height          =   1335
      Left            =   240
      TabIndex        =   39
      Top             =   6480
      Width           =   6255
      Begin VB.TextBox txtother 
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
         Left            =   2400
         TabIndex        =   42
         Top             =   210
         Width           =   2775
      End
      Begin VB.CheckBox chkDedPaid 
         Appearance      =   0  'Flat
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
         Left            =   720
         TabIndex        =   41
         Top             =   960
         Width           =   4455
      End
      Begin VB.TextBox txtNotPayD 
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
         TabIndex        =   40
         Top             =   600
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
         Index           =   9
         Left            =   2160
         TabIndex        =   50
         Top             =   600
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
         Index           =   8
         Left            =   2160
         TabIndex        =   49
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label1 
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
         Left            =   720
         TabIndex        =   44
         Top             =   210
         Width           =   795
      End
      Begin VB.Label Label7 
         Caption         =   "Not. Pay"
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
         Left            =   720
         TabIndex        =   43
         Top             =   600
         Width           =   1065
      End
   End
   Begin VB.Frame Frame3 
      Height          =   855
      Left            =   3480
      TabIndex        =   34
      Top             =   1080
      Width           =   3015
      Begin VB.CheckBox ChkResign 
         Caption         =   "Resignation"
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
         Left            =   960
         TabIndex        =   55
         Top             =   480
         Width           =   1575
      End
      Begin VB.CheckBox ChkLeft 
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
         Left            =   960
         TabIndex        =   38
         Top             =   240
         Width           =   1695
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
         Left            =   120
         TabIndex        =   35
         Top             =   240
         Width           =   675
      End
   End
   Begin VB.Frame Frame1 
      Height          =   4455
      Left            =   240
      TabIndex        =   7
      Top             =   1920
      Width           =   6255
      Begin VB.CheckBox chkFracD 
         Appearance      =   0  'Flat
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
         Height          =   225
         Left            =   720
         TabIndex        =   52
         Top             =   4080
         Width           =   4335
      End
      Begin VB.TextBox txtfracd 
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
         TabIndex        =   51
         Top             =   3720
         Width           =   2775
      End
      Begin VB.TextBox Txtothadd 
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
         TabIndex        =   48
         Top             =   3360
         Width           =   2775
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
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   16
         ToolTipText     =   "Employee Salary"
         Top             =   3000
         Width           =   2775
      End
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
         Left            =   2400
         Style           =   2  'Dropdown List
         TabIndex        =   15
         ToolTipText     =   "Select Date of Payment"
         Top             =   240
         Width           =   2265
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
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   14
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
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   13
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
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   12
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
         Left            =   2400
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   11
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
         Left            =   2400
         MaxLength       =   4
         TabIndex        =   10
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
         Left            =   3330
         Style           =   2  'Dropdown List
         TabIndex        =   9
         ToolTipText     =   "Select Name of Month"
         Top             =   2190
         Width           =   2505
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
         TabIndex        =   8
         Top             =   2580
         Width           =   2805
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
         Index           =   6
         Left            =   2160
         TabIndex        =   54
         Top             =   3720
         Width           =   255
      End
      Begin VB.Label Label5 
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
         Height          =   255
         Left            =   720
         TabIndex        =   53
         Top             =   3720
         Width           =   1215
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
         Index           =   7
         Left            =   2160
         TabIndex        =   47
         Top             =   3000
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
         Index           =   5
         Left            =   2160
         TabIndex        =   46
         Top             =   3360
         Width           =   255
      End
      Begin VB.Label Label10 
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
         Height          =   255
         Left            =   720
         TabIndex        =   45
         Top             =   3360
         Width           =   1095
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
         TabIndex        =   31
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
         Left            =   2130
         TabIndex        =   30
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
         Left            =   2130
         TabIndex        =   29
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
         Left            =   720
         TabIndex        =   28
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
         Left            =   720
         TabIndex        =   27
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
         TabIndex        =   26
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
         Left            =   720
         TabIndex        =   25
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
         Left            =   2130
         TabIndex        =   24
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
         Left            =   2130
         TabIndex        =   23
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
         Left            =   720
         TabIndex        =   22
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
         Left            =   2130
         TabIndex        =   21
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
         Left            =   720
         TabIndex        =   20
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
         Left            =   2130
         TabIndex        =   19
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
         Left            =   720
         TabIndex        =   18
         Top             =   2580
         Width           =   1335
      End
      Begin VB.Label Label2 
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
         Height          =   255
         Left            =   720
         TabIndex        =   17
         Top             =   3000
         Width           =   1335
      End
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
      Left            =   3120
      TabIndex        =   6
      Top             =   8280
      Width           =   1065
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
      Left            =   5520
      TabIndex        =   5
      Top             =   8280
      Width           =   1035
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
      TabIndex        =   4
      Top             =   8280
      Width           =   1065
   End
   Begin VB.Frame Frame2 
      Height          =   825
      Left            =   240
      TabIndex        =   0
      Top             =   1080
      Width           =   3105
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
         Left            =   1320
         TabIndex        =   2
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
         Left            =   2280
         TabIndex        =   1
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
         TabIndex        =   33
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
         TabIndex        =   32
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Line Line4 
      X1              =   0
      X2              =   6720
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Line Line3 
      X1              =   0
      X2              =   6720
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Edit-Left/Absent/Resignation Payment OT"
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
      Left            =   120
      TabIndex        =   37
      Top             =   240
      Width           =   6255
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   6840
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   36
      Top             =   0
      Width           =   6855
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   7080
      Y1              =   7920
      Y2              =   7920
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   3
      Top             =   7920
      Width           =   7095
   End
End
Attribute VB_Name = "frmEditLeftWorkerPayOT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim chkLeft1 As Integer

Private Sub cboMonthName_Click()
    If Len(TxtYear) = 0 Or Len(cboMonthName) = 0 Then Exit Sub
    Set r = New ADODB.Recordset
        StrRecord = "SELECT NetPayTK,OthersD,FracPayD FROM Salary_And_WagesOT WHERE ((EmployeeCode='" & cboEmpCode.Text & "')" _
            & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        
        If r.EOF = False And r.BOF = False Then
            txtEmpSalary.Text = Format(r![NetPayTK], "##0.00")
            txtother.Text = Format(r![OthersD], "##0.00")
            
            If chkFracD.Value = 1 Then
                txtFracD.Text = Format(r![FracPayD], "##0.00")
            Else
                txtFracD.Text = "0.00"
            End If
        Else
            txtEmpSalary.Text = "0.00"
            txtother.Text = "0.00"
            txtFracD.Text = "0.00"
            txtNotPayD.Text = "0.00"
        End If
        r.Close
          
        StrRecord = "SELECT PayDate,Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD FROM Left_Absent_PaymentOT WHERE ((EmpCode='" & cboEmpCode.Text & "')" _
                  & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            txtDate.Text = Format(r![PayDate], cnstDtFrmtI)
            
            txtother.Text = Format(r![OthersD], "##0.00")
            txtNotPayD.Text = Format(r![NoticePayD], "##0.00")
        Else
            MsgBox "Record not found", vbInformation, cnstMsgInfo
        End If
        r.Close
    Set r = Nothing
End Sub
Private Sub cboPayDate_Click()
    If Len(cboPayDate) = 0 Then Exit Sub
    Dim strPayDate As String
    strPayDate = Format(cboPayDate.Text, cnstDtFrmtQ)
    Set r = New ADODB.Recordset
        If optCash.Value = True Then
            StrRecord = "SELECT EmpCode FROM Left_Absent_PaymentOT WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "') AND (CashPay='Y')) GROUP BY EmpCode;"
        Else
            StrRecord = "SELECT EmpCode FROM Left_Absent_PaymentOT WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "') AND (CashPay='N')) GROUP BY EmpCode;"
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


Private Sub cmdDelete_Click()

   DeleteRow = 1

    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
    Exit Sub
    End If
    If cboEmpCode.Text = "" Then
        MsgBox "Please Select Emp Code", vbCritical
        cboEmpCode.SetFocus
        Exit Sub
    End If
    If TxtYear.Text = "" Then
        MsgBox "Please Type Year", vbCritical
        TxtYear.SetFocus
        Exit Sub
    End If
    If cboMonthName.Text = "" Then
        MsgBox "Please Select Month", vbCritical
        cboMonthName.SetFocus
        Exit Sub
    End If
    If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
    
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
    MainConn.BeginTrans
    
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_WagesOT SET Paid=0 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "')" _
              & " AND (Month ='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1));"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO  Left_Absent_PaymentOT_DelEdit " _
                          & " Select ComID,EmpCode,[Month],[Year],Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD,DeptName,SubDeptName,PayDate,CashPay,Absent,OthAdd," & DeleteRow & " ," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() From Left_Absent_PaymentOT " _
                           & "  WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
          & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
        
        
        MainComm.Execute
        
            
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Left_Absent_PaymentOT WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
          & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
        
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
    'chkSalary.Value = 0
    
    chkFracD.Value = 0
    chkPaid.Value = 0
   
    Call Form_Load
    cboEmpCode.SetFocus
    Screen.MousePointer = vbDefault
End Sub

Private Sub optCash_Click()
    cboPayDate.Clear
    Set r = New ADODB.Recordset
        If optCash.Value = True Then
            StrRecord = "SELECT PayDate FROM Left_Absent_PaymentOT WHERE ((ComID=" & CompanyID & ") AND (Year(PayDate)='" & PeriodYear & "') AND (CashPay='Y')) GROUP BY PayDate ORDER BY PayDate;"
        Else
            StrRecord = "SELECT PayDate FROM Left_Absent_PaymentOT WHERE ((ComID=" & CompanyID & ") AND (Year(PayDate)='" & PeriodYear & "') AND (CashPay='N')) GROUP BY PayDate ORDER BY PayDate;"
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
    Txtothadd = "0.00"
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
        
         StrRecord = "SELECT Month,Absent,Othadd FROM Left_Absent_PaymentOT WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "') AND (EmpCode='" & cboEmpCode.Text & "')) GROUP BY Month,absent,Othadd ;"
        r.Open StrRecord, MainConn, adOpenStatic
        cboMonthName.Clear
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                cboMonthName.AddItem r![Month]
                Txtothadd.Text = r![Othadd]
                
                
                If r![Absent] = 1 Then
                chkLeft.Value = 1
                chkLeft1 = 1
               
                ElseIf r![Absent] = 2 Then
                ChkResign.Value = 1
                chkLeft.Value = 1
                chkLeft1 = 2
                
                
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
    txtFracD.Text = ""
    txtDate.Text = ""
    txtother.Text = ""
    txtNotPayD.Text = ""
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtEmpSalary_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtEmpSalary_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtFracD_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtFracD_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtNotPay_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtNotPay_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtother_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtother_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtSubDept_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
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
    End If
    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500
        
        If chkDedPaid.Value = 1 Then GoTo gotoStart
        If chkPaid.Value = 0 Then
            StrRecord = "SELECT EmployeeCode FROM Salary_And_Wagesot WHERE ((EmployeeCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
                & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1)) GROUP BY EmployeeCode;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                MsgBox "Salary already Paid", vbInformation, cnstMsgInfo
                Screen.MousePointer = vbDefault
                Exit Sub
            End If
            r.Close
        End If
gotoStart:
        MainConn.BeginTrans
        
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO  Left_Absent_PaymentOT_DelEdit " _
                          & " Select ComID,EmpCode,[Month],[Year],Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD,DeptName,SubDeptName,PayDate,CashPay,Absent,OthAdd," & DeleteRow & " ," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() From Left_Absent_PaymentOT " _
                           & "   WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "') AND (Month='" & cboMonthName.Text & "')" _
                & " AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
            
        
        MainComm.Execute
        
        
        
        
        If chkDedPaid.Value = 1 Then GoTo gotoUpdateDeduction
        If chkPaid.Value = 0 Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_PaymentOT SET Salary=" & txtEmpSalary.Text & ",AddFracD=" & txtFracD.Text & "," _
                & " NoticePayD=" & CInt(txtNotPayD.Text) & ",OthersD=" & CInt(txtother.Text) & "," _
                & " PayDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "',othadd = " & CInt(Txtothadd.Text) & ",DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE()  WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "') AND (Month='" & cboMonthName.Text & "')" _
                & " AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
            
            
            MainComm.Execute
        Else
            strPayDate = Format(cboPayDate.Text, cnstDtFrmtQ)
            If optCash.Value = True Then
                StrRecord = "SELECT EmpCode,Month,Year,Salary,OT,Bonus,ELPay FROM Left_Absent_PaymentOT WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "') AND (CashPay='Y'));"
            Else
                StrRecord = "SELECT EmpCode,Month,Year,Salary,OT,Bonus,ELPay FROM Left_Absent_PaymentOT WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "') AND (CashPay='N'));"
            End If
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    If r![Salary] = True Then
                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wagesot SET Paid=1 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & r![empcode] & "')" _
                            & " AND (Month ='" & r![Month] & "') AND (Year='" & r![Year] & "') AND (Paid=0));"
                        MainComm.Execute
                    End If
                    r.MoveNext
                Loop
            End If
            r.Close
        End If
        'MsgBox "Transaction update successfully completed.", vbInformation + vbOKOnly
        'Call Form_Load
gotoUpdateDeduction:
        If chkDedPaid.Value = 1 Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_PaymentOT SET NoticePayD=" & CInt(txtNotPayD.Text) & ",AddFracD=" & CInt(txtFracD.Text) & ",OthersD=" & CInt(txtother.Text) & " " _
                & " WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "') AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (PayDate='" & Format(cboPayDate.Text, cnstDtFrmtQ) & "'));"
            MainComm.Execute
        End If
        MainConn.CommitTrans
        MsgBox "Transaction update successfully completed.", vbInformation + vbOKOnly
        Call Form_Load
Else

 If chkLeft.Value = 0 And ChkResign.Value = 0 Then
 chkLeft1 = 0
 ElseIf chkLeft.Value = 1 And ChkResign.Value = 0 Then
 chkLeft1 = 1
 ElseIf chkLeft.Value = 1 And ChkResign.Value = 1 Then
 chkLeft1 = 2
 
 End If
 
      
            Set MainComm = New ADODB.Command
            MainComm.ActiveConnection = MainConn
            MainComm.CommandTimeout = 500
        
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET absent = " & CInt(chkLeft1) & "  WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "')" _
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
        'cboMonthName.ListIndex = -1
        
'        txtother.Text = "0.00"
'        cboEmpCode.SetFocus
        Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Edit - Left && Absent Worker Payment"
    TxtYear.Text = ""
    optPkt.Value = True
    txtDate.Text = ""
    txtEmpSalary.Text = 0
    txtFracD.Text = 0
    txtother.Text = 0
    txtNotPayD.Text = 0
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


