VERSION 5.00
Begin VB.Form frmRptSalarySheetPaySlip 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8606
   ClientLeft      =   2301
   ClientTop       =   2080
   ClientWidth     =   6383
   ControlBox      =   0   'False
   Icon            =   "frmRptSalarySheetPaySlip.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8606
   ScaleWidth      =   6383
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameDetails 
      Height          =   2175
      Left            =   120
      TabIndex        =   13
      Top             =   3360
      Width           =   6135
      Begin VB.ComboBox txtFrom 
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
         Height          =   315
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.ComboBox txtTo 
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
         Height          =   315
         Left            =   4200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.CheckBox chkFromTo 
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   1800
         Width           =   255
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
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1320
         Width           =   3495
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
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   1
         ToolTipText     =   "Select Name of Month"
         Top             =   360
         Width           =   3495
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
         Left            =   2160
         Sorted          =   -1  'True
         TabIndex        =   2
         Text            =   "cboDept"
         Top             =   840
         Width           =   3495
      End
      Begin VB.Label lblTo 
         Alignment       =   2  'Center
         Caption         =   "To"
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
         Height          =   255
         Left            =   3600
         TabIndex        =   23
         Top             =   1800
         Width           =   615
      End
      Begin VB.Label lblFrom 
         Caption         =   "From Emp Code  "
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
         Height          =   255
         Left            =   600
         TabIndex        =   22
         Top             =   1800
         Width           =   1335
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
         Left            =   1920
         TabIndex        =   21
         Top             =   1800
         Width           =   255
      End
      Begin VB.Label Label6 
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
         Left            =   1920
         TabIndex        =   20
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label lblSubDept 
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
         Left            =   240
         TabIndex        =   19
         Top             =   1320
         Width           =   1575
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
         Left            =   240
         TabIndex        =   18
         Top             =   360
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
         Left            =   1920
         TabIndex        =   17
         Top             =   360
         Width           =   255
      End
      Begin VB.Label lblDept 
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
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label6 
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
         Left            =   1920
         TabIndex        =   15
         Top             =   840
         Width           =   255
      End
   End
   Begin VB.Frame Frame6 
      Height          =   615
      Left            =   120
      TabIndex        =   54
      Top             =   5520
      Width           =   6135
      Begin VB.CheckBox chkJun16 
         Caption         =   "June 2016"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004000&
         Height          =   225
         Left            =   4940
         TabIndex        =   58
         Top             =   234
         Width           =   1105
      End
      Begin VB.CheckBox chkPrev 
         Caption         =   "Show ML (Previous Month)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004000&
         Height          =   225
         Left            =   2600
         TabIndex        =   56
         Top             =   240
         Width           =   2223
      End
      Begin VB.CheckBox chkShowML 
         Caption         =   "Show ML (Current Month) "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004000&
         Height          =   225
         Left            =   221
         TabIndex        =   55
         Top             =   240
         Width           =   2197
      End
   End
   Begin VB.Frame Frame5 
      Height          =   855
      Left            =   120
      TabIndex        =   40
      Top             =   1053
      Width           =   6135
      Begin VB.ComboBox cboBankName 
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
         Left            =   1920
         Sorted          =   -1  'True
         TabIndex        =   0
         Top             =   360
         Width           =   3705
      End
      Begin VB.Label Label4 
         Caption         =   "Bank Name:"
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
         Left            =   240
         TabIndex        =   41
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Pay Slip"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Left            =   120
      TabIndex        =   39
      Top             =   6120
      Width           =   6135
      Begin VB.CheckBox chkSetName 
         Caption         =   "Set Name in Page Footer"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   2626
         TabIndex        =   59
         Top             =   1222
         Width           =   2171
      End
      Begin VB.OptionButton optPaySlipBank 
         Caption         =   "Pay Slip Bangla (Bank)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   2400
         TabIndex        =   57
         Top             =   270
         Width           =   1965
      End
      Begin VB.OptionButton ChkPIB 
         Caption         =   "PIB Summary Report"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   4200
         TabIndex        =   53
         Top             =   960
         Width           =   1815
      End
      Begin VB.OptionButton Chkbonus 
         Caption         =   "Bonus Report"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   4200
         TabIndex        =   52
         Top             =   600
         Width           =   1455
      End
      Begin VB.OptionButton ChkBankStatement 
         Caption         =   "Bank Statement"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   2400
         TabIndex        =   51
         Top             =   930
         Width           =   1575
      End
      Begin VB.OptionButton ChkBankForwarding 
         Caption         =   "Bank Forwarding"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   2400
         TabIndex        =   50
         Top             =   570
         Width           =   1575
      End
      Begin VB.OptionButton chkAcknowledgement 
         Caption         =   "Acknowledgment Sheet"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   240
         TabIndex        =   49
         Top             =   1200
         Width           =   2055
      End
      Begin VB.OptionButton chkBenCopy 
         Caption         =   "Beneficiary Copy"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   240
         TabIndex        =   48
         Top             =   507
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.OptionButton chkMultiSlip 
         Caption         =   "Show multiple Pay Slip"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   240
         TabIndex        =   47
         Top             =   240
         Width           =   1935
      End
      Begin VB.Frame FrameBenCopy 
         Height          =   375
         Left            =   240
         TabIndex        =   43
         Top             =   741
         Width           =   2055
         Begin VB.OptionButton rdbMLPaySlip 
            Caption         =   "ML"
            ForeColor       =   &H00008000&
            Height          =   195
            Left            =   1320
            TabIndex        =   46
            Top             =   143
            Width           =   615
         End
         Begin VB.OptionButton rdbEngPaySlip 
            Caption         =   "E"
            ForeColor       =   &H00008000&
            Height          =   195
            Left            =   720
            TabIndex        =   45
            Top             =   143
            Width           =   495
         End
         Begin VB.OptionButton rdbBanPaySlip 
            Caption         =   "B"
            ForeColor       =   &H00008000&
            Height          =   195
            Left            =   120
            TabIndex        =   44
            Top             =   143
            Value           =   -1  'True
            Width           =   495
         End
      End
      Begin VB.TextBox txtNetAmount 
         Height          =   285
         Left            =   4550
         TabIndex        =   42
         Top             =   195
         Visible         =   0   'False
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   1435
      Left            =   3939
      TabIndex        =   31
      Top             =   1920
      Width           =   2310
      Begin VB.OptionButton optPaid 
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
         Height          =   255
         Left            =   1275
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   960
         Width           =   735
      End
      Begin VB.OptionButton optAll 
         Caption         =   "Without Held Up"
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
         Left            =   240
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.OptionButton optHeldUp 
         Caption         =   "Only Held Up"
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
         Left            =   240
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   600
         Width           =   1455
      End
      Begin VB.OptionButton optUnPaid 
         Caption         =   "Un Paid"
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
         Left            =   240
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   960
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Show Report"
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
      Height          =   735
      Left            =   120
      TabIndex        =   24
      Tag             =   "W"
      Top             =   1920
      Width           =   3855
      Begin VB.OptionButton optJRMgt 
         Caption         =   "JR Mgt."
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
         Left            =   240
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   360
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
         Left            =   1470
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   360
         Width           =   825
      End
      Begin VB.OptionButton optWorkForce 
         Caption         =   "Work Force"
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
         Left            =   2430
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   720
      Left            =   120
      TabIndex        =   27
      Top             =   2640
      Width           =   3855
      Begin VB.OptionButton optList 
         Caption         =   "List"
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
         Left            =   2880
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   280
         Width           =   735
      End
      Begin VB.OptionButton optPaySlip 
         Caption         =   "Pay Slip"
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
         Left            =   1800
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   280
         Width           =   975
      End
      Begin VB.OptionButton optSheet 
         Caption         =   "Salary Sheet"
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
         Left            =   240
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   280
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Generate &Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   1320
      TabIndex        =   6
      Top             =   7980
      Width           =   1935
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
      Height          =   415
      Left            =   3480
      TabIndex        =   7
      Top             =   7980
      Width           =   1695
   End
   Begin VB.Frame framName 
      Height          =   4329
      Left            =   6214
      TabIndex        =   60
      Top             =   3354
      Visible         =   0   'False
      Width           =   2756
      Begin VB.TextBox txtName4 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   780
         Left            =   104
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   11
         Top             =   3406
         Width           =   2535
      End
      Begin VB.TextBox txtName3 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   780
         Left            =   104
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   10
         Top             =   2418
         Width           =   2535
      End
      Begin VB.TextBox txtName2 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   780
         Left            =   104
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   9
         Top             =   1430
         Width           =   2535
      End
      Begin VB.TextBox txtName1 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   780
         Left            =   104
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   8
         Top             =   442
         Width           =   2535
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Name 4 : "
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
         Height          =   260
         Left            =   104
         TabIndex        =   64
         Top             =   3172
         Width           =   2535
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Name 3 : "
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
         Height          =   260
         Left            =   104
         TabIndex        =   63
         Top             =   2184
         Width           =   2535
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Name 2 : "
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
         Height          =   260
         Left            =   104
         TabIndex        =   62
         Top             =   1196
         Width           =   2535
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Name 1 : "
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
         Height          =   260
         Left            =   104
         TabIndex        =   61
         Top             =   208
         Width           =   2535
      End
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   819
      Left            =   0
      TabIndex        =   38
      Top             =   7800
      Width           =   9100
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Salary Sheet Pay Slip Report"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   495
      Left            =   240
      TabIndex        =   37
      Top             =   240
      Width           =   4200
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   36
      Top             =   0
      Width           =   9100
   End
End
Attribute VB_Name = "frmRptSalarySheetPaySlip"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Sub Sleep Lib "Kernel32.dll" (ByVal dwMilliseconds As Long)

Private Sub cboDept_Click()
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboSubDept_Click()
    chkFromTo.Value = 0
End Sub

Private Sub ChkBankStatement_Click()
  chkSetName.Enabled = True
End Sub

Private Sub chkFromTo_Click()
    If chkFromTo.Value = vbChecked Then
        If boJRMgt = True Then
        EmpCodeMonthlySalary txtFrom, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
         EmpCodeMonthlySalary txtTo, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
   
        ElseIf optStaff = True Then
         EmpCodeMonthlySalary txtFrom, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
         EmpCodeMonthlySalary txtTo, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
        Else
           EmpCodeMonthlySalary txtFrom, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
         EmpCodeMonthlySalary txtTo, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
       
        End If
        lblFrom.Enabled = True
        txtFrom.Enabled = True
        txtFrom.ListIndex = -1
        lblTo.Enabled = True
        txtTo.Enabled = True
        txtTo.ListIndex = -1
        txtFrom.SetFocus
    Else
        lblFrom.Enabled = False
        txtFrom.ListIndex = -1
        txtFrom.Enabled = False
        lblTo.Enabled = False
        txtTo.ListIndex = -1
        txtTo.Enabled = False
    End If
End Sub

Private Sub chkSetName_Click()
  If chkSetName.Value = 1 Then
    Me.width = 9125
    framName.Visible = True
  Else
    txtName1.Text = ""
    txtName2.Text = ""
    txtName3.Text = ""
    txtName4.Text = ""
    Me.width = 6460
    framName.Visible = False
  End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()

Dim V_Status As String, V_TotalPaid As Integer, V_TotalUnPaid As Integer, tblName As String

If Len(cboMonthName) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
''    If Len(cboDept) = 0 Then
''        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
''        cboDept.SetFocus
''        Exit Sub
''    End If
If (Len(txtFrom) <> 0 And Len(txtTo) = 0) Or (Len(txtTo) <> 0 And Len(txtFrom) = 0) Then
  MsgBox "'From Emp Code' or 'To Emp Code' is Empty", vbInformation, cnstMsgInfo
  Exit Sub
End If

''     If optStaff.Value = True And Len(cboBankName) = 0 Then
''
''        MsgBox "Select Name of Bank", vbInformation, cnstMsgInfo
''        cboMonthName.SetFocus
''
''     End If

If optHeldUp.Value = True Then
  V_Status = "EMPLOYEE LIST (HELD UP - SALARY) FOR THE MONTH OF"
ElseIf optAll.Value = True Then
  V_Status = "EMPLOYEE LIST FOR THE MONTH OF"
ElseIf optPaid.Value = True Then
  V_Status = "EMPLOYEE LIST (PAID - SALARY) FOR THE MONTH OF"
ElseIf optUnPaid.Value = True Then
  V_Status = "EMPLOYEE LIST (UN PAID - SALARY) FOR THE MONTH OF"
End If

If chkPrev.Value = vbChecked Then
  tblName = "Salary_And_Wages_ML"
ElseIf chkJun16.Value = vbChecked Then
  tblName = "Salary_And_Wages_June16"
Else
  tblName = "Salary_And_Wages"
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
Set r = New ADODB.Recordset
Set R1 = New ADODB.Recordset

MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc;"
MainComm.Execute

If Chkbonus.Value = 0 And ChkPIB = 0 Then
''        StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
''        r.Open StrRecord, MainConn, adOpenStatic
''        If r.EOF = False And r.BOF = False Then
''            MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
''
''            Screen.MousePointer = vbDefault
''        Exit Sub
''        End If
''        r.Close
'
''  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM rptab;"
''  MainComm.Execute
''
''  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO rptab(DEPT) VALUES ('" & cboBankName & "')"
''  MainComm.Execute


'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'-------------------------------------- Query for Salary sheet / list----------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'

Dim Insert_Query As String

StrRecord = ""
 
Insert_Query = "INSERT INTO [Temp_Salary_And_Wages_WithAcc]([Name],[Address],[BankName],[BankAdd],[BankAccNo],[Accno],[Year],[Month],[EmployeeCode],[JoiningDate]" _
                & "    ,[EmpName],[Designation],[DeptName],[SubDeptName],[RatePay],[WorkDays],[AttenDays],[CasLeaveDay],[MedLeaveDay],[EarLeaveDay],[OTHours],[FoodDays]" _
                & "    ,[Basic],[HouseRent],[Medical],[Transport],[SpAllow],[WEarned],[OTPay],[FoodPay],[AttenBonus],[OthersE],[AbsentDay],[AbsAmount],[PIB_Days],[PIB],[FracPay],[TransAllow]" _
                & "    ,[DinnerAllow],[FoodAllow],[TransportD],[OthersD],[GrossPayD],[Subs],[Cont],[Loan],[Interest],[FracPayD],[NetPayTK],[OneT],[FiveH],[OneH],[Fifty],[Twenty],[Ten],[Five],[Two],[One],[Wstatus],[Stamp],[Paid],[TransDay],[TransPay])"

StrRecord = "SELECT  dbo.Company_Information.Name,dbo.Company_Information.Address,CASE WHEN LEFT(dbo.Emp_Account.HeldUp,1)='Y' OR dbo.New_Bank_Name.BankName IS NULL THEN '=N/A=' ELSE dbo.New_Bank_Name.BankName END AS BankName," _
                & "     dbo.New_Bank_Name.BankAdd,dbo.New_Bank_Account.BankAccNo,dbo.Emp_Account.Accno,dbo." & tblName & ".Year, dbo." & tblName & ".Month," _
                & "     dbo." & tblName & ".EmployeeCode, dbo.Employee_Information.JoiningDate, LTRIM(dbo.Employee_Information.Name) AS EmpName," _
                & "     dbo.Employee_Information.Designation, dbo." & tblName & ".DeptName, dbo." & tblName & ".SubDeptName, dbo." & tblName & ".RatePay," _
                & "     dbo." & tblName & ".WorkDays, dbo." & tblName & ".AttenDays, dbo." & tblName & ".CasLeaveDay," _
                & "     dbo." & tblName & ".MedLeaveDay, dbo." & tblName & ".EarLeaveDay, dbo." & tblName & ".OTHours, dbo." & tblName & ".FoodDays," _
                & "     dbo." & tblName & ".Basic, dbo." & tblName & ".HouseRent, dbo." & tblName & ".Medical, dbo." & tblName & ".Transport," _
                & "     dbo." & tblName & ".SpAllow, dbo." & tblName & ".WEarned, dbo." & tblName & ".OTPay, dbo." & tblName & ".FoodPay," _
                & "     dbo." & tblName & ".AttenBonus, dbo." & tblName & ".OthersE, dbo." & tblName & ".AbsentDay, dbo." & tblName & ".AbsAmount," _
                & "     dbo." & tblName & ".PIB_Days, dbo." & tblName & ".PIB, dbo." & tblName & ".FracPay, dbo." & tblName & ".TransAllow," _
                & "     dbo." & tblName & ".DinnerAllow, dbo." & tblName & ".FoodAllow, dbo." & tblName & ".TransportD, dbo." & tblName & ".OthersD," _
                & "     dbo." & tblName & ".GrossPayD, dbo." & tblName & ".Subs, dbo." & tblName & ".Cont, dbo." & tblName & ".Loan," _
                & "     dbo." & tblName & ".Interest, dbo." & tblName & ".FracPayD, dbo." & tblName & ".NetPayTK, dbo." & tblName & ".OneT," _
                & "     dbo." & tblName & ".FiveH, dbo." & tblName & ".OneH, dbo." & tblName & ".Fifty, dbo." & tblName & ".Twenty," _
                & "     dbo." & tblName & ".Ten, dbo." & tblName & ".Five, dbo." & tblName & ".Two, dbo." & tblName & ".One," _
                & "     dbo." & tblName & ".WSTATUS, dbo." & tblName & ".Stamp, dbo." & tblName & ".Paid, dbo." & tblName & ".TransDay, dbo." & tblName & ".TransPay FROM dbo.New_Bank_Name INNER JOIN " _
                & "     dbo.Emp_Account ON dbo.New_Bank_Name.BankID = dbo.Emp_Account.BankID INNER JOIN " _
                & "     dbo.New_Bank_Account ON dbo.New_Bank_Name.BankID = dbo.New_Bank_Account.BankID RIGHT OUTER JOIN " _
                & "     dbo." & tblName & " INNER JOIN dbo.Company_Information ON dbo.Company_Information.ID = dbo." & tblName & ".ComID INNER JOIN " _
                & "     dbo.Employee_Information ON dbo." & tblName & ".EmployeeCode = dbo.Employee_Information.EmployeeCode ON " _
                & "     dbo.Emp_Account.empcode = dbo." & tblName & ".EmployeeCode " _
                & "    WHERE " & tblName & ".ComID=" & CompanyID & " And " & tblName & ".Wstatus='" & Frame3.Tag & "' AND " & tblName & ".Year='" & PeriodYear & "' AND " & tblName & ".Month='" & cboMonthName.Text & "'"
                
                
    If cboBankName.Text <> "" Then
     
       If cboBankName.Text = "=N/A=" Then
       
         StrRecord = StrRecord + " AND (dbo.Emp_Account.AccNo IN (NULL,'','=N/A=') OR  dbo.Emp_Account.AccNo IS NULL OR LEFT(dbo.Emp_Account.HeldUp,1)='Y')"
        
       Else
       
         StrRecord = StrRecord + " AND dbo.New_Bank_Name.BankName='" & cboBankName.Text & "'"
        
         StrRecord = StrRecord + " AND (dbo.Emp_Account.AccNo IS NOT NULL OR dbo.Emp_Account.AccNo <> '')"
        
         StrRecord = StrRecord + " AND LEFT(dbo.Emp_Account.HeldUp,1)='N'"
       
       End If
    End If
                              
    If cboDept.Text <> "" Then StrRecord = StrRecord + " AND " & tblName & ".DeptName='" & cboDept.Text & "'"
    
    If cboSubDept.Text <> "" Then StrRecord = StrRecord + " AND " & tblName & ".SubDeptName='" & cboSubDept.Text & "'"
 
    If chkFromTo = vbChecked Then StrRecord = StrRecord + " AND " & tblName & ".EmployeeCode BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'"
    
    '-- Check ML
     
    If chkShowML = vbChecked Or chkPrev = vbChecked Then
      StrRecord = StrRecord + " AND " & tblName & ".EntryStatus = 'M'"
    Else
      StrRecord = StrRecord + " AND " & tblName & ".EntryStatus <> 'M'"
    End If

   
'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'-------------------------------------- List ----------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'


     '---------------------------------
     
If optList.Value = True Then
            
 '................... Check Condition...................................
 
 
        '--- without Held Up ---'
        
        If optAll.Value = True Then
        
          StrRecord = StrRecord + " AND " & tblName & ".HeldUp=0 "
        
        End If
        
        
        '--- Only Held Up ---'
        
        
        If optHeldUp.Value = True Then
        
            StrRecord = StrRecord + " AND " & tblName & ".HeldUp=1"
        
        End If
         
          '---------------- Count Total Paid Employee and Total UnPaid Employee ---------------------'
     
    r.Open StrRecord + " AND " & tblName & ".Paid=1 ", MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then V_TotalPaid = r.RecordCount
    r.Close
  
    r.Open StrRecord + " AND " & tblName & ".Paid=0 ", MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then V_TotalUnPaid = r.RecordCount
    r.Close

        '--- Only Paid ---'

        If optPaid.Value = True Then
        
            StrRecord = StrRecord + " AND " & tblName & ".Paid=1 "
        
        End If
        
        
        '--- Only Un Paid ---'
        
         
        If optUnPaid.Value = True Then
        
           StrRecord = StrRecord + " AND " & tblName & ".Paid=0 "
        
        End If
 
 
 
  StrRecord = Insert_Query + StrRecord + " ORDER BY " & tblName & ".EmployeeCode "
 
   
    MainComm.CommandText = StrRecord
    MainComm.Execute
    
    StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages_WithAcc;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
      MsgBox "Record not found", vbCritical, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    r.Close

  '---------------- Total Paid Employee and Total UnPaid Employee ---------------------'
  
   
'    StrRecord = " SELECT Count(Temp_Salary_And_Wages_WithAcc.EmployeeCode) AS TotalPaid FROM Temp_Salary_And_Wages_WithAcc WHERE Temp_Salary_And_Wages_WithAcc.Paid=1 ;"
'    r.Open StrRecord, MainConn, adOpenStatic
'    If r.EOF = False And r.BOF = False Then V_TotalPaid = r![TotalPaid]
'    r.Close
'
'
'    StrRecord = " SELECT Count(Temp_Salary_And_Wages_WithAcc.EmployeeCode) AS TotalPaid FROM Temp_Salary_And_Wages_WithAcc WHERE Temp_Salary_And_Wages_WithAcc.Paid=0 ;"
'    r.Open StrRecord, MainConn, adOpenStatic
'    If r.EOF = False And r.BOF = False Then V_TotalUnPaid = r![TotalPaid]
'    r.Close


    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET Basic=" & V_TotalPaid & ",WEarned=" & V_TotalUnPaid & ";"
    MainComm.Execute

'--------------------------------------------------------------------------------------'
    If boJRMgt = False Then
      MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc WHERE Left(EmployeeCode,2)='JR';"
      MainComm.Execute
    End If

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET GradeNo='ST';"  'NetPayTK with Stamp
    MainComm.Execute

    StrRecord = "SELECT Name,Address FROM Company_Information WHERE ID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET Name='" & r![Name] & "',Address='" & r![Address] & "',Status='" & V_Status & "';"
      MainComm.Execute
    End If
    r.Close
  
  '-- Insert data from temp table to record set

 StrRecord = "SELECT * FROM Temp_Salary_And_Wages_WithAcc"
 r.Open StrRecord, MainConn, adOpenStatic
    
    
 '-- Clear temp table Temp_Salary_And_Wages_WithAcc
 
 MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc;"
 MainComm.Execute


    '--- set report ----------
    
    If optPaid.Value = True Or optUnPaid.Value = True Then
      Set Report = Appl.OpenReport(ReportPath & "list of un paid_New.rpt")
    
    Else
      Set Report = Appl.OpenReport(ReportPath & "employee list_New.rpt")
    
    End If

  '--- Preview report ----------

    Report.DiscardSavedData

    frmMainReport.CRVIEWER.ReportSource = Report
    Report.Database.SetDataSource r
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1


  '--- Reset Record set ----------
     r.Close
    Set r = Nothing
    Set R1 = Nothing
    Screen.MousePointer = vbDefault
    Exit Sub
  End If


'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'------------------------------- Salary Sheet / Pay Slip -------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'

'------------------------------- Query for Pay Slip -------------------------------'

If optPaySlip.Value = True Then

 '................... Check Condition...................................
     
      StrRecord = StrRecord + " ORDER BY " & tblName & ".EmployeeCode; "
      
End If

StrRecord = Insert_Query + StrRecord

MainComm.CommandText = StrRecord
  
MainConn.BeginTrans
MainComm.Execute
  
'--- Check if Record not Found

  StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages_WithAcc;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.RecordCount = 0 Then
    MsgBox "Select Proper Category/Record not found", vbCritical, cnstMsgInfo
    MainConn.RollbackTrans
    Screen.MousePointer = vbDefault
    Exit Sub
  End If
  r.Close

'--- Delete All Junior Managemnet

  If boJRMgt = False Then
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc WHERE Left(EmployeeCode,2)='JR';"
    MainComm.Execute
  End If

'--- Update Doller Rate

  StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND ComID=" & CompanyID & ";"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET DollarRate=" & r![Rate] & ";"
    MainComm.Execute
  End If
  r.Close

'-----------NetPayTK  Convert To Words -----------

'
'    StrRecord = "SELECT EmployeeCode,NetPayTK FROM Temp_Salary_And_Wages_WithAcc GROUP BY EmployeeCode,NetPayTK;"
'    r.Open StrRecord, MainConn, adOpenStatic
'    If r.EOF = False And r.BOF = False Then
'     Do Until r.EOF
'       MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET Status='" & ConvertToWords(r![NetPayTK]) & "' WHERE EmployeeCode='" & r![EmployeeCode] & "';"
'       MainComm.Execute
'       r.MoveNext
'     Loop
'    End If
'    r.Close

'-----------SUM OF NetPayTK AS NetAmount OF  STAFF SALARY FOR Bank Forwarding and Bank Statement-----------
  
    txtNetAmount.Text = "0"
     
    StrRecord = "SELECT SUM(NetPayTK) AS SUMNETPAY FROM Temp_Salary_And_Wages_WithAcc;"
    r.Open StrRecord, MainConn, adOpenStatic
    If IsNull(r![SUMNETPAY]) = True Then
       txtNetAmount.Text = 0
    Else
       txtNetAmount.Text = r![SUMNETPAY]
    End If
    r.Close
    
    '-- Update PF Joining / Subs Todate Balance --

    If ChkBankForwarding.Value = False Then
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET BankAdd = '';"
      MainComm.Execute
   
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET Cont = 0;"
      MainComm.Execute
    
      MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.BankAdd = LEFT(B.PFMonth,3) + ', ' + B.PFYear FROM Temp_Salary_And_Wages_WithAcc A" _
            & " INNER JOIN New_Emp_PF_Member B ON A.EmployeeCode = B.EmpCode WHERE B.ComID = " & CompanyID & " AND B.PFMember = 1;"
      MainComm.Execute
    
      MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.Cont = B.OpenBalTK + B.ToDateBalTK FROM Temp_Salary_And_Wages_WithAcc A" _
            & " INNER JOIN Acc_New_Ledger B ON A.EmployeeCode = B.EmpCode WHERE B.ComID = " & CompanyID & " AND legStatus = 'S' AND FinalSettle = 'N';"
      MainComm.Execute
    End If

    If optPaySlip.Value = True Then
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET TransAllow = TransAllow + TransPay;"
      MainComm.Execute
      
      If ChkBankForwarding.Value = False Then
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET BankAccNo = '';"
        MainComm.Execute
        MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.BankAccNo = B.PFCode FROM Temp_Salary_And_Wages_WithAcc A" _
              & " INNER JOIN Acc_New_Ledger B ON A.EmployeeCode = B.EmpCode WHERE B.ComID = " & CompanyID & " AND B.legStatus = 'S' AND Len(A.BankAdd)>0;"
        MainComm.Execute
      End If
    End If

    If chkShowML.Value = vbChecked Or chkPrev.Value = vbChecked Then
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET Status = ' (ML EMPLOYEE)';"
    Else
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET Status = ' ';"
    End If
    MainComm.Execute

  MainConn.CommitTrans

  '-- Insert data from temp table to record set

 StrRecord = "SELECT * FROM Temp_Salary_And_Wages_WithAcc"
 
    r.Open StrRecord, MainConn, adOpenStatic
    
    
 '-- Clear  temp table Temp_Salary_And_Wages_WithAcc
 
 MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc;"
 MainComm.Execute


'----------------------------------
'----------- PIB Checked-----------
'----------------------------------

ElseIf ChkPIB = True Then


                StrRecord = "SELECT dbo.Company_Information.Name AS NAME," _
                               & " dbo." & tblName & ".Month , dbo." & tblName & ".Year, " _
                               & " dbo." & tblName & ".DeptName, dbo." & tblName & ".SubDeptName, COUNT(*) AS TotalEmp, SUM(dbo." & tblName & ".PIB_Days)" _
                               & " AS PIB_Days, SUM(dbo." & tblName & ".PIB) AS PIB" _
                               & " FROM         dbo." & tblName & " INNER JOIN" _
                               & " dbo.Company_Information ON dbo." & tblName & ".ComID = dbo.Company_Information.ID" _
                               & " WHERE     (dbo." & tblName & ".Month ='" & cboMonthName.Text & "') AND (dbo." & tblName & ".Year = '" & PeriodYear & "') AND (dbo." & tblName & ".Wstatus = '" & Frame3.Tag & "')" '' AND (dbo." & tblName & ".PIB > 0)"
                
                If Len(cboDept) > 0 Then
                
                    StrRecord = StrRecord + " AND DeptName ='" & cboDept.Text & "' "

                End If
                
                      StrRecord = StrRecord + " GROUP BY dbo." & tblName & ".ComID, dbo." & tblName & ".Month, dbo." & tblName & ".Year, dbo." & tblName & ".DeptName," _
                    & " dbo." & tblName & ".SubDeptName , dbo.Company_Information.Name" _
                    & " ORDER BY NAME, dbo." & tblName & ".Month, dbo." & tblName & ".Year, dbo." & tblName & ".DeptName," _
                 & " dbo." & tblName & ".SubDeptName ;"
                                            
             
 '-- Insert data from temp table to record set

    r.Open StrRecord, MainConn, adOpenStatic
    

 '----------- Atten Bonus Checked-----------
 
Else

  MainComm.CommandText = "SET NOCOUNT ON delete from Temp_AttenBonus;"
  MainComm.Execute

  MainComm.CommandText = "Exec Proc_AttenBonus " & CompanyID & "," & PeriodYear & ",'" & cboMonthName.Text & "' ;"
  MainComm.Execute
  
  
    '-- Insert data from temp table to record set

 StrRecord = "SELECT * FROM Temp_AttenBonus"
    r.Open StrRecord, MainConn, adOpenStatic
    
    
 '-- Clear  temp table Temp_Salary_And_Wages_WithAcc
 
 MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_AttenBonus;"
 MainComm.Execute


End If

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

'Report Show

'------------------------------- 1 -------------------------------'

If Chkbonus.Value = False And ChkPIB = False Then


'------------------------- 1.1 -------Sheet--------------'

  If optSheet.Value = True Then
  
    If optStaff.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "salary sheet staff_New.rpt")
    Else
      Set Report = Appl.OpenReport(ReportPath & "salary sheet_New.rpt")
    End If
      
      
 '----------------------- 1.2 -----------pay Slip worker----------'
    ElseIf optWorkForce.Value = True And optPaySlip.Value = True Then
    
    
    '----------- 1.2.1 --------Beneficiary Copy-------'
    
    If chkBenCopy.Value = True Then
  
  
    '----- 1.2.1.1 -----'
   
        If rdbEngPaySlip.Value = True Then
          Set Report = Appl.OpenReport(ReportPath & "Pay Slip_New.rpt")
            
    '----- 1.2.1.2 -----'
        ElseIf rdbBanPaySlip.Value = True Then
        
          Set Report = Appl.OpenReport(ReportPath & "pay slip Bangla_New.rpt")
       
         
    '----- 1.2.1.3 -----'
 
        ElseIf rdbMLPaySlip.Value = True Then
          Set Report = Appl.OpenReport(ReportPath & "pay slip For ML Worker_New.rpt")
        
        End If
          
   '----------- 1.2.2 --------Bank Statement Worker------'
    
    ElseIf optPaySlipBank.Value = True Then
        If cboBankName.Text = "=N/A=" Then
          Set Report = Appl.OpenReport(ReportPath & "pay slip Bangla_New.rpt")
        Else
          Set Report = Appl.OpenReport(ReportPath & "pay slip Bangla_New_BANK.rpt")
        End If
        
    ElseIf ChkBankStatement.Value = True Then
   
       ''If cboBankName.Text <> "=N/A=" And Len(cboBankName.Text) > 0 Then
         Set Report = Appl.OpenReport(ReportPath & "rptBank_Statement_Worker_New.rpt")
         Report.FormulaFields(8).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
         
       ''Else
       ''  Set Report = Appl.OpenReport(ReportPath & "rptBank_Statement_Worker_New.rpt")
       ''  ''Set Report = Appl.OpenReport(ReportPath & "Staff_Salary\rptBank_Statement_DEM_NEW.rpt")
       ''  Report.FormulaFields(8).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
      ''End If
      
 '------------- 1.2.3 ---------Bank Forwarding Worker----'
 
    ElseIf ChkBankForwarding.Value = True Then
        
       If cboBankName.Text <> "=N/A=" And Len(cboBankName.Text) > 0 Then
         Set Report = Appl.OpenReport(ReportPath & "rptBank_Forwarding_Worker_New.rpt")
         Report.FormulaFields(7).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
       Else
         Set Report = Appl.OpenReport(ReportPath & "rptBank_Forwarding_DEM_Worker_New.rpt")
         Report.FormulaFields(7).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
      End If
      

 '----------- 1.2.4 -----------Acknowledgement worker----'
    Else
      If Len(cboBankName) = 0 Or cboBankName.Text = "=N/A=" Then
        Set Report = Appl.OpenReport(ReportPath & "rptSalaryAcknow_New.rpt")
      Else
        Set Report = Appl.OpenReport(ReportPath & "rptSalaryAcknow_New_Bank.rpt")
      End If
    End If
    
    
    
   '--------------------- 1.3 -------------------Pay Slip Multiple staff----'
   
  ElseIf optStaff.Value = True And optPaySlip.Value = True And chkMultiSlip.Value = True Then
    If cboBankName.Text = "=N/A=" Then
      Set Report = Appl.OpenReport(ReportPath & "pay slip for staff multiP_NA_New.rpt")
    Else
      Set Report = Appl.OpenReport(ReportPath & "pay slip for staff multiP_New.rpt")
    End If
  
  
  '------------------------- 1.4 ------------------- Pay Slip staff------'
  
  ElseIf optStaff.Value = True And optPaySlip.Value = True Then


 '------------- 1.4.1 -------Beneficiary Copy staff-----'
  
  
    If chkBenCopy.Value = True Then
    
    If rdbMLPaySlip.Value = True Then
     Set Report = Appl.OpenReport(ReportPath & "Staff_Salary\rptSalary_PaySlip_ML_NEW.rpt")
     Else
    
      Set Report = Appl.OpenReport(ReportPath & "Staff_Salary\rptSalary_PaySlip_Ben_NEW.rpt")
     
    End If
    
    
     '------------- 1.4.2 -------Acknowledgement staff-----'
  
  
    ElseIf chkAcknowledgement.Value = True Then

''      If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
''        Set Report = Appl.OpenReport(ReportPath & "Staff_Salary\rptSalary_PaySlip_Ack_NEW_Dept.rpt")
''      Else
''        Set Report = Appl.OpenReport(ReportPath & "Staff_Salary\rptSalary_PaySlip_Ack_NEW.rpt")
''      End If

      If Len(cboBankName) = 0 Or cboBankName.Text = "=N/A=" Then
        Set Report = Appl.OpenReport(ReportPath & "Staff_Salary\rptSalary_PaySlip_Ack_Cash.rpt")
      Else
        Set Report = Appl.OpenReport(ReportPath & "Staff_Salary\rptSalary_PaySlip_Ack_Bank.rpt")
      End If
      
     '------------- 1.4.3 --------Bank Statement staff----'
     
    ElseIf ChkBankStatement.Value = True Then
      If cboBankName.Text <> "=N/A=" Then
        Set Report = Appl.OpenReport(ReportPath & "Staff_Salary\rptBank_Statement_NEW.rpt")
        Report.FormulaFields(8).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
    
      Else
        Set Report = Appl.OpenReport(ReportPath & "Staff_Salary\rptBank_Statement_DEM_NEW.rpt")
        Report.FormulaFields(8).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
      End If

 '------------- 1.4.4 ---------Bank Forwarding staff----'
 
    ElseIf ChkBankForwarding.Value = True Then
      Set Report = Appl.OpenReport(ReportPath & "Staff_Salary\rptBank_Forwarding_NEW.rpt")
      Report.FormulaFields(7).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
    
 '------------- 1.4.5 ------------'
 
    Else
      Set Report = Appl.OpenReport(ReportPath & "pay slip for staff_New.rpt")
       End If

'------------------------ 1.5------------Pay Slip JRMgt-----------'

  ElseIf optJRMgt.Value = True And optPaySlip.Value = True Then
    If chkBenCopy.Value = True Then
      Set Report = Appl.OpenReport(ReportPath & "beneficiary copy JR.rpt")
     Else
      Set Report = Appl.OpenReport(ReportPath & "pay slip for jr.rpt")
    End If
    
    
  End If


'------------------------------- 2 -------------------------------'

ElseIf ChkPIB = True Then
  Set Report = Appl.OpenReport(ReportPath & "PIB Summary_New.rpt")
    If Frame3.Tag = "W" Then
    Report.FormulaFields(2).Text = "' WORKER '"
    ElseIf Frame3.Tag = "F" Then
    Report.FormulaFields(2).Text = "' STAFF '"
    End If

'------------------------------- 3 -------------------------------'

Else
  Set Report = Appl.OpenReport(ReportPath & "RptAttenbonusSummary.rpt")

End If

Report.DiscardSavedData
frmMainReport.CRVIEWER.ReportSource = Report
Report.Database.SetDataSource r

''If optWorkForce.Value = True And optPaySlip.Value = True And ChkBankStatement.Value = True Then
If optPaySlip.Value = True And ChkBankStatement.Value = True Then
  Report.ParameterFields.GetItemByName("SetName1").AddCurrentValue txtName1.Text
  Report.ParameterFields.GetItemByName("SetName2").AddCurrentValue txtName2.Text
  Report.ParameterFields.GetItemByName("SetName3").AddCurrentValue txtName3.Text
  Report.ParameterFields.GetItemByName("SetName4").AddCurrentValue txtName4.Text
End If

frmMainReport.CRVIEWER.ViewReport
frmMainReport.Show 1


'frmMainReport.Text1.Text = ""
'    Set MainComm = New ADODB.Command
'        MainComm.ActiveConnection = MainConn
'        MainComm.CommandTimeout = 500
'    MainConn.BeginTrans
'    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
'    MainComm.Execute
'    MainConn.CommitTrans

'End If
'    frmMainReport.Show 1

'    CrystalReport1.PrintReport
'
'    Screen.MousePointer = vbDefault
If ChkPIB = True Then r.Close
Set r = Nothing
Set R1 = Nothing

'    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
'    MainComm.Execute
End Sub

Private Sub Form_Load()

MDIfrmMain.lblCaption.Caption = "Report - Salary Sheet / Pay Slip"
If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"

Call DeptName(cboDept)
Call prcMonthName(cboMonthName)
cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))

optJRMgt.Enabled = False
optStaff.Enabled = False

' Call prcConReport(CrystalReport1)
Set r = New ADODB.Recordset
StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
r.Open StrRecord, MainConn, adOpenStatic
If r![JRmgt] = 1 Then optJRMgt.Enabled = True
If r![Staff] = 1 Then optStaff.Enabled = True
r.Close

StrRecord = "SELECT BankName FROM New_Bank_Name WHERE CompID=" & CompanyID & ";"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    cboBankName.AddItem r![BankName]
    r.MoveNext
  Loop
End If
r.Close
Screen.MousePointer = vbDefault
Set r = Nothing

''If CompanyID = 5 Or CompanyID = 13 Then optPaySlipBank.Visible = True

End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptSalarySheetPaySlip = Nothing
End Sub

Private Sub optJrMgt_Click()
    Frame3.Tag = "J"
'    chkAcknowledgement.Visible = False
'    chkMultiSlip.Visible = False
'    If optPaySlip.Value = True Then chkBenCopy.Visible = True
    
   ' FrameBenCopy.Visible = False
      
End Sub

Private Sub optList_Click()
'    chkMultiSlip.Visible = False
'    chkBenCopy.Visible = False
'    ChkBankForwarding.Visible = False
'    ChkBankStatement.Visible = False
    'FrameBenCopy.Visible = False
End Sub

Private Sub optPaySlip_Click()
'    chkBenCopy.Visible = True
'    If CompanyID <> 5 Then chkMultiSlip.Visible = False Else chkMultiSlip.Visible = True
'    If optStaff.Value = True Then chkMultiSlip.Visible = True
'
'    If optWorkForce.Value = True Or optStaff.Value = True Then
'        chkAcknowledgement.Visible = True
'        ChkBankStatement.Visible = True
'        ChkBankForwarding.Visible = True
'        If optWorkForce.Value = True Then
'         FrameBenCopy.Visible = True
'
'        End If
'    End If
End Sub

Private Sub optSheet_Click()
'    chkMultiSlip.Visible = False
'    chkBenCopy.Visible = False
'    ChkBankForwarding.Visible = False
'    ChkBankStatement.Visible = False
        
    ' FrameBenCopy.Visible = False
End Sub

Private Sub optStaff_Click()

    Frame3.Tag = "F"
    
'    If optPaySlip.Value = True Then
'        chkMultiSlip.Visible = True
'        chkBenCopy.Visible = True
'        chkAcknowledgement.Visible = True
'       ' FrameBenCopy.Visible = False
'    End If
    
End Sub

Private Sub optWorkForce_Click()
    Frame3.Tag = "W"
'    If CompanyID <> 5 Then chkMultiSlip.Visible = False
''    chkBenCopy.Visible = False
'    If CompanyID <> 5 Then ChkBankStatement.Visible = False
'    If optPaySlip.Value = True Then
'        chkAcknowledgement.Visible = True
'
'         ' FrameBenCopy.Visible = True
'
'    End If
End Sub

Private Sub txtFrom_Click()
    If txtFrom.Text <> "" Then txtTo.Text = txtFrom.Text
End Sub

Private Sub txtName1_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub

Private Sub txtName2_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub

Private Sub txtName3_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub

Private Sub txtName4_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
