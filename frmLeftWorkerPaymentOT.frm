VERSION 5.00
Begin VB.Form frmLeftWorkerPaymentOT 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8021
   ClientLeft      =   2041
   ClientTop       =   2431
   ClientWidth     =   6695
   ControlBox      =   0   'False
   Icon            =   "frmLeftWorkerPaymentOT.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8021
   ScaleWidth      =   6695
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   855
      Left            =   3840
      TabIndex        =   44
      Top             =   1080
      Width           =   2655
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
         Left            =   240
         TabIndex        =   48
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
         Height          =   375
         Left            =   240
         TabIndex        =   45
         Top             =   120
         Width           =   1935
      End
   End
   Begin VB.Frame Frame1 
      Height          =   5055
      Left            =   240
      TabIndex        =   18
      Top             =   1920
      Width           =   6255
      Begin VB.CheckBox ChkPaid 
         Caption         =   "Paid"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5520
         TabIndex        =   49
         Top             =   1440
         Width           =   705
      End
      Begin VB.TextBox txtothadd 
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
         Left            =   2130
         TabIndex        =   9
         Top             =   3450
         Width           =   3315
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
         Left            =   2130
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   3
         ToolTipText     =   "Select Name of Department"
         Top             =   1020
         Width           =   3315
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
         Left            =   2130
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         ToolTipText     =   "Select Sub Department"
         Top             =   1410
         Width           =   3315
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
         Left            =   2130
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   3315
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
         Left            =   2130
         Locked          =   -1  'True
         TabIndex        =   6
         ToolTipText     =   "Employee Name"
         Top             =   2190
         Width           =   3315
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
         Left            =   2130
         TabIndex        =   0
         Top             =   240
         Width           =   2025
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
         Left            =   3090
         Style           =   2  'Dropdown List
         TabIndex        =   2
         ToolTipText     =   "Select Name of Month"
         Top             =   630
         Width           =   2355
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
         Left            =   2130
         MaxLength       =   4
         TabIndex        =   1
         Top             =   630
         Width           =   885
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
         Left            =   2130
         Locked          =   -1  'True
         TabIndex        =   7
         ToolTipText     =   "Employee Salary"
         Top             =   2610
         Width           =   3315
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
         Left            =   2130
         TabIndex        =   11
         Top             =   4290
         Width           =   3315
      End
      Begin VB.TextBox txtfracpay 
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
         Left            =   2130
         TabIndex        =   8
         Top             =   3030
         Width           =   3315
      End
      Begin VB.CheckBox CHKFRAC 
         Appearance      =   0  'Flat
         Caption         =   "Add Last Month Fraction Deduction."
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
         Height          =   195
         Left            =   240
         TabIndex        =   19
         Top             =   4710
         Width           =   4095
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
         Left            =   2130
         TabIndex        =   10
         Top             =   3870
         Width           =   3315
      End
      Begin VB.Label Label9 
         Caption         =   "Others Addition"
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
         TabIndex        =   47
         Top             =   3450
         Width           =   1635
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
         Left            =   1890
         TabIndex        =   46
         Top             =   3450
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
         Left            =   240
         TabIndex        =   39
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
         Left            =   1890
         TabIndex        =   38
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
         Left            =   1890
         TabIndex        =   37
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
         Left            =   240
         TabIndex        =   36
         Top             =   1410
         Width           =   1425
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
         Left            =   240
         TabIndex        =   35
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
         Left            =   1890
         TabIndex        =   34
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
         Left            =   1890
         TabIndex        =   33
         Top             =   2220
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
         Left            =   240
         TabIndex        =   32
         Top             =   2220
         Width           =   495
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
         Left            =   240
         TabIndex        =   31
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
         Left            =   1890
         TabIndex        =   30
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
         Left            =   240
         TabIndex        =   29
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
         Left            =   1890
         TabIndex        =   28
         Top             =   630
         Width           =   255
      End
      Begin VB.Label Label4 
         Caption         =   "Others Deduction"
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
         TabIndex        =   27
         Top             =   4290
         Width           =   1635
      End
      Begin VB.Label Label1 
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
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   240
         TabIndex        =   26
         Top             =   2670
         Width           =   645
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
         Left            =   1890
         TabIndex        =   25
         Top             =   2640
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
         Left            =   1890
         TabIndex        =   24
         Top             =   4290
         Width           =   255
      End
      Begin VB.Label Label2 
         Caption         =   "Fracpay"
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
         TabIndex        =   23
         Top             =   3030
         Width           =   1065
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
         Height          =   225
         Index           =   6
         Left            =   1890
         TabIndex        =   22
         Top             =   3030
         Width           =   255
      End
      Begin VB.Label Label7 
         Caption         =   "Not. Pay Deduction"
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
         Left            =   240
         TabIndex        =   21
         Top             =   3870
         Width           =   1665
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
         Height          =   195
         Index           =   7
         Left            =   1890
         TabIndex        =   20
         Top             =   3870
         Width           =   255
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
      Left            =   3960
      TabIndex        =   12
      Top             =   7440
      Width           =   1035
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
      Left            =   5160
      TabIndex        =   13
      Top             =   7440
      Width           =   1065
   End
   Begin VB.Frame Frame2 
      Height          =   825
      Left            =   240
      TabIndex        =   14
      Top             =   1080
      Width           =   3465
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
         Left            =   2640
         TabIndex        =   16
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
         Left            =   1680
         TabIndex        =   15
         Top             =   240
         Value           =   -1  'True
         Width           =   885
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
         TabIndex        =   41
         Top             =   240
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
         Index           =   3
         Left            =   1320
         TabIndex        =   40
         Top             =   240
         Width           =   255
      End
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Caption         =   "Left/Absent/Resignation Payment OT"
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
      Height          =   615
      Left            =   240
      TabIndex        =   43
      Top             =   240
      Width           =   6015
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   42
      Top             =   0
      Width           =   7455
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   17
      Top             =   7080
      Width           =   7455
   End
End
Attribute VB_Name = "frmLeftWorkerPaymentOT"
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
    Txtothadd = "0.00"
    txtNotPayD.Text = "0.00"
    txtOthersD.Text = "0.00"
    Set r = New ADODB.Recordset
        StrRecord = "SELECT Name FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then txtEmpName.Text = r![Name]
        r.Close
        
        StrRecord = "SELECT NetPayTK,OthersD,FracpayD FROM Salary_And_WagesOT WHERE ((EmployeeCode='" & cboEmpCode.Text & "')" _
            & " AND (ComID=" & CompanyID & ") AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            txtEmpSalary.Text = Format(r![NetPayTK], "##0.00")
            'txtOthersD.Text = Format(r![OthersD], "##0.00")
            If CHKFRAC.Value = 1 Then
                txtfracpay.Text = Format(r![FracPayD], "##0.00")
            Else
                txtfracpay.Text = "0.00"
            End If
        Else
            
            txtEmpSalary.Text = "0.00"
            txtOthersD.Text = "0.00"
            txtfracpay.Text = "0.00"
        End If
        r.Close
    Set r = Nothing
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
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
          
          MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Salary_And_WagesOT.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_WagesOT" _
                & " ON (Employee_Information.EmployeeCode = Salary_And_WagesOT.EmployeeCode) AND (Employee_Information.ComID = Salary_And_WagesOT.ComID)" _
                & " WHERE (((Salary_And_WagesOT.Month)='" & cboMonthName.Text & "') AND ((Salary_And_WagesOT.Year)='" & TxtYear.Text & "') AND ((Salary_And_WagesOT.DeptName)='" & cboDept.Text & "')" _
                & " AND ((Salary_And_WagesOT.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_WagesOT.Paid)=1) AND ((Salary_And_WagesOT.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus)IN ('W', 'F')))" _
                & " GROUP BY Salary_And_WagesOT.EmployeeCode;"
          MainComm.Execute
          
          Else
          MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode) SELECT Salary_And_WagesOT.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_WagesOT" _
                & " ON (Employee_Information.EmployeeCode = Salary_And_WagesOT.EmployeeCode) AND (Employee_Information.ComID = Salary_And_WagesOT.ComID)" _
                & " WHERE (((Salary_And_WagesOT.Month)='" & cboMonthName.Text & "') AND ((Salary_And_WagesOT.Year)='" & TxtYear.Text & "') AND ((Salary_And_WagesOT.DeptName)='" & cboDept.Text & "')" _
                & " AND ((Salary_And_WagesOT.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_WagesOT.Paid)=0 OR ((Salary_And_WagesOT.Paid)=1 AND (Salary_And_WagesOT.NetPayTk)=0)) AND ((Salary_And_WagesOT.ComID)=" & CompanyID & ") AND ((Employee_Information.WStatus)IN ('W', 'F')))" _
                & " GROUP BY Salary_And_WagesOT.EmployeeCode;"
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
       If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If

    If chkLeft.Value = 1 Then
    If ChkResign.Value = 0 Then
    chkLeft1 = 1
    ElseIf ChkResign.Value = 1 Then
    chkLeft1 = 2
    End If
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
    If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    DeleteRow = 0
        StrRecord = "SELECT EmpCode,PayDate FROM Left_Absent_PaymentOT WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
            & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Salary=1)) GROUP BY EmpCode,PayDate;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Salary already in requisition (Date - " & Format(r![PayDate], cnstDtFrmtD) & ")", vbInformation, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        r.Close
        StrRecord = "SELECT EmployeeCode FROM Salary_And_WagesOT WHERE ((EmployeeCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & ")" _
            & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & TxtYear.Text & "') AND (Paid=1)) GROUP BY EmployeeCode;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Salary already Paid", vbInformation, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        r.Close
    MainConn.BeginTrans
    
        If optCash.Value = True Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Left_Absent_PaymentOT(ComID,EmpCode,Month,Year,Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD,DeptName,SubDeptName,PayDate,CashPay,Absent,Othadd,DeleteRow,UserId,IDNo,EntryDate,EntryTime)" _
                & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonthName.Text & "','" & TxtYear.Text & "'," & txtEmpSalary.Text & ",0,0,0," & txtfracpay.Text & ",0," _
                & " 0," & CInt(txtNotPayD.Text) & "," & CInt(txtOthersD.Text) & ",'" & cboDept.Text & "','" & cboSubDept.Text & "','" & Format(txtDate.Text, cnstDtFrmtD) & "','Y'," & chkLeft1 & ", " & Txtothadd & "," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
        Else
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Left_Absent_PaymentOT(ComID,EmpCode,Month,Year,Salary,OT,Bonus,ELPay,AddFracD,IDCardD,UniformD,NoticePayD,OthersD,DeptName,SubDeptName,PayDate,CashPay,Absent,Othadd,DeleteRow,UserId,IDNo,EntryDate,EntryTime)" _
                & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonthName.Text & "','" & TxtYear.Text & "'," & txtEmpSalary.Text & ",0,0,0," & txtfracpay.Text & ",0," _
                & " 0," & CInt(txtNotPayD.Text) & "," & CInt(txtOthersD.Text) & ",'" & cboDept.Text & "','" & cboSubDept.Text & "','" & Format(txtDate.Text, cnstDtFrmtD) & "','N'," & chkLeft1 & ", " & Txtothadd & "," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
        End If
        MainComm.Execute
    MainConn.CommitTrans
    MsgBox "Transaction updated.", vbInformation + vbOKCancel
ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault
        MainConn.RollbackTrans
        Err.Number = 0
        Exit Sub
    End If
    txtEmpName.Text = ""
    'chkSalary.Value = 0
    txtfracpay.Text = 0
    Txtothadd = "0.00"
    txtOthersD.Text = "0.00"
    txtNotPayD.Text = "0.00"
    cboEmpCode.SetFocus
    Screen.MousePointer = vbDefault
End Sub
Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Left && Absent Worker Payment"
    prcMonthName cboMonthName
    DeptName cboDept
    
End Sub
Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmLeftWorkerPayment = Nothing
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
''    If CInt(txtYear.Text) < 2001 Or CInt(txtYear.Text) > 2015 Then
''        MsgBox "Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''        txtYear.SetFocus
''    End If
End Sub
