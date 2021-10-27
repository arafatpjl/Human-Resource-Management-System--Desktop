VERSION 5.00
Begin VB.Form frmRptBonusSheet 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7787
   ClientLeft      =   2275
   ClientTop       =   2041
   ClientWidth     =   6955
   ControlBox      =   0   'False
   Icon            =   "frmRptBonusSheet.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7787
   ScaleWidth      =   6955
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame framName 
      Height          =   4329
      Left            =   6708
      TabIndex        =   52
      Top             =   2028
      Visible         =   0   'False
      Width           =   2756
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
         TabIndex        =   56
         Top             =   208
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
         TabIndex        =   55
         Top             =   1196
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
         TabIndex        =   54
         Top             =   2184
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
         TabIndex        =   53
         Top             =   3172
         Width           =   2535
      End
   End
   Begin VB.CheckBox ChkCategory 
      BackColor       =   &H8000000D&
      Caption         =   "Employee Category"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   4080
      TabIndex        =   51
      Top             =   480
      Visible         =   0   'False
      Width           =   2655
   End
   Begin VB.Frame Frame4 
      Height          =   1335
      Left            =   240
      TabIndex        =   44
      Top             =   2400
      Width           =   6495
      Begin VB.CheckBox chkSetName 
         Caption         =   "Set Name in Page Footer"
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
         Left            =   2028
         TabIndex        =   57
         Top             =   1066
         Width           =   2171
      End
      Begin VB.CheckBox ChkBen 
         Caption         =   "Beneficiary"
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
         Left            =   4433
         TabIndex        =   50
         Top             =   840
         Width           =   1455
      End
      Begin VB.CheckBox ChkBankStatement 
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
         Height          =   255
         Left            =   2040
         TabIndex        =   49
         Top             =   767
         Width           =   1815
      End
      Begin VB.CheckBox ChkBankForwarding 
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
         Height          =   255
         Left            =   120
         TabIndex        =   48
         Top             =   840
         Width           =   1815
      End
      Begin VB.TextBox txtNetAmount 
         Height          =   285
         Left            =   6000
         TabIndex        =   47
         Top             =   840
         Visible         =   0   'False
         Width           =   375
      End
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
         Left            =   2520
         Sorted          =   -1  'True
         TabIndex        =   45
         Top             =   240
         Width           =   3705
      End
      Begin VB.Label Label4 
         Caption         =   "Bank Name  :"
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
         Height          =   260
         Left            =   1274
         TabIndex        =   46
         Top             =   234
         Width           =   1118
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   6480
         Y1              =   720
         Y2              =   720
      End
   End
   Begin VB.CheckBox chkAcknowledgement 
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
      Height          =   255
      Left            =   4650
      TabIndex        =   40
      Top             =   6480
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CheckBox chkBeneficiary 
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
      Height          =   255
      Left            =   2640
      TabIndex        =   39
      Top             =   6480
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CheckBox chkMultiSlip 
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
      Height          =   255
      Left            =   270
      TabIndex        =   38
      Top             =   6480
      Visible         =   0   'False
      Width           =   2055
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
      Height          =   1320
      Left            =   4665
      TabIndex        =   31
      Top             =   1080
      Width           =   2070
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
         Left            =   1285
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   960
         Width           =   735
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
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   960
         Width           =   975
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
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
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
      Height          =   855
      Left            =   240
      TabIndex        =   19
      Top             =   1080
      Width           =   4455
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
         Left            =   360
         TabIndex        =   37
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
         Left            =   1590
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   360
         Width           =   975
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
         Left            =   2760
         TabIndex        =   20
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
      Height          =   600
      Left            =   240
      TabIndex        =   22
      Top             =   1800
      Width           =   4455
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
         Left            =   3480
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optPaySlip 
         Caption         =   "Bonus Slip"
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
         Left            =   2040
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optSheet 
         Caption         =   "Bonus Sheet"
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
         Left            =   360
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.Frame FrameDetails 
      Height          =   2775
      Left            =   240
      TabIndex        =   12
      Top             =   3600
      Width           =   6495
      Begin VB.CheckBox chkFromTo 
         Height          =   255
         Left            =   360
         TabIndex        =   30
         Top             =   1800
         Width           =   255
      End
      Begin VB.ComboBox cboTo 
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
         Left            =   4800
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.ComboBox cboFrom 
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
         Left            =   2760
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   3
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.TextBox txtHeader 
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
         Height          =   315
         Left            =   2760
         MaxLength       =   50
         TabIndex        =   5
         Top             =   2280
         Width           =   3495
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
         Left            =   2760
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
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
         Left            =   2760
         Style           =   2  'Dropdown List
         TabIndex        =   0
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
         Left            =   2760
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   840
         Width           =   3495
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
         Left            =   2520
         TabIndex        =   29
         Top             =   1800
         Width           =   255
      End
      Begin VB.Label lblFrom 
         Caption         =   "From Code"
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
         Left            =   840
         TabIndex        =   28
         Top             =   1800
         Width           =   1695
      End
      Begin VB.Label lblTo 
         Alignment       =   2  'Center
         Caption         =   "To"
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
         Left            =   4200
         TabIndex        =   27
         Top             =   1800
         Width           =   615
      End
      Begin VB.Label Label26 
         Caption         =   "Report Header"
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
         TabIndex        =   26
         Top             =   2280
         Width           =   1575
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
         Left            =   2520
         TabIndex        =   25
         Top             =   2280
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
         Left            =   2520
         TabIndex        =   18
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label lblSubDept 
         Caption         =   "Select Sub Department"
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
         TabIndex        =   17
         Top             =   1320
         Width           =   2055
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
         Left            =   360
         TabIndex        =   16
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
         Left            =   2520
         TabIndex        =   15
         Top             =   360
         Width           =   255
      End
      Begin VB.Label lblDept 
         Caption         =   "Select Department"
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
         TabIndex        =   14
         Top             =   840
         Width           =   1695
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
         Left            =   2520
         TabIndex        =   13
         Top             =   840
         Width           =   255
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
      Left            =   4800
      TabIndex        =   6
      Top             =   7110
      Width           =   1815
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
      Left            =   2880
      TabIndex        =   7
      Top             =   7110
      Width           =   1815
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   43
      Top             =   6838
      Width           =   9763
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Bonus Sheet"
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
      Height          =   390
      Left            =   -810
      TabIndex        =   42
      Top             =   240
      Width           =   3885
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   41
      Top             =   0
      Width           =   9737
   End
End
Attribute VB_Name = "frmRptBonusSheet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'-----Dim Appl As New CRAXDRT.Application
'-----Dim Report As New CRAXDRT.Report
Private Sub cboBankName_GotFocus()
cboBankName.Clear
Set r = New ADODB.Recordset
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
End Sub

Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboFrom_Click()
    If Len(cboFrom) = 0 Then Exit Sub
    cboTo.Text = cboFrom.Text
End Sub

Private Sub cboSubDept_Click()
    chkFromTo.Value = 0
End Sub

Private Sub ChkCategory_Click()
  If ChkCategory.Value = 1 Then
    cboDept.Enabled = False
    cboSubDept.Enabled = False
  Else
    cboDept.Enabled = True
    cboSubDept.Enabled = True
  End If
End Sub

Private Sub chkFromTo_Click()
    Set r = New ADODB.Recordset
    If chkFromTo.Value = vbChecked Then
        cboFrom.Clear
        cboTo.Clear
        
        Screen.MousePointer = vbHourglass
            StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ")" _
                & " AND (Department='" & cboDept.Text & "') AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0 OR MLeft=0));"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    cboFrom.AddItem r![EmployeeCode]
                    cboTo.AddItem r![EmployeeCode]
                r.MoveNext
                Loop
            End If
            r.Close
        Screen.MousePointer = vbDefault
    End If

    If chkFromTo.Value = vbChecked Then
        lblFrom.Enabled = True
        cboFrom.Enabled = True
        cboFrom.ListIndex = -1
        
        lblTo.Enabled = True
        cboTo.Enabled = True
        cboTo.ListIndex = -1

        cboFrom.SetFocus
    Else
        lblFrom.Enabled = False
        cboFrom.ListIndex = -1
        cboFrom.Enabled = False
        lblTo.Enabled = False
        cboTo.ListIndex = -1
        cboTo.Enabled = False
    End If
    Set r = Nothing
End Sub

Private Sub chkSetName_Click()
  If chkSetName.Value = 1 Then
    Me.width = 9711
    framName.Visible = True
  Else
    txtName1.Text = ""
    txtName2.Text = ""
    txtName3.Text = ""
    txtName4.Text = ""
    Me.width = 7033
    framName.Visible = False
  End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()

Dim V_Status As String
    Dim V_TotalPaid As Integer, V_TotalUnPaid As Integer
    Dim V_OneT As Long, V_FiveH As Long, V_OneH As Integer, V_Fifty As Integer, V_Twenty As Integer
    Dim V_Ten As Integer, V_Five As Integer, V_Two As Integer, V_One As Integer
    Dim BonusCaption As String
   
    If cboMonthName.Text = "" Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonthName.SetFocus
    Exit Sub
    End If
    
'    If cboDept.Text = "" Then
'        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
'        cboDept.SetFocus
'    Exit Sub
'    End If

    If (cboFrom.Text <> "" And cboTo.Text = "") Or (cboTo.Text <> "" And cboFrom.Text = "") Then
        MsgBox "'From Emp Code' or 'To Emp Code' is Empty", vbInformation, cnstMsgInfo
    Exit Sub
    End If

    If optHeldUp.Value = True Then
        V_Status = "EMPLOYEE LIST (HELD UP - BONUS) FOR THE MONTH OF"
    ElseIf optAll.Value = True Then
        V_Status = "EMPLOYEE LIST(BONUS) FOR THE MONTH OF"
    ElseIf optPaid.Value = True Then
        V_Status = "EMPLOYEE LIST (PAID - BONUS) FOR THE MONTH OF"
    ElseIf optUnPaid.Value = True Then
        V_Status = "EMPLOYEE LIST (UN PAID - BONUS) FOR THE MONTH OF"
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM rptab;"
    MainComm.Execute
        
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO rptab(DEPT) VALUES ('" & cboBankName & "')"
    MainComm.Execute
 
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
    MainComm.Execute
 
    ''Collect Bonus Caption
    BonusCaption = fncBonusCaption

'********************************************
Dim Insert_Query As String


Insert_Query = "INSERT INTO [Temp_Salary_And_Wages_WithAcc]([Name],[Address],[BankName],[BankAdd],[BankAccNo],[Accno],[Year],[Month],[EmployeeCode],[JoiningDate]   " _
                & "  ,[EmpName],[Designation],[DeptName],[SubDeptName],[RatePay],    [Basic],NetPayTK, [FracPayD],[Wstatus],[Stamp],Paid,Status)"
                
StrRecord = "  SELECT  dbo.Company_Information.Name, dbo.Company_Information.Address, ISNULL(dbo.New_Bank_Name.BankName,'=N/A=') AS BankName,  dbo.New_Bank_Name.BankAdd," _
                & " dbo.New_Bank_Account.BankAccNo, dbo.Emp_Account.Accno, dbo.Bonus_Entry.Year, dbo.Bonus_Entry.Month,     dbo.Bonus_Entry.EmployeeCode, dbo.Employee_Information.JoiningDate," _
                & "  LTRIM(dbo.Employee_Information.Name) AS EmpName,     dbo.Employee_Information.Designation, dbo.Bonus_Entry.DeptName, dbo.Bonus_Entry.SubDeptName, dbo.Bonus_Entry.RatePay," _
                & "     dbo.Bonus_Entry.Basic,   dbo.Bonus_Entry.Basic,   dbo.Bonus_Entry.FracPayD,dbo.Bonus_Entry.WSTATUS , dbo.Bonus_Entry.Stamp , dbo.Bonus_Entry.Paid,Bonus_Entry.ReportHeader FROM dbo.New_Bank_Name INNER JOIN " _
                & "     dbo.Emp_Account ON dbo.New_Bank_Name.BankID = dbo.Emp_Account.BankID INNER JOIN " _
                & "     dbo.New_Bank_Account ON dbo.New_Bank_Name.BankID = dbo.New_Bank_Account.BankID RIGHT OUTER JOIN " _
                & "     dbo.Bonus_Entry INNER JOIN       dbo.Company_Information ON dbo.Company_Information.ID = dbo.Bonus_Entry.ComID INNER JOIN " _
                & "     dbo.Employee_Information ON dbo.Bonus_Entry.EmployeeCode = dbo.Employee_Information.EmployeeCode ON " _
                & "     dbo.Emp_Account.empcode = dbo.Bonus_Entry.EmployeeCode " _
                & "    WHERE Bonus_Entry.ComID=" & CompanyID & " And Bonus_Entry.Wstatus='" & Frame3.Tag & "' AND Bonus_Entry.Year='" & PeriodYear & "'AND Bonus_Entry.Month='" & cboMonthName.Text & "'"
                
                
 If cboBankName.Text <> "" Then
     
       If cboBankName.Text = "=N/A=" Then
       
       StrRecord = StrRecord + " AND( dbo.Emp_Account.AccNo  IN (NULL,'','=N/A=') OR  dbo.Emp_Account.AccNo IS NULL OR LEFT(dbo.Emp_Account.HeldUp,1) = 'Y')"
        
       Else
       
       StrRecord = StrRecord + " AND dbo.New_Bank_Name.BankName = '" & cboBankName.Text & "'"
        
        StrRecord = StrRecord + " AND dbo.Emp_Account.AccNo IS NOT NULL AND dbo.Emp_Account.AccNo <> ''"
        
        StrRecord = StrRecord + " AND LEFT(dbo.Emp_Account.HeldUp,1) = 'N'"
       
       End If
         
     End If
                        
           
   If cboDept.Text <> "" Then
     
    StrRecord = StrRecord + " AND Bonus_Entry.DeptName='" & cboDept.Text & "'"
    
     End If
 
       If cboSubDept.Text <> "" Then
     
    StrRecord = StrRecord + " AND Bonus_Entry.SubDeptName='" & cboSubDept.Text & "'"
    
     End If
     
      If chkFromTo = vbChecked Then
    
    StrRecord = StrRecord + " AND Bonus_Entry.EmployeeCode BETWEEN '" & cboFrom.Text & "'AND'" & cboTo.Text & "'"
    
     End If
     
     
     '-- Check ML
     
'    If chkShowML = vbChecked Then
'
'     StrRecord = StrRecord + " AND Bonus_Entry.EntryStatus='ML'"
'
'    Else
'    StrRecord = StrRecord + " AND Bonus_Entry.EntryStatus<>'ML'"
'     End If
'
   
     
'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'-------------------------------------- List ----------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'


     '---------------------------------
     
     
If optList.Value = True Then
        
        
        
        
 '................... Check Condition...................................
 
 
        '--- without Held Up ---'
        
        If optAll.Value = True Then
        
          StrRecord = StrRecord + " AND Bonus_Entry.HeldUp=0 "
        
        End If
        
        
        '--- Only Held Up ---'
        
        
        If optHeldUp.Value = True Then
        
            StrRecord = StrRecord + " AND Bonus_Entry.HeldUp=1"
        
        End If
        
     
        
          '---------------- Count Total Paid Employee and Total UnPaid Employee ---------------------'
     
    r.Open StrRecord + " AND Bonus_Entry.Paid=1 ", MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then V_TotalPaid = r.RecordCount
    r.Close
  
    r.Open StrRecord + " AND Bonus_Entry.Paid=0 ", MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then V_TotalUnPaid = r.RecordCount
    r.Close



   
        '--- Only Paid ---'
        
        
        If optPaid.Value = True Then
        
            StrRecord = StrRecord + " AND Bonus_Entry.Paid=1 "
        
        End If
        


        '--- Only Un Paid ---'
        
         
        If optUnPaid.Value = True Then
        
           StrRecord = StrRecord + " AND Bonus_Entry.Paid=0 "
        
        End If
 
 
 
  StrRecord = Insert_Query + StrRecord + " ORDER BY Bonus_Entry.EmployeeCode "
 
   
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
    
    
 '-- Clear  temp table Temp_Salary_And_Wages_WithAcc
 
 MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc;"
 MainComm.Execute


    '--- set report ----------
    
    If optPaid.Value = True Or optUnPaid.Value = True Then
      Set Report = Appl.OpenReport(ReportPath & "list of un paid_New.rpt")
    
    Else
      Set Report = Appl.OpenReport(ReportPath & "employee list bonus_New.rpt")
    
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




    Exit Sub
  End If

                

'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'------------------------------- Salary Sheet / Pay Slip -------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'




'------------------------------- Query for  Pay Slip -------------------------------'

      
If optPaySlip.Value = True Then



 '................... Check Condition...................................
              
              

     
      StrRecord = StrRecord + " ORDER BY Bonus_Entry.EmployeeCode ; "
      
      
      
End If

      
StrRecord = Insert_Query + StrRecord

MainComm.CommandText = StrRecord
  
  MainConn.BeginTrans
  MainComm.Execute
  
  
  
'--- Check if Record not Found

  StrRecord = "SELECT EmployeeCode,Basic,Status,STAMP FROM Temp_Salary_And_Wages_WithAcc;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.RecordCount = 0 Then
    MsgBox "Select Proper Category/Record  not found", vbCritical, cnstMsgInfo
    MainConn.RollbackTrans
    Screen.MousePointer = vbDefault
    Exit Sub
 Else
 
 
 
' UpdateDenomination
'    @tblName VARCHAR(50),
'    @month VARCHAR(15),
'    @year VARCHAR(15),
'    @DenoFrom VARCHAR(50),
'    @DenoTo VARCHAR(50)
    
' update Denomination
  MainComm.CommandText = "exec PrcUpdateDenomination 'Temp_Salary_And_Wages_WithAcc','" & cboMonthName.Text & "','" & PeriodYear & "','1000','1'"
  MainComm.Execute
  
  
 
 
'            Do Until r.EOF
'                If txtHeader.Text <> "" Then
'                    V_Status = txtHeader.Text
'                Else
'                    V_Status = r![Status]
'                End If
'
'           'If cboDept.Text <> "TRANSPORT" Then
'
'        'End If
'
'                NoteCountingBonus (r![BASIC] - r![Stamp]), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
'
'
'
'                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET OneT=" & V_OneT & ",FiveH = " & V_FiveH & ",OneH = " & V_OneH & "," _
'                    & " Fifty = " & V_Fifty & ",Twenty = " & V_Twenty & ",Ten = " & V_Ten & ",Five = " & V_Five & "," _
'                    & " Two = " & V_Two & ",One = " & V_One & ",Status = '" & V_Status & "' WHERE EmployeeCode='" & r![EmployeeCode] & "';"
'                MainComm.Execute
'            r.MoveNext
'            Loop
        
        End If
        r.Close


'--- Delete All Junior Managemnet

  If boJRMgt = False Then
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc WHERE Left(EmployeeCode,2)='JR';"
    MainComm.Execute
  End If



'--- Update Doller Rate

'  StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND ComID=" & CompanyID & ";"
'  r.Open StrRecord, MainConn, adOpenStatic
'  If r.EOF = False And r.BOF = False Then
'    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET DollarRate=" & r![Rate] & ";"
'    MainComm.Execute
'  End If
'  r.Close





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
     
    StrRecord = "SELECT SUM(BASIC) AS SUMNETPAY FROM Temp_Salary_And_Wages_WithAcc;"
    r.Open StrRecord, MainConn, adOpenStatic
    If IsNull(r![SUMNETPAY]) = True Then
       txtNetAmount.Text = 0
    Else
       txtNetAmount.Text = r![SUMNETPAY]
    End If
    r.Close
    
MainConn.CommitTrans

'-- Insert data from temp table to record set

StrRecord = "SELECT * FROM Temp_Salary_And_Wages_WithAcc"
 
r.Open StrRecord, MainConn, adOpenStatic
    
    
'-- Clear  temp table Temp_Salary_And_Wages_WithAcc
 
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc;"
MainComm.Execute

'************** Report Start ****************************

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If



''If ChkCategory.Value = 0 Then
  
''If optWorkForce.Value = True And optPaySlip.Value = True And ChkBankStatement.Value = 1 Then
If optPaySlip.Value = True And ChkBankStatement.Value = 1 Then
  
  Set Report = Appl.OpenReport(ReportPath & "rptBonus_Bank_Statement_New.rpt")
  Report.FormulaFields(7).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"

Else

  If optSheet.Value = True Then
  
    If ChkBankForwarding.Value = 0 And ChkBankStatement.Value = 1 Then
    '--------
      If cboBankName.Text = "=N/A=" Then
        Set Report = Appl.OpenReport(ReportPath & "Staff_bonus\rptBonus_Bank_Statement_New_NA.rpt") '''''''
      Else
        Set Report = Appl.OpenReport(ReportPath & "Staff_bonus\rptBonus_Bank_Statement_New.rpt") '''''''
      End If
      Report.FormulaFields(7).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
    
    ElseIf ChkBankForwarding.Value = 1 And ChkBankStatement.Value = 0 Then
      Set Report = Appl.OpenReport(ReportPath & "Staff_bonus\rptBonus_Bank_Forwarding_New.rpt")     '''''''''''''
      Report.FormulaFields(6).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
    Else
      Set Report = Appl.OpenReport(ReportPath & "\Bonus Sheet_New.rpt") ''''''''''''''''''''''
    End If
  
  ElseIf optWorkForce.Value = True Then
  
    If chkAcknowledgement.Value = 0 Then
      Set Report = Appl.OpenReport(ReportPath & "\Bonus Slip_New.rpt") '''''''''''''''''''''''''
    Else
      Set Report = Appl.OpenReport(ReportPath & "\rptBonusAcknow_New.rpt") ''''''''''''''''
    End If
  
  ElseIf optStaff.Value = True And optPaySlip.Value = True And chkMultiSlip.Value = 1 Then
    If cboBankName.Text = "=N/A=" Then
      Set Report = Appl.OpenReport(ReportPath & "\Bonus slip staff multi_New.rpt") ''''''''
    Else
      Set Report = Appl.OpenReport(ReportPath & "\Bonus slip staff multiA4_New.rpt") ''''''''
    End If
  
  ElseIf optStaff.Value = True And optPaySlip.Value = True And chkAcknowledgement.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "Staff_bonus\rptBonus_PaySlip_Ack_JR_New.rpt") '''''''''
  
  Else
    If chkMultiSlip.Value = 1 Then
      Set Report = Appl.OpenReport(ReportPath & "\BonusSlipPayPakt_New.rpt") ''''''''''''''
    
    ElseIf chkBeneficiary.Value = 1 Then
      Set Report = Appl.OpenReport(ReportPath & "\rptBenefeciaryJR_Bonus_New.rpt") ''''''''''''
    
    Else
      If ChkBen.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "\Staff_bonus\Bonus Slip for JR_New.rpt") '''''''''''''''
      Else
        Set Report = Appl.OpenReport(ReportPath & "\Bonus Slip for JR_New.rpt") ''''''''''''''
      End If
    End If
  End If

''Else
''  If optSheet.Value = True Then
''    If ChkBankForwarding.Value = 0 And ChkBankStatement.Value = 1 Then
''      Set Report = Appl.OpenReport(ReportPath & "Staff_bonus\rptBonus_Bank_Statement_CATEGORY_New.rpt") ''''''''''
''      Report.FormulaFields(6).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
''
''    ElseIf ChkBankForwarding.Value = 1 And ChkBankStatement.Value = 0 Then
''      Set Report = Appl.OpenReport(ReportPath & "Staff_bonus\rptBonus_Bank_Forwarding_CATEGORY_New.rpt") '''''''''
''      Report.FormulaFields(6).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
''    Else
''      Set Report = Appl.OpenReport(ReportPath & "\Bonus Sheet_CATEGORY_New.rpt") '''''''''''''''
''    End If
''
''  ElseIf optWorkForce.Value = True Then
''    If chkAcknowledgement.Value = 0 Then
''      Set Report = Appl.OpenReport(ReportPath & "\Bonus Slip_CATEGORY_New.rpt") '''''''''''''''''
''    Else
''      Set Report = Appl.OpenReport(ReportPath & "\rptBonusAcknow_CATEGORY_New.rpt") '''''''''''''''
''    End If
''
''  ElseIf optStaff.Value = True And optPaySlip.Value = True And chkMultiSlip.Value = 1 Then
''    Set Report = Appl.OpenReport(ReportPath & "\Bonus slip staff multi_CATEGORY_New.rpt") '''''''''''
''
''  ElseIf optStaff.Value = True And optPaySlip.Value = True And chkAcknowledgement.Value = 1 Then
''    Set Report = Appl.OpenReport(ReportPath & "Staff_bonus\rptBonus_PaySlip_Ack_JR_CATEGORY_New.rpt") ''''''''''''
''  Else
''    If chkMultiSlip.Value = 1 Then
''      Set Report = Appl.OpenReport(ReportPath & "\BonusSlipPayPakt_CATEGORY_New.rpt") '''''''''
''
''    ElseIf chkBeneficiary.Value = 1 Then
''      Set Report = Appl.OpenReport(ReportPath & "\rptBenefeciaryJR_Bonus_CATEGORY_New.rpt") ''''''''''
''    Else
''      If ChkBen.Value = 1 Then
''        Set Report = Appl.OpenReport(ReportPath & "\Staff_bonus\Bonus Slip for JR_CATEGORY_New.rpt") '''''''''
''      Else
''        Set Report = Appl.OpenReport(ReportPath & "\Bonus Slip for JR_CATEGORY_New.rpt") '''''''''''''
''      End If
''    End If
''  End If
End If

Report.DiscardSavedData
frmMainReport.CRVIEWER.Refresh
frmMainReport.CRVIEWER.ReportSource = Report
Report.Database.SetDataSource r

''If optWorkForce.Value = True And optPaySlip.Value = True And ChkBankStatement.Value = 1 Then
If optPaySlip.Value = True And ChkBankStatement.Value = 1 Then
  Report.ParameterFields.GetItemByName("SetName1").AddCurrentValue txtName1.Text
  Report.ParameterFields.GetItemByName("SetName2").AddCurrentValue txtName2.Text
  Report.ParameterFields.GetItemByName("SetName3").AddCurrentValue txtName3.Text
  Report.ParameterFields.GetItemByName("SetName4").AddCurrentValue txtName4.Text
End If

frmMainReport.CRVIEWER.ViewReport
frmMainReport.Show 1

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Bonus Sheet / Slip"
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
Frame3.Tag = "W"
    Call prcMonthName(cboMonthName)
    cboMonthName.Text = UCase(Format(Date, "MMMM"))

    Call DeptName(cboDept)
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    
    If r![JRmgt] = 1 Then
    optJRMgt.Enabled = True
    Else
    optJRMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptBonusSheet = Nothing
End Sub

Private Sub optJrMgt_Click()
    chkAcknowledgement.Visible = False
    If optSheet.Value = True Or optList.Value = True Then
        chkMultiSlip.Visible = False
        chkBeneficiary.Visible = False
    Else
        chkMultiSlip.Visible = True
        chkBeneficiary.Visible = True
    End If
End Sub

Private Sub optList_Click()
    chkMultiSlip.Visible = False
    chkBeneficiary.Visible = False
    chkAcknowledgement.Visible = False
End Sub

Private Sub optPaySlip_Click()
''    If optPaySlip.Value = True And optStaff.Value = True Then
''        chkMultiSlip.Visible = True
''    End If
    If optStaff.Value = True Or optJRMgt.Value = True Then
        chkMultiSlip.Visible = True
        chkAcknowledgement.Visible = True
    End If

    If optJRMgt.Value = True Then
        chkBeneficiary.Visible = True
    Else
        chkBeneficiary.Visible = False
    End If
    If optWorkForce.Value = True Then
        chkAcknowledgement.Visible = True
    Else
        chkAcknowledgement.Visible = True
    End If
End Sub

Private Sub optSheet_Click()
    chkMultiSlip.Visible = False
    chkBeneficiary.Visible = False
    chkAcknowledgement.Visible = False
End Sub

Private Sub optStaff_Click()
 Frame3.Tag = "F"
    chkBeneficiary.Visible = False
    chkAcknowledgement.Visible = True
    
    If optSheet.Value = True Or optList.Value = True Then
        chkAcknowledgement.Visible = False
    Else
        chkMultiSlip.Visible = True
        chkAcknowledgement.Visible = True
    End If
''    If optStaff.Value = True And optPaySlip.Value = True Then chkMultiSlip.Visible = True
''    chkBeneficiary.Visible = False
''    chkAcknowledgement.Visible = False
End Sub

Private Sub optWorkForce_Click()
 Frame3.Tag = "W"
    chkMultiSlip.Visible = False
    chkBeneficiary.Visible = False

    If optSheet.Value = True Or optList.Value = True Then
        chkAcknowledgement.Visible = False
    Else
        chkAcknowledgement.Visible = True
    End If
''
''    chkMultiSlip.Visible = False
''    chkBeneficiary.Visible = False
''    If optWorkForce.Value = True And optPaySlip.Value = True Then chkAcknowledgement.Visible = True Else chkAcknowledgement.Visible = False
End Sub

Private Sub txtHeader_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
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

Private Function fncBonusCaption() As String
    Set R1 = New Recordset
    StrRecord = "Select * from viewBonusAcknow Where comid = " & CompanyID & " and [Year] = " & PeriodYear & " and [Month] = '" & cboMonthName.Text & "' and DeptName = '" & cboDept.Text & "' Order By DeptName, SubDeptName, EmployeeCode"
    MainComm.CommandText = StrRecord
    Set R1 = MainComm.Execute
    If R1.EOF = False And R1.BOF = False Then
        fncBonusCaption = R1("ReportHeader")
    Else
        fncBonusCaption = ""
    End If
    Set R1 = Nothing
End Function

