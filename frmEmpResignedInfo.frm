VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmEmpResignedInfo 
   Caption         =   "Information on Resigned Employees"
   ClientHeight    =   9880
   ClientLeft      =   117
   ClientTop       =   455
   ClientWidth     =   8229
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9880
   ScaleWidth      =   8229
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
      Caption         =   "S"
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
      Left            =   7590
      TabIndex        =   61
      Top             =   900
      Width           =   315
   End
   Begin VB.TextBox txtEmpCode 
      Alignment       =   2  'Center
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
      Left            =   6240
      MaxLength       =   15
      TabIndex        =   60
      Top             =   870
      Width           =   1305
   End
   Begin VB.Frame Frame1 
      Caption         =   "Employee Info"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1395
      Left            =   300
      TabIndex        =   11
      Top             =   1230
      Width           =   7575
      Begin VB.TextBox txtDiscDate 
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
         Height          =   285
         Left            =   5790
         TabIndex        =   58
         TabStop         =   0   'False
         Top             =   630
         Width           =   1545
      End
      Begin VB.TextBox txtLeftDate 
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
         Height          =   285
         Left            =   5790
         Locked          =   -1  'True
         TabIndex        =   55
         TabStop         =   0   'False
         Top             =   990
         Width           =   1545
      End
      Begin VB.TextBox txtGrossSalary 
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
         Height          =   285
         Left            =   5790
         Locked          =   -1  'True
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   270
         Width           =   1545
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
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   1260
         Locked          =   -1  'True
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   990
         Width           =   1755
      End
      Begin VB.TextBox txtDesign 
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
         Height          =   285
         Left            =   1260
         Locked          =   -1  'True
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   630
         Width           =   2475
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
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   1260
         Locked          =   -1  'True
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   270
         Width           =   3135
      End
      Begin VB.Label Label11 
         Caption         =   "Discontinue Date :"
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
         Height          =   255
         Left            =   4380
         TabIndex        =   59
         Top             =   630
         Width           =   1365
      End
      Begin VB.Label Label10 
         Caption         =   "Left Date :"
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
         Height          =   255
         Left            =   4920
         TabIndex        =   56
         Top             =   990
         Width           =   795
      End
      Begin VB.Label Label5 
         Caption         =   "Name :"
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
         Height          =   255
         Left            =   210
         TabIndex        =   19
         Top             =   270
         Width           =   555
      End
      Begin VB.Label Label4 
         Caption         =   "Gross Salary :"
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
         Height          =   255
         Left            =   4710
         TabIndex        =   16
         Top             =   270
         Width           =   1035
      End
      Begin VB.Label Label3 
         Caption         =   "Joining Date :"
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
         Height          =   255
         Left            =   180
         TabIndex        =   14
         Top             =   990
         Width           =   1005
      End
      Begin VB.Label Label2 
         Caption         =   "Designation :"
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
         Height          =   255
         Left            =   210
         TabIndex        =   12
         Top             =   630
         Width           =   1005
      End
   End
   Begin VB.Frame FrameJoin 
      Caption         =   "At Present  Have you Joined in any Factory / Company?"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   300
      TabIndex        =   21
      Tag             =   "False"
      Top             =   3990
      Width           =   7575
      Begin VB.OptionButton rdbJoinNO 
         Caption         =   "No"
         Height          =   195
         Left            =   3600
         TabIndex        =   23
         Top             =   330
         Value           =   -1  'True
         Width           =   795
      End
      Begin VB.OptionButton rdbJoinYes 
         Caption         =   "Yes"
         Height          =   195
         Left            =   2610
         TabIndex        =   22
         Top             =   330
         Width           =   765
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Present Job Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   300
      TabIndex        =   24
      Top             =   4650
      Width           =   7575
      Begin VB.CheckBox chkInEPZ 
         Caption         =   "In CEPZ"
         Height          =   255
         Left            =   4200
         TabIndex        =   29
         Top             =   720
         Width           =   1035
      End
      Begin VB.TextBox txtJoinSalary 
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
         Height          =   285
         Left            =   2280
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   720
         Width           =   1245
      End
      Begin VB.TextBox txtJoinComName 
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
         Height          =   285
         Left            =   2280
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   360
         Width           =   4365
      End
      Begin VB.Label Label7 
         Caption         =   "Company Name :"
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
         Height          =   255
         Left            =   840
         TabIndex        =   28
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label6 
         Caption         =   "Gross Salary :"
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
         Height          =   255
         Left            =   840
         TabIndex        =   26
         Top             =   720
         Width           =   1095
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "Facilities In Present Job "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   300
      TabIndex        =   30
      Top             =   5730
      Width           =   7575
      Begin VB.CheckBox chkJoinBreakFast 
         Caption         =   "Break Fast"
         Height          =   255
         Left            =   840
         TabIndex        =   35
         Top             =   360
         Width           =   1185
      End
      Begin VB.CheckBox chkJoinLunch 
         Caption         =   "Lunch"
         Height          =   255
         Left            =   3000
         TabIndex        =   34
         Top             =   360
         Width           =   915
      End
      Begin VB.CheckBox chkJoinPre_Att_Bonus 
         Caption         =   "Present / Attendence Bonus"
         Height          =   255
         Left            =   4200
         TabIndex        =   33
         Top             =   360
         Width           =   2445
      End
      Begin VB.CheckBox chkJoinProdBonus 
         Caption         =   "Production Bonus"
         Height          =   255
         Left            =   840
         TabIndex        =   32
         Top             =   720
         Width           =   1755
      End
      Begin VB.CheckBox chkJoinOthers 
         Caption         =   "Others"
         Height          =   255
         Left            =   3000
         TabIndex        =   31
         Top             =   720
         Width           =   855
      End
   End
   Begin VB.Frame FrameHappy 
      Caption         =   "Are you happy With Your Present Job?"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   300
      TabIndex        =   39
      Tag             =   "False"
      Top             =   6810
      Width           =   7575
      Begin VB.OptionButton rdbHappyYes 
         Caption         =   "Yes"
         Height          =   195
         Left            =   2040
         TabIndex        =   41
         Top             =   360
         Width           =   1095
      End
      Begin VB.OptionButton rdbHappyNo 
         Caption         =   "No"
         Height          =   195
         Left            =   3720
         TabIndex        =   40
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.Frame FrameWillJoin 
      Caption         =   "Will You Join Again In this Factory?"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   300
      TabIndex        =   36
      Tag             =   "False"
      Top             =   7530
      Width           =   7575
      Begin VB.TextBox txtExpectSalary 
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
         Height          =   285
         Left            =   5580
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   330
         Width           =   1605
      End
      Begin VB.OptionButton rdbJoinAgainYes 
         Caption         =   "Yes"
         Height          =   195
         Left            =   2220
         TabIndex        =   38
         Top             =   360
         Width           =   825
      End
      Begin VB.OptionButton rdbJoinAgainNo 
         Caption         =   "No"
         Height          =   195
         Left            =   3060
         TabIndex        =   37
         Top             =   360
         Value           =   -1  'True
         Width           =   795
      End
      Begin VB.Label Label8 
         Caption         =   "Expect  Salary :"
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
         Height          =   255
         Left            =   4260
         TabIndex        =   42
         Top             =   330
         Width           =   1095
      End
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
      Height          =   360
      Left            =   5550
      TabIndex        =   57
      Top             =   9270
      Width           =   1185
   End
   Begin VB.CheckBox chkLeft 
      Caption         =   "Show Left Emp."
      Height          =   255
      Left            =   7920
      TabIndex        =   48
      Top             =   510
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   1425
   End
   Begin VB.CommandButton btnPreview 
      BackColor       =   &H8000000D&
      Caption         =   "Preview"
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
      Left            =   2160
      TabIndex        =   47
      Top             =   9270
      Width           =   1335
   End
   Begin VB.Frame Frame8 
      Caption         =   "Remarks"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   300
      TabIndex        =   45
      Top             =   8250
      Width           =   7575
      Begin VB.TextBox txtFinalPayDate 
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
         Height          =   285
         Left            =   5280
         TabIndex        =   53
         TabStop         =   0   'False
         Top             =   480
         Width           =   1605
      End
      Begin VB.TextBox txtRemarks 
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
         Height          =   525
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   240
         Width           =   3765
      End
      Begin VB.Label Label9 
         Caption         =   "Final Payment Date"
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
         Height          =   255
         Left            =   5280
         TabIndex        =   54
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.CommandButton btnSave 
      BackColor       =   &H8000000D&
      Caption         =   "Save"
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
      TabIndex        =   44
      Top             =   9270
      Width           =   1215
   End
   Begin VB.ComboBox cboEmpCode 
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
      Left            =   4710
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   870
      Width           =   1485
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
      Left            =   4710
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   90
      Width           =   3165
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
      Left            =   4710
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   480
      Width           =   3165
   End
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
      Height          =   915
      Left            =   300
      TabIndex        =   0
      Tag             =   "W"
      Top             =   90
      Width           =   2715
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
         Left            =   270
         TabIndex        =   4
         Top             =   570
         Width           =   885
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
         Left            =   1500
         TabIndex        =   3
         Top             =   570
         Width           =   1035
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
         Left            =   1500
         TabIndex        =   2
         Top             =   270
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
         Left            =   270
         TabIndex        =   1
         Top             =   270
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.TextBox txtReason 
      Height          =   495
      Left            =   660
      MultiLine       =   -1  'True
      TabIndex        =   50
      Top             =   3330
      Width           =   2655
   End
   Begin VB.Frame Frame2 
      Caption         =   "Reason (s) of Resignation"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   300
      TabIndex        =   20
      Top             =   2610
      Width           =   7575
      Begin VB.CommandButton btnAddReason 
         BackColor       =   &H8000000D&
         Caption         =   "Add"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3120
         TabIndex        =   52
         Top             =   840
         Width           =   495
      End
      Begin VB.ComboBox cmbReason 
         Height          =   315
         Left            =   360
         TabIndex        =   49
         Top             =   360
         Width           =   2655
      End
      Begin MSFlexGridLib.MSFlexGrid gridReason 
         Height          =   1140
         Left            =   3720
         TabIndex        =   51
         Top             =   150
         Width           =   3765
         _ExtentX        =   6638
         _ExtentY        =   2013
         _Version        =   393216
         Rows            =   1
         FixedCols       =   0
         BackColor       =   -2147483626
         ForeColor       =   12582912
         BackColorFixed  =   -2147483645
         ForeColorFixed  =   16776960
         BackColorSel    =   -2147483642
         ForeColorSel    =   -2147483633
         BackColorBkg    =   -2147483626
         GridColor       =   -2147483630
         GridColorFixed  =   -2147483630
         AllowBigSelection=   -1  'True
         ScrollBars      =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.1509
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.Label Label1 
      Caption         =   "Emp Code"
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
      Height          =   255
      Left            =   3330
      TabIndex        =   10
      Top             =   870
      Width           =   975
   End
   Begin VB.Label lblSubDept 
      Caption         =   "Sub Dept."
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
      Height          =   255
      Left            =   3330
      TabIndex        =   9
      Top             =   480
      Width           =   975
   End
   Begin VB.Label lblDept 
      Caption         =   "Department"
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
      Height          =   255
      Left            =   3330
      TabIndex        =   8
      Top             =   90
      Width           =   1095
   End
End
Attribute VB_Name = "frmEmpResignedInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub btnAddReason_Click()
'If gridReason.row = 0 Then
    If Len(cmbReason) = 0 Then
        MsgBox "Please select a Reason", vbInformation, cnstMsgInfo
        cmbReason.SetFocus
    Exit Sub
    End If

    With gridReason
        .Rows = .Rows + 1
        .row = .Rows - 1
        
        .col = 0:    .Text = cmbReason.Text
        .col = 1:    .Text = txtReason.Text
      
    End With
   '   End If
   
End Sub

Private Sub btnPreview_Click()

  frmRptResignInfo.Show 1

End Sub

Private Sub btnSave_Click()
 
If Len(cboEmpCode.Text) = 0 And Len(txtEmpCode.Text) = 0 Then
  MsgBox "Select/Enter Employee Code", vbInformation, cnstMsgInfo
  Exit Sub
End If

If gridReason.row = 0 Then
  MsgBox "Please select a Reason", vbInformation, cnstMsgInfo
  cmbReason.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Save this Record", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

' set Present job facilities
'*****************************

Dim Facilities As String
Facilities = ""

If chkJoinBreakFast.Value = 1 Then Facilities = Facilities + "Break Fast,"
If chkJoinLunch.Value = 1 Then Facilities = Facilities + "Lunch,"
If chkJoinPre_Att_Bonus.Value = 1 Then Facilities = Facilities + "Present/Attendence Bonus,"
If chkJoinProdBonus.Value = 1 Then Facilities = Facilities + "Production Bonus,"
If chkJoinOthers.Value = 1 Then Facilities = Facilities + "Others,"

Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode,name,Designation FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & txtEmpCode.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Employee Information not Found", vbInformation, cnstMsgInfo
  txtEmpCode.SetFocus
  Exit Sub
End If
r.Close

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

' Insert
'******************************

Dim InsertQuery As String
InsertQuery = ""

Dim InEPZ As String
InEPZ = "False"

If chkInEPZ.Value = 1 Then
InEPZ = "True"
End If

''' Delete and Insert Resign info
InsertQuery = InsertQuery + "DELETE from tblResignEmpInfo where comid=" & CompanyID & " and Empcode='" & txtEmpCode.Text & "'"
InsertQuery = InsertQuery + "SET NOCOUNT ON INSERT INTO tblResignEmpInfo([Comid],FinalPayDate,[Empcode],[Joined],[ComName],[Salary],[InEPZ],[Facilities],[HappyNewJob],[JoinAgain],[Remarks],[DeleteRow])"
InsertQuery = InsertQuery + " VALUES(" & CompanyID & ",'" & Format(txtFinalPayDate.Text, cnstDtFrmtQ) & "','" & txtEmpCode.Text & "','" & FrameJoin.Tag & "','" & txtJoinComName & "','" & txtJoinSalary & "','" & InEPZ & "','" & Facilities & "','" & FrameHappy.Tag & "','" & FrameWillJoin.Tag & "','" & txtRemarks & "','0')"

''' Delete and Insert Resign Reason info
InsertQuery = InsertQuery + "DELETE from tblResignReason where comid=" & CompanyID & " and Empcode='" & txtEmpCode.Text & "'"

With gridReason
  If .Rows > 1 Then
    For intI = 1 To .Rows - 1
      .row = intI
      .col = 0:      Reason = .Text
      .col = 1:      Detail = .Text
      
      InsertQuery = InsertQuery + "SET NOCOUNT ON INSERT INTO tblResignReason([Comid],[Empcode],[Reason],Detail)"
      InsertQuery = InsertQuery + " VALUES(" & CompanyID & ",'" & txtEmpCode.Text & "','" & Reason & "','" & Detail & "');"
    Next intI
  End If
End With

If txtLeftDate <> txtDiscDate Then
  InsertQuery = InsertQuery + "SET NOCOUNT ON UPDATE Employee_Information SET DiscDate = '" & Format(txtDiscDate.Text, cnstDtFrmtQ) & "' WHERE EmployeeCode='" & txtEmpCode.Text & "' AND ComID = " & CompanyID & ";"
End If

MainComm.CommandText = InsertQuery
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

MsgBox "Data Saved Successfully !", vbInformation, cnstMsgInfo

cboEmpCode.ListIndex = -1
txtEmpCode.Text = ""
txtEmpName.Text = ""
txtDesign.Text = ""
txtJoinDate.Text = ""
txtDiscDate.Text = ""
txtLeftDate.Text = ""
txtGrossSalary.Text = ""

cmbReason.ListIndex = -1
txtReason.Text = ""
gridReason.Rows = 1
rdbJoinNO.Value = False
txtJoinComName.Text = ""
txtJoinSalary.Text = ""
chkInEPZ.Value = 0

chkJoinBreakFast.Value = 0
chkJoinLunch.Value = 0
chkJoinPre_Att_Bonus.Value = 0
chkJoinProdBonus.Value = 0
chkJoinOthers.Value = 0

rdbHappyNo.Value = False
rdbJoinAgainNo.Value = False

txtExpectSalary.Text = ""
txtRemarks.Text = ""
txtFinalPayDate.Text = ""

Set r = Nothing
Screen.MousePointer = vbDefault
End Sub

Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub chkLeft_Click()
  cboEmpCode.Clear
  txtEmpCode.Text = ""
  cboSubDept_LostFocus
End Sub

Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub

Private Sub cmdShow_Click()

If Len(txtEmpCode.Text) = 0 Then
  MsgBox "Enter Employee Code", vbInformation, cnstMsgInfo
  txtEmpCode.SetFocus
  Exit Sub
End If

Call Show_EmpInfo(txtEmpCode.Text)

End Sub

Private Sub gridReason_KeyDown(KeyCode As Integer, Shift As Integer)
    
 If KeyCode = 13 Then
        With gridReason
            RowNo = .row
            
            .col = 0:   cmbReason.Text = .Text
            .col = 1:   txtReason.Text = .Text
            
        End With
        
    End If
    
    If KeyCode = vbKeyDelete Then
        With gridReason
            If .RowSel = 0 Then
                Beep
            Else
                .row = .RowSel
                .col = 0:   s = .Text
                
                If MsgBox("Are you sure to Delete Reason " + s, vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbYes Then
                    If (.RowSel = 1) And (.Rows = 2) Then
                        .Rows = 1
                    Else
                        .RemoveItem .RowSel
                    End If
                End If
            End If
        End With
    End If
End Sub
Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
   
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
   
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
   
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
    
End Sub

Private Sub cboEmpCode_Click()
  If Len(cboEmpCode.Text) = 0 Then Exit Sub
  Call Show_EmpInfo(cboEmpCode.Text)
End Sub

Sub Show_EmpInfo(strEmpCode As String)

txtEmpName.Text = ""
txtDesign.Text = ""
txtJoinDate.Text = ""
txtDiscDate.Text = ""
txtLeftDate.Text = ""
txtGrossSalary.Text = ""

cmbReason.ListIndex = -1
txtReason.Text = ""
gridReason.Rows = 1
rdbJoinNO.Value = False
txtJoinComName.Text = ""
txtJoinSalary.Text = ""
chkInEPZ.Value = 0

chkJoinBreakFast.Value = 0
chkJoinLunch.Value = 0
chkJoinPre_Att_Bonus.Value = 0
chkJoinProdBonus.Value = 0
chkJoinOthers.Value = 0

rdbHappyNo.Value = False
rdbJoinAgainNo.Value = False

txtExpectSalary.Text = ""
txtRemarks.Text = ""
txtFinalPayDate.Text = ""

Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode,name,Designation,CurrRate,JoiningDate,LeftDate,DiscDate FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & strEmpCode & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtEmpCode.Text = r![EmployeeCode]
  txtEmpName.Text = r![Name]
  txtDesign.Text = r![Designation]
  txtJoinDate.Text = Format(r![JoiningDate], cnstDtFrmtI)
  txtGrossSalary.Text = Format(r![CurrRate], "##,##0.00")
  If r![DiscDate] <> "01-Jan-1900" Then txtDiscDate.Text = Format(r![DiscDate], cnstDtFrmtI)
  If r![LeftDate] <> "01-Jan-1900" Then txtLeftDate.Text = Format(r![LeftDate], cnstDtFrmtI)

Else
  MsgBox "Employee Information not Found", vbInformation, cnstMsgInfo
  txtEmpCode.SetFocus
  Exit Sub
End If
r.Close

Dim Reason As String
Dim Facilities As String
    
Set r = New ADODB.Recordset
StrRecord = "SELECT * from tblResignEmpInfo where comid=" & CompanyID & " and Empcode='" & strEmpCode & "'"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
    
     If r![Joined] = "True" Then
     rdbJoinYes.Value = True
     FrameJoin.Tag = "True"
     Else
     rdbJoinNO.Value = True
     FrameJoin.Tag = "False"
     End If
     
    txtJoinComName.Text = r![ComName]
    txtJoinSalary.Text = r![Salary]
      
    If r![InEPZ] = "True" Then
    chkInEPZ.Value = 1
    Else
    chkInEPZ.Value = 0
    End If

    Facilities = r![Facilities]
    
    If r![HappyNewJob] = "True" Then
    rdbHappyYes.Value = True
    FrameHappy.Tag = "True"
    Else
    rdbHappyNo.Value = True
    FrameHappy.Tag = "False"
    End If
    
    If r![JoinAgain] = "True" Then
    rdbJoinAgainYes.Value = True
    FrameWillJoin.Tag = "True"
    Else
    rdbJoinAgainNo.Value = True
    FrameWillJoin.Tag = "False"
    End If
    
    txtRemarks.Text = r![Remarks]
    
    If r![FinalPayDate] <> "01-Jan-1900" Then txtFinalPayDate.Text = Format(r![FinalPayDate], cnstDtFrmtI)
      
End If
r.Close
    
    StrRecord = "select Reason,Detail from tblResignReason where comid=" & CompanyID & "and Empcode='" & strEmpCode & "'"
    r.Open StrRecord, MainConn, adOpenStatic
    
    gridReason.Rows = 1
    With gridReason
      Do Until r.EOF
        .Rows = .Rows + 1
        .row = .Rows - 1
        
        .col = 0:    .Text = r![Reason]
        .col = 1:    .Text = r![Detail]
         r.MoveNext
  Loop
  
    End With
    
      r.Close

     ' select * from dbo.fnSplitString('Low Salary,Family Problem,',',')
  
    StrRecord = "select * from dbo.fnSplitString('" & Reason & "',',')"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
     Do Until r.EOF
   
    
    If r![splitdata] = "Low Salary" Then
    chkReasonLowSalary.Value = 1
    End If
    
    If r![splitdata] = "No Lunch" Then
    chkReasonLowSalary.Value = 1
    End If
     
    If r![splitdata] = "Work Pressure" Then
    chkReasonWorkPress.Value = 1
    End If
     
    If r![splitdata] = "Rough Behaviuor" Then
    chkReasonRoughBeh.Value = 1
    End If
    
      If r![splitdata] = "Family Problem" Then
    chkReasonFamilyProblem.Value = 1
    End If
    
      If r![splitdata] = "Others" Then
    chkReasonOthers.Value = 1
    End If
    
    
        r.MoveNext
  Loop
  
  
    End If
     
    r.Close
    
    
    ' Facilities
     
    StrRecord = "select * from dbo.fnSplitString('" & Facilities & "',',')"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
    
       Do Until r.EOF
  
    If r![splitdata] = "Break Fast" Then
    chkJoinBreakFast.Value = 1
    End If
    
    If r![splitdata] = "Lunch" Then
    chkJoinLunch.Value = 1
    End If
     
    If r![splitdata] = "Present / Attendence Bonus" Then
    chkJoinPre_Att_Bonus.Value = 1
    End If
     
    If r![splitdata] = "Production Bonus" Then
    chkJoinProdBonus.Value = 1
    End If
    
    If r![splitdata] = "Others" Then
    chkJoinOthers.Value = 1
    End If
    
       r.MoveNext
  Loop
    
    End If
 r.Close
 Set r = Nothing
End Sub

Private Sub cboSubDept_LostFocus()
    If Len(cboSubDept) = 0 Then Exit Sub
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
        If chkLeft.Value = 1 Then
            StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "') AND ((MLeave = 1) or (MLeft = 1)) AND (WStatus = '" & FrameCategory.Tag & "'));"
        Else
            StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "')  AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
        End If
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboEmpCode.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
        End If
        r.Close
    Set r = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub cboSubDept_Click()
  cboEmpCode.Clear
  txtEmpCode.Text = ""
End Sub

Private Sub Form_Load()

Call DeptName(cboDept)
 
Set r = New ADODB.Recordset
StrRecord = "SELECT Reason FROM tblReasonName"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    cmbReason.AddItem r![Reason]
    r.MoveNext
  Loop
End If
r.Close
Set r = Nothing
 
With gridReason
    .Rows = 1
    .HighLight = flexHighlightWithFocus
    
    .row = 0
    .col = 0:       .Text = "Reason"
    .col = 1:       .Text = "Detail"
        
    .ColWidth(0) = 1500
    .ColWidth(1) = 3200
    
'        .ColAlignment(0) = flexAlignCenterCenter
'        .ColAlignment(1) = flexAlignCenterCenter
        
End With
        
End Sub

Private Sub rdbHappyNo_Click()
  FrameHappy.Tag = "False"
End Sub

Private Sub rdbHappyYes_Click()
  FrameHappy.Tag = "True"
End Sub

Private Sub rdbJoinAgainNo_Click()
  FrameWillJoin.Tag = "False"
End Sub

Private Sub rdbJoinAgainYes_Click()
  FrameWillJoin.Tag = "True"
End Sub

Private Sub rdbJoinNO_Click()
  FrameJoin.Tag = "False"
End Sub

Private Sub rdbJoinYes_Click()
  FrameJoin.Tag = "True"
End Sub

Private Sub txtDiscDate_KeyPress(KeyAscii As Integer)
  Call CurrFunc(KeyAscii)
End Sub

Private Sub txtDiscDate_LostFocus()
  If Len(txtDiscDate) = 0 Then Exit Sub
  txtDiscDate.Text = FormatDate(txtDiscDate)
End Sub

Private Sub txtEmpCode_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtExpectSalary_KeyPress(KeyAscii As Integer)
  Call CurrFunc(KeyAscii)
End Sub

Private Sub txtFinalPayDate_KeyPress(KeyAscii As Integer)
  Call DateFunc(KeyAscii)
End Sub

Private Sub txtFinalPayDate_LostFocus()
  If Len(txtFinalPayDate) = 0 Then Exit Sub
  txtFinalPayDate.Text = FormatDate(txtFinalPayDate)
End Sub

Private Sub txtReason_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Or KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub txtRemarks_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Or KeyAscii = 39 Then KeyAscii = 0
End Sub
