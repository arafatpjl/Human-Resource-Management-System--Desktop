VERSION 5.00
Begin VB.Form frmEmpLeaveEntryN 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8177
   ClientLeft      =   2964
   ClientTop       =   2509
   ClientWidth     =   5512
   ControlBox      =   0   'False
   Icon            =   "frmEmpLeaveEntryN.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8177
   ScaleWidth      =   5512
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Multi NP"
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
      Left            =   2730
      TabIndex        =   19
      Top             =   7650
      Width           =   1095
   End
   Begin VB.TextBox txtdate 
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
      Height          =   315
      Left            =   1740
      TabIndex        =   4
      Top             =   1290
      Width           =   1815
   End
   Begin VB.CommandButton cmdShow 
      Caption         =   "&p"
      Height          =   286
      Left            =   4920
      TabIndex        =   61
      Top             =   1290
      Visible         =   0   'False
      Width           =   375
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
      Height          =   555
      Left            =   420
      TabIndex        =   53
      Tag             =   "W"
      Top             =   690
      Width           =   4845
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
         Left            =   3720
         TabIndex        =   3
         Top             =   240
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
         TabIndex        =   1
         Top             =   240
         Width           =   885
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
         Left            =   2580
         TabIndex        =   2
         Top             =   240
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
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1215
      End
   End
   Begin VB.TextBox txtELEndDt 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      Locked          =   -1  'True
      TabIndex        =   59
      Top             =   1710
      Visible         =   0   'False
      Width           =   1005
   End
   Begin VB.TextBox txtELBegDt 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      Locked          =   -1  'True
      TabIndex        =   58
      Top             =   1380
      Visible         =   0   'False
      Width           =   1005
   End
   Begin VB.TextBox txtPerBegDt 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      Locked          =   -1  'True
      TabIndex        =   57
      Top             =   1050
      Visible         =   0   'False
      Width           =   1005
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
      Height          =   315
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   17
      Top             =   7110
      Width           =   4065
   End
   Begin VB.ComboBox cboPeriod 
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
      Left            =   1740
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1680
      Width           =   3555
   End
   Begin VB.TextBox txtAllowDate 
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
      Height          =   315
      Left            =   1740
      Locked          =   -1  'True
      TabIndex        =   46
      Top             =   4200
      Width           =   3555
   End
   Begin VB.Frame Frame1 
      Caption         =   "Leave Details"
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
      Height          =   2505
      Left            =   180
      TabIndex        =   36
      Top             =   4530
      Width           =   5085
      Begin VB.OptionButton OptUDP 
         Caption         =   "UDP"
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
         Left            =   2730
         TabIndex        =   68
         Top             =   2100
         Width           =   767
      End
      Begin VB.OptionButton OptLWOP 
         Caption         =   "NP"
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
         Left            =   1800
         TabIndex        =   67
         Top             =   2100
         Width           =   611
      End
      Begin VB.OptionButton OptAbsent 
         Caption         =   "Absent"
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
         Left            =   120
         TabIndex        =   66
         Top             =   1482
         Width           =   1575
      End
      Begin VB.CheckBox chkLateLV 
         Caption         =   "for Late Attend."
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
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   3360
         TabIndex        =   60
         Top             =   1800
         Width           =   1605
      End
      Begin VB.CheckBox chkAdvEL 
         Caption         =   "Allow Advance EL"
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
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   3360
         TabIndex        =   56
         Top             =   1500
         Width           =   1605
      End
      Begin VB.OptionButton optNW 
         Caption         =   "With Pay (Present but no work)"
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
         Left            =   120
         TabIndex        =   52
         Top             =   1800
         Width           =   3015
      End
      Begin VB.OptionButton optNP 
         Caption         =   "NA"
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
         Left            =   120
         TabIndex        =   9
         Top             =   270
         Width           =   1365
      End
      Begin VB.CheckBox chkHalfDay 
         Caption         =   "Allow Half Day"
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
         Height          =   285
         Left            =   1830
         TabIndex        =   47
         Top             =   1500
         Width           =   1365
      End
      Begin VB.TextBox txtDays 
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
         Height          =   315
         Left            =   3900
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   1140
         Width           =   1035
      End
      Begin VB.TextBox txtFromDate 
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
         Height          =   315
         Left            =   1350
         TabIndex        =   14
         Top             =   1140
         Width           =   1215
      End
      Begin VB.TextBox txtToDate 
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
         Height          =   315
         Left            =   2610
         TabIndex        =   15
         Top             =   1140
         Width           =   1245
      End
      Begin VB.TextBox txtBalance 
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
         Left            =   3900
         Locked          =   -1  'True
         TabIndex        =   41
         Top             =   450
         Width           =   1035
      End
      Begin VB.TextBox txtEnjoy 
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
         Left            =   2880
         Locked          =   -1  'True
         TabIndex        =   39
         Top             =   450
         Width           =   1035
      End
      Begin VB.TextBox txtAllow 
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
         Left            =   1860
         Locked          =   -1  'True
         TabIndex        =   37
         Top             =   450
         Width           =   1035
      End
      Begin VB.OptionButton optML 
         Caption         =   "Maternity"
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
         Left            =   120
         TabIndex        =   13
         Top             =   2100
         Width           =   1155
      End
      Begin VB.OptionButton optSL 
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
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   120
         TabIndex        =   12
         Top             =   1170
         Width           =   945
      End
      Begin VB.OptionButton optCL 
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
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   120
         TabIndex        =   11
         Top             =   870
         Width           =   855
      End
      Begin VB.OptionButton optEL 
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
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   120
         TabIndex        =   10
         Top             =   570
         Width           =   915
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Day(s)"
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
         Left            =   3900
         TabIndex        =   45
         Top             =   780
         Width           =   1035
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "From Date"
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
         Left            =   1350
         TabIndex        =   44
         Top             =   780
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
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
         Height          =   315
         Left            =   2610
         TabIndex        =   43
         Top             =   780
         Width           =   1245
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Balance"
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
         Height          =   255
         Left            =   3900
         TabIndex        =   42
         Top             =   210
         Width           =   1035
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Enjoy"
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
         Height          =   255
         Left            =   2880
         TabIndex        =   40
         Top             =   210
         Width           =   1035
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Allowed"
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
         Height          =   255
         Left            =   1860
         TabIndex        =   38
         Top             =   210
         Width           =   1035
      End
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
      Height          =   315
      Left            =   1740
      Locked          =   -1  'True
      TabIndex        =   23
      Top             =   3840
      Width           =   3555
   End
   Begin VB.TextBox txtDesig 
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
      Left            =   1740
      Locked          =   -1  'True
      TabIndex        =   22
      Top             =   3480
      Width           =   3555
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
      Height          =   315
      Left            =   1740
      Locked          =   -1  'True
      TabIndex        =   21
      Top             =   3120
      Width           =   3555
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
      Left            =   1740
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   2760
      Width           =   3555
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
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
      Left            =   1222
      TabIndex        =   18
      Top             =   7650
      Width           =   1215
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
      Left            =   4056
      TabIndex        =   20
      Top             =   7650
      Width           =   1215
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
      Left            =   1740
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2040
      Width           =   3555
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
      Left            =   1740
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   2400
      Width           =   3555
   End
   Begin VB.Label Label16 
      Caption         =   "Update Date       :"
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
      TabIndex        =   65
      Top             =   1290
      Width           =   1455
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Emp Leave Entry"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   150
      TabIndex        =   64
      Top             =   60
      Width           =   2730
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   675
      Index           =   2
      Left            =   0
      TabIndex        =   63
      Top             =   7500
      Width           =   6855
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   615
      Index           =   1
      Left            =   0
      TabIndex        =   62
      Top             =   0
      Width           =   6855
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
      Index           =   5
      Left            =   960
      TabIndex        =   55
      Top             =   7110
      Width           =   255
   End
   Begin VB.Label Label14 
      Caption         =   "Remarks"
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
      TabIndex        =   54
      Top             =   7110
      Width           =   795
   End
   Begin VB.Label Label13 
      Caption         =   "Leave Period"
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
      TabIndex        =   51
      Top             =   1680
      Width           =   1095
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
      Index           =   4
      Left            =   1500
      TabIndex        =   50
      Top             =   1680
      Width           =   255
   End
   Begin VB.Label Label3 
      Caption         =   "Allowed Date"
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
      TabIndex        =   49
      Top             =   4200
      Width           =   1185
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
      Index           =   2
      Left            =   1500
      TabIndex        =   48
      Top             =   4200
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
      Index           =   8
      Left            =   1500
      TabIndex        =   35
      Top             =   3840
      Width           =   255
   End
   Begin VB.Label Label8 
      Caption         =   "Joining Date"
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
      Left            =   180
      TabIndex        =   34
      Top             =   3840
      Width           =   1095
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
      Index           =   7
      Left            =   1500
      TabIndex        =   33
      Top             =   3480
      Width           =   255
   End
   Begin VB.Label Label7 
      Caption         =   "Designation"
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
      TabIndex        =   32
      Top             =   3480
      Width           =   1095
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
      Index           =   6
      Left            =   1500
      TabIndex        =   31
      Top             =   3120
      Width           =   255
   End
   Begin VB.Label Label5 
      Caption         =   "Emp Name"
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
      TabIndex        =   30
      Top             =   3120
      Width           =   1095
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
      Index           =   3
      Left            =   1500
      TabIndex        =   29
      Top             =   2760
      Width           =   255
   End
   Begin VB.Label Label1 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   180
      TabIndex        =   28
      Top             =   2760
      Width           =   975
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
      Left            =   1500
      TabIndex        =   27
      Top             =   2040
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   180
      TabIndex        =   26
      Top             =   2040
      Width           =   1095
   End
   Begin VB.Label lblSubDept 
      Caption         =   "Sub Dept."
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
      TabIndex        =   25
      Top             =   2400
      Width           =   975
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
      Left            =   1500
      TabIndex        =   24
      Top             =   2400
      Width           =   255
   End
End
Attribute VB_Name = "frmEmpLeaveEntryN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim intEL As Byte, intCL As Byte, intSL As Byte
Dim bytML As Byte, bytNP As Byte, bytNW As Byte

Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_Click()
Dim intDay As Integer, strDate1 As String, strDate2 As String

    intEL = 0:  intCL = 0:  intSL = 0
    bytML = 0:  bytNP = 0:  bytNW = 0

    If Len(cboPeriod) = 0 Then
      MsgBox "Select Leave Period", vbInformation, cnstMsgInfo
      cboPeriod.SetFocus
      Exit Sub
    End If

    If Len(cboEmpCode) = 0 Then Exit Sub

    Set r = New ADODB.Recordset
    StrRecord = "SELECT Name,JoiningDate,Designation,WStatus,EmpLVID FROM Employee_Information" _
          & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
      If r.EOF = False And r.BOF = False Then
          txtEmpName.Text = r![Name]
          txtDesig.Text = r![Designation]
          txtJoinDate.Text = Format(r![JoiningDate], cnstDtFrmtI)
          txtAllowDate.Text = txtJoinDate.Text
    
''          'If CompanyID = 1 And optWorker.Value = True Then
''          If CompanyID = 1 And (FrameCategory.Tag = "W" Or FrameCategory.Tag = "F") Then
''              txtAllowDate.Text = Format(DateAdd("M", 6, CDate(txtJoinDate.Text)), cnstDtFrmtI)
''          End If
          
          bytNW = r![EmpLVID]
          bytNP = 1
          If r![WSTATUS] = "W" Or r![WSTATUS] = "F" Then bytNP = 0
      End If
    r.Close
    
    strDate1 = Format(txtPerBegDt.Text, cnstDtFrmtI)
    If CDate(txtPerBegDt.Tag) > CDate(Date) Then
        strDate2 = Format(Date, cnstDtFrmtI)
    Else
        strDate2 = Format(txtPerBegDt.Tag, cnstDtFrmtI)
    End If
    intDay = DateDiff("D", CDate(strDate1), CDate(strDate2))
    
    If intDay >= 0 And intDay < 366 Then
        ''intCL = CInt(intCL * intDay / 365)
        ''intSL = CInt(intSL * intDay / 365)
  
        StrRecord = "SELECT EmpEL,EmpCL,EmpSL,EmpML FROM Emp_General_Leave WHERE EmpLVID = " & bytNW & ";"
        r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                ''intEL = r![EmpEL]
                intCL = r![EmpCL]
                intSL = r![EmpSL]
                bytML = r![EmpML]
            End If
        r.Close
        
        If CInt(cboPeriod.Tag) > 1 Then
          StrRecord = "SELECT ELDays FROM EMP_EL_Calculation WHERE COMID = " & CompanyID & " AND ELYear = " & Year(CDate(txtELBegDt.Text)) & " AND EmployeeCode = '" & cboEmpCode.Text & "';"
          r.Open StrRecord, MainConn, adOpenStatic
          If r.EOF = False And r.BOF = False Then intEL = r![ELDays]
          r.Close
        End If
        
        Set r = Nothing

        If Year(CDate(txtJoinDate.Text)) = Year(CDate(txtPerBegDt.Text)) Then
            ''strDate1 = Format(txtJoinDate.Text, cnstDtFrmtI)
            strDate1 = Format("01-" & Month(CDate(txtJoinDate.Text)) & "-" & Year(CDate(txtJoinDate.Text)), cnstDtFrmtI)
            
            intDay = DateDiff("D", CDate(strDate1), CDate(strDate2))
            ''intCL = CInt(intCL * intDay / 365)
            ''intSL = CInt(intSL * intDay / 365)
            intEL = 0
        ElseIf Year(CDate(txtPerBegDt.Text)) - Year(CDate(txtJoinDate.Text)) = 1 Then
            strDate1 = Format(txtJoinDate.Text, cnstDtFrmtI)
            strDate2 = Format(txtELEndDt.Text, cnstDtFrmtI)
            intDay = DateDiff("D", CDate(strDate1), CDate(strDate2))
            ''intEL = CInt(Round((intEL * intDay / 365), 0))
            
            ''If CDate(Format(txtJoinDate.Text, "DD-MMM")) > "09-DEC" And intEL > 0 Then intEL = intEL - 1
        ElseIf Year(CDate(txtPerBegDt.Text)) - Year(CDate(txtJoinDate.Text)) < 1 And CDate(txtPerBegDt.Text) > CDate(txtJoinDate.Text) Then
            strDate1 = Format(txtELBegDt.Text, cnstDtFrmtI)
            strDate2 = Format(txtELEndDt.Text, cnstDtFrmtI)
            intDay = DateDiff("D", CDate(strDate1), CDate(strDate2))
            ''intEL = CInt(Round((intEL * intDay / 365), 0))
            
            ''If CDate(Format(txtJoinDate.Text, "DD-MMM")) > "09-DEC" And intEL > 0 Then intEL = intEL - 1
        End If
    End If
    optEL.Value = True
    Call optEL_Click
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboPeriod_Click()
    If Len(cboPeriod) = 0 Then Exit Sub
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT SalPerID,BeginDate, EndDate FROM new_Sal_Period WHERE SalPeriod='" & cboPeriod.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        txtPerBegDt.Text = Format(r![BeginDate], cnstDtFrmtI)
        txtPerBegDt.Tag = Format(r![EndDate], cnstDtFrmtI)
        cboPeriod.Tag = r![SalPerID]
    End If
    r.Close
  
    cboPeriod.Refresh
    
    txtELBegDt.Text = ""
    txtELEndDt.Text = ""
    
    If CInt(cboPeriod.Tag) > 1 Then
        StrRecord = "SELECT BeginDate,EndDate FROM new_Sal_Period WHERE SalPerID=" & CInt(cboPeriod.Tag) - 1 & ";"
        r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                txtELBegDt.Text = Format(r![BeginDate], cnstDtFrmtI)
                txtELEndDt.Text = Format(r![EndDate], cnstDtFrmtI)
            End If
        r.Close
    End If
    Set r = Nothing
End Sub

Private Sub cboperiod_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_Click()
    cboEmpCode.Clear
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_LostFocus()
    If Len(cboSubDept) = 0 Then Exit Sub
  
    cboEmpCode.Clear
  
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
  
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
Private Sub chkHalfDay_Click()
    If chkhalfday.Value = 1 Then
        txtToDate.Text = txtFromDate.Text
        txtDays.Text = "1"
    End If
End Sub

Private Sub cmdClose_Click()
    If cmdClose.Caption = "&Close" Then
        If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
        Unload Me
    Exit Sub
    End If

    Dim strFrDate As String, strFrMonth As String, strToMonth As String, strYear As String
    If Len(txtFromDate) = 0 Then
        MsgBox "Enter From Date", vbInformation, cnstMsgInfo
        txtFromDate.SetFocus
    Exit Sub
    End If

    If Len(txtToDate) = 0 Then
        MsgBox "Enter To Date", vbInformation, cnstMsgInfo
        txtToDate.SetFocus
    Exit Sub
    End If
    
    If fncSalaryFound = True Then Exit Sub
    
    If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    DeleteRow = 1
    strFrDate = Format(txtFromDate.Text, cnstDtFrmtQ)
    strFrMonth = UCase(Format(CDate(txtFromDate.Text), "MMMM"))
    strToMonth = UCase(Format(CDate(txtToDate.Text), "MMMM"))
    strYear = Format(CDate(txtFromDate.Text), "YYYY")

    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strFrMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
              & " AND (ComID=" & CompanyID & ")) GROUP BY EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      MsgBox "Leave already adjusted with Salary", vbInformation, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    r.Close

    StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strToMonth & "') AND ([Year]='" & strYear & "')" _
              & " AND (ComID=" & CompanyID & ")) GROUP BY EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      MsgBox "Leave already adjusted with Salary", vbInformation, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    r.Close
    Screen.MousePointer = vbDefault
    
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
        
            MainComm.CommandText = "SET NOCOUNT ON Insert Into Emp_Leave_Entry_Delete(ComID,EmpCode,LType,LDays,FrDate,ToDate,DayHalf,SalPerID,Remarks,Advance,LateAtt,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime) " _
                                & " Select ComID,EmpCode,LType,LDays,FrDate,ToDate,DayHalf,SalPerID,Remarks,Advance,LateAtt," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() FROM Emp_Leave_Entry WHERE ((EmpCode='" & cboEmpCode.Text & "') And (ComID=" & CompanyID & ") And (FrDate='" & strFrDate & "'));"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Leave_Entry WHERE ((EmpCode='" & cboEmpCode.Text & "') And (ComID=" & CompanyID & ") And (FrDate='" & strFrDate & "'));"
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

    txtFromDate.Text = ""
    txtToDate.Text = ""
    txtDays.Text = ""
    txtRemarks.Text = ""
    chkhalfday.Value = 0
    optEL.Value = True
    cmdClose.Caption = "&Close"
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub cmdSave_Click()
    
    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
      MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
      Exit Sub
    End If
    
    Dim strLDate As String, strLType As String * 4, bytHalfDay As Byte, intSalPerID As Integer
    Dim bytAdvEL As Byte, bytLateLV As Byte
    
    If Len(txtDate) = 0 Then
        MsgBox "Enter Update Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
        Exit Sub
    End If
    If Len(cboPeriod) = 0 Then
        MsgBox "Select Leave Period", vbInformation, cnstMsgInfo
        cboPeriod.SetFocus
        Exit Sub
    End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
        Exit Sub
    End If
    If Len(txtFromDate) = 0 Then
        MsgBox "Enter From Date", vbInformation, cnstMsgInfo
        txtFromDate.SetFocus
        Exit Sub
    End If
    If Len(txtToDate) = 0 Then
        MsgBox "Enter To Date", vbInformation, cnstMsgInfo
        txtToDate.SetFocus
        Exit Sub
    End If
    If chkAdvEL.Value = 0 And Year(CDate(txtFromDate.Text)) <> Year(CDate(txtPerBegDt.Text)) Then
        MsgBox "Invalid Year", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    If Year(CDate(txtFromDate.Text)) <> Year(CDate(txtToDate.Text)) Then
        MsgBox "Invalid Year", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    If Month(CDate(txtFromDate.Text)) <> Month(CDate(txtToDate.Text)) Then
        MsgBox "Invalid Month", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    If Len(txtDays) <> 0 And CInt(txtDays.Text) <= 0 Then
        MsgBox "Invalid Leave Day", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    If chkhalfday.Value = 1 And CSng(txtBalance.Text) < 0.5 Then
        MsgBox "Invalid Leave Day", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    
''    If optCL.Value = True And CInt(txtDays.Text) > 3 Then
''        MsgBox "Casual Leave not more than (3) Days", vbInformation, cnstMsgInfo
''        Exit Sub
''    End If
    If optNP.Value = False And optNW.Value = False And CDate(txtFromDate.Text) <= CDate(txtAllowDate.Text) Then
        MsgBox "Leave not allowed", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    If optML.Value = False Then
        If optEL.Value = True Or optCL.Value = True Or optNP.Value = False Or optNW.Value = False Or optAbsent.Value = False Or OptLWOP.Value = False Or OptUDP.Value = False Then
            If CInt(txtDays.Text) > CInt(txtBalance.Text) And optNP.Value = False And optNW.Value = False And optAbsent.Value = False And OptLWOP.Value = False And OptUDP.Value = False And chkhalfday.Value = 0 Then
                MsgBox "Leave Day not excess than Balance Day", vbInformation, cnstMsgInfo
                Exit Sub
            End If
        End If
    End If

    If optSL.Value = True Then
        If FrameCategory.Tag = "W" Or FrameCategory.Tag = "F" Then
            If CInt(txtDays.Text) > CInt(txtBalance.Text) And optNP.Value = False And optNW.Value = False Then
                MsgBox "Leave Day not excess than Balance Day", vbInformation, cnstMsgInfo
                Exit Sub
            End If
         ElseIf FrameCategory.Tag = "J" Or FrameCategory.Tag = "S" Then
            ''If CInt(txtDays.Text) > CInt(txtBalance.Text) / 2 And optNP.Value = False And optNW.Value = False Then
            If CInt(txtDays.Text) > CInt(CSng(txtBalance.Text) / 1.4) And optNP.Value = False And optNW.Value = False Then
               MsgBox "Leave Day not excess than Balance Day", vbInformation, cnstMsgInfo
               Exit Sub
            End If
        End If
    End If
    
    If chkAdvEL.Value = 1 And CInt(Year(CDate(txtFromDate.Text))) > CInt(Year(CDate(txtPerBegDt.Text))) Then
        MsgBox "Leave Period (Year) must be grater than From Date (Year)", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    If chkLateLV.Value = 1 And Len(txtRemarks) = 0 Then
        MsgBox "Remarks not empty for Late Attendance Leave", vbInformation, cnstMsgInfo
        txtRemarks.SetFocus
        Exit Sub
    End If
    
    If fncSalaryFound = True Then Exit Sub
    Call Validity(txtDate, True)
    If VAREXIT = 1 Then Exit Sub
    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    bytHalfDay = 0
    strLDate = Format(txtFromDate.Text, cnstDtFrmtQ)

    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
        For intI = 1 To CByte(txtDays.Text)
            StrRecord = "SELECT LType From Emp_Leave_Entry Where ((EmpCode='" & cboEmpCode.Text & "') And (ComID=" & CompanyID & ")" _
                & " And ('" & strLDate & "' Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate));"
            r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    bytHalfDay = 1
                Exit For
                End If
            r.Close

            strLDate = Format(DateAdd("d", intI, CDate(txtFromDate.Text)), cnstDtFrmtQ)
        Next intI

        If bytHalfDay = 1 Then
            MsgBox "Leave already adjusted (Date: " & strLDate & ")", vbInformation, cnstMsgInfo
            Screen.MousePointer = vbDefault
        Exit Sub
        End If

        If chkhalfday.Value = 0 And chkLateLV.Value = 0 Then
            bytHalfDay = 0
            strLDate = Format(txtFromDate.Text, cnstDtFrmtQ)
            
            For intI = 1 To CByte(txtDays.Text)
'' Old Code
''                StrRecord = "SELECT EmpCode FROM Emp_Daily_Attendance WHERE (EmpCode='" & cboEmpCode.Text & "')" _
''                    & " AND (ComID=" & CompanyID & ") AND (DailyDate = '" & strLDate & "') AND (ShiftN='N');"
''Changed -  (With permission of seraj bhai)
                If optNW.Value = True Then
                  StrRecord = "SELECT EmpCode FROM Emp_Daily_Attendance WHERE (EmpCode='" & cboEmpCode.Text & "')" _
                            & " AND (ComID=" & CompanyID & ") AND (DailyDate = '" & strLDate & "') AND (ShiftN='N');"
                Else
                  StrRecord = "SELECT EmpCode FROM Emp_Daily_Attendance WHERE (EmpCode='" & cboEmpCode.Text & "')" _
                            & " AND (ComID=" & CompanyID & ") AND (DailyDate = '" & strLDate & "');"
                End If
                r.Open StrRecord, MainConn, adOpenStatic
                    If r.EOF = False And r.BOF = False Then
                        bytHalfDay = 1
                    Exit For
                    End If
                r.Close
                
                strLDate = Format(DateAdd("d", intI, CDate(txtFromDate.Text)), cnstDtFrmtQ)
            Next intI

            If bytHalfDay = 1 Then
                MsgBox "In/Out Time found in Daily Attendance (Date: " & strLDate & ")", vbInformation, cnstMsgInfo
                Screen.MousePointer = vbDefault
            Exit Sub
            End If
        End If
        Screen.MousePointer = vbDefault

        StrRecord = "SELECT SalPerID From new_Sal_Period WHERE SalPeriod='" & cboPeriod.Text & "';"
        r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then intSalPerID = r![SalPerID]
        r.Close

        If optNP.Value = True Then
            strLType = "NA"
        ElseIf optEL.Value = True Then
            strLType = "EL"
        ElseIf optCL.Value = True Then
            strLType = "CL"
        ElseIf optSL.Value = True Then
            strLType = "SL"
        ElseIf optML.Value = True Then
            strLType = "ML"
        ElseIf optNW.Value = True Then
            strLType = "NW"
        ElseIf optAbsent.Value = True Then
            strLType = "A"
        ElseIf OptLWOP.Value = True Then
            strLType = "NP"
        ElseIf OptUDP.Value = True Then
            strLType = "UDP"
        End If
        
        If chkhalfday.Value = 1 Then bytHalfDay = 1 Else bytHalfDay = 0
        If chkAdvEL.Value = 1 Then bytAdvEL = 1 Else bytAdvEL = 0
        If chkLateLV.Value = 1 Then bytLateLV = 1 Else bytLateLV = 0

        On Error GoTo ErrorHandler
        Screen.MousePointer = vbHourglass

        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
'            MainComm.CommandText = "SET NOCOUNT ON Insert Into Emp_Leave_Entry_Delete(ComID,EmpCode,LType,LDays,FrDate,ToDate,DayHalf,SalPerID,Remarks,Advance,LateAtt,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime) " _
'                                & " Select ComID,EmpCode,LType,LDays,FrDate,ToDate,DayHalf,SalPerID,Remarks,Advance,LateAtt,2,'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() FROM Emp_Leave_Entry WHERE ((EmpCode='" & cboEmpCode.Text & "') And (ComID=" & CompanyID & ") And (FrDate='" & strFrDate & "'));"
'            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Leave_Entry(ComID,EmpCode,LType,LDays,FrDate,ToDate,DayHalf,SalPerID,Remarks,Advance,LateAtt,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime)VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & strLType & "'," _
                & " " & CByte(txtDays.Text) & ",'" & Format(txtFromDate.Text, cnstDtFrmtQ) & "','" & Format(txtToDate.Text, cnstDtFrmtQ) & "'," & bytHalfDay & "," & intSalPerID & ",'" & txtRemarks.Text & "'," & bytAdvEL & "," & bytLateLV & ",2,'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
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

    txtFromDate.Text = ""
    txtToDate.Text = ""
    txtDays.Text = 0
    txtRemarks.Text = ""
    chkhalfday.Value = 0
    chkAdvEL.Value = 0
    chkLateLV.Value = 0
    
    Call optEL_Click
    
    cboEmpCode.SetFocus
    Screen.MousePointer = vbDefault
    
    Set r = Nothing
End Sub

Private Sub Command2_Click()
  frmMultiNoPayEntry.Show 1
End Sub

Private Sub Form_Load()

    MDIfrmMain.lblCaption.Caption = "Employee Leave Entry"
    
    '''-------------------------
    
'    Set r = New ADODB.Recordset
'StrRecord = "SELECT Editstatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
'r.Open StrRecord, MainConn, adOpenStatic
'If r![Editstatus] = 1 Then
'  cmdSave.Enabled = True
'  Else
'   cmdSave.Enabled = False
'End If

'''----------------------------

    Call DeptName(cboDept)
  
    Set r = New ADODB.Recordset
    StrRecord = "SELECT SalPeriod FROM new_Sal_Period;"
    r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                cboPeriod.AddItem r![SalPeriod]
            r.MoveNext
            Loop
        End If
    r.Close
    Set r = Nothing
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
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
'    If boSRMgt = False And CompanyID = 1 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    End If

'    If boSRMgt = False And CompanyID = 1 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'
'     ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    End If
 End Sub
 
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpLeaveEntry = Nothing
End Sub

Private Sub OptAbsent_Click()
  Call optEL_Click
End Sub

Private Sub optCL_Click()
  Call optEL_Click
End Sub

Private Sub optEL_Click()
    txtEnjoy.Text = "0"
    txtFromDate.Text = ""
    txtToDate.Text = ""
    txtDays.Text = ""
    txtRemarks.Text = ""
    cmdClose.Caption = "&Close"
    chkAdvEL.Enabled = False
    chkhalfday.Enabled = True
    If optSL.Value = True Then chkhalfday.Enabled = False
      
    Dim strLType As String
  
    If optNP.Value = True Then
        txtAllowDate.Text = Format(txtJoinDate.Text, cnstDtFrmtI)
        txtAllow.Text = "0"
        strLType = "NA"
    ElseIf optEL.Value = True Then
        txtAllowDate.Text = Format(DateAdd("M", 12, CDate(txtJoinDate.Text)), cnstDtFrmtI)
        txtAllow.Text = intEL
        strLType = "EL"
        chkAdvEL.Enabled = True
    ElseIf optCL.Value = True Then
        'txtAllowDate.Text = Format(DateAdd("M", 6, CDate(txtJoinDate.Text)), cnstDtFrmtI)
        txtAllowDate.Text = Format(txtJoinDate.Text, cnstDtFrmtI)
        txtAllow.Text = intCL
        strLType = "CL"
    ElseIf optSL.Value = True Then
        txtAllowDate.Text = Format(txtJoinDate.Text, cnstDtFrmtI)
        'Changed Date 03-Nov-2007 :: Requirement Of Mr. Wadud
        ' Previous Data  :: txtAllow.Text = 14
        txtAllow.Text = intSL
        strLType = "SL"
    ElseIf optML.Value = True Then
        txtAllowDate.Text = Format(DateAdd("M", 4, CDate(txtJoinDate.Text)), cnstDtFrmtI)
        txtAllow.Text = "0"
'        txtAllow.Text = bytML
        strLType = "ML"
    ElseIf optNW.Value = True Then
        txtAllowDate.Text = Format(txtJoinDate.Text, cnstDtFrmtI)
        txtAllow.Text = "0"
        strLType = "NW"
    ElseIf optAbsent.Value = True Then
        txtAllowDate.Text = Format(txtJoinDate.Text, cnstDtFrmtI)
        txtAllow.Text = "0"
        strLType = "A"
    ElseIf OptLWOP.Value = True Then
        txtAllowDate.Text = Format(txtJoinDate.Text, cnstDtFrmtI)
        txtAllow.Text = "0"
        strLType = "NP"
    ElseIf OptUDP.Value = True Then
        txtAllowDate.Text = Format(txtJoinDate.Text, cnstDtFrmtI)
        txtAllow.Text = "0"
        strLType = "UDP"
    Else
        txtAllowDate.Text = Format(txtJoinDate.Text, cnstDtFrmtI)
        txtAllow.Text = "0"
        strLType = ""
    End If
  
    Set R1 = New ADODB.Recordset
    StrRecord = "SELECT Sum(CASE WHEN  Emp_Leave_Entry.DayHalf = 1 THEN 0.5 ELSE Emp_Leave_Entry.LDays END) AS TLDays" _
              & " FROM Emp_Leave_Entry INNER JOIN new_Sal_Period ON Emp_Leave_Entry.SalPerID = new_Sal_Period.SalPerID" _
              & " WHERE (((Emp_Leave_Entry.EmpCode)='" & cboEmpCode.Text & "') AND ((Emp_Leave_Entry.LType)='" & strLType & "')" _
              & " AND ((Emp_Leave_Entry.ComID)=" & CompanyID & ") AND ((new_Sal_Period.SalPeriod)='" & cboPeriod.Text & "'));"
    R1.Open StrRecord, MainConn, adOpenStatic
    
    If R1.EOF = False And R1.BOF = False And Not IsNull(R1![TLDays]) Then
        txtEnjoy.Text = R1![TLDays]
        If strLType = "SL" And bytNP = 1 Then txtEnjoy.Text = R1![TLDays] * 1.4 ''R1![TLDays] * 2
    End If
    R1.Close
    Set R1 = Nothing
  
    If optNP.Value = True Or optNW.Value = True Then
        txtBalance.Text = "0"
    Else
        txtBalance.Text = CInt(txtAllow.Text) - CSng(txtEnjoy.Text)
    End If
    If optML.Value = True Then
        txtAllow.Text = "0"
        txtEnjoy.Text = "0"
        txtBalance.Text = "0"
    End If
End Sub
Private Sub optJrMgt_Click()
  'If optJrMgt.Value = True Then
    chkAdvEL.Enabled = True
    chkLateLV.Enabled = True
  'End If
  FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub OptLWOP_Click()
  Call optEL_Click
End Sub

Private Sub optML_Click()
  Call optEL_Click
  txtAllow.Text = "0"
  txtEnjoy.Text = "0"
  txtBalance.Text = "0"
End Sub
Private Sub optNP_Click()
  Call optEL_Click
End Sub
Private Sub optUDP_Click()
  Call optEL_Click
End Sub
Private Sub optNW_Click()
  Call optEL_Click
End Sub
Private Sub optSL_Click()
  Call optEL_Click
End Sub
Private Sub optSrMgt_Click()
    'If optSrMgt.Value = True Then
        chkAdvEL.Enabled = True
        chkLateLV.Enabled = True
    'End If
    FrameCategory.Tag = "S"
End Sub

Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optStaff_Click()
  FrameCategory.Tag = "F"
  chkAdvEL.Enabled = False
  chkLateLV.Enabled = False
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
    chkAdvEL.Enabled = False
    chkLateLV.Enabled = False
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_LostFocus()
  If Len(txtDate) = 0 Then Exit Sub
  txtDate.Text = FormatDate(txtDate)
End Sub

Private Sub txtDays_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtDesig_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtEmpName_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtFromDate_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub txtFromDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFromDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtFromDate_LostFocus()
  If Len(txtFromDate) = 0 Then Exit Sub
  txtFromDate.Text = FormatDate(txtFromDate)
  If ValidDate = False Then Exit Sub
  
  Dim strFrDate As String
  strFrDate = Format(txtFromDate.Text, cnstDtFrmtQ)
  
  Set r = New ADODB.Recordset
  StrRecord = "SELECT LType,LDays,ToDate,DayHalf From Emp_Leave_Entry Where ((EmpCode='" & cboEmpCode.Text & "') And (ComID=" & CompanyID & ") And (FrDate='" & strFrDate & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    If r![LType] = "EL" Then optEL.Value = True
    If r![LType] = "CL" Then optCL.Value = True
    If r![LType] = "SL" Then optSL.Value = True
    If r![LType] = "ML" Then optML.Value = True
    If r![LType] = "NW" Then optNW.Value = True
    txtDays.Text = r![LDays]
    txtToDate.Text = Format(r![ToDate], cnstDtFrmtI)
    If r![DayHalf] = True Then chkhalfday.Value = 1
    cmdClose.Caption = "&Delete"
  Else
    txtDays.Text = ""
    cmdClose.Caption = "&Close"
  End If
  r.Close
  Set r = Nothing
End Sub
Private Sub txtJoinDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtRemarks_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtRemarks_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtRemarks_LostFocus()
  txtRemarks.Text = Trim(UCase(txtRemarks.Text))
End Sub
Private Sub txtToDate_GotFocus()
'  SendKeys "{Home}+{End}"
End Sub

Private Sub txtToDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtToDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtToDate_LostFocus()
  If Len(txtToDate) = 0 Then Exit Sub
  txtToDate.Text = FormatDate(txtToDate)
  If chkhalfday.Value = 1 Then txtToDate.Text = txtFromDate.Text
  On Error Resume Next
  txtDays.Text = CInt(DateDiff("D", CDate(txtFromDate.Text), CDate(txtToDate.Text)) + 1)
End Sub

Private Function fncSalaryFound() As Boolean
fncSalaryFound = True
    
    Dim strFrDate As String
    strFrDate = Format(txtFromDate.Text, cnstDtFrmtQ)
  
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Count(EmployeeCode) AS RC From Salary_And_Wages Where (([EmployeeCode]='" & cboEmpCode.Text & "') And ([ComID]=" & CompanyID & ") And ([Month] ='" & MonthName(Month(strFrDate)) & "')And ([Year] ='" & Year(strFrDate) & "') and EntryStatus='A');"
    r.Open StrRecord, MainConn, adOpenStatic
    If r("RC").Value > 0 Then
        MsgBox "Salary Already Generated.", vbCritical, App.Title
        r.Close
        Set r = Nothing
    Exit Function
    End If
    r.Close
    Set r = Nothing
fncSalaryFound = False
End Function

Private Sub cmdShow_Click()
    optJrMgt.Enabled = True
    optSrMgt.Enabled = True
End Sub
