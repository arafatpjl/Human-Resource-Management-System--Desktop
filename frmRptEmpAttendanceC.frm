VERSION 5.00
Begin VB.Form frmRptEmpAttendanceC 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7800
   ClientLeft      =   2964
   ClientTop       =   2509
   ClientWidth     =   6409
   ControlBox      =   0   'False
   Icon            =   "frmRptEmpAttendanceC.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   6409
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.CheckBox chkPaceP 
      Caption         =   "Present (PACE List)"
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
      Height          =   325
      Left            =   1950
      TabIndex        =   60
      Top             =   5252
      Width           =   1157
   End
   Begin VB.CheckBox chkCashP 
      Caption         =   "Present (Cash Payment only)"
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
      Height          =   377
      Left            =   1950
      TabIndex        =   59
      Top             =   4810
      Width           =   1339
   End
   Begin VB.CheckBox chkEdit 
      Caption         =   "Update Request only Edited In/Out."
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
      TabIndex        =   58
      Top             =   6540
      Width           =   2925
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00C0C000&
      Caption         =   "&Update Request"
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
      Left            =   4170
      TabIndex        =   57
      Top             =   7200
      Width           =   1845
   End
   Begin VB.ListBox lstSubDept2 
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
      Height          =   2132
      ItemData        =   "frmRptEmpAttendanceC.frx":000C
      Left            =   3360
      List            =   "frmRptEmpAttendanceC.frx":000E
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   52
      Top             =   3450
      Width           =   2865
   End
   Begin VB.ComboBox cmbDesignation 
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
      Left            =   3360
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   47
      Top             =   6120
      Width           =   2865
   End
   Begin VB.CheckBox chkAttSum 
      Caption         =   "Emp Attend"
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
      Height          =   345
      Left            =   1980
      TabIndex        =   44
      Top             =   2130
      Width           =   975
   End
   Begin VB.CheckBox chkLeft 
      Caption         =   "Left Emp. Only"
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
      Height          =   375
      Left            =   5280
      TabIndex        =   43
      Top             =   2160
      Width           =   1005
   End
   Begin VB.CheckBox chkPrev 
      Caption         =   "Previous Data"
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
      Height          =   345
      Left            =   5280
      TabIndex        =   42
      Top             =   1770
      Width           =   945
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
      Left            =   1980
      TabIndex        =   36
      Tag             =   "W"
      Top             =   1110
      Width           =   4185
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
         Left            =   1200
         TabIndex        =   46
         Top             =   240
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
         Left            =   3120
         TabIndex        =   39
         Top             =   240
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
         Left            =   1980
         TabIndex        =   38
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
         Left            =   90
         TabIndex        =   37
         Top             =   240
         Value           =   -1  'True
         Width           =   1065
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Emp. Status"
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
      Height          =   3825
      Left            =   120
      TabIndex        =   21
      Top             =   1710
      Width           =   1725
      Begin VB.TextBox txtOTHrs2 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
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
         Left            =   420
         TabIndex        =   56
         Top             =   3480
         Width           =   705
      End
      Begin VB.TextBox Text4 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Left            =   1110
         Locked          =   -1  'True
         TabIndex        =   55
         TabStop         =   0   'False
         Text            =   "Hrs."
         Top             =   3480
         Width           =   435
      End
      Begin VB.TextBox Text3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Left            =   90
         Locked          =   -1  'True
         TabIndex        =   54
         TabStop         =   0   'False
         Text            =   ">="
         Top             =   3480
         Width           =   345
      End
      Begin VB.CheckBox chk_After_6_3O_pm 
         Caption         =   "After 6:3O PM"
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
         TabIndex        =   53
         Top             =   3480
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.OptionButton optNonOT 
         Caption         =   "Non Overtime"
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
         Left            =   180
         TabIndex        =   45
         Top             =   2550
         Width           =   1455
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Left            =   90
         Locked          =   -1  'True
         TabIndex        =   41
         TabStop         =   0   'False
         Text            =   "="
         Top             =   3150
         Width           =   345
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Left            =   1110
         Locked          =   -1  'True
         TabIndex        =   40
         TabStop         =   0   'False
         Text            =   "Hrs."
         Top             =   3150
         Width           =   435
      End
      Begin VB.TextBox txtOTHrs 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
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
         Left            =   420
         TabIndex        =   14
         Top             =   3150
         Width           =   705
      End
      Begin VB.OptionButton optOut 
         Caption         =   "Only Out"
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
         Left            =   180
         TabIndex        =   11
         Top             =   1890
         Width           =   1455
      End
      Begin VB.OptionButton optIn 
         Caption         =   "Only In"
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
         Left            =   180
         TabIndex        =   10
         Top             =   1560
         Width           =   1455
      End
      Begin VB.OptionButton optInOut 
         Caption         =   "In && Out"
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
         Left            =   180
         TabIndex        =   12
         Top             =   2220
         Width           =   1455
      End
      Begin VB.OptionButton optOT 
         Caption         =   "Overtime"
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
         Left            =   180
         TabIndex        =   13
         Top             =   2850
         Width           =   1455
      End
      Begin VB.OptionButton optLate 
         Caption         =   "Late Emp."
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
         Left            =   180
         TabIndex        =   8
         Top             =   900
         Width           =   1455
      End
      Begin VB.OptionButton optMisOut 
         Caption         =   "Missing "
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
         Left            =   180
         TabIndex        =   9
         Top             =   1230
         Width           =   1455
      End
      Begin VB.OptionButton optAbsent 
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
         Left            =   180
         TabIndex        =   7
         Top             =   600
         Width           =   1455
      End
      Begin VB.OptionButton optPresent 
         Caption         =   "Present"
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
         Left            =   180
         TabIndex        =   6
         Top             =   300
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.Frame Frame3 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   1417
      Left            =   1880
      TabIndex        =   31
      Top             =   3367
      Width           =   1455
      Begin VB.TextBox txtShiftIn 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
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
         Left            =   150
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   1027
         Width           =   1155
      End
      Begin VB.ComboBox cboShiftName 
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   150
         Style           =   2  'Dropdown List
         TabIndex        =   32
         Top             =   450
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Shift Time In : "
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
         Height          =   221
         Left            =   234
         TabIndex        =   35
         Top             =   793
         Width           =   1066
      End
      Begin VB.Label Label3 
         Caption         =   "Shift Name : "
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
         Left            =   150
         TabIndex        =   33
         Top             =   180
         Width           =   975
      End
   End
   Begin VB.CheckBox chkSubDept 
      Caption         =   "Show multiple Sub Dept. in single Date."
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
      Height          =   315
      Left            =   120
      TabIndex        =   29
      Top             =   6591
      Width           =   3135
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
      Left            =   3360
      TabIndex        =   1
      Top             =   2190
      Width           =   1815
   End
   Begin VB.CheckBox chkEmpSL 
      Caption         =   "Emp Serial from all Selected Sub Dept."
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
      Height          =   315
      Left            =   120
      TabIndex        =   26
      Top             =   6266
      Width           =   3135
   End
   Begin VB.Frame Frame2 
      Caption         =   "Wet Processing"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   645
      Left            =   120
      TabIndex        =   23
      Top             =   5603
      Width           =   3155
      Begin VB.CheckBox chkShiftC 
         Caption         =   "Shift C"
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
         Height          =   225
         Left            =   2130
         TabIndex        =   30
         Top             =   300
         Width           =   795
      End
      Begin VB.CheckBox chkShiftB 
         Caption         =   "Shift B"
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
         Height          =   225
         Left            =   1200
         TabIndex        =   25
         Top             =   300
         Width           =   795
      End
      Begin VB.CheckBox chkShiftA 
         Caption         =   "Shift A"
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
         Height          =   225
         Left            =   270
         TabIndex        =   24
         Top             =   300
         Width           =   795
      End
   End
   Begin VB.ListBox lstSubDept 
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
      Height          =   2054
      ItemData        =   "frmRptEmpAttendanceC.frx":0010
      Left            =   3360
      List            =   "frmRptEmpAttendanceC.frx":0012
      Sorted          =   -1  'True
      TabIndex        =   22
      Top             =   3450
      Width           =   2865
   End
   Begin VB.TextBox txtDate 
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
      Left            =   3360
      TabIndex        =   0
      Top             =   1770
      Width           =   1815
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
      Height          =   375
      Left            =   2100
      TabIndex        =   4
      Top             =   7200
      Width           =   1785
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
      Left            =   840
      TabIndex        =   5
      Top             =   7200
      Width           =   975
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
      Left            =   3360
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2610
      Width           =   2865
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
      Left            =   3360
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   3030
      Width           =   2865
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Caption         =   "Daily Attendence Report (C)"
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
      Left            =   120
      TabIndex        =   51
      Top             =   240
      Width           =   5295
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   855
      Index           =   1
      Left            =   0
      TabIndex        =   50
      Top             =   6960
      Width           =   8295
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   49
      Top             =   0
      Width           =   8055
   End
   Begin VB.Label Label2 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   3360
      TabIndex        =   48
      Top             =   5880
      Width           =   1185
   End
   Begin VB.Label lblToDate 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   2670
      TabIndex        =   28
      Top             =   2190
      Width           =   285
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
      Left            =   3120
      TabIndex        =   27
      Top             =   2190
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
      Index           =   2
      Left            =   3120
      TabIndex        =   20
      Top             =   1770
      Width           =   255
   End
   Begin VB.Label Label4 
      Caption         =   "Date From"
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
      TabIndex        =   19
      Top             =   1770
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
      Left            =   3120
      TabIndex        =   18
      Top             =   2610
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
      Left            =   1980
      TabIndex        =   17
      Top             =   2610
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
      Left            =   1980
      TabIndex        =   16
      Top             =   3030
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
      Left            =   3120
      TabIndex        =   15
      Top             =   3030
      Width           =   255
   End
End
Attribute VB_Name = "frmRptEmpAttendanceC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
    lstSubDept.Clear
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboShiftName_Click()
    If Len(cboShiftName) = 0 Then Exit Sub
    txtShiftIn.Text = ""
    cboShiftName.Tag = ""
    Set r = New ADODB.Recordset
    StrRecord = "SELECT ShiftID,ShiftIn FROM Emp_General_Shift WHERE ShiftName = '" & cboShiftName.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        txtShiftIn.Text = Format(r![ShiftIn], "HH:mm AMPM")
        cboShiftName.Tag = r![ShiftID]
    End If
    r.Close
    Set r = Nothing
End Sub

Private Sub cboShiftName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_Click()
    If Len(cboSubDept) = 0 Then Exit Sub
    lstSubDept.ListIndex = -1
    For intI = 1 To lstSubDept.ListCount
        lstSubDept.ListIndex = lstSubDept.ListIndex + 1
        If lstSubDept.Text = cboSubDept.Text Then
            MsgBox "Adding Duplicate Sub Dept.", vbInformation, cnstMsgInfo
            cboSubDept.SetFocus
        Exit Sub
        End If
    Next intI
    lstSubDept.AddItem cboSubDept.Text
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkShiftA_Click()
    If chkShiftA.Value = 1 Then
        chkShiftB.Value = 0
        chkShiftC.Value = 0
    End If
End Sub

Private Sub chkShiftB_Click()
    If chkShiftB.Value = 1 Then
        chkShiftA.Value = 0
        chkShiftC.Value = 0
    End If
End Sub

Private Sub chkShiftC_Click()
    If chkShiftC.Value = 1 Then
        chkShiftA.Value = 0
        chkShiftB.Value = 0
    End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    Dim strFrDate As String, strToDate As String, strEmp As String, strEmpSt As String
    Dim strHeader As String, strHeader1 As String, strStatus As String
    'lstSubDept.ListIndex = 0
    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If
    If optWorker.Value = True Then
    If Len(cboDept) = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    
    End If
    
    If Len(cboSubDept) = 0 Or lstSubDept.ListCount = 0 Then
        MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If
    End If

    If Len(txtToDate) = 0 Or (lstSubDept.Visible = True And lstSubDept.ListCount > 1) Or (lstSubDept2.Visible = True And lstSubDept2.SelCount > 1) Then txtToDate.Text = txtDate.Text
    txtToDate.Refresh

    strFrDate = Format(txtDate.Text, cnstDtFrmtQ)
    strToDate = Format(txtToDate.Text, cnstDtFrmtQ)
    strHeader = UCase("Date :  " & txtDate.Text)
    If chkLeft.Value = 1 Then strEmp = "1" Else strEmp = "0"

    If chkPrev.Value = 1 Then strEmpSt = "Back_PacPay.DBO.Emp_Daily_Attend_" & Format(CDate(txtDate.Text), "MM") & Format(CDate(txtDate.Text), "YY")

    If optPresent.Value = True Then
        strHeader1 = "Employee Attendance - Daily Present List"
    ElseIf optAbsent.Value = True Then
        strHeader1 = "Employee Attendance - Daily Absent List"
    ElseIf optLate.Value = True Then
        strHeader1 = "Employee Attendance - Daily Late List"
    ElseIf optMisOut.Value = True Then
        strHeader1 = "Employee Attendance - Daily Missing In/Out List"
    ElseIf optIn.Value = True Then
        strHeader1 = "Employee Attendance - Daily List (Time In only)"
    ElseIf optOut.Value = True Then
        strHeader1 = "Employee Attendance - Daily List (Time Out only)"
    ElseIf optInOut.Value = True Then
        strHeader1 = "Employee Attendance - Daily In & Out List"
    ElseIf optNonOT.Value = True Then
        strHeader1 = "Employee Attendance - Daily Non-Overtime List"
    ElseIf optOT.Value = True Then
        strHeader1 = "Employee Attendance - Daily Overtime List"
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    StrRecord = "SELECT DeptName FROM Temp_Emp_Daily_Atten GROUP BY DeptName;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Another User busy with same Process", vbCritical, "Error"
        Screen.MousePointer = vbDefault
    Exit Sub
    End If
    r.Close

    MainConn.BeginTrans
    
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM TempEmpSexCount;"
        MainComm.Execute

        lstSubDept.ListIndex = -1
        lstSubDept2.ListIndex = -1
        If optAbsent.Value = True Then
            StrRecord = "SELECT prDate FROM Daily_Process_Status WHERE ((ComID=" & CompanyID & ") AND (prDate BETWEEN '" & strFrDate & "' And '" & strToDate & "')) GROUP BY prDate;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.BOF = False And r.EOF = False Then
              If optWorker.Value = True Then
                Do Until r.EOF
                    lstSubDept.ListIndex = -1
                     For intI = 1 To lstSubDept.ListCount
                        lstSubDept.ListIndex = lstSubDept.ListIndex + 1
                            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Daily_Atten(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,RestOT,EmpStatus,EmpName,EmpDesig,DeptName,SubDept,Sex) SELECT ComID,EmployeeCode," _
                            & " '" & Format(r![prDate], cnstDtFrmtQ) & "' AS DailyDate,'00:00' AS TimeIn,'00:00' AS TimeOut,'00:00' AS LateHrs,'00:00' AS DailyHrs,'00:00' AS OTHrs,'00:00' AS RestOT,'A' AS EmpStatus,[Name],Designation,Department,Section,Sex" _
                            & " FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Section='" & lstSubDept.Text & "') AND (Department='" & cboDept.Text & "') AND (MLeft=" & strEmp & ") AND (WStatus = '" & FrameCategory.Tag & "'));"
                           MainComm.Execute
                           
                           MainComm.CommandText = " SET NOCOUNT ON Insert Into TempEmpSexCount (Department,Section,ESex,EsexCount,Status)" _
                            & " Select Department,Section,Sex,Count(Sex) As SexCount,9 From Employee_Information" _
                            & " Where ComID=" & CompanyID & " And (Section='" & lstSubDept.Text & "') AND (Department='" & cboDept.Text & "') AND (MLeft=" & strEmp & ") AND (WStatus = '" & FrameCategory.Tag & "') And (AttOff='" & "N" & "') " _
                            & " Group By Department,Section,Sex;"
                        MainComm.Execute
                    Next intI
                r.MoveNext
                Loop
             Else
              Do Until r.EOF
                    lstSubDept2.ListIndex = -1
                    For intI = 1 To lstSubDept2.ListCount
                       'If lstSubDept.ListIndex < lstSubDept.ListCount - 1 Then
                        lstSubDept2.ListIndex = lstSubDept2.ListIndex + 1
                         If lstSubDept2.Selected(intI - 1) = True Then
                            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Daily_Atten(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,RestOT,EmpStatus,EmpName,EmpDesig,DeptName,SubDept,Sex) SELECT ComID,EmployeeCode," _
                            & " '" & Format(r![prDate], cnstDtFrmtQ) & "' AS DailyDate,'00:00' AS TimeIn,'00:00' AS TimeOut,'00:00' AS LateHrs,'00:00' AS DailyHrs,'00:00' AS OTHrs,'00:00' AS RestOT,'A' AS EmpStatus,[Name],Designation,Department,Section,Sex" _
                            & " FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Section='" & lstSubDept2.Text & "') AND (MLeft=" & strEmp & ") AND (WStatus = '" & FrameCategory.Tag & "'));"
                           MainComm.Execute
                           
                           MainComm.CommandText = " SET NOCOUNT ON Insert Into TempEmpSexCount (Department,Section,ESex,EsexCount,Status)" _
                            & " Select Department,Section,Sex,Count(Sex) As SexCount,9 From Employee_Information" _
                            & " Where ComID=" & CompanyID & " And (Section='" & lstSubDept2.Text & "') AND (MLeft=" & strEmp & ") AND (WStatus = '" & FrameCategory.Tag & "') And (AttOff='" & "N" & "') " _
                            & " Group By Department,Section,Sex;"
                        MainComm.Execute
                        End If
                        
                    Next intI
                r.MoveNext
                Loop
            
            End If
            End If
            r.Close

            If chkPrev.Value = 1 Then
                MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Emp_Daily_Atten FROM Temp_Emp_Daily_Atten INNER JOIN " & strEmpSt & " ON Temp_Emp_Daily_Atten.DailyDate = " & strEmpSt & ".DailyDate" _
                    & " AND Temp_Emp_Daily_Atten.EmpCode = " & strEmpSt & ".EmpCode AND Temp_Emp_Daily_Atten.ComID = " & strEmpSt & ".ComID WHERE " & strEmpSt & ".ShiftN='N';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Emp_Daily_Atten FROM Temp_Emp_Daily_Atten INNER JOIN " & strEmpSt & " ON Temp_Emp_Daily_Atten.DailyDate = " & strEmpSt & ".DailyDate" _
                    & " AND Temp_Emp_Daily_Atten.EmpCode = " & strEmpSt & ".EmpCode AND Temp_Emp_Daily_Atten.ComID = " & strEmpSt & ".ComID WHERE (" & strEmpSt & ".ShiftN='Y')" _
                    & " AND (" & strEmpSt & ".TimeIn > '12:00');"
                MainComm.Execute
            Else
                MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Emp_Daily_Atten FROM Temp_Emp_Daily_Atten INNER JOIN Emp_Daily_Attendance ON Temp_Emp_Daily_Atten.DailyDate = Emp_Daily_Attendance.DailyDate" _
                    & " AND Temp_Emp_Daily_Atten.EmpCode = Emp_Daily_Attendance.EmpCode AND Temp_Emp_Daily_Atten.ComID = Emp_Daily_Attendance.ComID WHERE Emp_Daily_Attendance.ShiftN='N';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Emp_Daily_Atten FROM Temp_Emp_Daily_Atten INNER JOIN Emp_Daily_Attendance ON Temp_Emp_Daily_Atten.DailyDate = Emp_Daily_Attendance.DailyDate" _
                    & " AND Temp_Emp_Daily_Atten.EmpCode = Emp_Daily_Attendance.EmpCode AND Temp_Emp_Daily_Atten.ComID = Emp_Daily_Attendance.ComID WHERE (Emp_Daily_Attendance.ShiftN='Y') AND (Emp_Daily_Attendance.TimeIn > '12:00');"
                MainComm.Execute
            End If
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET Temp_Emp_Daily_Atten.EmpStatus = Emp_Leave_Entry.LType FROM Emp_Leave_Entry WHERE Temp_Emp_Daily_Atten.DailyDate Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate" _
                & " AND Temp_Emp_Daily_Atten.EmpCode = Emp_Leave_Entry.EmpCode AND Temp_Emp_Daily_Atten.ComID = Emp_Leave_Entry.ComID;"
            MainComm.Execute
        Else
            If chkPrev.Value = 1 Then
              If optWorker.Value = True Then
                For intI = 1 To lstSubDept.ListCount
                    lstSubDept.ListIndex = lstSubDept.ListIndex + 1
      
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Daily_Atten(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,RestOT,TiffAllow,ShiftN,BusAvail,EmpStatus,EmpName,EmpDesig,DeptName,SubDept,Sex) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode," _
                        & " " & strEmpSt & ".DailyDate," & strEmpSt & ".TimeIn," & strEmpSt & ".TimeOut," & strEmpSt & ".LateHrs," & strEmpSt & ".DailyHrs," & strEmpSt & ".ValidOT," _
                        & " " & strEmpSt & ".RestOT," & strEmpSt & ".TiffAllow," & strEmpSt & ".ShiftN," & strEmpSt & ".BusAvail," & strEmpSt & ".EmpStatus,Employee_Information.Name,Employee_Information.Designation," _
                        & " Employee_Information.Department,Employee_Information.Section,Employee_Information.Sex FROM Employee_Information INNER JOIN " & strEmpSt & " ON Employee_Information.ComID = " & strEmpSt & ".ComID AND Employee_Information.EmployeeCode = " & strEmpSt & ".EmpCode" _
                        & " WHERE ((Employee_Information.ComID=" & CompanyID & ") AND (" & strEmpSt & ".DailyDate BETWEEN '" & strFrDate & "' And '" & strToDate & "') AND (Employee_Information.Section='" & lstSubDept.Text & "') AND (Employee_Information.Department='" & cboDept.Text & "')" _
                        & " AND (Employee_Information.MLeft=" & strEmp & ") AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "'));"
                    MainComm.Execute
                    
                    MainComm.CommandText = " SET NOCOUNT ON Insert Into TempEmpSexCount (Department,Section,ESex,EsexCount,Status)" _
                        & " Select Department,Section,Sex,Count(Sex) As SexCount,9 From Employee_Information" _
                        & " Where ComID=" & CompanyID & " And (Section='" & lstSubDept.Text & "') AND (Department='" & cboDept.Text & "') AND (MLeft=" & strEmp & ") AND (WStatus = '" & FrameCategory.Tag & "') And (AttOff='" & "N" & "') " _
                        & " Group By Department,Section,Sex;"
                    MainComm.Execute
                    Next intI
              Else
                For intI = 1 To lstSubDept2.ListCount
                   'If lstSubDept.ListIndex < lstSubDept.ListCount - 1 Then
                    lstSubDept2.ListIndex = lstSubDept2.ListIndex + 1
                    
                   If lstSubDept2.Selected(intI - 1) = True Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Daily_Atten(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,RestOT,TiffAllow,ShiftN,BusAvail,EmpStatus,EmpName,EmpDesig,DeptName,SubDept,Sex) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode," _
                        & " " & strEmpSt & ".DailyDate," & strEmpSt & ".TimeIn," & strEmpSt & ".TimeOut," & strEmpSt & ".LateHrs," & strEmpSt & ".DailyHrs," & strEmpSt & ".ValidOT," _
                        & " " & strEmpSt & ".RestOT," & strEmpSt & ".TiffAllow," & strEmpSt & ".ShiftN," & strEmpSt & ".BusAvail," & strEmpSt & ".EmpStatus,Employee_Information.Name,Employee_Information.Designation," _
                        & " Employee_Information.Department,Employee_Information.Section,Employee_Information.Sex FROM Employee_Information INNER JOIN " & strEmpSt & " ON Employee_Information.ComID = " & strEmpSt & ".ComID AND Employee_Information.EmployeeCode = " & strEmpSt & ".EmpCode" _
                        & " WHERE ((Employee_Information.ComID=" & CompanyID & ") AND (" & strEmpSt & ".DailyDate BETWEEN '" & strFrDate & "' And '" & strToDate & "') AND (Employee_Information.Section='" & lstSubDept2.Text & "')" _
                        & " AND (Employee_Information.MLeft=" & strEmp & ") AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "'));"
                    MainComm.Execute
                    
                    MainComm.CommandText = " SET NOCOUNT ON Insert Into TempEmpSexCount (Department,Section,ESex,EsexCount,Status)" _
                        & " Select Department,Section,Sex,Count(Sex) As SexCount,9 From Employee_Information" _
                        & " Where ComID=" & CompanyID & " And (Section='" & lstSubDept2.Text & "') AND (MLeft=" & strEmp & ") AND (WStatus = '" & FrameCategory.Tag & "') And (AttOff='" & "N" & "') " _
                        & " Group By Department,Section,Sex;"
                    MainComm.Execute
                   End If
                   
                    Next intI
             End If
            Else
              If optWorker.Value = True Then
                For intI = 1 To lstSubDept.ListCount
                    lstSubDept.ListIndex = lstSubDept.ListIndex + 1
          
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Daily_Atten(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,RestOT,TiffAllow,ShiftN,BusAvail,EmpStatus,EmpName,EmpDesig,DeptName,SubDept,Sex) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode," _
                        & " Emp_Daily_Attendance.DailyDate,Emp_Daily_Attendance.TimeIn,Emp_Daily_Attendance.TimeOut,Emp_Daily_Attendance.LateHrs,Emp_Daily_Attendance.DailyHrs,Emp_Daily_Attendance.ValidOT,Emp_Daily_Attendance.RestOT+Emp_Daily_Attendance.ExtraOT,Emp_Daily_Attendance.TiffAllow,Emp_Daily_Attendance.ShiftN," _
                        & " Emp_Daily_Attendance.BusAvail,Emp_Daily_Attendance.EmpStatus,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department, Employee_Information.Section,Employee_Information.Sex FROM Employee_Information INNER JOIN Emp_Daily_Attendance" _
                        & " ON Employee_Information.ComID = Emp_Daily_Attendance.ComID AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID=" & CompanyID & ") AND (Emp_Daily_Attendance.DailyDate BETWEEN '" & strFrDate & "' And '" & strToDate & "')" _
                        & " AND (Employee_Information.Section='" & lstSubDept.Text & "') AND (Employee_Information.Department='" & cboDept.Text & "') AND (Employee_Information.MLeft=" & strEmp & ") AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "'));"
                      
                    MainComm.Execute
                    MainComm.CommandText = " SET NOCOUNT ON Insert Into TempEmpSexCount (Department,Section,ESex,EsexCount,Status)" _
                            & " Select Department,Section,Sex,Count(Sex) As SexCount,9 From Employee_Information" _
                            & " Where ComID=" & CompanyID & " And (Section='" & lstSubDept.Text & "') AND (Department='" & cboDept.Text & "') AND (MLeft=" & strEmp & ") AND (WStatus = '" & FrameCategory.Tag & "') And (AttOff='" & "N" & "') " _
                            & " Group By Department,Section,Sex;"
                    MainComm.Execute
                Next intI
              Else
               For intI = 1 To lstSubDept2.ListCount
                'If lstSubDept.ListIndex < lstSubDept.ListCount - 1 Then
                    lstSubDept2.ListIndex = lstSubDept2.ListIndex + 1
                   If lstSubDept2.Selected(intI - 1) = True Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Daily_Atten(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,RestOT,TiffAllow,ShiftN,BusAvail,EmpStatus,EmpName,EmpDesig,DeptName,SubDept,Sex) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode," _
                        & " Emp_Daily_Attendance.DailyDate,Emp_Daily_Attendance.TimeIn,Emp_Daily_Attendance.TimeOut,Emp_Daily_Attendance.LateHrs,Emp_Daily_Attendance.DailyHrs,Emp_Daily_Attendance.ValidOT,Emp_Daily_Attendance.RestOT,Emp_Daily_Attendance.TiffAllow,Emp_Daily_Attendance.ShiftN," _
                        & " Emp_Daily_Attendance.BusAvail,Emp_Daily_Attendance.EmpStatus,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department, Employee_Information.Section,Employee_Information.Sex FROM Employee_Information INNER JOIN Emp_Daily_Attendance" _
                        & " ON Employee_Information.ComID = Emp_Daily_Attendance.ComID AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID=" & CompanyID & ") AND (Emp_Daily_Attendance.DailyDate BETWEEN '" & strFrDate & "' And '" & strToDate & "')" _
                        & " AND (Employee_Information.Section='" & lstSubDept2.Text & "') AND (Employee_Information.MLeft=" & strEmp & ") AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "'));"
                      
                    MainComm.Execute
                    MainComm.CommandText = " SET NOCOUNT ON Insert Into TempEmpSexCount (Department,Section,ESex,EsexCount,Status)" _
                            & " Select Department,Section,Sex,Count(Sex) As SexCount,9 From Employee_Information" _
                            & " Where ComID=" & CompanyID & " And (Section='" & lstSubDept2.Text & "') AND (MLeft=" & strEmp & ") AND (WStatus = '" & FrameCategory.Tag & "') And (AttOff='" & "N" & "') " _
                            & " Group By Department,Section,Sex;"
                    MainComm.Execute
                   End If
                   
                Next intI
               
               End If
            End If
        End If

'''=== Delete Duplicate Emp ==='
    
    MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET SubHeder = 'Y';"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Temp_Emp_Daily_Atten(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,RestOT,EmpStatus,EmpName,EmpDesig,DeptName,SubDept,Sex,SubHeder)" _
          & " SELECT DISTINCT ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,RestOT,EmpStatus,EmpName,EmpDesig,DeptName,SubDept,Sex,'N' FROM Temp_Emp_Daily_Atten WHERE SubHeder = 'Y';"
    MainComm.Execute
    MainComm.CommandText = "DELETE FROM Temp_Emp_Daily_Atten WHERE SubHeder = 'Y';"
    MainComm.Execute
    MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET SubHeder = '';"
    MainComm.Execute

'=== SET Delete If Emp Attend Off ==='
        StrRecord = "SELECT Emp_Daily_Off_On.EmpCode,Emp_Daily_Off_On.DailyDate FROM Emp_Daily_Off_On INNER JOIN Temp_Emp_Daily_Atten ON Emp_Daily_Off_On.ComID = Temp_Emp_Daily_Atten.ComID" _
            & " AND Emp_Daily_Off_On.EmpCode = Temp_Emp_Daily_Atten.EmpCode WHERE (Emp_Daily_Off_On.DailyDate <= '" & strToDate & "') AND (Emp_Daily_Off_On.EmpOff = 1) AND (Emp_Daily_Off_On.ComID = " & CompanyID & ");"
''        StrRecord = "SELECT Emp_Daily_Off_On.EmpCode,Emp_Daily_Off_On.DailyDate FROM Emp_Daily_Off_On INNER JOIN Temp_Emp_Daily_Atten ON Emp_Daily_Off_On.ComID = Temp_Emp_Daily_Atten.ComID" _
            & " AND Emp_Daily_Off_On.EmpCode = Temp_Emp_Daily_Atten.EmpCode WHERE (Emp_Daily_Off_On.DailyDate Between '" & strFromDate & "' And '" & strToDate & "') AND (Emp_Daily_Off_On.EmpOff = 1) AND (Emp_Daily_Off_On.ComID = " & CompanyID & ");"
        
        r.Open StrRecord, MainConn, adOpenStatic
        If r.BOF = False And r.EOF = False Then
            Do Until r.EOF
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE ((EmpCode='" & r![empcode] & "') AND (DailyDate >= '" & Format(r![DailyDate], cnstDtFrmtQ) & "'));"
                MainComm.Execute
                r.MoveNext
            Loop
        End If
        r.Close

        If chkCashP.Value = 1 Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE EmpCode NOT IN (SELECT DISTINCT Empcode FROM Emp_Account WHERE (AccNo IS NOT NULL AND AccNo <> '' AND AccNo <> '=N/A=') AND LEFT(HeldUp,1) = 'N');"
            MainComm.Execute
        End If
        
        If chkPaceP.Value = 1 Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE EmpCode NOT IN (SELECT DISTINCT EmpCode FROM Employee_PACE_List WHERE PACE = 'Y');"
            MainComm.Execute
        End If
        
        If boRptBuyer = True Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET TimeOut=([TimeOut]-[RestOT]),DailyHrs=([DailyHrs]-[RestOT]) WHERE (RestOT > '00:00') AND (DailyHrs > '08:00');"
            MainComm.Execute
  
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET Temp_Emp_Daily_Atten.ComName = Daily_Process_Status.Status,Temp_Emp_Daily_Atten.SubHeder = Daily_Process_Status.DayHide" _
                & " FROM Daily_Process_Status INNER JOIN Temp_Emp_Daily_Atten ON Daily_Process_Status.prDate = Temp_Emp_Daily_Atten.DailyDate AND Daily_Process_Status.ComID = Temp_Emp_Daily_Atten.ComID;"
            MainComm.Execute
  
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET ComName = 'R', SubHeder = 'N' WHERE ComName IS NULL;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET TimeIn='00:00',TimeOut='00:00',LateHrs='00:00',DailyHrs='00:00',OTHrs='00:00',RestOT='00:00',ExtraOT='00:00',TiffAllow='N',ShiftN='N',BusAvail='N' WHERE SubHeder = 'Y';" ' WHERE ComName = 'G' OR ComName = 'W';"
            MainComm.Execute
        End If

        If optMisOut.Value = False Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET EmpStatus='P' WHERE (TimeIn <> '00:00') AND (EmpStatus = '-');"
            MainComm.Execute
        End If

''      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET TimeIn='00:00',EmpStatus='A' WHERE (ShiftN='Y') AND (TimeIn < '12:00') AND (TimeOut = '00:00');"
''      MainComm.Execute

        If optAbsent.Value = False Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE (ShiftN='Y') AND (TimeIn < '12:00') AND (TimeOut = '00:00');"
            MainComm.Execute
        End If

        If optInOut.Value = True Then
''''        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET OTHrs='00:00',RestOT='00:00';"
''''        MainComm.Execute

''''        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET OTHrs=[DailyHrs]-'08:00' WHERE DailyHrs > '08:00';"
''''        MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET OTHrs = ([OTHrs]+[RestOT]);"
            MainComm.Execute
        End If

        If optMisOut.Value = True Then
            strFrDate = Format("00:00", "HH:mm")
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET EmpStatus = '-' WHERE (((TimeIn = '" & strFrDate & "') OR (TimeOut = '" & strFrDate & "')) AND (EmpStatus <> '-'));"
            MainComm.Execute
  
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE EmpStatus <> '-';"
            MainComm.Execute
        End If

        If Len(cboShiftName) <> 0 Then
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET Temp_Emp_Daily_Atten.ShiftN = Emp_General_Shift.ShiftID" _
'                & " FROM Emp_General_Shift WHERE Emp_General_Shift.ShiftID=1;"
            MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.ShiftN = B.ShiftID FROM Temp_Emp_Daily_Atten A INNER JOIN Employee_Information B ON A.EmpCode = B.EmployeeCode AND A.ComID = B.ComID;"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET Temp_Emp_Daily_Atten.ShiftN = Emp_Transfer_Shift.ShiftID FROM Emp_Transfer_Shift" _
                & " INNER JOIN Temp_Emp_Daily_Atten ON Emp_Transfer_Shift.ComID = Temp_Emp_Daily_Atten.ComID AND Emp_Transfer_Shift.EmpCode = Temp_Emp_Daily_Atten.EmpCode" _
                & " AND Emp_Transfer_Shift.DailyDate = Temp_Emp_Daily_Atten.DailyDate;"
            MainComm.Execute
    
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE ShiftN <> '" & cboShiftName.Tag & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET ShiftN = '" & txtShiftIn.Text & "';"
            MainComm.Execute
        End If

        If optIn.Value = True Then
            strFrDate = Format("00:00", "HH:mm")
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE TimeIn='" & strFrDate & "';"
            MainComm.Execute
        ElseIf optOut.Value = True Then
            strFrDate = Format("00:00", "HH:mm")
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE TimeOut='" & strFrDate & "';"
            MainComm.Execute
        ElseIf optLate.Value = True Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE EmpStatus<>'L';"
            MainComm.Execute
''      ElseIf optMisOut.Value = True Then
''          strFrDate = Format("00:00", "HH:mm")

''          MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE TimeOut<>'" & strFrDate & "';"
''          MainComm.Execute
        ElseIf optNonOT.Value = True Then
        '' ===  (For Getting Non-OT Employee List)
            strFrDate = Format("00:00", "HH:mm")
            
            'MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE OTHrs <> '" & strFrDate & "';"
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE OTHrs+ RestOT <> '" & strFrDate & "';"
            MainComm.Execute
            
''            If Len(txtOTHrs) > 0 Then
''                strFrDate = Format(txtOTHrs.Text, "HH:mm")
''
''                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE OTHrs <> '" & strFrDate & "';"
''                MainComm.Execute
''            End If
        ElseIf optOT.Value = True And chkAttSum.Value = 0 Then
            strFrDate = Format("00:00", "HH:mm")
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE OTHrs + RestOT='" & strFrDate & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET OTHrs = ([OTHrs]+[RestOT]);"
            MainComm.Execute
            
            
'            If chk_After_6_3O_pm.Value = 1 Then
'             MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE TimeOut <'1900-01-01 18:56:00';"
'            MainComm.Execute
'            End If
            
            If Len(txtOTHrs) > 0 Then
                strFrDate = Format(txtOTHrs.Text, "HH:mm")
                
'                MainComm.CommandText = "SET NOCOUNT ON Delete Temp_Emp_Daily_Atten  From Temp_Emp_Daily_Atten AS A Inner Join ( Select OTHrs From Temp_Emp_Daily_Atten Where OTHrs " & cmbOT.Text & " '" & strFrDate & "' ) AS B On A.OTHrs <> B.OTHrs ;"
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE cast( OTHrs as time) <> '" & strFrDate & "';"
                MainComm.Execute
            ElseIf Len(txtOTHrs2) > 0 Then
                strFrDate = Format(txtOTHrs2.Text, "HH:mm")
                
'                MainComm.CommandText = "SET NOCOUNT ON Delete Temp_Emp_Daily_Atten  From Temp_Emp_Daily_Atten AS A Inner Join ( Select OTHrs From Temp_Emp_Daily_Atten Where OTHrs " & cmbOT.Text & " '" & strFrDate & "' ) AS B On A.OTHrs <> B.OTHrs ;"
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE cast( OTHrs as time)< '" & strFrDate & "';"
                MainComm.Execute
              
            End If
        End If

''      If optOT.Value = True And chkAttSum.Value = 1 Then
''          MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE EmpStatus NOT IN ('G','W');"
''          MainComm.Execute
''      End If

        If chkShiftA.Value = 1 Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE SUBSTRING([EmpCode],3,1)='B';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE SUBSTRING([EmpCode],3,1)='C';"
            MainComm.Execute
        
        ElseIf chkShiftB.Value = 1 Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE SUBSTRING([EmpCode],3,1)='A';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE SUBSTRING([EmpCode],3,1)='C';"
            MainComm.Execute

        ElseIf chkShiftC.Value = 1 Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE SUBSTRING([EmpCode],3,1)='A';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE SUBSTRING([EmpCode],3,1)='B';"
            MainComm.Execute
        End If

        If chkEmpSL.Value = 1 Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET SubDept='';"
            MainComm.Execute
        End If
        
        ''Designation Wise Present List
        If optPresent.Value = True Then
            If Len(cmbDesignation.Text) > 0 Then
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE EmpDesig <> '" & cmbDesignation.Text & "';"
                MainComm.Execute
            End If
        End If

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & strHeader1 & "',SubHeder='" & strHeader & "';"
        MainComm.Execute
        
        ''*******************Newly Added *********************************
'        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM TempEmpSexCount;"
'        MainComm.Execute


        MainComm.CommandText = "Insert Into TempEmpSexCount(Designation,DeCount,Department,[Section],Sex,SexCount,Status)" _
                        & " Select EmpDesig,Count(EmpDesig),DeptName,SubDept,Sex,Count(Sex),1 From Temp_Emp_Daily_Atten" _
                        & " Where Sex in('Male','Female')" _
                        & " Group By EmpDesig,DeptName,SubDept,Sex;"
        MainComm.Execute
        
        MainComm.CommandText = "Insert Into TempEmpSexCount(Department,Section,Sex,SexCount,Status)" _
                        & " Select Department,Section,Sex,Sum(Sexcount) As SexCount,2 From TempEmpSexCount" _
                        & " Where Status = 1 Group By Department,Section,Sex;"
        MainComm.Execute
        
        MainComm.CommandText = "Delete From TempEmpSexCount Where Status=1;"
        MainComm.Execute
        
        MainComm.CommandText = "Exec PrcEmpSexCount2;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE TempEmpSexCount SET Header='" & strHeader1 & "';"
        MainComm.Execute
''*******************Close *********************************
        MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If
    
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    

    If chkSubDept.Value = 1 Then
        If optInOut.Value = True Or optOT.Value = True Then
        
        Set Report = Appl.OpenReport(ReportPath & "\Attendance\daily list inout sdept.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "Attendance\daily list inout sdept.rpt"
        ElseIf optIn.Value = True Then
        
        Set Report = Appl.OpenReport(ReportPath & "\Attendance\daily list time in sdept.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "Attendance\daily list time in sdept.rpt"
        Else
        Set Report = Appl.OpenReport(ReportPath & "\Attendance\daily list present sdept.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "Attendance\daily list present sdept.rpt"
        End If
    Else
        If optInOut.Value = True Or optNonOT.Value = True Or optOT.Value = True Then
        
        Set Report = Appl.OpenReport(ReportPath & "\Attendance\daily list inout.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "Attendance\daily list inout.rpt"
        ElseIf optIn.Value = True Then
        
        Set Report = Appl.OpenReport(ReportPath & "\Attendance\daily list time in.rpt")
        
'            CrystalReport1.ReportFileName = ReportPath + "Attendance\daily list time in.rpt"
        Else
        Set Report = Appl.OpenReport(ReportPath & "\Attendance\daily list present.rpt")
        
'            CrystalReport1.ReportFileName = ReportPath + "Attendance\daily list present.rpt"
        End If
    End If
''  If optOT.Value = True And chkAttSum.Value = 1 Then
''      CrystalReport1.ReportFileName = ReportPath + "Attendance\rptEmpAttendSummary.rpt"
''  End If


'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'    CrystalReport1.PrintReport

    Set r = Nothing
    lstSubDept.Clear
    lstSubDept2.Clear


'Set MainComm = New ADODB.Command
'MainComm.ActiveConnection = MainConn
'MainComm.CommandTimeout = 500
'
'MainConn.BeginTrans
'    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten;"
'    MainComm.Execute
'
'    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM TempEmpSexCount;"
'    MainComm.Execute
'MainConn.CommitTrans
'
'
'
    
    If optStaff.Value = True Then
        optStaff_Click
    End If
    
    If optJrMgt.Value = True Then
        optJrMgt_Click
    End If
    
    If optSrMgt.Value = True Then
        optSrMgt_Click
    End If
    
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdUpdate_Click()

Dim strDept As String, strSubDept As String
  
  lstSubDept.ListIndex = -1
  lstSubDept2.ListIndex = -1
  If Len(cboDept) > 0 Then strDept = "'" + cboDept.Text + "'"
  
''  If Len(txtDate) > 0 And Len(txtToDate) > 0 Then
''    strFromTo = "Date from " + txtDate.Text + " To " + txtToDate.Text + "."
''  ElseIf Len(txtDate) > 0 And Len(txtToDate) = 0 Then
''    strFromTo = "Date from " + txtDate.Text + " To " + txtDate.Text + "."
''  End If
  
  strSubDept = ""
  If optWorker.Value = True Then
    For i = 0 To lstSubDept.ListCount - 1
      lstSubDept.ListIndex = lstSubDept.ListIndex + 1
      strSubDept = strSubDept + "'" + Trim(lstSubDept.Text) + "',"
    Next i
  Else
    For i = 1 To lstSubDept2.ListCount
      lstSubDept2.ListIndex = lstSubDept2.ListIndex + 1
      If lstSubDept2.Selected(i - 1) = True Then strSubDept = strSubDept + "'" + Trim(lstSubDept2.Text) + "',"
    Next i
  End If
  If Len(strSubDept) > 0 Then strSubDept = Mid(strSubDept, 1, Len(strSubDept) - 1)
  
  Set r = New ADODB.Recordset
  
  Mysql = "SELECT A.EmpCode,B.Name,B.JoiningDate,B.Designation,B.Department,B.Section,A.DailyDate,C.TimeIn,C.[TimeOut],A.TimeIn AS TimeInM,A.[TimeOut] AS TimeOutM" _
        & " FROM Emp_Daily_Attendance_Manual A INNER JOIN Employee_Information B ON A.ComID = B.ComID AND A.EmpCode = B.EmployeeCode LEFT JOIN Emp_Daily_Attendance C" _
        & " ON A.ComID = C.ComID AND A.EmpCode = C.EmpCode AND A.DailyDate = C.DailyDate WHERE B.WStatus = '" & FrameCategory.Tag & "'"

  If chkEdit.Value = 1 Then Mysql = Mysql + " AND (C.TimeIn <> A.TimeIn AND C.TimeIn <> '1900-01-01 00:00:00') OR (C.[TimeOut] <> A.[TimeOut] AND C.[TimeOut] <> '1900-01-01 00:00:00')"
  
  If Len(txtDate) > 0 And Len(txtToDate) > 0 Then
    Mysql = Mysql + " AND A.DailyDate BETWEEN '" & Format(txtDate.Text, cnstDtFrmtQ) & "' AND '" & Format(txtToDate.Text, cnstDtFrmtQ) & "'"
  ElseIf Len(txtDate) > 0 And Len(txtToDate) = 0 Then
    Mysql = Mysql + " AND A.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "'"
  End If
  
  If Len(strDept) > 0 Then Mysql = Mysql + " AND B.Department IN (" + strDept + ")"
  
  If Len(strSubDept) > 0 Then Mysql = Mysql + " AND B.Section IN (" + strSubDept + ")"
  
  Mysql = Mysql + " ORDER BY B.Department,B.Section,A.EmpCode"
  
  r.Open Mysql, MainConn, adOpenStatic

  Set Report = Appl.OpenReport(ReportPath & "rptEmpDailyUpdateRequest.rpt")
  ''Report.FormulaFields(1).Text = "'" & strFromTo & "'"
  ''Report.FormulaFields(1).Text = "Update Request - Daily Time In/Out."
  ''Report.FormulaFields(2).Text = "'" & cboOpt.Text + txtOT.Text & "'"
  
  Report.DiscardSavedData
  frmMainReport.CRVIEWER.ReportSource = Report
  Report.Database.SetDataSource r
  frmMainReport.CRVIEWER.ViewReport
  frmMainReport.Show 1

  Set r = Nothing
End Sub

Private Sub Form_Load()
    Top = (MDIfrmMain.Height - Height) / 2
    Left = (MDIfrmMain.width - width) / 2
    
    MDIfrmMain.lblCaption.Caption = "Report - Daily Attendance List"
    lstSubDept2.Visible = False
    Call DeptName(cboDept)
    Call AddShiftName(cboShiftName)
    ' Call prcConReport(CrystalReport1)
    
    cmbDesignation.AddItem ""
    Call Designation(cmbDesignation)
    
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
'    If boSRMgt = False And CompanyID = 1 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptEmpAttendance = Nothing
End Sub



Private Sub lstSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Then
        If lstSubDept.ListIndex >= 0 Then
            lstSubDept.RemoveItem (lstSubDept.ListIndex)
        End If
    End If
End Sub

Private Sub lstSubDept2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Then
        If lstSubDept2.ListIndex >= 0 Then
            lstSubDept2.RemoveItem (lstSubDept2.ListIndex)
        End If
    End If
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
    cboDept.Visible = False
    cboSubDept.Visible = False
    lblDept.Visible = False
    lblSubDept.Visible = False
    Label6(0).Visible = False
    Label6(1).Visible = False
    lstSubDept.Visible = False
    lstSubDept2.Visible = True
    lstSubDept2.Top = 2610
    lstSubDept2.Height = 3045
    Call prcFillListSEC(lstSubDept2, FrameCategory.Tag)
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
    cboDept.Visible = False
    cboSubDept.Visible = False
    lblDept.Visible = False
    lblSubDept.Visible = False
    Label6(0).Visible = False
    Label6(1).Visible = False
    lstSubDept.Visible = False
    lstSubDept2.Visible = True
    lstSubDept2.Top = 2610
    lstSubDept2.Height = 3045
    Call prcFillListSEC(lstSubDept2, FrameCategory.Tag)
    End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
    cboDept.Visible = False
    cboSubDept.Visible = False
    lblDept.Visible = False
    lblSubDept.Visible = False
    Label6(0).Visible = False
    Label6(1).Visible = False
    lstSubDept.Visible = False
    lstSubDept2.Visible = True
    lstSubDept2.Top = 2610
    lstSubDept2.Height = 3045
    Call prcFillListSEC(lstSubDept2, FrameCategory.Tag)
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
    cboDept.Visible = True
    cboSubDept.Visible = True
    lblDept.Visible = True
    lblSubDept.Visible = True
    Label6(0).Visible = True
    Label6(1).Visible = True
    lstSubDept.Clear
    lstSubDept.Visible = True
    lstSubDept2.Visible = False
    lstSubDept.Top = 3450
    lstSubDept.Height = 2205
    
End Sub

Private Sub txtDate_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtDate_LostFocus()
    If Len(txtDate) = 0 Then Exit Sub
    txtDate.Text = FormatDate(txtDate)
End Sub

Private Sub txtOTHrs_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub txtOTHrs_KeyPress(KeyAscii As Integer)
    DateFunc KeyAscii
End Sub

Private Sub txtOTHrs_LostFocus()
    If Len(txtOTHrs) = 0 Then Exit Sub
        txtOTHrs.Text = frmtTime(txtOTHrs)
        txtOTHrs2.Text = ""
    End Sub


Private Sub txtOTHrs2_LostFocus()
    If Len(txtOTHrs2) = 0 Then Exit Sub
        txtOTHrs2.Text = frmtTime(txtOTHrs2)
        txtOTHrs.Text = ""
    End Sub
Private Sub txtToDate_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub txtToDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtToDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtToDate_LostFocus()
    If Len(txtToDate) = 0 Then Exit Sub
    txtToDate.Text = FormatDate(txtToDate)
End Sub
