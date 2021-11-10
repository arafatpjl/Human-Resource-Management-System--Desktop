VERSION 5.00
Begin VB.Form frmRptEmpAttendanceN 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7770
   ClientLeft      =   2970
   ClientTop       =   2505
   ClientWidth     =   6420
   ControlBox      =   0   'False
   Icon            =   "frmRptEmpAttendanceN.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7770
   ScaleWidth      =   6420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmbDesignation 
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      Top             =   6030
      Width           =   2865
   End
   Begin VB.CheckBox chkAttSum 
      Caption         =   "Emp Attend"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
         Size            =   8.25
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
         Size            =   8.25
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
         Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   3585
      Left            =   120
      TabIndex        =   21
      Top             =   1710
      Width           =   1725
      Begin VB.OptionButton optNonOT 
         Caption         =   "Non Overtime"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   210
         Locked          =   -1  'True
         TabIndex        =   41
         TabStop         =   0   'False
         Text            =   "="
         Top             =   3150
         Width           =   225
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   1515
      Left            =   1815
      TabIndex        =   31
      Top             =   3780
      Width           =   1455
      Begin VB.TextBox txtShiftIn 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
         Top             =   1110
         Width           =   1155
      End
      Begin VB.ComboBox cboShiftName 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   150
         TabIndex        =   35
         Top             =   840
         Width           =   1065
      End
      Begin VB.Label Label3 
         Caption         =   "Shift Name : "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   225
      Left            =   120
      TabIndex        =   29
      Top             =   6450
      Width           =   3135
   End
   Begin VB.TextBox txtToDate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   225
      Left            =   120
      TabIndex        =   26
      Top             =   6120
      Width           =   3135
   End
   Begin VB.Frame Frame2 
      Caption         =   "Wet Processing"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      Top             =   5340
      Width           =   3155
      Begin VB.CheckBox chkShiftC 
         Caption         =   "Shift C"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   2205
      ItemData        =   "frmRptEmpAttendanceN.frx":000C
      Left            =   3360
      List            =   "frmRptEmpAttendanceN.frx":000E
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
         Size            =   8.25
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2280
      TabIndex        =   4
      Top             =   7050
      Width           =   1785
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00C0C000&
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1200
      TabIndex        =   5
      Top             =   7050
      Width           =   975
   End
   Begin VB.ComboBox cboDept 
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
         Size            =   8.25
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
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   51
      Top             =   6840
      Width           =   7455
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Caption         =   "Daily Attendence Report"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   615
      Left            =   120
      TabIndex        =   50
      Top             =   240
      Width           =   5055
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   49
      Top             =   0
      Width           =   7455
   End
   Begin VB.Label Label2 
      Caption         =   "Designation :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      Top             =   5790
      Width           =   1185
   End
   Begin VB.Label lblToDate 
      Caption         =   "To"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
         Size            =   8.25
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
         Size            =   8.25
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
         Size            =   8.25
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
         Size            =   8.25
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
         Size            =   8.25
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
         Size            =   8.25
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
         Size            =   8.25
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
Attribute VB_Name = "frmRptEmpAttendanceN"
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

    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If
    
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

    If Len(txtToDate) = 0 Or lstSubDept.ListCount > 1 Then txtToDate.Text = txtDate.Text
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
'    Screen.MousePointer = vbHourglass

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
        If optAbsent.Value = True Then
            StrRecord = "SELECT prDate FROM Daily_Process_Status WHERE ((ComID=" & CompanyID & ") AND (prDate BETWEEN '" & strFrDate & "' And '" & strToDate & "')) GROUP BY prDate;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.BOF = False And r.EOF = False Then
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
                MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Emp_Daily_Atten FROM Temp_Emp_Daily_Atten INNER JOIN Emp_Daily_AttendanceN ON Temp_Emp_Daily_Atten.DailyDate = Emp_Daily_AttendanceN.DailyDate" _
                    & " AND Temp_Emp_Daily_Atten.EmpCode = Emp_Daily_AttendanceN.EmpCode AND Temp_Emp_Daily_Atten.ComID = Emp_Daily_AttendanceN.ComID WHERE Emp_Daily_AttendanceN.ShiftN='N';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Emp_Daily_Atten FROM Temp_Emp_Daily_Atten INNER JOIN Emp_Daily_AttendanceN ON Temp_Emp_Daily_Atten.DailyDate = Emp_Daily_AttendanceN.DailyDate" _
                    & " AND Temp_Emp_Daily_Atten.EmpCode = Emp_Daily_AttendanceN.EmpCode AND Temp_Emp_Daily_Atten.ComID = Emp_Daily_AttendanceN.ComID WHERE (Emp_Daily_AttendanceN.ShiftN='Y') AND (Emp_Daily_AttendanceN.TimeIn > '12:00');"
                MainComm.Execute
            End If
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET Temp_Emp_Daily_Atten.EmpStatus = Emp_Leave_Entry.LType FROM Emp_Leave_Entry WHERE Temp_Emp_Daily_Atten.DailyDate Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate" _
                & " AND Temp_Emp_Daily_Atten.EmpCode = Emp_Leave_Entry.EmpCode AND Temp_Emp_Daily_Atten.ComID = Emp_Leave_Entry.ComID;"
            MainComm.Execute
        Else
            If chkPrev.Value = 1 Then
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
                For intI = 1 To lstSubDept.ListCount
                    lstSubDept.ListIndex = lstSubDept.ListIndex + 1
          
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Daily_Atten(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,RestOT,TiffAllow,ShiftN,BusAvail,EmpStatus,EmpName,EmpDesig,DeptName,SubDept,Sex) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode," _
                        & " Emp_Daily_AttendanceN.DailyDate,Emp_Daily_AttendanceN.TimeIn,Emp_Daily_AttendanceN.TimeOut,Emp_Daily_AttendanceN.LateHrs,Emp_Daily_AttendanceN.DailyHrs,Emp_Daily_AttendanceN.ValidOT,Emp_Daily_AttendanceN.RestOT,Emp_Daily_AttendanceN.TiffAllow,Emp_Daily_AttendanceN.ShiftN," _
                        & " Emp_Daily_AttendanceN.BusAvail,Emp_Daily_AttendanceN.EmpStatus,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department, Employee_Information.Section,Employee_Information.Sex FROM Employee_Information INNER JOIN Emp_Daily_AttendanceN" _
                        & " ON Employee_Information.ComID = Emp_Daily_AttendanceN.ComID AND Employee_Information.EmployeeCode = Emp_Daily_AttendanceN.EmpCode WHERE ((Employee_Information.ComID=" & CompanyID & ") AND (Emp_Daily_AttendanceN.DailyDate BETWEEN '" & strFrDate & "' And '" & strToDate & "')" _
                        & " AND (Employee_Information.Section='" & lstSubDept.Text & "') AND (Employee_Information.Department='" & cboDept.Text & "') AND (Employee_Information.MLeft=" & strEmp & ") AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "'));"
                      
                    MainComm.Execute
                    MainComm.CommandText = " SET NOCOUNT ON Insert Into TempEmpSexCount (Department,Section,ESex,EsexCount,Status)" _
                            & " Select Department,Section,Sex,Count(Sex) As SexCount,9 From Employee_Information" _
                            & " Where ComID=" & CompanyID & " And (Section='" & lstSubDept.Text & "') AND (Department='" & cboDept.Text & "') AND (MLeft=" & strEmp & ") AND (WStatus = '" & FrameCategory.Tag & "') And (AttOff='" & "N" & "') " _
                            & " Group By Department,Section,Sex;"
                    MainComm.Execute
                Next intI
            End If
        End If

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
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET Temp_Emp_Daily_Atten.ShiftN = Emp_General_Shift.ShiftID" _
                & " FROM Emp_General_Shift WHERE Emp_General_Shift.ShiftID=1;"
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
        '' === (For Getting Non-OT Employee List)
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
            
            If Len(txtOTHrs) > 0 Then
                strFrDate = Format(txtOTHrs.Text, "HH:mm")
                
'                MainComm.CommandText = "SET NOCOUNT ON Delete Temp_Emp_Daily_Atten  From Temp_Emp_Daily_Atten AS A Inner Join ( Select OTHrs From Temp_Emp_Daily_Atten Where OTHrs " & cmbOT.Text & " '" & strFrDate & "' ) AS B On A.OTHrs <> B.OTHrs ;"
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten WHERE OTHrs <> '" & strFrDate & "';"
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
        
        MainComm.CommandText = "Delete  From TempEmpSexCount Where Status=1;"
        MainComm.Execute
        
        MainComm.CommandText = "Exec PrcEmpSexCount;"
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
'    CrystalReport1.PrintReport


'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    Set r = Nothing
    lstSubDept.Clear

'    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten;"
'    MainComm.Execute
'
'    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM TempEmpSexCount;"
'    MainComm.Execute
'
    Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
    Top = (MDIfrmMain.Height - Height) / 2
    Left = (MDIfrmMain.width - width) / 2
    
    MDIfrmMain.lblCaption.Caption = "Report - Daily Attendance List"
    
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

Private Sub txtDate_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtdate_LostFocus()
    If Len(txtDate) = 0 Then Exit Sub
    txtDate.Text = FormatDate(txtDate)
End Sub

Private Sub txtOTHrs_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtOTHrs_KeyPress(KeyAscii As Integer)
    DateFunc KeyAscii
End Sub

Private Sub txtOTHrs_LostFocus()
    If Len(txtOTHrs) = 0 Then Exit Sub
        txtOTHrs.Text = frmtTime(txtOTHrs)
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
