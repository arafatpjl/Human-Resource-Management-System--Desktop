VERSION 5.00
Begin VB.Form frmEmpsetyInOutEntryC 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8632
   ClientLeft      =   6981
   ClientTop       =   2119
   ClientWidth     =   5811
   ControlBox      =   0   'False
   Icon            =   "frmEmpsetyInOutEntryC.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8632
   ScaleWidth      =   5811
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
      Height          =   555
      Left            =   210
      TabIndex        =   41
      Tag             =   "W"
      Top             =   1080
      Width           =   5445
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
         Left            =   450
         TabIndex        =   45
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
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
         Left            =   2760
         TabIndex        =   44
         Top             =   240
         Width           =   1035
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
         Left            =   3960
         TabIndex        =   43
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
         Left            =   1740
         TabIndex        =   42
         Top             =   240
         Width           =   885
      End
   End
   Begin VB.TextBox txtFrDate 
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
      Left            =   225
      TabIndex        =   40
      Top             =   7305
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtToDate1 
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
      Left            =   1965
      TabIndex        =   39
      Top             =   7320
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Pre&view"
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
      Left            =   3000
      TabIndex        =   38
      Top             =   7920
      Width           =   1215
   End
   Begin VB.CheckBox chkNextDayOut 
      Caption         =   "Next Day Out"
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
      Left            =   4260
      TabIndex        =   37
      Top             =   4950
      Width           =   1305
   End
   Begin VB.CheckBox chkOT 
      Caption         =   "Allow 100% OT"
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
      Left            =   4260
      TabIndex        =   36
      Top             =   5400
      Width           =   1425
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
      Height          =   285
      Left            =   1770
      Locked          =   -1  'True
      TabIndex        =   35
      Top             =   6900
      Visible         =   0   'False
      Width           =   675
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
      Height          =   285
      Left            =   210
      TabIndex        =   8
      Top             =   6900
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.CheckBox chkDate 
      Caption         =   "Allow Multi Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   255
      Left            =   210
      TabIndex        =   34
      Top             =   6630
      Width           =   1485
   End
   Begin VB.CommandButton cmdUpdateCode 
      BackColor       =   &H00C0C000&
      Caption         =   "Edit Emp Code"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2595
      TabIndex        =   33
      Top             =   6885
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtShiftIn 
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
      Height          =   285
      Left            =   4260
      Locked          =   -1  'True
      TabIndex        =   31
      TabStop         =   0   'False
      Top             =   3270
      Width           =   1365
   End
   Begin VB.TextBox txtExtOT 
      Alignment       =   2  'Center
      BackColor       =   &H80000016&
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
      MaxLength       =   5
      TabIndex        =   30
      Top             =   6885
      Visible         =   0   'False
      Width           =   1365
   End
   Begin VB.CommandButton cmdAddEmp 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add Present Emp."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1350
      TabIndex        =   12
      Top             =   4020
      Width           =   1515
   End
   Begin VB.TextBox txtEmpName 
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
      Left            =   210
      Locked          =   -1  'True
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   3270
      Width           =   3765
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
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
      Left            =   1680
      TabIndex        =   11
      Top             =   7920
      Width           =   1215
   End
   Begin VB.TextBox txtTotal 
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
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   2970
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   27
      Top             =   6570
      Width           =   1035
   End
   Begin VB.CheckBox chkMulti 
      Caption         =   "Update Multiple Employee"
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
      Left            =   3510
      TabIndex        =   26
      Top             =   1710
      Width           =   2175
   End
   Begin VB.TextBox txtOut 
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
      Left            =   4260
      MaxLength       =   5
      TabIndex        =   7
      Top             =   4560
      Width           =   1365
   End
   Begin VB.TextBox txtIn 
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
      Left            =   4260
      MaxLength       =   5
      TabIndex        =   6
      Top             =   3870
      Width           =   1365
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add to List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2940
      TabIndex        =   5
      Top             =   4020
      Width           =   1065
   End
   Begin VB.CommandButton cmdRemoveAll 
      BackColor       =   &H00C0C000&
      Caption         =   "Re&move All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   210
      TabIndex        =   13
      Top             =   4020
      Width           =   1065
   End
   Begin VB.ListBox lstEmpCode 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      Columns         =   3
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
      Height          =   2028
      ItemData        =   "frmEmpsetyInOutEntryC.frx":000C
      Left            =   210
      List            =   "frmEmpsetyInOutEntryC.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   23
      Top             =   4410
      Width           =   3795
   End
   Begin VB.ComboBox cboToCode 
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
      Left            =   1590
      Sorted          =   -1  'True
      TabIndex        =   4
      Top             =   3600
      Width           =   2385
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2490
      Width           =   4035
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2100
      Width           =   4035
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2880
      Width           =   2385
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
      Left            =   1590
      TabIndex        =   0
      Top             =   1710
      Width           =   1815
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
      Left            =   360
      TabIndex        =   9
      Top             =   7920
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
      Left            =   4320
      TabIndex        =   10
      Top             =   7920
      Width           =   1215
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "In and Out  Time Entry (C)"
      BeginProperty Font 
         Name            =   "Arial"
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
      TabIndex        =   49
      Top             =   240
      Width           =   6615
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   48
      Top             =   7680
      Width           =   7215
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   47
      Top             =   0
      Width           =   7215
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
      Left            =   210
      TabIndex        =   46
      Top             =   2100
      Width           =   1095
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000016&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Shift Time In : "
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
      Height          =   285
      Left            =   4260
      TabIndex        =   32
      Top             =   3000
      Width           =   1365
   End
   Begin VB.Label lblTotal 
      Caption         =   "Total : "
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
      Left            =   2340
      TabIndex        =   28
      Top             =   6600
      Width           =   615
   End
   Begin VB.Label Label5 
      Caption         =   "Time Out : "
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
      Left            =   4260
      TabIndex        =   25
      Top             =   4290
      Width           =   945
   End
   Begin VB.Label Label3 
      Caption         =   "Time In : "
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
      Left            =   4260
      TabIndex        =   24
      Top             =   3600
      Width           =   795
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
      Left            =   1350
      TabIndex        =   22
      Top             =   2490
      Width           =   255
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
      Left            =   210
      TabIndex        =   21
      Top             =   2490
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
      Left            =   1350
      TabIndex        =   20
      Top             =   2100
      Width           =   255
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   720
      TabIndex        =   19
      Top             =   3600
      Width           =   435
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
      Left            =   1350
      TabIndex        =   18
      Top             =   3600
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
      Left            =   210
      TabIndex        =   17
      Top             =   2880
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
      Index           =   3
      Left            =   1350
      TabIndex        =   16
      Top             =   2880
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
      Index           =   4
      Left            =   1350
      TabIndex        =   15
      Top             =   1710
      Width           =   255
   End
   Begin VB.Label Label2 
      Caption         =   "Date"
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
      Left            =   210
      TabIndex        =   14
      Top             =   1710
      Width           =   765
   End
End
Attribute VB_Name = "frmEmpsetyInOutEntryC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_Click()
    cboToCode.Text = cboEmpCode.Text
    txtExtOT.Text = "00:00"
    txtShiftIn.Tag = "1"
    If Len(cboEmpCode) = 0 Or Len(txtDate) = 0 Or chkMulti.Value = 1 Then Exit Sub
    txtEmpName.Text = ""
    txtShiftIn.Text = ""
    txtShiftIn.Tag = ""
    txtIn.Text = "00:00"
    txtIn.Refresh
    txtOut.Text = "00:00"
    txtOut.Refresh
    chkOT.Value = 0
    'cmdDelete.Enabled = False
    Screen.MousePointer = vbHourglass
  
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Name,ShiftID FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        txtEmpName.Text = r![Name]
        txtShiftIn.Tag = r![ShiftID]
    End If
    r.Close
    
    StrRecord = "SELECT ShiftID FROM Emp_Transfer_Shift WHERE ((EmpCode = '" & cboEmpCode.Text & "') AND (DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID = " & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then txtShiftIn.Tag = r![ShiftID]
    r.Close
    
    ''Code Off
    ''StrRecord = "SELECT ShiftIn FROM Emp_General_Shift WHERE ShiftID= " & txtShiftIn.Tag & ";"
    cmdSave.Tag = "N"
    StrRecord = "SELECT ShiftIn, ShiftN FROM Emp_General_Shift WHERE ShiftID= " & txtShiftIn.Tag & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        txtShiftIn.Text = Format(r![ShiftIn], "HH:mm AMPM")
        cmdSave.Tag = r![ShiftN]
    End If
    r.Close
  
    StrRecord = "SELECT TimeIn,TimeOut,RestOT,ExtraOT,DayStatus,IfFullOT FROM Emp_Daily_Attendance WHERE ((EmpCode='" & cboEmpCode.Text & "')" _
        & " AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtD) & "') AND (ComID=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        If boRptBuyer = True Then
            If r![DayStatus] = "G" Or r![DayStatus] = "W" Then
                txtIn.Text = "00:00"
                txtIn.Refresh
                txtOut.Text = "00:00"
                txtOut.Refresh
            Else
                txtIn.Text = Format(r![TimeIn], "HH:mm")
                txtOut.Text = Format((r![TimeOut] - r![RestOt]), "HH:mm")
                txtExtOT.Text = Format(r![ExtraOT], "HH:mm")
                
               ' cmdDelete.Enabled = True
            End If
        Else
            txtIn.Text = Format(r![TimeIn], "HH:mm")
            txtOut.Text = Format(r![TimeOut], "HH:mm")
            txtExtOT.Text = Format(r![ExtraOT], "HH:mm")
           ' cmdDelete.Enabled = True
        End If
        
        If r![IfFullOT] = "Y" Then chkOT.Value = 1
    End If
    r.Close
    Set r = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_Click()
    cboEmpCode.Clear
    cboToCode.Clear
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_LostFocus()
    If Len(cboSubDept) = 0 Then Exit Sub
    cboEmpCode.Clear
    cboToCode.Clear
    
    Screen.MousePointer = vbHourglass
        Set r = New ADODB.Recordset
        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                cboEmpCode.AddItem r![EmployeeCode]
                cboToCode.AddItem r![EmployeeCode]
            r.MoveNext
            Loop
        End If
        r.Close
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub cboToCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkDate_Click()
    If chkDate.Value = 1 Then
        txtToDate.Visible = True
        txtToDate.SetFocus
    Else
        txtToDate.Text = ""
        txtToDate.Visible = False
    End If
End Sub

Private Sub chkMulti_Click()
    If chkMulti.Value = 1 Then
        txtEmpName.Text = ""
        txtEmpName.Enabled = False
        lblTo.Enabled = True
        cboToCode.Enabled = True
        cmdAdd.Enabled = True
        cmdRemoveAll.Enabled = True
        lstEmpCode.Enabled = True
        txtTotal.Enabled = True
        lblTotal.Enabled = True
        txtIn.Text = ""
        txtOut.Text = ""
        txtExtOT.Text = ""
'        cmdDelete.Enabled = True
    Else
        txtEmpName.Enabled = True
        lblTo.Enabled = False
        cboToCode.Text = ""
        cboToCode.Enabled = False
        cmdAdd.Enabled = False
        cmdRemoveAll.Enabled = False
        lstEmpCode.Clear
        lstEmpCode.Enabled = False
        txtTotal.Text = ""
        txtTotal.Enabled = False
        lblTotal.Enabled = False
    End If
End Sub

Private Sub cmdAdd_Click()
    
    If Len(cboEmpCode) = 0 Or Len(cboToCode) = 0 Then
        MsgBox "Select Emp Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    
    If cboEmpCode.Text = cboToCode.Text Then
        lstEmpCode.AddItem cboEmpCode.Text
        txtTotal.Text = CStr(lstEmpCode.ListCount)
    Exit Sub
    End If

    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='" & FrameCategory.Tag & "') AND (MLeave=0) AND (MLeft=0)) GROUP BY EmployeeCode" _
        & " HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            lstEmpCode.AddItem r![EmployeeCode]
            txtTotal.Text = CStr(lstEmpCode.ListCount)
        r.MoveNext
        Loop
    End If
    r.Close
    Set r = Nothing
End Sub

Private Sub cmdAddEmp_Click()

    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If
    
    If Len(cboSubDept) = 0 Then
        MsgBox "Select Sub Dept.", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If
    
  
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
        & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
        & " AND (Employee_Information.MLeave = 0) AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
        & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            lstEmpCode.AddItem r![empcode]
            txtTotal.Text = CStr(lstEmpCode.ListCount)
        r.MoveNext
        Loop
    End If
    r.Close
    Set r = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdDelete_Click()

If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
End If
    Dim strMonth As String, strYear As String

    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If
    
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    
    If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
    strYear = Format(CDate(txtDate.Text), "YYYY")
    
    If optSrMgt.Value = False Then
        Screen.MousePointer = vbHourglass
            Set r = New ADODB.Recordset
            StrRecord = "SELECT EmployeeCode FROM Salary_And_WagesN WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
                & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
                Screen.MousePointer = vbDefault
            Exit Sub
            End If
            r.Close
        Screen.MousePointer = vbDefault
    End If
     '''''''DATA LOCK''''''''''
        Set r = New ADODB.Recordset
        StrRecord = "SELECT LockDate FROM Daily_Attend_Lock WHERE ComId =" & CompanyID & " AND LockDate >='" & txtDate.Text & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Date : " + txtDate.Text + " Locked. Please change date.", vbCritical, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        r.Close
        Screen.MousePointer = vbDefault
    '''''''''''''''''''''''''''
    
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON Insert Into Emp_Daily_Attendance_Delete Select Comid,Dailydate,Empcode,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,EmpStatus,DayStatus,BusAvail,MinTime,TransAllow,DinnerAllow,NextDayOut,AttnStatus,1,'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE(),Shiftname FROM Emp_Daily_Attendance WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_Attendance WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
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
    txtIn.Text = ""
    txtOut.Text = ""
    txtExtOT.Text = ""
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub cmdPrint_Click()
cmdAdd.Enabled = True
Dim bytMonth As Byte, strDate As String, strJoinDt As String
Dim strDept As String, strSubDept As String, sngAttDay As Single
Dim strEmpSt As String, strDaySt As String * 1
Dim bytYear As Integer
Dim strMonth As String
    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
        Exit Sub
    End If
    If lstEmpCode.ListCount = 0 Then
        MsgBox "Employee list is empty.", vbInformation, cnstMsgInfo
        Exit Sub
    End If

    bytMonth = DatePart("m", txtDate.Text)
    strMonth = MonthName(bytMonth)
    bytYear = DatePart("YYYY", txtDate.Text)
    Set r = New ADODB.Recordset
    StrRecord = "SELECT prMonth From Daily_Process_Status Where ((prYear=" & bytYear & ")" _
        & " And (ComID=" & CompanyID & ") And (Status Is Null)) GROUP BY prMonth HAVING prMonth=" & bytMonth & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Daily Process Status is Empty", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    r.Close

    StrRecord = "SELECT Min(prDate) AS FirstDt From Daily_Process_Status GROUP BY prMonth,prYear" _
        & " HAVING ((prMonth=" & bytMonth & ") AND (prYear=" & bytYear & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then txtFrDate.Text = Format(r![FirstDt], cnstDtFrmtI)
    r.Close

    StrRecord = "SELECT Max(prDate) AS LastDt From Daily_Process_Status GROUP BY prMonth,prYear" _
        & " HAVING ((prMonth=" & bytMonth & ") AND (prYear=" & bytYear & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then txtToDate1.Text = Format(r![LastDt], cnstDtFrmtI)
    r.Close
    On Error GoTo ErrorHandler
'    Screen.MousePointer = vbHourglass

        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Final;"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub;"
            MainComm.Execute

            strDate = Format(txtFrDate.Text, cnstDtFrmtQ)
            strJoinDt = Format(txtToDate1.Text, cnstDtFrmtQ)
            lstEmpCode.ListIndex = -1
                For intI = 1 To lstEmpCode.ListCount
                    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                    
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow)" _
                        & " SELECT ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow FROM Emp_Daily_Attendance" _
                        & " WHERE ((ComID=" & CompanyID & ") AND (DailyDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND (EmpCode='" & lstEmpCode.Text & "'));"
                    MainComm.Execute
    
                    '=== For Absent Days (if whole month absent) ==='
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,DayStatus)VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & strDate & "','D');"
                    MainComm.Execute
                Next intI

            lstEmpCode.ListIndex = -1

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET TimeIn='00:00',EmpStatus='A' WHERE (ShiftN='Y') AND (TimeIn < '12:00') AND (TimeOut = '00:00');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub WHERE (TimeIn = '00:00') AND (TimeOut = '00:00');"
            MainComm.Execute

            '=== For Hide/NoHide OT (without Extra OT) ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.ValidOT = Temp_Job_Card_Sub.ValidOT+Temp_Job_Card_Sub.RestOT,Temp_Job_Card_Sub.RestOT = 0 FROM Temp_Job_Card_Sub" _
                & " INNER JOIN Daily_Process_Status ON Temp_Job_Card_Sub.DailyDate = Daily_Process_Status.prDate AND Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID WHERE Daily_Process_Status.DayHide = 'N';"
            MainComm.Execute

            '=== Update Absent Days ==='
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Absent_JobCard;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Absent_JobCard(ComID,EmpCode,DailyDate,EmpStatus) SELECT Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate,Daily_Process_Status.Status" _
                & " FROM Temp_Job_Card_Sub INNER JOIN Daily_Process_Status ON Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID GROUP BY Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate," _
                & " Daily_Process_Status.Status HAVING (Daily_Process_Status.prDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND ((Daily_Process_Status.Status='W') OR (Daily_Process_Status.Status='G'));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Absent_JobCard(ComID,EmpCode,DailyDate,EmpStatus) SELECT Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate,'A' AS EmpStatus" _
                & " FROM Temp_Job_Card_Sub INNER JOIN Daily_Process_Status ON Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID GROUP BY Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate," _
                & " Daily_Process_Status.Status HAVING (Daily_Process_Status.prDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND (Daily_Process_Status.Status<>'W') AND (Daily_Process_Status.Status<>'G');"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub WHERE DayStatus = 'D';"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Absent_JobCard FROM Temp_Absent_JobCard INNER JOIN Temp_Job_Card_Sub ON Temp_Absent_JobCard.DailyDate = Temp_Job_Card_Sub.DailyDate" _
                & " AND Temp_Absent_JobCard.EmpCode = Temp_Job_Card_Sub.EmpCode AND Temp_Absent_JobCard.ComID = Temp_Job_Card_Sub.ComID;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus) SELECT ComID,EmpCode,DailyDate," _
                & " '00:00' AS TimeIn,'00:00' AS TimeOut,'00:00' AS LateHrs,'00:00' AS DailyHrs,'00:00' AS ValidOT,'00:00' AS RestOT,'00:00' AS ExtraOT,'N' AS TiffAllow,'N' AS ShiftN,'N' as IfFullOT,'N' AS BusAvail,EmpStatus FROM Temp_Absent_JobCard;"
            MainComm.Execute

            '=== Update 'NP' (If JoinDate > ToDate / Between From and ToDate) ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = 'NP' FROM Temp_Job_Card_Sub INNER JOIN Employee_Information ON Temp_Job_Card_Sub.EmpCode = Employee_Information.EmployeeCode" _
                & " AND Temp_Job_Card_Sub.ComID = Employee_Information.ComID WHERE (Employee_Information.JoiningDate > '" & strJoinDt & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = 'NP' FROM Temp_Job_Card_Sub INNER JOIN Employee_Information ON Temp_Job_Card_Sub.EmpCode = Employee_Information.EmployeeCode" _
                & " AND Temp_Job_Card_Sub.ComID = Employee_Information.ComID WHERE (Employee_Information.JoiningDate Between '" & strDate & "' And '" & strJoinDt & "') AND (Temp_Job_Card_Sub.DailyDate < Employee_Information.JoiningDate);"
            MainComm.Execute

            '=== Update Leave Days ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = Emp_Leave_Entry.LType,Temp_Job_Card_Sub.TimeIn='00:00',Temp_Job_Card_Sub.TimeOut='00:00',Temp_Job_Card_Sub.LateHrs='00:00'," _
                & " Temp_Job_Card_Sub.DailyHrs='00:00',Temp_Job_Card_Sub.ValidOT='00:00',Temp_Job_Card_Sub.RestOT='00:00' FROM Emp_Leave_Entry WHERE ((Temp_Job_Card_Sub.DailyDate Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate)" _
                & " AND (Temp_Job_Card_Sub.EmpCode = Emp_Leave_Entry.EmpCode) AND (Temp_Job_Card_Sub.ComID = Emp_Leave_Entry.ComID) AND (Emp_Leave_Entry.LType<>'NW') AND (Emp_Leave_Entry.DayHalf=0) AND (Emp_Leave_Entry.LateAtt=0));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = Emp_Leave_Entry.LType,Temp_Job_Card_Sub.ValidOT='00:00',Temp_Job_Card_Sub.RestOT='00:00' FROM Emp_Leave_Entry" _
                & " WHERE ((Temp_Job_Card_Sub.DailyDate Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate) AND (Temp_Job_Card_Sub.EmpCode = Emp_Leave_Entry.EmpCode) AND (Temp_Job_Card_Sub.ComID = Emp_Leave_Entry.ComID)" _
                & " AND ((Emp_Leave_Entry.LType='NW') OR (Emp_Leave_Entry.DayHalf=1)));"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.DayStatus = Daily_Process_Status.Status FROM Daily_Process_Status" _
                & " WHERE Temp_Job_Card_Sub.DailyDate = Daily_Process_Status.prDate AND Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID AND Temp_Job_Card_Sub.DayStatus IS NULL;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET DayStatus = 'R' WHERE DayStatus IS NULL;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.DayHide = Daily_Process_Status.DayHide FROM Daily_Process_Status" _
                & " INNER JOIN Temp_Job_Card_Sub ON Daily_Process_Status.prDate = Temp_Job_Card_Sub.DailyDate AND Daily_Process_Status.ComID = Temp_Job_Card_Sub.ComID;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET DayHide = 'N' WHERE DayHide IS NULL;"
            MainComm.Execute
            
                         '''' Shift Status----------------
            MainComm.CommandText = "SET NOCOUNT ON Update A Set A.ShiftName=B.ShiftID From  Temp_Job_Card_Sub A " _
                                & " Inner Join Employee_Information  B On A.EmpCode=B.EmployeeCode;"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON Update A Set A.ShiftName=B.ShiftID From Temp_Job_Card_Sub A " _
                                & " Inner Join Emp_Transfer_Shift B On A.Empcode=B.EmpCode And A.DailyDate=B.DailyDate;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON Update A Set A.ShiftName=B.ShiftName From Temp_Job_Card_Sub A " _
                                & "Inner Join Emp_General_Shift B On A.ShiftName=B.ShiftID;"
            MainComm.Execute

            If boRptBuyer = True Then
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET TimeOut=([TimeOut]-[RestOT]),DailyHrs=([DailyHrs]-[RestOT]) WHERE (RestOT > '00:00') AND (DailyHrs > '08:00');"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET TimeIn='00:00',TimeOut='00:00',LateHrs='00:00',DailyHrs='00:00',ValidOT='00:00',RestOT='00:00',ExtraOT='00:00',TiffAllow='N',ShiftN='N',BusAvail='N' WHERE DayHide = 'Y';" 'WHERE DayStatus = 'G' OR DayStatus = 'W';"
                MainComm.Execute
            End If

            '''=== Save into Temp Final Table ==='
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Final(ComID,EmpCode) SELECT ComID,EmpCode FROM Temp_Job_Card_Sub GROUP BY ComID,EmpCode;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET Temp_Job_Card_Final.EmpName = Employee_Information.Name,Temp_Job_Card_Final.EmpDesig = Employee_Information.Designation," _
                & " Temp_Job_Card_Final.DeptName = Employee_Information.Department,Temp_Job_Card_Final.SubDept = Employee_Information.Section,Temp_Job_Card_Final.JoinDate = Employee_Information.JoiningDate" _
                & " FROM Temp_Job_Card_Final INNER JOIN Employee_Information ON (Temp_Job_Card_Final.EmpCode = Employee_Information.EmployeeCode) AND (Temp_Job_Card_Final.ComID = Employee_Information.ComID);"
            MainComm.Execute
            
            '''=== Update from Salary_And_WagesN ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET Temp_Job_Card_Final.AttDay = Salary_And_WagesN.AttenDays,Temp_Job_Card_Final.OTHrs = Salary_And_WagesN.OTHours," _
                & " Temp_Job_Card_Final.FoodDay = Salary_And_WagesN.FoodDays,Temp_Job_Card_Final.EmpEL = 1, Temp_Job_Card_Final.WorkDay = 1 FROM Temp_Job_Card_Final INNER JOIN Salary_And_WagesN ON (Temp_Job_Card_Final.EmpCode = Salary_And_WagesN.EmployeeCode)" _
                & " AND (Temp_Job_Card_Final.ComID = Salary_And_WagesN.ComID) WHERE (((Salary_And_WagesN.Month)='" & strMonth & "') AND ((Salary_And_WagesN.Year)='" & bytYear & "'));"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET Temp_Job_Card_Final.LeaveDay = Emp_Monthly_AttendN.LVDay,Temp_Job_Card_Final.THoliDay = Emp_Monthly_AttendN.GHDay,Temp_Job_Card_Final.AbsDay = Emp_Monthly_AttendN.AbsDay," _
                & " Temp_Job_Card_Final.ExtFDay = Emp_Monthly_AttendN.ExtFDay,Temp_Job_Card_Final.ComAdd = Emp_Monthly_AttendN.AttBonus,Temp_Job_Card_Final.RestOt = Emp_Monthly_AttendN.RestOt,Temp_Job_Card_Final.OtFDay = Emp_Monthly_AttendN.OtFDay," _
                & " Temp_Job_Card_Final.OtExtF = Emp_Monthly_AttendN.OtExtF,Temp_Job_Card_Final.EmpEL = Emp_Monthly_AttendN.EmpEL,Temp_Job_Card_Final.EmpCL = Emp_Monthly_AttendN.EmpCL,Temp_Job_Card_Final.EmpSL = Emp_Monthly_AttendN.EmpSL," _
                & " Temp_Job_Card_Final.EmpML = Emp_Monthly_AttendN.EmpML,Temp_Job_Card_Final.EmpNP = Emp_Monthly_AttendN.EmpNP,Temp_Job_Card_Final.TransAllow = Emp_Monthly_AttendN.TransAllow,Temp_Job_Card_Final.DinnerAllow = Emp_Monthly_AttendN.DinnerAllow" _
                & " FROM Temp_Job_Card_Final INNER JOIN Emp_Monthly_AttendN ON (Temp_Job_Card_Final.EmpCode = Emp_Monthly_AttendN.EmpCode) AND (Temp_Job_Card_Final.ComID = Emp_Monthly_AttendN.ComID)" _
                & " WHERE (((Emp_Monthly_AttendN.dtMonth)='" & strMonth & "') AND ((Emp_Monthly_AttendN.dtYear)='" & bytYear & "') AND ((Temp_Job_Card_Final.EmpEL)=1));"
            MainComm.Execute
            
            strDaySt = "W"
            'If chk30Days.Value = 1 Then strDaySt = "S"
            If optStaff.Value = True Then strDaySt = "F"
            If optJrMgt.Value = True Then strDaySt = "J"
            If optSrMgt.Value = True Then strDaySt = "A"

            strEmpSt = UCase("For the month of  " & strMonth & ", " & bytYear)
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET ComName='" & FindCompName(CompanyID) & "',AttBonus='" & strDaySt & "',SubHeader='" & strEmpSt & "';"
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
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    
       
'With CrystalReport1
        If boRptBuyer = True Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\emp job card.rpt")
'            .ReportFileName = ReportPath + "Attendance\emp job card.rpt"
'            .PrintFileName = ReportPath + "Attendance\emp job card.rpt"
        Else
        Set Report = Appl.OpenReport(ReportPath & "Attendance\rptJobCard30Days.rpt")
'            .ReportFileName = ReportPath + "Attendance\rptJobCard30Days.rpt"
'            .PrintFileName = ReportPath + "Attendance\rptJobCard30Days.rpt"
        End If
        Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'    .PrintReport
'End With
    Set r = Nothing
    Screen.MousePointer = vbDefault
    cmdAdd.Enabled = False
    lstEmpCode.Clear
End Sub

Private Sub cmdRemoveAll_Click()
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub

Private Sub cmdSave_Click()

Dim strDate As String, strToDate As String, strMonth As String, strYear As String, intZ As Integer
Dim strFullOT As String, strEmpSt As String, intNextDay As Integer
Dim strIn As String, strOut As String, strSrvTime As String
Dim DeleteRow As Integer
DeleteRow = 2

If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
  MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
  Exit Sub
End If

    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
        Exit Sub
    End If
    If Len(txtIn) = 0 Then
        MsgBox "Enter Time In", vbInformation, cnstMsgInfo
        txtIn.SetFocus
        Exit Sub
    End If
    If txtIn.Text = "00:00" Then
        MsgBox "Invalid In Time", vbInformation, cnstMsgInfo
        txtIn.SetFocus
        Exit Sub
    End If
    If Len(txtOut) = 0 Then
        MsgBox "Enter Time Out", vbInformation, cnstMsgInfo
        txtOut.SetFocus
        Exit Sub
    End If
    If chkMulti.Value = 1 And txtOut.Text = "00:00" Then
        MsgBox "Invalid Out Time", vbInformation, cnstMsgInfo
        txtOut.SetFocus
        Exit Sub
    End If
    If (chkMulti.Value = 1 And lstEmpCode.ListCount = 0) Or (chkMulti.Value = 0 And Len(cboEmpCode) = 0) Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
        Exit Sub
    End If
    If chkDate.Value = 1 And Len(txtToDate) = 0 Then
        MsgBox "Enter To Date", vbInformation, cnstMsgInfo
        txtToDate.SetFocus
        Exit Sub
    End If
    If Len(txtToDate) = 0 Then txtToDate.Text = txtDate.Text
    txtDays.Text = CInt(DateDiff("D", CDate(txtDate.Text), CDate(txtToDate.Text)) + 1)
    txtDays.Refresh
    
    strDate = Format(txtDate.Text, cnstDtFrmtQ)
    strToDate = Format(txtToDate.Text, cnstDtFrmtQ)
    strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
    strYear = Format(CDate(txtDate.Text), "YYYY")
    
    If chkOT.Value = 1 Then strFullOT = "Y" Else strFullOT = "N"
    If chkDate.Value = 1 Then
        strEmpSt = UCase(Format(CDate(txtToDate.Text), "MMMM"))
        If strMonth <> strEmpSt Then
            MsgBox "Month/Year must be same between Date", vbInformation, cnstMsgInfo
            txtToDate.SetFocus
            Exit Sub
        End If
    End If
    Call Validity(txtDate, True)
    If VAREXIT = 1 Then Exit Sub
    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    Set r = New ADODB.Recordset
    Screen.MousePointer = vbHourglass
    '''''''DATA LOCK''''''''''
        StrRecord = "SELECT LockDate FROM Daily_Attend_Lock WHERE ComId =" & CompanyID & " AND LockDate >='" & txtDate.Text & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Date : " + txtDate.Text + " Locked. Please change date.", vbCritical, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        r.Close
        Screen.MousePointer = vbDefault
    '''''''''''''''''''''''''''
    strEmpSt = "T" 'True
    strTiffin = strDate
    For intI = 1 To CByte(txtDays.Text)
        StrRecord = "SELECT prDate FROM Daily_Process_Status WHERE ((ComID=" & CompanyID & ") AND (prDate='" & strTiffin & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        
        If r.RecordCount = 0 Then
            strEmpSt = "F" 'False
            r.Close
        Exit For
        End If
        r.Close
        
        strTiffin = Format(DateAdd("d", intI, CDate(txtDate.Text)), cnstDtFrmtQ)
    Next intI
    
    If strEmpSt = "F" Then
        MsgBox "Date not found in 'Daily Process Status'", vbInformation, cnstMsgInfo
        Screen.MousePointer = vbDefault
    Exit Sub
    End If
    
    If optSrMgt.Value = False Then
        StrRecord = "SELECT DeptName, SubDeptName FROM Salary_And_WagesN WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        r.Close
        Screen.MousePointer = vbDefault
    End If
    
    StrRecord = "SELECT top 1 EmpCode FROM Download_Data_Prox_InOut GROUP BY EmpCode;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Another User busy with same Process", vbCritical, "Error"
        Screen.MousePointer = vbDefault
    Exit Sub
    End If
    r.Close
    
    StrRecord = "SELECT GETDATE() AS srvTime;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount > 0 Then strSrvTime = Format(r![srvTime], "DD-MMM-YYYY HH:NN:SS")
    r.Close
    
On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
    MainConn.BeginTrans
        intNextDay = chkNextDayOut.Value
        
        If CDate(txtIn.Text) > CDate(txtOut.Text) Then
            If cmdSave.Tag = "Y" Then
                intNextDay = 1
                strIn = txtIn.Text
                strOut = txtOut.Text
            Else
                strIn = txtOut.Text
                strOut = txtIn.Text
            End If
        Else
            strIn = txtIn.Text
            strOut = txtOut.Text
        End If
        If CByte(txtDays.Text) = 1 Then
          If IsNull(CompanyID) Or IsNull(strUser) Or IsNull(StrPass) Or IsNull(getComName) Or IsNull(Date) Or IsNull(Time) Then
            MsgBox "Insert Data Again..", vbInformation
          End If
            If chkMulti.Value = 0 Then
            
                MainComm.CommandText = "SET NOCOUNT ON Exec prcAttend_Update_Ind " & CompanyID & ", '" & cboEmpCode.Text & "', '" & txtDate.Text & "', '" & Format(strIn, "HH:mm") & "', '" & Format(strOut, "HH:mm") & "', " & chkOT.Value & ", " & intNextDay & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "','" & strSrvTime & "','T';"
                MainComm.Execute
            Else
                lstEmpCode.ListIndex = -1
                For intI = 1 To lstEmpCode.ListCount
                    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                    MainComm.CommandText = "SET NOCOUNT ON Exec prcAttend_Update_Ind " & CompanyID & ", '" & lstEmpCode.Text & "', '" & txtDate.Text & "', '" & Format(strIn, "HH:mm") & "', '" & Format(strOut, "HH:mm") & "', " & chkOT.Value & ", " & intNextDay & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "','" & strSrvTime & "','T';"
                    MainComm.Execute
                Next intI
            End If
        Else
          If chkMulti.Value = 0 Then
           strTiffin = strDate
            For intI = 1 To CByte(txtDays.Text)
                MainComm.CommandText = "SET NOCOUNT ON Exec prcAttend_Update_Ind " & CompanyID & ", '" & cboEmpCode.Text & "', '" & txtDate.Text & "', '" & Format(strIn, "HH:mm") & "', '" & Format(strOut, "HH:mm") & "', " & chkOT.Value & ", " & intNextDay & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "','" & strSrvTime & "','T';"
                MainComm.Execute
                strTiffin = Format(DateAdd("d", intJ, CDate(txtDate.Text)), cnstDtFrmtQ)
            Next intI
            Else
                lstEmpCode.ListIndex = -1
                For intI = 1 To lstEmpCode.ListCount
                    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                    strTiffin = strDate
                     For intJ = 1 To CByte(txtDays.Text)
                       MainComm.CommandText = "SET NOCOUNT ON Exec prcAttend_Update_Ind " & CompanyID & ", '" & lstEmpCode.Text & "', '" & strTiffin & "', '" & Format(strIn, "HH:mm") & "', '" & Format(strOut, "HH:mm") & "', " & chkOT.Value & ", " & intNextDay & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "','" & strSrvTime & "','T';"
                       MainComm.Execute
                       strTiffin = Format(DateAdd("d", intJ, CDate(txtDate.Text)), cnstDtFrmtQ)
                     Next intJ
                Next intI
            End If
        End If
    MainConn.CommitTrans

    If chkMulti.Value = 1 Then
        lstEmpCode.Clear
        txtTotal.Text = ""
        cboToCode.Text = ""
    End If
    txtEmpName.Text = ""
    txtIn.Text = ""
    txtOut.Text = ""
    txtExtOT.Text = ""
    chkDate.Value = 0
    txtToDate.Text = ""
    cmdDelete.Enabled = True

    Screen.MousePointer = vbDefault
    MsgBox "Successfully Updated", vbInformation, cnstMsgQ
    Set r = Nothing

Exit Sub
ErrorHandler:
    Screen.MousePointer = vbDefault
    MainConn.RollbackTrans
    MsgBox Err.Description, vbCritical, cnstMsgErDB
    Set r = Nothing
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdUpdateCode_Click()
    Dim strNewCode As String, strOldCode As String, bytComID As Byte

    If (chkMulti.Value = 1 And lstEmpCode.ListCount = 0) Or (chkMulti.Value = 0 And Len(cboEmpCode) = 0) Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If

    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    Call ConnectPFDataBase
    If boValidConn = False Then Exit Sub

    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    MainConn.BeginTrans
    PFDBConn.BeginTrans

    bytComID = CompanyID

    lstEmpCode.ListIndex = -1
    For intI = 1 To lstEmpCode.ListCount
        lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
        strOldCode = lstEmpCode.Text 'W3A0001,W3B0250
    
        If Mid(strOldCode, 3, 1) = "A" Or Mid(strOldCode, 3, 1) = "B" Then
            strNewCode = Left(strOldCode, 2) 'W3
            strNewCode = strNewCode & "C" & Right(strOldCode, 4) 'W3C0001,W3C0250
    
            StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ComID=" & bytComID & " AND EmployeeCode='" & strNewCode & "';"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then GoTo gotoNext
            r.Close
    
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET EmployeeCode='" & strNewCode & "' WHERE ComID=" & bytComID & " AND EmployeeCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_WagesN SET EmployeeCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmployeeCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET EmployeeCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmployeeCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET EmployeeCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmployeeCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Increment_Information SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Pro_Fund SET EmployeeCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmployeeCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE New_Emp_PF_Member SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Absent_Entry SET EmployeeCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmployeeCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Mat_Leave_Benifit SET EmployeeCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmployeeCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Pay_Advice_Officer SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Extra_OT SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Off_On SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
                    
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_EL_Payment SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Leave_Entry SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Monthly_AttendN SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Monthly_Extra_Day SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Transfer_Shift SET EmpCode='" & strNewCode & "'WHERE ComID=" & bytComID & " AND EmpCode='" & strOldCode & "';"
            MainComm.Execute
                    
'=== Update PF Database Table ==='
            MainComm.ActiveConnection = PFDBConn
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Acc_New_Ledger SET EmpCode='" & strNewCode & "' WHERE ((comID=" & bytComID & ") AND (EmpCode='" & strOldCode & "'));"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET EmployeeCode='" & strNewCode & "' WHERE ((ComID=" & bytComID & ") AND (EmployeeCode='" & strOldCode & "'));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_WagesN SET EmployeeCode='" & strNewCode & "' WHERE ((ComID=" & bytComID & ") AND (EmployeeCode='" & strOldCode & "'));"
            MainComm.Execute
        End If
        MainComm.ActiveConnection = MainConn

gotoNext:
    Next intI

    MainConn.CommitTrans
    PFDBConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault
  
        MainConn.RollbackTrans
        Err.Number = 0

        PFDBConn.RollbackTrans
        PFDBConn.Close
        Set PFDBConn = Nothing
    Exit Sub
    End If

    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo
    
    PFDBConn.Close
    Set PFDBConn = Nothing

    lstEmpCode.Clear
    txtTotal.Text = ""
    
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub Command1_Click()
Dim FirstDate, Msg As String   'Declare variables.
Dim SecondDate As Date
FirstDate = InputBox("Enter a date:")
SecondDate = CDate(FirstDate)
MsgBox "Quarter: " & DatePart(DateInterval.Quarter, SecondDate)
'MsgBox (Msg)
End Sub

Private Sub Form_Load()
    
    Set r = New ADODB.Recordset
StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
r.Open StrRecord, MainConn, adOpenStatic


If r![Editstatus] = 1 Then
  cmdSave.Enabled = True
  Else
   cmdSave.Enabled = False
   End If
'  If r![DelStatus] = 1 Then
'    cmdDelete.Enabled = True
'  Else
'   cmdDelete.Enabled = False
'   End If
    r.Close
    
    
    
    Call prcMakeCenter(Me)
    MDIfrmMain.lblCaption.Caption = "Daily In && Out Time Entry"
    
    
    chkMulti.Value = 1
    chkMulti.Value = 0
    
    Call DeptName(cboDept)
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
'
'     ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'End If
''
''    If CompanyID = 7 Then
''        chkDate.Visible = True
''        txtToDate.Visible = True
''        txtDays.Visible = True
''    End If

' Call prcConReport(CrystalReport1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmEmpInOutEntry = Nothing
End Sub

Private Sub lstEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode <> vbKeyDelete Then Exit Sub
    If lstEmpCode.ListIndex >= 0 Then
        lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
        txtTotal.Text = CStr(lstEmpCode.ListCount)
    End If
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
End Sub

Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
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

Private Sub txtIn_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtIn_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtIn_KeyPress(KeyAscii As Integer)
    DateFunc KeyAscii
End Sub
Private Sub txtIn_LostFocus()
    If Len(txtIn) = 0 Then Exit Sub
    txtIn.Text = frmtTime(txtIn)
End Sub

Private Sub txtOut_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtOut_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtOut_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtOut_LostFocus()
    If Len(txtOut) = 0 Then Exit Sub
    txtOut.Text = frmtTime(txtOut)
End Sub

Private Sub txtToDate_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtToDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtToDate_LostFocus()
    If Len(txtToDate) = 0 Then Exit Sub
    txtToDate.Text = FormatDate(txtToDate)
End Sub

Private Sub Old_Save()
    Dim strDate As String, strToDate As String, strMonth As String, strYear As String, intZ As Integer
    
    Dim dtSIn As Date, dtSLate As Date, dtSBreak As Date, dtAllowOT As Date, dtSRegHrs As Date
    Dim dtIn As Date, dtOut As Date, dtOut1 As Date, dtLateHrs As Date, dtMints As Date
    Dim dtTotalHrs As Date, dtOTHrs As Date, dtRestOT As Date
    Dim strTiffin As String, strEmpSt As String, strDaySt As String * 1, strFullOT As String * 1
    
    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If
    
    If Len(txtIn) = 0 Then
        MsgBox "Enter Time In", vbInformation, cnstMsgInfo
        txtIn.SetFocus
    Exit Sub
    End If
    
    If txtIn.Text = "00:00" Then
        MsgBox "Invalid In Time", vbInformation, cnstMsgInfo
        txtIn.SetFocus
    Exit Sub
    End If
    
    If Len(txtOut) = 0 Then
        MsgBox "Enter Time Out", vbInformation, cnstMsgInfo
        txtOut.SetFocus
    Exit Sub
    End If
    
    If chkMulti.Value = 1 And txtOut.Text = "00:00" Then
        MsgBox "Invalid Out Time", vbInformation, cnstMsgInfo
        txtOut.SetFocus
    Exit Sub
    End If
    
    If (chkMulti.Value = 1 And lstEmpCode.ListCount = 0) Or (chkMulti.Value = 0 And Len(cboEmpCode) = 0) Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    
    If chkDate.Value = 1 And Len(txtToDate) = 0 Then
        MsgBox "Enter To Date", vbInformation, cnstMsgInfo
        txtToDate.SetFocus
    Exit Sub
    End If
    
    If Len(txtToDate) = 0 Then txtToDate.Text = txtDate.Text
    txtDays.Text = CInt(DateDiff("D", CDate(txtDate.Text), CDate(txtToDate.Text)) + 1)
    txtDays.Refresh
    
    strDate = Format(txtDate.Text, cnstDtFrmtQ)
    strToDate = Format(txtToDate.Text, cnstDtFrmtQ)
    strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
    strYear = Format(CDate(txtDate.Text), "YYYY")
    
    If chkOT.Value = 1 Then strFullOT = "Y" Else strFullOT = "N"

    If chkDate.Value = 1 Then
        strEmpSt = UCase(Format(CDate(txtToDate.Text), "MMMM"))
        If strMonth <> strEmpSt Then
            MsgBox "Month/Year must be same between Date", vbInformation, cnstMsgInfo
            txtToDate.SetFocus
        Exit Sub
        End If
    End If

    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    Set r = New ADODB.Recordset
    Screen.MousePointer = vbHourglass

    strEmpSt = "T" 'True
    strTiffin = strDate
    For intI = 1 To CByte(txtDays.Text)
        StrRecord = "SELECT prDate FROM Daily_Process_Status WHERE ((ComID=" & CompanyID & ") AND (prDate='" & strTiffin & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        
        If r.RecordCount = 0 Then
            strEmpSt = "F" 'False
            r.Close
        Exit For
        End If
        r.Close
        
        strTiffin = Format(DateAdd("d", intI, CDate(txtDate.Text)), cnstDtFrmtQ)
    Next intI
    
    If strEmpSt = "F" Then
        MsgBox "Date not found in 'Daily Process Status'", vbInformation, cnstMsgInfo
        Screen.MousePointer = vbDefault
    Exit Sub
    End If
    
    If optSrMgt.Value = False Then
        StrRecord = "SELECT DeptName, SubDeptName FROM Salary_And_WagesN WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
            Screen.MousePointer = vbDefault
        Exit Sub
        End If
        r.Close
        Screen.MousePointer = vbDefault
    End If

    StrRecord = "SELECT top 1 EmpCode FROM Download_Data_Prox_InOut GROUP BY EmpCode;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Another User busy with same Process", vbCritical, "Error"
        Screen.MousePointer = vbDefault
    Exit Sub
    End If
    r.Close

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Download_Data_Prox_InOut;"
        MainComm.Execute

        strEmpSt = "N"

        If CByte(txtDays.Text) = 1 Then
            If chkMulti.Value = 0 Then
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Data_Prox_InOut(ComID,DailyDate,EmpAttID,EmpCode,TimeIn,TimeOut,ExtraOT,ShiftN,ShiftID)VALUES(" & CompanyID & ",'" & Format(txtDate.Text, cnstDtFrmtQ) & "','D'," _
                    & " '" & cboEmpCode.Text & "','" & Format(txtIn.Text, "HH:mm") & "','" & Format(txtOut.Text, "HH:mm") & "','" & Format(txtExtOT.Text, "HH:mm") & "','" & strEmpSt & "'," & txtShiftIn.Tag & ");"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Data_Prox_InOut(ComID,DailyDate,EmpAttID,EmpCode,TimeIn,TimeOut,ExtraOT,ShiftN,ShiftID)VALUES(" & CompanyID & ",'" & Format(txtDate.Text, cnstDtFrmtQ) & "','D'," _
                    & " '" & cboEmpCode.Text & "','" & Format(txtOut.Text, "HH:mm") & "','" & Format(txtOut.Text, "HH:mm") & "','" & Format(txtExtOT.Text, "HH:mm") & "','" & strEmpSt & "'," & txtShiftIn.Tag & ");"
                MainComm.Execute
            Else
                lstEmpCode.ListIndex = -1
                For intI = 1 To lstEmpCode.ListCount
                    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                    
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Data_Prox_InOut(ComID,DailyDate,EmpAttID,EmpCode,TimeIn,TimeOut,ExtraOT,ShiftN,ShiftID)VALUES(" & CompanyID & ",'" & Format(txtDate.Text, cnstDtFrmtQ) & "','D'," _
                        & " '" & lstEmpCode.Text & "','" & Format(txtIn.Text, "HH:mm") & "','" & Format(txtOut.Text, "HH:mm") & "','" & Format(txtExtOT.Text, "HH:mm") & "','" & strEmpSt & "'," & txtShiftIn.Tag & ");"
                    MainComm.Execute
                    
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Data_Prox_InOut(ComID,DailyDate,EmpAttID,EmpCode,TimeIn,TimeOut,ExtraOT,ShiftN,ShiftID)VALUES(" & CompanyID & ",'" & Format(txtDate.Text, cnstDtFrmtQ) & "','D'," _
                        & " '" & lstEmpCode.Text & "','" & Format(txtOut.Text, "HH:mm") & "','" & Format(txtOut.Text, "HH:mm") & "','" & Format(txtExtOT.Text, "HH:mm") & "','" & strEmpSt & "'," & txtShiftIn.Tag & ");"
                    MainComm.Execute
                Next intI
            End If
        Else
            strTiffin = strDate
            
            For intZ = 1 To CByte(txtDays.Text)
                If chkMulti.Value = 0 Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Data_Prox_InOut(ComID,DailyDate,EmpAttID,EmpCode,TimeIn,TimeOut,ExtraOT,ShiftN,ShiftID)VALUES(" & CompanyID & ",'" & strTiffin & "','D'," _
                        & " '" & cboEmpCode.Text & "','" & Format(txtIn.Text, "HH:mm") & "','" & Format(txtOut.Text, "HH:mm") & "','" & Format(txtExtOT.Text, "HH:mm") & "','" & strEmpSt & "'," & txtShiftIn.Tag & ");"
                    MainComm.Execute
                    
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Data_Prox_InOut(ComID,DailyDate,EmpAttID,EmpCode,TimeIn,TimeOut,ExtraOT,ShiftN,ShiftID)VALUES(" & CompanyID & ",'" & strTiffin & "','D'," _
                        & " '" & cboEmpCode.Text & "','" & Format(txtOut.Text, "HH:mm") & "','" & Format(txtOut.Text, "HH:mm") & "','" & Format(txtExtOT.Text, "HH:mm") & "','" & strEmpSt & "'," & txtShiftIn.Tag & ");"
                    MainComm.Execute
                Else
                    lstEmpCode.ListIndex = -1
                    
                    For intI = 1 To lstEmpCode.ListCount
                        lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                        
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Data_Prox_InOut(ComID,DailyDate,EmpAttID,EmpCode,TimeIn,TimeOut,ExtraOT,ShiftN,ShiftID)VALUES(" & CompanyID & ",'" & strTiffin & "','D'," _
                            & " '" & lstEmpCode.Text & "','" & Format(txtIn.Text, "HH:mm") & "','" & Format(txtOut.Text, "HH:mm") & "','00:00','" & strEmpSt & "'," & txtShiftIn.Tag & ");"
                        MainComm.Execute
                        
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Data_Prox_InOut(ComID,DailyDate,EmpAttID,EmpCode,TimeIn,TimeOut,ExtraOT,ShiftN,ShiftID)VALUES(" & CompanyID & ",'" & strTiffin & "','D'," _
                            & " '" & lstEmpCode.Text & "','" & Format(txtOut.Text, "HH:mm") & "','" & Format(txtOut.Text, "HH:mm") & "','00:00','" & strEmpSt & "'," & txtShiftIn.Tag & ");"
                        MainComm.Execute
                    Next intI
                End If
                
                strTiffin = Format(DateAdd("d", intZ, CDate(txtDate.Text)), cnstDtFrmtQ)
            Next intZ
        End If

'=== Updating TimeIn, TimeOut ==='
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Data_Prox_InOut(ComID,DailyDate,EmpCode,TimeIn,TimeOut,ShiftID) SELECT ComID,DailyDate,EmpCode," _
            & " Min(TimeIn) AS TimeIn,Max(TimeIn) AS TimeOut,ShiftID FROM Download_Data_Prox_InOut GROUP BY ComID,DailyDate,EmpCode,ShiftID;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Download_Data_Prox_InOut WHERE EmpAttID Is not null;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET Download_Data_Prox_InOut.ShiftN='N',Download_Data_Prox_InOut.WStatus = Employee_Information.WStatus,Download_Data_Prox_InOut.BusAvail = Employee_Information.BusAvail" _
            & " FROM Employee_Information INNER JOIN Download_Data_Prox_InOut ON Employee_Information.ComID = Download_Data_Prox_InOut.ComID AND Employee_Information.EmployeeCode = Download_Data_Prox_InOut.EmpCode;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET MinTime = [TimeIn];"
        MainComm.Execute

'=== Updating Shift Information ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET Download_Data_Prox_InOut.ShiftID = Emp_Transfer_Shift.ShiftID,Download_Data_Prox_InOut.EmpAttID='Y' FROM Emp_Transfer_Shift" _
            & " INNER JOIN Download_Data_Prox_InOut ON Emp_Transfer_Shift.ComID = Download_Data_Prox_InOut.ComID AND Emp_Transfer_Shift.EmpCode = Download_Data_Prox_InOut.EmpCode AND Emp_Transfer_Shift.DailyDate = Download_Data_Prox_InOut.DailyDate;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET Download_Data_Prox_InOut.ShiftIn = Emp_General_Shift.ShiftIn,Download_Data_Prox_InOut.ShiftLate = Emp_General_Shift.ShiftLate," _
            & " Download_Data_Prox_InOut.BreakHrs = Emp_General_Shift.BreakHrs,Download_Data_Prox_InOut.ShiftOT = Emp_General_Shift.AllowOT,Download_Data_Prox_InOut.ShiftN = Emp_General_Shift.ShiftN FROM Emp_General_Shift" _
            & " WHERE Download_Data_Prox_InOut.ShiftID = Emp_General_Shift.ShiftID;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET Download_Data_Prox_InOut.ShiftIn = Daily_Process_Others.InTime," _
            & " Download_Data_Prox_InOut.ShiftLate = Daily_Process_Others.LateTime,Download_Data_Prox_InOut.ShiftOT = Daily_Process_Others.AllowOT FROM Daily_Process_Others" _
            & " INNER JOIN Download_Data_Prox_InOut ON Daily_Process_Others.ComID = Download_Data_Prox_InOut.ComID AND Daily_Process_Others.prDate = Download_Data_Prox_InOut.DailyDate" _
            & " WHERE Download_Data_Prox_InOut.ShiftID = 1 AND Download_Data_Prox_InOut.EmpAttID Is null;"
        MainComm.Execute

'=== Updating In && Out Time (Night Shift) ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET LateHrs = Download_Data_Prox_InOut.TimeIn WHERE ShiftN = 'Y';"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET TimeIn = Download_Data_Prox_InOut.TimeOut WHERE ShiftN = 'Y';"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET TimeOut = Download_Data_Prox_InOut.LateHrs WHERE ShiftN = 'Y';"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Download_Data_Prox_InOut WHERE (TimeIn Is Null) AND (TimeOut Is Null);"
        MainComm.Execute

'=== Updating Day Status ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET Download_Data_Prox_InOut.DayStatus = Daily_Process_Status.Status,Download_Data_Prox_InOut.DayHide = Daily_Process_Status.DayHide" _
            & " FROM Daily_Process_Status INNER JOIN Download_Data_Prox_InOut ON Daily_Process_Status.prDate = Download_Data_Prox_InOut.DailyDate AND Daily_Process_Status.ComID = Download_Data_Prox_InOut.ComID;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET DayStatus = 'R',DayHide = 'N' WHERE DayStatus IS NULL;"
        MainComm.Execute

'=== Updating Daily Hours ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET TimeOut='00:00' WHERE [TimeIn]=[TimeOut];"
        MainComm.Execute

        If r.State = 1 Then r.Close
        dtSRegHrs = Format("08:00", "HH:mm")
        StrRecord = "SELECT ComID,DailyDate,EmpCode,ShiftIn,TimeIn,ShiftLate,BreakHrs,TimeOut,ShiftOT,ShiftN,DayStatus,DayHide,BusAvail,WStatus FROM Download_Data_Prox_InOut;"
        r.Open StrRecord, MainConn, adOpenStatic
        
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                strDate = Format(r![DailyDate], cnstDtFrmtQ)
                dtIn = Format(r![TimeIn], "HH:mm")
                dtOut = Format(r![TimeOut], "HH:mm")
                dtOut1 = dtOut

                dtSIn = Format(r![ShiftIn], "HH:mm")
                dtSLate = Format(r![ShiftLate], "HH:mm")
                
                If r![BusAvail] = "Y" Then dtSLate = Format((dtSLate + "00:15"), "HH:mm")
                dtSBreak = Format(r![BreakHrs], "HH:mm")
                dtAllowOT = Format(r![ShiftOT], "HH:mm")
                strDaySt = UCase(r![DayStatus])

                strTiffin = "N"
                dtTotalHrs = "00:00"
                If Format(dtOut, "HH:mm") <> "00:00" Then
                    If Format(dtOut, "HH:mm") < "23:50" Then
                        dtMints = "00:" & CStr(Format(dtOut1, "nn"))
                        
                        If dtMints >= "00:50" And dtMints <= "00:59" Then
                            dtOut1 = Format((dtOut1 + "01:00" - dtMints), "HH:mm")
                        ElseIf dtMints >= "00:25" And dtMints <= "00:49" Then
                            dtOut1 = Format((dtOut1 + "00:30" - dtMints), "HH:mm")
                        ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
                            dtOut1 = Format((dtOut1 + "00:00" - dtMints), "HH:mm")
                        End If
                    End If
                    
                    If r![ShiftN] = "N" Then
                        dtMints = Format((dtIn - dtSLate), "HH:mm")
                        
                        If (dtIn <= dtSLate Or dtMints < "00:21") And (dtOut > dtSLate) Then
                            dtTotalHrs = Format(dtSIn - dtOut1, "HH:mm")
                        Else
                            dtTotalHrs = Format(dtIn - dtOut1, "HH:mm")
                        End If
                        
                        ''-------------------------------------------------------------------
                        If (dtSIn <> "7:00") And (dtSIn <> "7:30") And (dtTotalHrs > "7:00") And (dtOut < "19:45" Or dtOut > "20:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
                        ''-------------------------------------------------------------------
                        If (dtSIn = "7:00") And (dtTotalHrs > "7:00") And (dtOut < "18:45" Or dtOut > "19:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
                        If (dtSIn = "7:30") And (dtTotalHrs > "7:00") And (dtOut < "19:15" Or dtOut > "20:15") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
                    Else
                    
                        If dtIn < dtOut Then dtTotalHrs = Format(dtIn - dtOut1, "HH:mm")
                        If dtIn > dtOut Then
                          If dtOut > "19:00" And dtOut < "23:59" Then
                              ''dtTotalHrs = Format(dtSIn - dtOut1, "HH:mm")
                              dtTotalHrs = Format(dtIn - dtOut1, "HH:mm")
                          Else
                              ''dtTotalHrs = Format(CDate(Format("12:00", "HH:mm")) + CDate(Format("12:00", "HH:mm")) - dtSIn + dtOut1, "HH:mm")
                              dtTotalHrs = Format(CDate(Format("12:00", "HH:mm")) + CDate(Format("12:00", "HH:mm")) - dtIn + dtOut1, "HH:mm")
                          End If
                        End If
                    End If

                    dtMints = "00:" & CStr(Format(dtTotalHrs, "nn"))
                    If dtMints <> "00:00" Then
                        If dtMints >= "00:50" And dtMints <= "00:59" Then
                            dtTotalHrs = Format((dtTotalHrs + "01:00" - dtMints), "HH:mm")
                        ElseIf dtMints >= "00:25" And dtMints <= "00:49" Then
                            dtTotalHrs = Format((dtTotalHrs + "00:30" - dtMints), "HH:mm")
                        ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
                            dtTotalHrs = Format((dtTotalHrs + "00:00" - dtMints), "HH:mm")
                        End If
                    End If
                    
                    If dtTotalHrs >= "12:00" And dtOut < "21:00" Then strTiffin = "Y"
                End If

                strEmpSt = "-"
                dtLateHrs = Format("00:00", "HH:MM")
                If strDaySt = "G" Or strDaySt = "W" Then
                    If Format(dtIn, "HH:mm") <> "00:00" Then strEmpSt = strDaySt
                    
                    If dtIn > dtSLate And r![ShiftN] = "N" Then
                        dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
                    End If
                    If dtTotalHrs >= "12:00" And dtOut < "20:00" Then strTiffin = "Y"
                Else
                    If dtIn <> "00:00" And dtOut <> "00:00" And dtTotalHrs > "00:00" Then strEmpSt = "P"
                    If strDaySt = "S" Then strEmpSt = strDaySt
                    If dtIn > dtSLate And r![ShiftN] = "N" Then
                        dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
                        strEmpSt = "L"
                    End If
                    If dtTotalHrs > "00:00" And dtTotalHrs < "06:00" Then strEmpSt = "H" 'Half Day
                    If dtTotalHrs > "00:00" And dtTotalHrs < "04:00" Then strEmpSt = "A" 'Absent Day
                End If

                dtOTHrs = "00:00"
                dtRestOT = "00:00"
                If strDaySt = "G" Or strDaySt = "W" Or (strDaySt = "S" And strFullOT = "Y") Then
                    dtOTHrs = Format((dtOTHrs + dtTotalHrs), "HH:mm")
                    If r![DayHide] = "Y" Then
                        dtRestOT = dtOTHrs
                        dtOTHrs = "00:00"
                    ElseIf dtTotalHrs > dtSRegHrs And dtAllowOT <> "00:00" Then
                        dtRestOT = Format(dtOTHrs - dtSRegHrs, "HH:mm")
                        dtOTHrs = dtSRegHrs
                    End If
                    dtTotalHrs = "00:00"
                Else
                    If dtTotalHrs > dtSRegHrs Then dtOTHrs = Format(dtOTHrs + (dtTotalHrs - dtSRegHrs), "HH:mm")
                    If dtAllowOT <> "00:00" And dtOTHrs > dtAllowOT Then
                        dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
                        dtOTHrs = dtAllowOT
                    End If
                    If strDaySt = "F" And r![ShiftN] = "N" Then dtOTHrs = dtOTHrs + "02:00" 'Hartal
                End If
                
                If r![WSTATUS] = "J" Then strTiffin = "N"
            
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET LateHrs='" & CStr(dtLateHrs) & "',DailyHrs='" & CStr(dtTotalHrs) & "',ValidOT='" & CStr(dtOTHrs) & "'," _
                    & " RestOT='" & CStr(dtRestOT) & "',TiffAllow='" & strTiffin & "',IfFullOT='" & strFullOT & "',EmpStatus='" & strEmpSt & "' WHERE ((EmpCode='" & r![empcode] & "') AND (DailyDate='" & strDate & "'));"
                MainComm.Execute
            r.MoveNext
            Loop
        End If
        r.Close

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET TimeOut = [TimeIn],TimeIn = '00:00',LateHrs = '00:00',EmpStatus = '-' WHERE TimeOut = '00:00' AND LateHrs > '04:00';"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET ExtraOT = '00:00',TransAllow = 0,DinnerAllow = 0;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Data_Prox_InOut SET Download_Data_Prox_InOut.ExtraOT = Emp_Daily_Attendance.ExtraOT,Download_Data_Prox_InOut.TransAllow = Emp_Daily_Attendance.TransAllow," _
              & " Download_Data_Prox_InOut.DinnerAllow = Emp_Daily_Attendance.DinnerAllow FROM Emp_Daily_Attendance INNER JOIN Download_Data_Prox_InOut ON Emp_Daily_Attendance.DailyDate = Download_Data_Prox_InOut.DailyDate" _
              & " AND Emp_Daily_Attendance.EmpCode = Download_Data_Prox_InOut.EmpCode AND Emp_Daily_Attendance.ComID = Download_Data_Prox_InOut.ComID;"
        MainComm.Execute

'=== Adding Daily Attendance Finally ==='
        MainComm.CommandText = "SET NOCOUNT ON DELETE Emp_Daily_Attendance FROM Emp_Daily_Attendance INNER JOIN Download_Data_Prox_InOut ON Emp_Daily_Attendance.DailyDate = Download_Data_Prox_InOut.DailyDate" _
            & " AND Emp_Daily_Attendance.EmpCode = Download_Data_Prox_InOut.EmpCode AND Emp_Daily_Attendance.ComID = Download_Data_Prox_InOut.ComID;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Daily_Attendance(ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,EmpStatus,DayStatus,BusAvail,MinTime," _
            & " TransAllow,DinnerAllow, NextDayOut, AttnStatus) SELECT ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,EmpStatus,DayStatus,BusAvail,MinTime,TransAllow,DinnerAllow, 'N' AS NextDayOut, 'M' As AttnStatus  FROM Download_Data_Prox_InOut;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Download_Data_Prox_InOut;"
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

    If chkMulti.Value = 1 Then
        lstEmpCode.Clear
        txtTotal.Text = ""
        cboToCode.Text = ""
    End If
    txtEmpName.Text = ""
    txtIn.Text = ""
    txtOut.Text = ""
    txtExtOT.Text = ""
    chkDate.Value = 0
    txtToDate.Text = ""
    cmdDelete.Enabled = True
    Screen.MousePointer = vbDefault
    MsgBox "Successfully Updated", vbInformation, cnstMsgQ
    Set r = Nothing
End Sub

