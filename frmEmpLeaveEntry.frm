VERSION 5.00
Begin VB.Form frmEmpLeaveEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5490
   ClientLeft      =   2970
   ClientTop       =   2895
   ClientWidth     =   5445
   Icon            =   "frmEmpLeaveEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5490
   ScaleWidth      =   5445
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboPeriod 
      BackColor       =   &H80000016&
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
      Left            =   1740
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   90
      Width           =   3525
   End
   Begin VB.TextBox txtAllowDate 
      BackColor       =   &H8000000F&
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
      Left            =   1740
      Locked          =   -1  'True
      TabIndex        =   39
      Top             =   2820
      Width           =   2145
   End
   Begin VB.Frame Frame1 
      Caption         =   "Leave Details"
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
      Height          =   2145
      Left            =   180
      TabIndex        =   29
      Top             =   3240
      Width           =   5085
      Begin VB.OptionButton optNW 
         Caption         =   "With Pay (Present but no work)"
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
         Left            =   120
         TabIndex        =   45
         Top             =   1800
         Width           =   3015
      End
      Begin VB.OptionButton optNP 
         Caption         =   "Without Pay"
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
         Left            =   120
         TabIndex        =   4
         Top             =   270
         Width           =   1365
      End
      Begin VB.CheckBox chkHalfDay 
         Caption         =   "Allow Half Day"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2610
         TabIndex        =   40
         Top             =   1560
         Width           =   1425
      End
      Begin VB.TextBox txtDays 
         Alignment       =   2  'Center
         BackColor       =   &H8000000F&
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
         Left            =   3900
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   1200
         Width           =   1035
      End
      Begin VB.TextBox txtFromDate 
         Alignment       =   2  'Center
         BackColor       =   &H80000016&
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
         Left            =   1350
         TabIndex        =   9
         Top             =   1200
         Width           =   1215
      End
      Begin VB.TextBox txtToDate 
         Alignment       =   2  'Center
         BackColor       =   &H80000016&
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
         Left            =   2610
         TabIndex        =   10
         Top             =   1200
         Width           =   1245
      End
      Begin VB.TextBox txtBalance 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Left            =   3900
         Locked          =   -1  'True
         TabIndex        =   34
         Top             =   450
         Width           =   1035
      End
      Begin VB.TextBox txtEnjoy 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Left            =   2880
         Locked          =   -1  'True
         TabIndex        =   32
         Top             =   450
         Width           =   1035
      End
      Begin VB.TextBox txtAllow 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Left            =   1860
         Locked          =   -1  'True
         TabIndex        =   30
         Top             =   450
         Width           =   1035
      End
      Begin VB.OptionButton optML 
         Caption         =   "Maternity"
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
         Left            =   120
         TabIndex        =   8
         Top             =   1470
         Width           =   1155
      End
      Begin VB.OptionButton optSL 
         Caption         =   "Medical"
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
         Left            =   120
         TabIndex        =   7
         Top             =   1170
         Width           =   945
      End
      Begin VB.OptionButton optCL 
         Caption         =   "Casual"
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
         Left            =   120
         TabIndex        =   6
         Top             =   870
         Width           =   855
      End
      Begin VB.OptionButton optEL 
         Caption         =   "Earned"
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
         Left            =   120
         TabIndex        =   5
         Top             =   570
         Width           =   915
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Day(s)"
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
         Left            =   3900
         TabIndex        =   38
         Top             =   840
         Width           =   1035
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "From Date"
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
         Left            =   1350
         TabIndex        =   37
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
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
         Height          =   315
         Left            =   2610
         TabIndex        =   36
         Top             =   840
         Width           =   1245
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Balance"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   3900
         TabIndex        =   35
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
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2880
         TabIndex        =   33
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
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1860
         TabIndex        =   31
         Top             =   210
         Width           =   1035
      End
   End
   Begin VB.TextBox txtJoinDate 
      BackColor       =   &H8000000F&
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
      Left            =   1740
      Locked          =   -1  'True
      TabIndex        =   16
      Top             =   2430
      Width           =   2145
   End
   Begin VB.TextBox txtDesig 
      BackColor       =   &H8000000F&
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
      Left            =   1740
      Locked          =   -1  'True
      TabIndex        =   15
      Top             =   2040
      Width           =   2145
   End
   Begin VB.TextBox txtEmpName 
      BackColor       =   &H8000000F&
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
      Left            =   1740
      Locked          =   -1  'True
      TabIndex        =   14
      Top             =   1650
      Width           =   3525
   End
   Begin VB.ComboBox cboEmpCode 
      BackColor       =   &H80000016&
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
      Left            =   1740
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1260
      Width           =   3525
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Save"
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
      Left            =   4050
      TabIndex        =   12
      Top             =   2190
      Width           =   1215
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
      Left            =   4050
      TabIndex        =   13
      Top             =   2640
      Width           =   1215
   End
   Begin VB.ComboBox cboDept 
      BackColor       =   &H80000016&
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
      Left            =   1740
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   3525
   End
   Begin VB.ComboBox cboSubDept 
      BackColor       =   &H80000016&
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
      Left            =   1740
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   870
      Width           =   3525
   End
   Begin VB.Label Label13 
      Caption         =   "Leave Period"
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
      Left            =   180
      TabIndex        =   44
      Top             =   90
      Width           =   1095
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
      Index           =   4
      Left            =   1500
      TabIndex        =   43
      Top             =   90
      Width           =   255
   End
   Begin VB.Label Label3 
      Caption         =   "Allowed Date"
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
      Left            =   180
      TabIndex        =   42
      Top             =   2820
      Width           =   1185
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
      Left            =   1500
      TabIndex        =   41
      Top             =   2820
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
      Index           =   8
      Left            =   1500
      TabIndex        =   28
      Top             =   2430
      Width           =   255
   End
   Begin VB.Label Label8 
      Caption         =   "Joining Date"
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
      Left            =   180
      TabIndex        =   27
      Top             =   2430
      Width           =   1095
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
      Index           =   7
      Left            =   1500
      TabIndex        =   26
      Top             =   2040
      Width           =   255
   End
   Begin VB.Label Label7 
      Caption         =   "Designation"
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
      Left            =   180
      TabIndex        =   25
      Top             =   2040
      Width           =   1095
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
      Index           =   6
      Left            =   1500
      TabIndex        =   24
      Top             =   1650
      Width           =   255
   End
   Begin VB.Label Label5 
      Caption         =   "Emp Name"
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
      Left            =   180
      TabIndex        =   23
      Top             =   1650
      Width           =   1095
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
      Left            =   1500
      TabIndex        =   22
      Top             =   1260
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Emp Code"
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
      Left            =   180
      TabIndex        =   21
      Top             =   1260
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
      Left            =   1500
      TabIndex        =   20
      Top             =   480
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
      Left            =   180
      TabIndex        =   19
      Top             =   480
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
      Left            =   180
      TabIndex        =   18
      Top             =   870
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
      Left            =   1500
      TabIndex        =   17
      Top             =   870
      Width           =   255
   End
End
Attribute VB_Name = "frmEmpLeaveEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim bytEL As Byte, bytCL As Byte, bytSL As Byte
Dim bytML As Byte, bytNP As Byte, bytNW As Byte
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboEmpCode_Click()
  If Len(cboEmpCode) = 0 Then Exit Sub
  Set R = New ADODB.Recordset
  StrRecord = "SELECT Name,JoiningDate,Designation FROM Employee_Information" _
            & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    txtEmpName.Text = R![Name]
    txtDesig.Text = R![Designation]
    txtJoinDate.Text = Format(R![JoiningDate], cnstDtFrmtI)
    txtAllowDate.Text = Format(DateAdd("M", 6, CDate(txtJoinDate.Text)), cnstDtFrmtI)
  End If
  R.Close
  Set R = Nothing
  optEL.Value = True
End Sub
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
End Sub
Private Sub cboSubDept_LostFocus()
  If Len(cboSubDept) = 0 Then Exit Sub
  cboEmpCode.Clear
  Screen.MousePointer = vbHourglass
  Set R = New ADODB.Recordset
  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0));"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      cboEmpCode.AddItem R![EmployeeCode]
      R.MoveNext
    Loop
  End If
  R.Close
  Screen.MousePointer = vbDefault
  Set R = Nothing
End Sub
Private Sub chkHalfDay_Click()
  If chkHalfDay.Value = 1 Then
    txtToDate.Text = txtFromDate.Text
    txtDays.Text = "1"
  End If
End Sub
Private Sub cmdClose_Click()
If cmdClose.Caption = "&Close" Then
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

If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

strFrDate = "#" + Format(txtFromDate.Text, cnstDtFrmtI) + "#"
strFrMonth = UCase(Format(CDate(txtFromDate.Text), "MMMM"))
strToMonth = UCase(Format(CDate(txtToDate.Text), "MMMM"))
strYear = Format(CDate(txtFromDate.Text), "YYYY")

Screen.MousePointer = vbHourglass
Set R = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strFrMonth & "') AND ([Year]='" & strYear & "')" _
          & " AND (ComID=" & CompanyID & ")) GROUP BY EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Leave already adjusted with Salary", vbInformation, cnstMsgInfo
  Screen.MousePointer = vbDefault
  'Exit Sub
End If
R.Close

StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strToMonth & "') AND ([Year]='" & strYear & "')" _
          & " AND (ComID=" & CompanyID & ")) GROUP BY EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Leave already adjusted with Salary", vbInformation, cnstMsgInfo
  Screen.MousePointer = vbDefault
  'Exit Sub
End If
R.Close
Screen.MousePointer = vbDefault

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

MainComm.CommandText = "DELETE * FROM Emp_Leave_Entry WHERE ((EmpCode='" & cboEmpCode.Text & "') And (ComID=" & CompanyID & ") And (FrDate=" & strFrDate & "));"
MainComm.Execute

AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  AttenDBConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

txtFromDate.Text = ""
txtToDate.Text = ""
txtDays.Text = ""
chkHalfDay.Value = 0
optEL.Value = True

Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdSave_Click()

Dim strLDate As String, strLType As String * 2, boHalfDay As Boolean, intSalPerID As Integer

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
If Len(txtDays) <> 0 And CInt(txtDays.Text) <= 0 Then
  MsgBox "Invalid Leave Day", vbInformation, cnstMsgInfo
  Exit Sub
End If
If CInt(txtDays.Text) > CInt(txtBalance.Text) And optNP.Value = False And optNW.Value = False Then
  MsgBox "Leave Day not excess than Balance Day", vbInformation, cnstMsgInfo
  Exit Sub
End If
If Year(CDate(txtFromDate.Text)) <> Year(CDate(txtToDate.Text)) Then
  MsgBox "Invalid Year", vbInformation, cnstMsgInfo
  Exit Sub
End If
If optNP.Value = False And optNW.Value = False And CDate(txtFromDate.Text) <= CDate(txtAllowDate.Text) Then
  MsgBox "Leave not allowed", vbInformation, cnstMsgInfo
  txtFromDate.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

boHalfDay = False
strLDate = "#" & Format(txtFromDate.Text, cnstDtFrmtI) & "#"

Screen.MousePointer = vbHourglass
Set R = New ADODB.Recordset
For intI = 1 To CByte(txtDays.Text)
  StrRecord = "SELECT LType From Emp_Leave_Entry Where ((EmpCode='" & cboEmpCode.Text & "') And (ComID=" & CompanyID & ")" _
            & " And (" & strLDate & " Between [Emp_Leave_Entry]![FrDate] And [Emp_Leave_Entry]![ToDate]));"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    boHalfDay = True
    Exit For
  End If
  R.Close
  strLDate = "#" & Format(DateAdd("d", intI, CDate(txtFromDate.Text)), cnstDtFrmtI) & "#"
Next intI
If boHalfDay = True Then
  MsgBox "Leave already adjusted (Date: " & strLDate & ")", vbInformation, cnstMsgInfo
  Screen.MousePointer = vbDefault
  Exit Sub
End If
Screen.MousePointer = vbDefault

StrRecord = "SELECT SalPerID From new_Sal_Period WHERE SalPeriod='" & cboPeriod.Text & "';"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then intSalPerID = R![SalPerID]
R.Close

If optNP.Value = True Then
  strLType = "NP"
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
End If
If chkHalfDay.Value = 1 Then boHalfDay = True Else boHalfDay = False

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

MainComm.CommandText = "INSERT INTO Emp_Leave_Entry(ComID,EmpCode,LType,LDays,FrDate,ToDate,DayHalf,SalPerID)VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & strLType & "'," _
      & " " & CByte(txtDays.Text) & ",'" & Format(txtFromDate.Text, cnstDtFrmtI) & "','" & Format(txtToDate.Text, cnstDtFrmtI) & "'," & boHalfDay & "," & intSalPerID & ");"
MainComm.Execute

AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  AttenDBConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

txtFromDate.Text = ""
txtToDate.Text = ""
txtDays.Text = ""
chkHalfDay.Value = 0
optEL_Click
cboEmpCode.SetFocus
Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Employee Leave Entry"
  DeptName cboDept
  
  ConnectAttendanceDB
  If boValidConn = False Then
    MsgBox "File/Path not found. Please check all the Connections", vbCritical, cnstMsgInfo
    Exit Sub
  End If
  
  Set R = New ADODB.Recordset
  StrRecord = "SELECT SalPeriod FROM new_Sal_Period;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      cboPeriod.AddItem R![SalPeriod]
      R.MoveNext
    Loop
  End If
  R.Close
  
  bytEL = 0
  bytCL = 0
  bytSL = 0
  bytML = 0
  bytNP = 0
  bytNW = 0
  StrRecord = "SELECT EmpEL,EmpCL,EmpSL,EmpML FROM Emp_Shift_Entry GROUP BY EmpEL,EmpCL,EmpSL,EmpML;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    bytEL = R![EmpEL]
    bytCL = R![EmpCL]
    bytSL = R![EmpSL]
    bytML = R![EmpML]
  End If
  R.Close
  Set R = Nothing
 End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  If boValidConn = True Then
    AttenDBConn.Close
    Set AttenDBConn = Nothing
    boValidConn = False
  End If
  Set frmEmpLeaveEntry = Nothing
End Sub
Private Sub optCL_Click()
  optEL_Click
End Sub
Private Sub optEL_Click()
  txtEnjoy.Text = "0"
  txtFromDate.Text = ""
  txtToDate.Text = ""
  txtDays.Text = ""
  cmdClose.Caption = "&Close"
  
  Dim strLType As String
  
  If optNP.Value = True Then
    txtAllow.Text = bytNP
    strLType = "NP"
  ElseIf optEL.Value = True Then
    txtAllow.Text = bytEL
    strLType = "EL"
  ElseIf optCL.Value = True Then
    txtAllow.Text = bytCL
    strLType = "CL"
  ElseIf optSL.Value = True Then
    txtAllow.Text = bytSL
    strLType = "SL"
  ElseIf optML.Value = True Then
    txtAllow.Text = bytML
    strLType = "ML"
  ElseIf optNW.Value = True Then
    txtAllow.Text = bytNW
    strLType = "NW"
  Else
    txtAllow.Text = "0"
    strLType = ""
  End If
  
  Set R1 = New ADODB.Recordset
  StrRecord = "SELECT Sum(Emp_Leave_Entry.LDays) AS TLDays FROM Emp_Leave_Entry INNER JOIN new_Sal_Period ON Emp_Leave_Entry.SalPerID = new_Sal_Period.SalPerID" _
            & " WHERE (((Emp_Leave_Entry.EmpCode)='" & cboEmpCode.Text & "') AND ((Emp_Leave_Entry.LType)='" & strLType & "')" _
            & " AND ((Emp_Leave_Entry.ComID)=" & CompanyID & ") AND ((new_Sal_Period.SalPeriod)='" & cboPeriod.Text & "'));"
  R1.Open StrRecord, AttenDBConn, adOpenStatic
  If R1.RecordCount > 0 And Not IsNull(R1![TLDays]) Then txtEnjoy.Text = R1![TLDays]
  R1.Close
  Set R1 = Nothing
  If optNP.Value = True Or optNW.Value = True Then
    txtBalance.Text = "0"
  Else
    txtBalance.Text = CByte(txtAllow.Text) - CByte(txtEnjoy.Text)
  End If
End Sub
Private Sub optML_Click()
  optEL_Click
End Sub
Private Sub optNP_Click()
  optEL_Click
End Sub
Private Sub optNW_Click()
  optEL_Click
End Sub
Private Sub optSL_Click()
  optEL_Click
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
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFromDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtFromDate_LostFocus()
  If Len(txtFromDate) = 0 Then Exit Sub
  txtFromDate.Text = FormatDate(txtFromDate)
  If ValidDate = False Then Exit Sub
  
  Dim strFrDate As String
  strFrDate = "#" + Format(txtFromDate.Text, cnstDtFrmtI) + "#"
  
  Set R = New ADODB.Recordset
  StrRecord = "SELECT LType,LDays,ToDate,DayHalf From Emp_Leave_Entry Where ((EmpCode='" & cboEmpCode.Text & "') And (ComID=" & CompanyID & ") And (FrDate=" & strFrDate & "));"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    If R![LType] = "EL" Then optEL.Value = True
    If R![LType] = "CL" Then optCL.Value = True
    If R![LType] = "SL" Then optSL.Value = True
    If R![LType] = "ML" Then optML.Value = True
    If R![LType] = "NW" Then optNW.Value = True
    txtDays.Text = R![LDays]
    txtToDate.Text = Format(R![ToDate], cnstDtFrmtI)
    If R![DayHalf] = True Then chkHalfDay.Value = 1
    cmdClose.Caption = "&Delete"
  Else
    txtDays.Text = ""
    cmdClose.Caption = "&Close"
  End If
  R.Close
  Set R = Nothing
End Sub
Private Sub txtJoinDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtToDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtToDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtToDate_LostFocus()
  If Len(txtToDate) = 0 Then Exit Sub
  txtToDate.Text = FormatDate(txtToDate)
  If chkHalfDay.Value = 1 Then txtToDate.Text = txtFromDate.Text
  On Error Resume Next
  txtDays.Text = CInt(DateDiff("D", CDate(txtFromDate.Text), CDate(txtToDate.Text)) + 1)
End Sub
