VERSION 5.00
Begin VB.Form frmRptEmpLeaveReg 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8138
   ClientLeft      =   2964
   ClientTop       =   2509
   ClientWidth     =   5434
   ControlBox      =   0   'False
   Icon            =   "frmRptEmpLeaveReg.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8138
   ScaleWidth      =   5434
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox ChkELMinus 
      Caption         =   "MinusEL"
      ForeColor       =   &H00800080&
      Height          =   210
      Left            =   2520
      TabIndex        =   41
      Top             =   6840
      Width           =   1215
   End
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
      Caption         =   "&P"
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
      Left            =   -360
      TabIndex        =   40
      Top             =   3000
      Width           =   315
   End
   Begin VB.CheckBox chkLeft 
      Caption         =   "Show Left Employee"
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
      Height          =   405
      Left            =   4140
      TabIndex        =   39
      Top             =   3390
      Width           =   1065
   End
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   810
      TabIndex        =   38
      Top             =   6450
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CheckBox chkAllLV 
      Caption         =   "Month wise Register"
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
      Height          =   405
      Left            =   4140
      TabIndex        =   37
      Top             =   5100
      Width           =   1125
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
      Left            =   150
      TabIndex        =   36
      Tag             =   "W"
      Top             =   1110
      Width           =   5055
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
         Left            =   390
         TabIndex        =   0
         Top             =   210
         Value           =   -1  'True
         Width           =   1065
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
         Left            =   2670
         TabIndex        =   2
         Top             =   210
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
         Left            =   3870
         TabIndex        =   3
         Top             =   210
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
         Top             =   210
         Width           =   945
      End
   End
   Begin VB.CommandButton cmdSummary 
      BackColor       =   &H00C0C000&
      Caption         =   "Summary"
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
      Left            =   4140
      TabIndex        =   35
      Top             =   4230
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton cmdELAmount 
      BackColor       =   &H00C0C000&
      Caption         =   "EL Amount"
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
      Left            =   4140
      TabIndex        =   34
      Top             =   3840
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CheckBox chkPrev 
      Caption         =   "Preview from EL Table"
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
      Left            =   240
      TabIndex        =   33
      Top             =   6900
      UseMaskColor    =   -1  'True
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.CommandButton cmdELSave 
      BackColor       =   &H00C0C000&
      Caption         =   "Save EL"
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
      Left            =   3240
      TabIndex        =   32
      Top             =   7440
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtYear 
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
      MaxLength       =   4
      TabIndex        =   4
      Top             =   1740
      Width           =   885
   End
   Begin VB.ComboBox cboMonth 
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
      Left            =   2550
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1740
      Width           =   2655
   End
   Begin VB.CheckBox chkEL 
      Caption         =   "Show EL Summary"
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
      Height          =   405
      Left            =   4140
      TabIndex        =   29
      Top             =   4620
      Width           =   1065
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2160
      Width           =   3615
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
      TabIndex        =   9
      Top             =   3420
      Width           =   2385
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
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   3840
      Width           =   2385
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
      Height          =   1482
      ItemData        =   "frmRptEmpLeaveReg.frx":000C
      Left            =   210
      List            =   "frmRptEmpLeaveReg.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   21
      Top             =   4680
      Width           =   3795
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
      TabIndex        =   15
      Top             =   4290
      Width           =   1095
   End
   Begin VB.CommandButton cmdRemove 
      BackColor       =   &H00C0C000&
      Caption         =   "&Remove"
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
      Left            =   1380
      TabIndex        =   14
      Top             =   4290
      Width           =   1035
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
      Left            =   2820
      TabIndex        =   11
      Top             =   4290
      Width           =   1185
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
      TabIndex        =   20
      Top             =   6450
      Width           =   1035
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
      Left            =   840
      TabIndex        =   12
      Top             =   7440
      Width           =   1095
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
      Left            =   2040
      TabIndex        =   13
      Top             =   7440
      Width           =   1095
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
      TabIndex        =   7
      Top             =   2580
      Width           =   3615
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
      TabIndex        =   8
      Top             =   3000
      Width           =   3615
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   44
      Top             =   7200
      Width           =   5535
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Employee Leave Register"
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
      Left            =   90
      TabIndex        =   43
      Top             =   240
      Width           =   3705
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   42
      Top             =   0
      Width           =   5535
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
      Left            =   1350
      TabIndex        =   31
      Top             =   1740
      Width           =   255
   End
   Begin VB.Label Label3 
      Caption         =   "Salary Month"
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
      TabIndex        =   30
      Top             =   1740
      Width           =   1155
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
      TabIndex        =   28
      Top             =   2160
      Width           =   255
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
      Left            =   210
      TabIndex        =   27
      Top             =   2160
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
      Left            =   1350
      TabIndex        =   26
      Top             =   3420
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
      TabIndex        =   25
      Top             =   3420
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
      Index           =   2
      Left            =   1350
      TabIndex        =   24
      Top             =   3840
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
      TabIndex        =   23
      Top             =   3840
      Width           =   435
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
      TabIndex        =   22
      Top             =   6480
      Width           =   615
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
      TabIndex        =   19
      Top             =   2580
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
      Left            =   210
      TabIndex        =   18
      Top             =   2580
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
      Left            =   210
      TabIndex        =   17
      Top             =   3000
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
      Left            =   1350
      TabIndex        =   16
      Top             =   3000
      Width           =   255
   End
End
Attribute VB_Name = "frmRptEmpLeaveReg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DaysInMonth As Integer
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report

Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    SubDeptName cboSubDept, cboDept
End Sub

Private Sub cboEmpCode_Click()
    If Len(cboEmpCode) = 0 Then Exit Sub
    cboToCode.Text = cboEmpCode.Text
End Sub

Private Sub cboMonth_Click()
    cboMonth.Tag = "0"
    If Len(cboMonth) = 0 Then Exit Sub
    Set r = New ADODB.Recordset
    StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & cboMonth.Text & "' GROUP BY SLNo;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then cboMonth.Tag = r![SLNO]
    r.Close
    
    DaysInMonth = fncTotalDay(cboMonth.Tag, txtYear.Text)
    Set r = Nothing
End Sub

Private Sub cboPeriod_Click()
    If Len(cboPeriod) = 0 Then Exit Sub
    cboPeriod.Tag = "0"
    Set r = New ADODB.Recordset
    StrRecord = "SELECT SalPerID From new_Sal_Period WHERE SalPeriod='" & cboPeriod.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then cboPeriod.Tag = r![SalPerID]
    r.Close
    Set r = Nothing
End Sub

Private Sub cboSubDept_Click()
    If Len(cboSubDept) = 0 Then Exit Sub
    
    cboEmpCode.Clear
    cboToCode.Clear
    
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    If chkLeft.Value = 1 Then
        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeft = 1) AND (WStatus = '" & FrameCategory.Tag & "'));"
    Else
        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
    End If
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

Private Sub cmdAdd_Click()
    Dim strStatus As String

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
        & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus='" & FrameCategory.Tag & "'))" _
        & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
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

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdELAmount_Click()
    Dim bytFiveH As Byte, bytOneH As Byte, bytFifty As Byte, bytTwenty As Byte
    Dim bytTen As Byte, bytFive As Byte, bytTwo As Byte, bytOne As Byte
    Dim curGross As Currency, curELPay As Currency, strStatus As String

    If Len(txtYear) = 0 Then
        MsgBox "Enter Year", vbInformation, cnstMsgInfo
        txtYear.SetFocus
    Exit Sub
    End If

    If Len(cboMonth) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonth.SetFocus
    Exit Sub
    End If

    If Len(cboDept) = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If

''  If Len(cboSubDept) = 0 Then
''      MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
''      cboSubDept.SetFocus
''  Exit Sub
''  End If

    If optWorker.Value = True Then
        strStatus = "W"
    ElseIf optStaff.Value = True Then
        strStatus = "F"
    ElseIf optJrMgt.Value = True Then
        strStatus = "J"
    ElseIf optSrMgt.Value = True Then
        strStatus = "S"
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register;"
        MainComm.Execute
    
        If lstEmpCode.ListCount > 0 Then
            lstEmpCode.ListIndex = -1
            
            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDue,ELDays,DeptName,SubDept) SELECT ComID,EmpCode, TotalEL, ELEnjoy + AbsentDeduct,DeptName,SubDept" _
                    & " FROM Emp_EL_Balance_Day WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & lstEmpCode.Text & "') AND (ELYear=" & txtYear.Text & ") AND (Wstatus = '" & strStatus & "'));"
                MainComm.Execute
            Next intI
            lstEmpCode.ListIndex = -1
        ElseIf Len(cboSubDept) = 0 Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDue,ELDays,DeptName,SubDept) SELECT ComID,EmpCode,TotalEL,ELEnjoy + AbsentDeduct,DeptName,SubDept" _
                & " FROM Emp_EL_Balance_Day WHERE ((ComID=" & CompanyID & ") AND (ELYear=" & txtYear.Text & ") AND (DeptName ='" & cboDept.Text & "') AND (Wstatus = '" & strStatus & "'));"
            MainComm.Execute
        Else
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDue,ELDays,DeptName,SubDept) SELECT ComID,EmpCode,TotalEL,ELEnjoy + AbsentDeduct,DeptName,SubDept" _
                & " FROM Emp_EL_Balance_Day WHERE ((ComID=" & CompanyID & ") AND (ELYear=" & txtYear.Text & ") AND (DeptName ='" & cboDept.Text & "') AND (SubDept = '" & cboSubDept.Text & "') AND (Wstatus = '" & strStatus & "'));"
            MainComm.Execute
        End If
    
        MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Leave_Register FROM Temp_Leave_Register INNER JOIN Employee_Information ON Temp_Leave_Register.ComID = Employee_Information.ComID" _
            & " AND Temp_Leave_Register.EmpCode = Employee_Information.EmployeeCode WHERE Employee_Information.WStatus <> '" & strStatus & "';"
        MainComm.Execute
    
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.EmpName = Employee_Information.Name,Temp_Leave_Register.EmpDesig = Employee_Information.Designation," _
            & " Temp_Leave_Register.JoinDate = Employee_Information.JoiningDate FROM Employee_Information WHERE Temp_Leave_Register.EmpCode = Employee_Information.EmployeeCode AND Temp_Leave_Register.ComID = Employee_Information.ComID;"
        MainComm.Execute
    
        MainComm.CommandText = "SET NOCOUNT ON DELETE Emp_EL_Payment FROM Emp_EL_Payment INNER JOIN Temp_Leave_Register ON Emp_EL_Payment.EmpCode = Temp_Leave_Register.EmpCode" _
            & " AND Emp_EL_Payment.ComID = Temp_Leave_Register.ComID WHERE (Emp_EL_Payment.Year = " & txtYear.Text & ") AND (Emp_EL_Payment.Month = '" & cboMonth.Text & "');"
        MainComm.Execute
    
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_EL_Payment(ComID,[Year],[Month],EmpCode,Dept,SubDept,EmpName,Designation,DateOfJoining,ELDay,Paid,HeldUp,OtherAdd,GrossSalary) SELECT ComID," & txtYear.Text & " AS ELYear," _
            & " '" & cboMonth.Text & "' AS ELMonth,EmpCode,DeptName,SubDept,EmpName,EmpDesig,JoinDate,([ELDue]-[ELDays]) AS ELDay,0 AS Paid,0 AS HeldUp,1 AS OtherAdd,0 AS Gross FROM Temp_Leave_Register WHERE ([ELDue]-[ELDays]) > 0;"
        MainComm.Execute
    
    '=== IF WORKER OR STAFF THEN (GrossSalary = Basic) ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_EL_Payment SET Emp_EL_Payment.GrossSalary = Salary_And_Wages.Basic, Emp_EL_Payment.Wstatus = Salary_And_Wages.Wstatus, Emp_EL_Payment.EmpType = Salary_And_Wages.Wstatus FROM Salary_And_Wages INNER JOIN Emp_EL_Payment ON Salary_And_Wages.EmployeeCode = Emp_EL_Payment.EmpCode" _
            & " AND Salary_And_Wages.ComID = Emp_EL_Payment.ComID WHERE (Salary_And_Wages.Year = '" & CStr(CInt(txtYear.Text) + 1) & "') AND (Salary_And_Wages.Month = 'DECEMBER') AND (Emp_EL_Payment.OtherAdd = 1) AND (Emp_EL_Payment.GrossSalary = 0);"
        MainComm.Execute
    
    '=== IF JR MGT. THEN (GrossSalary = RatePay) ==='
    ''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_EL_Payment SET Emp_EL_Payment.GrossSalary = Salary_And_Wages.RatePay, Emp_EL_Payment.Wstatus = Salary_And_Wages.Wstatus, Emp_EL_Payment.EmpType = Salary_And_Wages.Wstatus FROM Salary_And_Wages INNER JOIN Emp_EL_Payment ON Salary_And_Wages.EmployeeCode = Emp_EL_Payment.EmpCode" _
    ''        & " AND Salary_And_Wages.ComID = Emp_EL_Payment.ComID WHERE (Salary_And_Wages.Year = '" & CStr(CInt(txtYear.Text) + 1) & "') AND (Salary_And_Wages.Month = 'DECEMBER') AND (Emp_EL_Payment.OtherAdd = 1) AND (Emp_EL_Payment.GrossSalary = 0);"
    ''    MainComm.Execute
    
    
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_EL_Payment SET Emp_EL_Payment.GrossSalary = Salary_And_Wages.Basic FROM Salary_And_Wages INNER JOIN Emp_EL_Payment ON Salary_And_Wages.EmployeeCode = Emp_EL_Payment.EmpCode" _
            & " AND Salary_And_Wages.ComID = Emp_EL_Payment.ComID WHERE (Salary_And_Wages.Year = '" & CStr(CInt(txtYear.Text) + 1) & "') AND (Salary_And_Wages.Month = 'NOVEMBER') AND (Emp_EL_Payment.OtherAdd = 1) AND (Emp_EL_Payment.GrossSalary = 0);"
        MainComm.Execute
    
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_EL_Payment SET Emp_EL_Payment.GrossSalary = Salary_And_Wages.Basic FROM Salary_And_Wages INNER JOIN Emp_EL_Payment ON Salary_And_Wages.EmployeeCode = Emp_EL_Payment.EmpCode" _
            & " AND Salary_And_Wages.ComID = Emp_EL_Payment.ComID WHERE (Salary_And_Wages.Year = '" & CStr(CInt(txtYear.Text) + 1) & "') AND (Salary_And_Wages.Month = 'OCTOBER') AND (Emp_EL_Payment.OtherAdd = 1) AND (Emp_EL_Payment.GrossSalary = 0);"
        MainComm.Execute
    
        StrRecord = "SELECT EmpCode,GrossSalary,ELDay FROM Emp_EL_Payment WHERE OtherAdd = 1;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                curGross = 0
                curGross = CInt(r![GrossSalary])
                curELPay = CInt(CSng(curGross / 30) * r![ELDay]) '(STAFF, JR MGT.)
                ''curELPay = CInt(CSng(curGross / 26) * r![ELDay]) '(WORKER)
                NoteCountingMat CDbl(curELPay), bytFiveH, bytOneH, bytFifty, bytTwenty, bytTen, bytFive, bytTwo, bytOne
    
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_EL_Payment SET ELAmount=" & curELPay & ",OtherAdd=0,OtherDeduct=0,NetAmount=" & curELPay & ",OneT=" & bytOneT & ",FiveH=" & bytFiveH & ",OneH=" & bytOneH & "," _
                    & " Fifty=" & bytFifty & ",Twenty=" & bytTwenty & ",Ten=" & bytTen & ",Five=" & bytFive & ",Two=" & bytTwo & ",One=" & bytOne & " WHERE (EmpCode='" & r![empcode] & "') AND (OtherAdd = 1);"
                MainComm.Execute
            r.MoveNext
            Loop
        End If
        r.Close
    MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
    MsgBox Err.Description, vbCritical, cnstMsgErDB
    MainConn.RollbackTrans
    Screen.MousePointer = vbDefault
    Err.Number = 0
Exit Sub
End If

MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub

Private Sub cmdELSave_Click()
    Dim strELDate1 As String, strELDate2 As String, intDay As Integer
    
    If Len(txtYear) = 0 Then
        MsgBox "Enter Year", vbInformation, cnstMsgInfo
        txtYear.SetFocus
    Exit Sub
    End If
    
    If Len(cboMonth) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonth.SetFocus
    Exit Sub
    End If
    
    If Len(cboPeriod) = 0 Then
        MsgBox "Select Leave Period", vbInformation, cnstMsgInfo
        cboPeriod.SetFocus
    Exit Sub
    End If

    If Len(cboDept) = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If

''''strELDate1 = CStr(CInt(cboPeriod.Text) - 1)

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register;"
        MainComm.Execute

        If lstEmpCode.ListCount > 0 Then
            lstEmpCode.ListIndex = -1
            
            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1

''''            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_EL_Balance_Day WHERE ((ComID = " & CompanyID & ") AND (ELYear = " & strELDate1 & ") AND (EmpCode = '" & lstEmpCode.Text & "'));"
''''            MainComm.Execute

                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,FrDate,ToDate,DayHalf,ELDue) SELECT ComID,EmployeeCode,LDays,FrDate,ToDate,DayHalf,0 AS ELDue FROM View_Leave_Register" _
                    & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & lstEmpCode.Text & "') AND (LType='EL') AND (SalPeriod='" & cboPeriod.Text & "'));"
                MainComm.Execute

                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,DayHalf,ELDue,DeptName,SubDept) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode,0 AS ELDays,'0' AS DayHalf," _
                    & " 0 AS ELDue,Employee_Information.Department,Employee_Information.Section FROM Temp_Leave_Register RIGHT OUTER JOIN Employee_Information ON Temp_Leave_Register.EmpCode = Employee_Information.EmployeeCode" _
                    & " AND Temp_Leave_Register.ComID = Employee_Information.ComID WHERE (Employee_Information.ComID = " & CompanyID & ") AND (Employee_Information.EmployeeCode = '" & lstEmpCode.Text & "') AND (Temp_Leave_Register.EmpCode IS NULL);"
                MainComm.Execute
            Next intI
            lstEmpCode.ListIndex = -1
        ElseIf Len(cboSubDept) = 0 Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " Emp_Leave_Entry.LDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry" _
                & " INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ")" _
                & " AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "') AND (Salary_And_Wages.Year = '" & txtYear.Text & "')" _
                & " AND (Emp_Leave_Entry.LType= 'EL') AND (Emp_Leave_Entry.SalPerID=" & cboPeriod.Tag & ");"
            MainComm.Execute
  
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,DayHalf,ELDue,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode,0 AS ELDays," _
                & " '0' AS DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Salary_And_Wages LEFT OUTER JOIN Temp_Leave_Register ON Salary_And_Wages.ComID = Temp_Leave_Register.ComID" _
                & " AND Salary_And_Wages.EmployeeCode = Temp_Leave_Register.EmpCode WHERE (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                & " AND (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Temp_Leave_Register.EmpCode IS NULL);"
            MainComm.Execute
        Else
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " Emp_Leave_Entry.LDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry" _
                & " INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ")" _
                & " AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                & " AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'EL') AND (Emp_Leave_Entry.SalPerID=" & cboPeriod.Tag & ");"
            MainComm.Execute
  
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,DayHalf,ELDue,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode,0 AS ELDays," _
                & " '0' AS DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Salary_And_Wages LEFT OUTER JOIN Temp_Leave_Register ON Salary_And_Wages.ComID = Temp_Leave_Register.ComID" _
                & " AND Salary_And_Wages.EmployeeCode = Temp_Leave_Register.EmpCode WHERE (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                & " AND (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "') AND (Temp_Leave_Register.EmpCode IS NULL);"
            MainComm.Execute
        End If

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDays=0.5 WHERE ELDays=1 AND DayHalf='1';"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.JoinDate = Employee_Information.JoiningDate,Temp_Leave_Register.DeptName = Employee_Information.Department," _
            & " Temp_Leave_Register.SubDept = Employee_Information.Section,Temp_Leave_Register.ELAvail = Employee_Information.EmpLVID FROM Employee_Information INNER JOIN Temp_Leave_Register" _
            & " ON Employee_Information.EmployeeCode = Temp_Leave_Register.EmpCode AND Employee_Information.ComID = Temp_Leave_Register.ComID;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.ELAvail = Emp_General_Leave.EmpEL FROM Emp_General_Leave INNER JOIN Temp_Leave_Register ON Emp_General_Leave.EmpLVID = Temp_Leave_Register.ELAvail;"
        MainComm.Execute

        strELDate1 = CStr(CInt(cboPeriod.Text) - 1)
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDue = [ELAvail] WHERE DatePart(YYYY,Temp_Leave_Register.JoinDate) < '" & strELDate1 & "';"
        MainComm.Execute

        strELDate2 = Format("01-01-" & cboPeriod.Text, cnstDtFrmtI)
        StrRecord = "SELECT EmpCode,JoinDate,ELAvail FROM Temp_Leave_Register WHERE DatePart(YYYY,Temp_Leave_Register.JoinDate) ='" & strELDate1 & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                intDay = DateDiff("D", Format(r![Joindate], cnstDtFrmtI), strELDate2)
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET DayHalf='" & intDay & "',ELDue=" & CInt((r![ELAvail] * intDay) / 365) & " WHERE EmpCode='" & r![empcode] & "';"
                MainComm.Execute
            r.MoveNext
            Loop
        End If
        r.Close

        strELDate2 = Format("09-DEC-" & CInt(cboPeriod.Text) - 1, cnstDtFrmtQ)
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDue = 0 WHERE ((JoinDate > '" & strELDate2 & "') AND (ELDue > 0));"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,JoinDate,ELDays,ELDue,DeptName,SubDept,SubHeader) SELECT ComID,EmpCode,JoinDate," _
            & " Sum(ELDays) AS TEnjoy,ELDue,DeptName,SubDept,'N' AS NewR FROM Temp_Leave_Register GROUP BY ComID,EmpCode,JoinDate,ELDue,DeptName,SubDept,SubHeader;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register WHERE SubHeader IS NULL;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register WHERE ELDue < 1;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Leave_Register FROM Emp_EL_Balance_Day INNER JOIN Temp_Leave_Register ON Emp_EL_Balance_Day.EmpCode = Temp_Leave_Register.EmpCode" _
            & " AND Emp_EL_Balance_Day.ComID = Temp_Leave_Register.ComID WHERE (Emp_EL_Balance_Day.ELYear = " & strELDate1 & ");"
        MainComm.Execute

''      MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_EL_Balance_Day WHERE ((ComID = " & CompanyID & ") AND (ELYear = " & strELDate1 & ")" _
''          & " AND (DeptName = '" & cboDept.Text & "') AND (SubDept = '" & cboSubDept.Text & "'));"
''      MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_EL_Balance_Day(ComID,ELYear,EmpCode,TotalEL,ELEnjoy,DeptName,SubDept)" _
            & " SELECT ComID," & strELDate1 & " AS ELYear,EmpCode,ELDue,ELDays,DeptName,SubDept FROM Temp_Leave_Register;"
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

    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub cmdPrint_Click()
    If optWorker.Value = True Then
        strStatus = "W"
    ElseIf optStaff.Value = True Then
        strStatus = "F"
    ElseIf optJrMgt.Value = True Then
        strStatus = "J"
    ElseIf optSrMgt.Value = True Then
        strStatus = "S"
    End If
    Dim strELDate1 As String, strELDate2 As String, intDay As Integer

    If Len(cboPeriod) = 0 Then
        MsgBox "Select Leave Period", vbInformation, cnstMsgInfo
        cboPeriod.SetFocus
        Exit Sub
    End If
    If Len(cboDept) = 0 And chkAllLV.Value = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
        Exit Sub
    End If
    If chkEL.Value = 1 Or chkAllLV.Value = 1 Then
        If Len(txtYear) = 0 Then
            MsgBox "Enter Year", vbInformation, cnstMsgInfo
            txtYear.SetFocus
            Exit Sub
        End If
        If Len(cboMonth) = 0 Then
            MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
            cboMonth.SetFocus
            Exit Sub
        End If
    End If
    Set r = New ADODB.Recordset
   
    If chkAllLV.Value = 1 Then
        StrRecord = "SELECT prMonth From Daily_Process_Status Where ((prYear=" & txtYear.Text & ")" _
            & " And (ComID=" & CompanyID & ") And (Status Is Null)) GROUP BY prMonth HAVING prMonth=" & cboMonth.Tag & ";"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Daily Process Status is Empty", vbInformation, cnstMsgInfo
        Exit Sub
        End If
        r.Close
        
        StrRecord = "SELECT Min(prDate) AS FirstDt From Daily_Process_Status GROUP BY prMonth,prYear" _
            & " HAVING ((prMonth=" & cboMonth.Tag & ") AND (prYear=" & txtYear.Text & "));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then strELDate1 = Format(r![FirstDt], cnstDtFrmtQ)
        r.Close
  
        StrRecord = "SELECT Max(prDate) AS LastDt From Daily_Process_Status GROUP BY prMonth,prYear" _
            & " HAVING ((prMonth=" & cboMonth.Tag & ") AND (prYear=" & txtYear.Text & "));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then strELDate2 = Format(r![LastDt], cnstDtFrmtQ)
        r.Close
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register_New;"
        MainComm.Execute
       
        
        If lstEmpCode.ListCount > 0 Then
            lstEmpCode.ListIndex = -1
            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    

                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,Remarks) SELECT ComID,EmployeeCode,LDays,0 AS CLDays,0 AS SLDays,FrDate,ToDate," _
                    & " DayHalf,0 AS ELDue,Remarks FROM View_Leave_Register WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & lstEmpCode.Text & "') AND (LType='EL') AND (SalPeriod='" & cboPeriod.Text & "'));"
                MainComm.Execute

                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,Remarks) SELECT ComID,EmployeeCode,0 AS ELDays,LDays,0 AS SLDays,FrDate,ToDate," _
                    & " DayHalf,0 AS ELDue,Remarks FROM View_Leave_Register WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & lstEmpCode.Text & "') AND (LType='CL') AND (SalPeriod='" & cboPeriod.Text & "'));"
                MainComm.Execute

                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,Remarks) SELECT ComID,EmployeeCode,0 AS ELDays,0 AS CLDays,LDays,FrDate,ToDate," _
                    & " DayHalf,0 AS ELDue,Remarks FROM View_Leave_Register WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & lstEmpCode.Text & "') AND (LType='SL') AND (SalPeriod='" & cboPeriod.Text & "'));"
                MainComm.Execute
    
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,DayHalf,ELDue,DeptName,SubDept) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode," _
                    & " 0 AS ELDays,0 AS CLDays,0 AS SLDays,'0' AS DayHalf,0 AS ELDue,Employee_Information.Department,Employee_Information.Section FROM Temp_Leave_Register RIGHT OUTER JOIN Employee_Information" _
                    & " ON Temp_Leave_Register.EmpCode = Employee_Information.EmployeeCode AND Temp_Leave_Register.ComID = Employee_Information.ComID WHERE (Employee_Information.ComID = " & CompanyID & ")" _
                    & " AND (Employee_Information.EmployeeCode = '" & lstEmpCode.Text & "') AND (Temp_Leave_Register.EmpCode IS NULL);"
                MainComm.Execute
            Next intI
            lstEmpCode.ListIndex = -1
        ElseIf Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
            If chkAllLV.Value = 1 Then
            Else
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept,Remarks) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                    & " Emp_Leave_Entry.LDays,0 AS CLDays,0 AS SLDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Emp_Leave_Entry.Remarks FROM Emp_Leave_Entry" _
                    & " INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "')" _
                    & " AND (Salary_And_Wages.Month = '" & cboMonth.Text & "') AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'EL') AND (Emp_Leave_Entry.SalPerID=" & cboPeriod.Tag & ");"
                MainComm.Execute
        
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept,Remarks) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                    & " 0 AS ELDays,Emp_Leave_Entry.LDays,0 AS SLDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Emp_Leave_Entry.Remarks FROM Emp_Leave_Entry" _
                    & " INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "')" _
                    & " AND (Salary_And_Wages.Month = '" & cboMonth.Text & "') AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'CL') AND (Emp_Leave_Entry.SalPerID=" & cboPeriod.Tag & ");"
                MainComm.Execute

                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept,Remarks) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                    & " 0 AS ELDays,0 AS CLDays,Emp_Leave_Entry.LDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Emp_Leave_Entry.Remarks FROM Emp_Leave_Entry" _
                    & " INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "')" _
                    & " AND (Salary_And_Wages.Month = '" & cboMonth.Text & "') AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'SL') AND (Emp_Leave_Entry.SalPerID=" & cboPeriod.Tag & ");"
                MainComm.Execute
            End If
        ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
            If chkAllLV.Value = 1 Then
            Else
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept,Remarks) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                    & " Emp_Leave_Entry.LDays,0 AS CLDays,0 AS SLDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Emp_Leave_Entry.Remarks" _
                    & " FROM Emp_Leave_Entry INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ")" _
                    & " AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                    & " AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'EL') AND (Emp_Leave_Entry.SalPerID=" & cboPeriod.Tag & ");"
                MainComm.Execute

                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept,Remarks) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                    & " 0 AS ELDays,Emp_Leave_Entry.LDays,0 AS SLDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Emp_Leave_Entry.Remarks" _
                    & " FROM Emp_Leave_Entry INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ")" _
                    & " AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                    & " AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'CL') AND (Emp_Leave_Entry.SalPerID=" & cboPeriod.Tag & ");"
                MainComm.Execute

                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept,Remarks) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                    & " 0 AS ELDays,0 AS CLDays,Emp_Leave_Entry.LDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Emp_Leave_Entry.Remarks" _
                    & " FROM Emp_Leave_Entry INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ")" _
                    & " AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                    & " AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'SL') AND (Emp_Leave_Entry.SalPerID=" & cboPeriod.Tag & ");"
                MainComm.Execute
            End If
        ElseIf Len(cboDept) = 0 And chkAllLV.Value = 1 Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept,Remarks) SELECT Emp_Leave_Entry.ComID,Emp_Leave_Entry.EmpCode,Emp_Leave_Entry.LDays,0 AS CLDays,0 AS SLDays," _
                & " Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Employee_Information.Department,Employee_Information.Section,Emp_Leave_Entry.Remarks FROM Emp_Leave_Entry INNER JOIN Employee_Information ON Emp_Leave_Entry.ComID = Employee_Information.ComID" _
                & " AND Emp_Leave_Entry.EmpCode = Employee_Information.EmployeeCode WHERE (Emp_Leave_Entry.ComID = " & CompanyID & ") AND (Emp_Leave_Entry.LType= 'EL') AND (Emp_Leave_Entry.FrDate BETWEEN '" & strELDate1 & "' AND '" & strELDate2 & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept,Remarks) SELECT Emp_Leave_Entry.ComID,Emp_Leave_Entry.EmpCode,0 AS ELDays,Emp_Leave_Entry.LDays,0 AS SLDays," _
                & " Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Employee_Information.Department,Employee_Information.Section,Emp_Leave_Entry.Remarks FROM Emp_Leave_Entry INNER JOIN Employee_Information ON Emp_Leave_Entry.ComID = Employee_Information.ComID" _
                & " AND Emp_Leave_Entry.EmpCode = Employee_Information.EmployeeCode WHERE (Emp_Leave_Entry.ComID = " & CompanyID & ") AND (Emp_Leave_Entry.LType= 'CL') AND (Emp_Leave_Entry.FrDate BETWEEN '" & strELDate1 & "' AND '" & strELDate2 & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,ELDue,DeptName,SubDept,Remarks) SELECT Emp_Leave_Entry.ComID,Emp_Leave_Entry.EmpCode,0 AS ELDays,0 AS CLDays,Emp_Leave_Entry.LDays," _
                & " Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,0 AS ELDue,Employee_Information.Department,Employee_Information.Section,Emp_Leave_Entry.Remarks FROM Emp_Leave_Entry INNER JOIN Employee_Information ON Emp_Leave_Entry.ComID = Employee_Information.ComID" _
                & " AND Emp_Leave_Entry.EmpCode = Employee_Information.EmployeeCode WHERE (Emp_Leave_Entry.ComID = " & CompanyID & ") AND (Emp_Leave_Entry.LType= 'SL') AND (Emp_Leave_Entry.FrDate BETWEEN '" & strELDate1 & "' AND '" & strELDate2 & "');"
            MainComm.Execute
        End If
        If lstEmpCode.ListCount = 0 And chkAllLV.Value = 0 Then
            If Len(cboSubDept) = 0 Then
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,DayHalf,ELDue,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode,0 AS ELDays,0 AS CLDays,0 AS SLDays," _
                    & " '0' AS DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Salary_And_Wages LEFT OUTER JOIN Temp_Leave_Register ON Salary_And_Wages.ComID = Temp_Leave_Register.ComID" _
                    & " AND Salary_And_Wages.EmployeeCode = Temp_Leave_Register.EmpCode WHERE (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                    & " AND (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Temp_Leave_Register.EmpCode IS NULL);"
            Else
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,DayHalf,ELDue,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode,0 AS ELDays,0 AS CLDays,0 AS SLDays," _
                    & " '0' AS DayHalf,0 AS ELDue,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Salary_And_Wages LEFT OUTER JOIN Temp_Leave_Register ON Salary_And_Wages.ComID = Temp_Leave_Register.ComID" _
                    & " AND Salary_And_Wages.EmployeeCode = Temp_Leave_Register.EmpCode WHERE (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                    & " AND (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "') AND (Temp_Leave_Register.EmpCode IS NULL);"
            End If
            MainComm.Execute
        End If

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDays=0.5 WHERE ELDays=1 AND DayHalf='1';"
        MainComm.Execute
        If chkEL.Value = 0 Or chkAllLV.Value = 0 Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET CLDays=0.5 WHERE CLDays=1 AND DayHalf='1';"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET SLDays=0.5 WHERE SLDays=1 AND DayHalf='1';"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.JoinDate = Employee_Information.JoiningDate,Temp_Leave_Register.EmpName = Employee_Information.Name," _
                & " Temp_Leave_Register.EmpDesig = Employee_Information.Designation,Temp_Leave_Register.DeptName = Employee_Information.Department,Temp_Leave_Register.SubDept = Employee_Information.Section," _
                & " Temp_Leave_Register.ELAvail = Employee_Information.EmpLVID FROM Employee_Information INNER JOIN Temp_Leave_Register ON Employee_Information.EmployeeCode = Temp_Leave_Register.EmpCode" _
                & " AND Employee_Information.ComID = Temp_Leave_Register.ComID;"
            MainComm.Execute
        Else

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.JoinDate = Employee_Information.JoiningDate,Temp_Leave_Register.DeptName = Employee_Information.Department," _
                & " Temp_Leave_Register.SubDept = Employee_Information.Section,Temp_Leave_Register.ELAvail = Employee_Information.EmpLVID FROM Employee_Information INNER JOIN Temp_Leave_Register" _
                & " ON Employee_Information.EmployeeCode = Temp_Leave_Register.EmpCode AND Employee_Information.ComID = Temp_Leave_Register.ComID;"
            MainComm.Execute

      End If
      If chkAllLV.Value = 0 Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.ELAvail = Emp_General_Leave.EmpEL FROM Emp_General_Leave" _
                & " INNER JOIN Temp_Leave_Register ON Emp_General_Leave.EmpLVID = Temp_Leave_Register.ELAvail;"
            MainComm.Execute

'       strELDate1 = Format("01-01-" + CStr(CInt(cboPeriod.Text) - 1), cnstDtFrmtQ)
'       MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDue = [ELAvail] WHERE Temp_Leave_Register.JoinDate < '" & strELDate1 & "';"
        
        strELDate1 = CStr(CInt(cboPeriod.Text) - 1)
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDue = [ELAvail] WHERE DatePart(YYYY,Temp_Leave_Register.JoinDate) < '" & strELDate1 & "';"
        MainComm.Execute

        strELDate2 = Format("01-01-" & cboPeriod.Text, cnstDtFrmtI)
        StrRecord = "SELECT EmpCode,JoinDate,ELAvail FROM Temp_Leave_Register WHERE DatePart(YYYY,Temp_Leave_Register.JoinDate) ='" & strELDate1 & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                intDay = DateDiff("D", Format(r![Joindate], cnstDtFrmtI), strELDate2)
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET DayHalf='" & intDay & "',ELDue=" & CInt((r![ELAvail] * intDay) / 365) & " WHERE EmpCode='" & r![empcode] & "';"
                MainComm.Execute
            r.MoveNext
            Loop
        End If
        r.Close

        strELDate2 = Format("09-DEC-" & CInt(cboPeriod.Text) - 1, cnstDtFrmtQ)
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDue = 0 WHERE ((JoinDate > '" & strELDate2 & "') AND (ELDue > 0));"
        MainComm.Execute
  If chkEL.Value = 1 Then
'----------------------
                If lstEmpCode.ListCount > 0 Then
                    lstEmpCode.ListIndex = -1
                    For intI = 1 To lstEmpCode.ListCount
                        lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1

                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register_New(ComName,ComAdd,DeptName,SubDept,EmpCode,EmpName,EmpDesig,JoinDate,Present,ELDays,MainEL,Balance) SELECT Name,Address,Department,Section,EmpCode,EmpName,Designation,JoiningDate,Present,EL,MainEL,Balance" _
                            & " FROM YearEmpEL WHERE ((ID=" & CompanyID & ") AND (EmpCode='" & lstEmpCode.Text & "'));" '' AND (LType='EL') AND (SalPeriod='" & cboPeriod.Text & "'))
                        MainComm.Execute
                        Next intI
                    lstEmpCode.ListIndex = -1

'                    End If
                Else
                    Dim datenew As Date
                    MainComm.CommandText = "delete from rptfor"
                    MainComm.Execute
        
        
                    datenew = Date
        
                    MainComm.CommandText = "INSERT INTO rptfor VALUES('" & cboDept & "','" & cboSubDept & "','" & datenew & "','" & cboPeriod & "','" & strStatus & "' )"
                    MainComm.Execute
        
'                    MainComm.CommandText = "Exec proc_ELLeave " & cboPeriod.Text & "  "
'                    MainComm.Execute
'            '--pjl
                End If


'            If optJrMgt = True Or optSrMgt = True Then
''      '----off31.10.2008pjl
'
'            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,JoinDate,ELDays,ELDue,DeptName,SubDept,SubHeader) SELECT ComID,EmpCode,JoinDate," _
'                & " Sum(ELDays) AS TEnjoy,ELDue,DeptName,SubDept,'N' AS NewR FROM Temp_Leave_Register GROUP BY ComID,EmpCode,JoinDate,ELDue,DeptName,SubDept,SubHeader;"
'            MainComm.Execute
'
'            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register WHERE SubHeader IS NULL;"
'            MainComm.Execute
'
'            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register WHERE ELDue < 1;"
'            MainComm.Execute
'
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.EmpName = Employee_Information.Name,Temp_Leave_Register.EmpDesig = Employee_Information.Designation" _
'                & " FROM Employee_Information WHERE Temp_Leave_Register.EmpCode = Employee_Information.EmployeeCode AND Temp_Leave_Register.ComID = Employee_Information.ComID;"
'            MainComm.Execute
''        '---pjl
'
'   Else
'
''     '------------pjl
'
'                If lstEmpCode.ListCount > 0 Then
'                    lstEmpCode.ListIndex = -1
'                    For intI = 1 To lstEmpCode.ListCount
'                        lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
'
'                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register_New(ComName,ComAdd,DeptName,SubDept,EmpCode,EmpName,EmpDesig,JoinDate,Present,ELDays,MainEL,Balance) SELECT Name,Address,Department,Section,EmpCode,EmpName,Designation,JoiningDate,Present,EL,MainEL,Balance" _
'                            & " FROM YearEmpEL WHERE ((ID=" & CompanyID & ") AND (EmpCode='" & lstEmpCode.Text & "'));" '' AND (LType='EL') AND (SalPeriod='" & cboPeriod.Text & "'))
'                        MainComm.Execute
'                        Next intI
'                    lstEmpCode.ListIndex = -1
'
''                    End If
'                Else
'                    Dim datenew As Date
'                    MainComm.CommandText = "delete from rptfor"
'                    MainComm.Execute
'
'
'                    datenew = Date
'
'                    MainComm.CommandText = "INSERT INTO rptfor VALUES('" & cboDept & "','" & cboSubDept & "','" & datenew & "','" & cboPeriod & "','" & strStatus & "' )"
'                    MainComm.Execute
'
'                    MainComm.CommandText = "Exec proc_ELLeave"
'                    MainComm.Execute
''            '--pjl
'                End If
''
''      '----off31.10.2008pjl
'
'
'''
'''            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,JoinDate,ELDays,ELDue,DeptName,SubDept,SubHeader) SELECT ComID,EmpCode,JoinDate," _
'''                & " Sum(ELDays) AS TEnjoy,ELDue,DeptName,SubDept,'N' AS NewR FROM Temp_Leave_Register GROUP BY ComID,EmpCode,JoinDate,ELDue,DeptName,SubDept,SubHeader;"
'''            MainComm.Execute
'''
'''            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register WHERE SubHeader IS NULL;"
'''            MainComm.Execute
'''
'''            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register WHERE ELDue < 1;"
'''            MainComm.Execute
'''
'''            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.EmpName = Employee_Information.Name,Temp_Leave_Register.EmpDesig = Employee_Information.Designation" _
'''                & " FROM Employee_Information WHERE Temp_Leave_Register.EmpCode = Employee_Information.EmployeeCode AND Temp_Leave_Register.ComID = Employee_Information.ComID;"
'''            MainComm.Execute
''        '---pjl
'        End If

        End If
'''**************End
''      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET DayHalf=DateDiff(D,Temp_Leave_Register.JoinDate,'" & strELDate2 & "') WHERE DatePart(YYYY,Temp_Leave_Register.JoinDate) ='" & strELDate1 & "';"
''      MainComm.Execute

'''     MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDue=([ELAvail] * DateDiff(D,Temp_Leave_Register.JoinDate,'" & strELDate2 & "')/365)" _
''          & " WHERE Temp_Leave_Register.JoinDate >= '" & strELDate1 & "' AND Temp_Leave_Register.JoinDate < '" & strELDate2 & "';"
''      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDue=([ELAvail] * DateDiff(D,Temp_Leave_Register.JoinDate,'" & strELDate2 & "')/365)" _
            & " WHERE DatePart(YYYY,Temp_Leave_Register.JoinDate) ='" & strELDate1 & "';"
''      MainComm.Execute
End If

    If chkEL.Value = 1 Then

        strELDate1 = UCase("Selected Salary Month of " & cboMonth.Text & " - " & txtYear.Text)
        strELDate1 = strELDate1 & vbCrLf & UCase(" For the Year of " & CStr(CInt(cboPeriod.Text) - 1))

    
    ElseIf chkAllLV.Value = 1 Then
        strELDate1 = UCase("Period from the Date of " & strELDate1 & " To " & strELDate2)
    Else
        strELDate1 = UCase("For the Year of " & cboPeriod.Text)
    End If

'If chkEL.Value = 0 Then
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.ComName = Company_Information.Name,Temp_Leave_Register.ComAdd = Company_Information.Address," _
        & " SubHeader='" & strELDate1 & "' FROM Company_Information WHERE Temp_Leave_Register.ComID = Company_Information.ID;"
    MainComm.Execute
'Else
'End If
MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If

    If chkEL.Value = 1 Then
'
       If optJrMgt = True Or optSrMgt = True Then
'
'            ''CrystalReport1.ReportFileName = ReportPath + "emp leave summary el.rpt"
'            ''CrystalReport1.ReportFileName = ReportPath + "emp leave summary el===.rpt"
         
 
    
         If ChkELMinus.Value = 1 Then
         Set Report = Appl.OpenReport(ReportPath & "emp leave summary elSJ===M.rpt")
         
'         CrystalReport1.ReportFileName = ReportPath + "emp leave summary elSJ===M.rpt"
        
        Else
        Set Report = Appl.OpenReport(ReportPath & "emp leave summary elSJ===.rpt")
'        CrystalReport1.ReportFileName = ReportPath + "emp leave summary elSJ===.rpt"
        
        
        End If
        
        
        Else
'
        If lstEmpCode.ListCount = 0 Then
            ''CrystalReport1.ReportFileName = ReportPath + "emp leave summary el.rpt"
            
           If ChkELMinus.Value = 1 Then
           Set Report = Appl.OpenReport(ReportPath & "emp leave summary el===M.rpt")
           
'           CrystalReport1.ReportFileName = ReportPath + "emp leave summary el===M.rpt"
        
           
            Else
           Set Report = Appl.OpenReport(ReportPath & "emp leave summary el===.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "emp leave summary el===.rpt"
        
            End If
          
        
        Else
        Set Report = Appl.OpenReport(ReportPath & "emp leave summary el_New.rpt")
        
'            CrystalReport1.ReportFileName = ReportPath + "emp leave summary el_New.rpt"
        End If
        
        End If
    ElseIf chkAllLV.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "emp leave summary monthly.rpt")
    
'        CrystalReport1.ReportFileName = ReportPath + "emp leave summary monthly.rpt"
    Else
    Set Report = Appl.OpenReport(ReportPath & "emp leave register.rpt")
'        CrystalReport1.ReportFileName = ReportPath + "emp leave register.rpt"
    End If
'    If chkEL.Value = 0 Then
'
'    Report.FormulaFields(0).Text = ""
'    Report.FormulaFields(0).Text = ""
If chkEL.Value = 0 Then
If strStatus = "W" Or strStatus = "F" Then
 Report.FormulaFields(4).Text = "14"
 '  Report.FormulaFields(0).Text = "14"
''    CrystalReport1report.FormulaFields(0).Text = "CountSL = 14"
''    Else: CrystalReport1report.FormulaFields(0).Text = "CountSL = 7"
Else: Report.FormulaFields(4).Text = "10" ''"7"
   End If
   End If
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
'    CrystalReport1.PrintReport

    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub cmdRemove_Click()
    If lstEmpCode.ListIndex >= 0 Then
        lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
        txtTotal.Text = CStr(lstEmpCode.ListCount)
    End If
End Sub

Private Sub cmdRemoveAll_Click()
    lstEmpCode.Clear
    txtTotal.Text = ""
    If chkPrev.Value = 0 Then Exit Sub

    Dim strHeader As String

    If Len(cboPeriod) = 0 Then
        MsgBox "Select Leave Period", vbInformation, cnstMsgInfo
        cboPeriod.SetFocus
    Exit Sub
    End If
    
    If Len(cboDept) = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register;"
        MainComm.Execute

        strHeader = CStr(CInt(cboPeriod.Text) - 1)
        
        If Len(cboSubDept) = 0 Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDue,ELDays,DeptName,SubDept) SELECT ComID,EmpCode,TotalEL,ELEnjoy,DeptName,SubDept" _
                & " FROM Emp_EL_Balance_Day WHERE (ComID = " & CompanyID & ") AND (ELYear = " & strHeader & ") AND (DeptName ='" & cboDept.Text & "');"
        Else
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDue,ELDays,DeptName,SubDept) SELECT ComID,EmpCode,TotalEL,ELEnjoy,DeptName,SubDept" _
                & " FROM Emp_EL_Balance_Day WHERE (ComID = " & CompanyID & ") AND (ELYear = " & strHeader & ") AND (DeptName ='" & cboDept.Text & "') AND (SubDept = '" & cboSubDept.Text & "');"
        End If
        MainComm.Execute

        If optOths.Value = True Then
            strHeader = "W"
        ElseIf optJrMgt.Value = True Then
            strHeader = "J"
        ElseIf optSrMgt.Value = True Then
            strHeader = "S"
        End If

        MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Leave_Register FROM Temp_Leave_Register INNER JOIN Employee_Information ON Temp_Leave_Register.ComID = Employee_Information.ComID" _
            & " AND Temp_Leave_Register.EmpCode = Employee_Information.EmployeeCode WHERE Employee_Information.WStatus <> '" & strHeader & "';"
        MainComm.Execute
    
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.JoinDate = Employee_Information.JoiningDate,Temp_Leave_Register.EmpName = Employee_Information.Name," _
            & " Temp_Leave_Register.EmpDesig = Employee_Information.Designation FROM Employee_Information INNER JOIN Temp_Leave_Register" _
            & " ON Employee_Information.EmployeeCode = Temp_Leave_Register.EmpCode AND Employee_Information.ComID = Temp_Leave_Register.ComID;"
        MainComm.Execute
    
        strHeader = UCase("List prepared based on Salary Month of " & cboMonth.Text & " - " & txtYear.Text)
        strHeader = strHeader & vbCrLf & UCase(" For the EL Year of " & CStr(CInt(cboPeriod.Text) - 1))
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.ComName = Company_Information.Name,Temp_Leave_Register.ComAdd = Company_Information.Address," _
            & " SubHeader='" & strHeader & "' FROM Company_Information WHERE Temp_Leave_Register.ComID = Company_Information.ID;"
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

    CrystalReport1.ReportFileName = ReportPath + "emp leave summary el.rpt"
    CrystalReport1.PrintReport

    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdShow_Click()
    optJrMgt.Enabled = True
    optSrMgt.Enabled = True
End Sub

Private Sub cmdSummary_Click()
    Dim strDate1 As String, strDate2 As String

    If Len(txtYear) = 0 Then
        MsgBox "Enter Year", vbInformation, cnstMsgInfo
        txtYear.SetFocus
    Exit Sub
    End If
    If Len(cboMonth) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonth.SetFocus
    Exit Sub
    End If
    If Len(cboPeriod) = 0 Then
        MsgBox "Select Leave Period", vbInformation, cnstMsgInfo
        cboPeriod.SetFocus
        Exit Sub
    End If
    
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    strDate1 = Format("01-May-2005", cnstDtFrmtQ)
    strDate2 = Format("31-May-2005", cnstDtFrmtQ)

    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register;"
        MainComm.Execute

        If lstEmpCode.ListCount > 0 Then
            lstEmpCode.ListIndex = -1
            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf) SELECT ComID,EmployeeCode,LDays,0 AS CLDays,0 AS SLDays,FrDate,ToDate,DayHalf" _
                    & " FROM View_Leave_Register WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & lstEmpCode.Text & "') AND (LType='EL') AND (FrDate Between '" & strDate1 & "' And '" & strDate2 & "'));"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf) SELECT ComID,EmployeeCode,0 AS ELDays,LDays,0 AS SLDays,FrDate,ToDate,DayHalf" _
                    & " FROM View_Leave_Register WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & lstEmpCode.Text & "') AND (LType='CL') AND (FrDate Between '" & strDate1 & "' And '" & strDate2 & "'));"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf) SELECT ComID,EmployeeCode,0 AS ELDays,0 AS CLDays,LDays,FrDate,ToDate,DayHalf" _
                    & " FROM View_Leave_Register WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & lstEmpCode.Text & "') AND (LType='SL') AND (FrDate Between '" & strDate1 & "' And '" & strDate2 & "'));"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,DayHalf,DeptName,SubDept) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode," _
                    & " 0 AS ELDays,0 AS CLDays,0 AS SLDays,'0' AS DayHalf,Employee_Information.Department,Employee_Information.Section FROM Temp_Leave_Register RIGHT OUTER JOIN Employee_Information" _
                    & " ON Temp_Leave_Register.EmpCode = Employee_Information.EmployeeCode AND Temp_Leave_Register.ComID = Employee_Information.ComID WHERE (Employee_Information.ComID = " & CompanyID & ")" _
                    & " AND (Employee_Information.EmployeeCode = '" & lstEmpCode.Text & "') AND (Temp_Leave_Register.EmpCode IS NULL);"
                MainComm.Execute
            Next intI
            lstEmpCode.ListIndex = -1
        ElseIf Len(cboDept) = 0 And Len(cboSubDept) = 0 Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " Emp_Leave_Entry.LDays,0 AS CLDays,0 AS SLDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry INNER JOIN Salary_And_Wages" _
                & " ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                & " AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'EL') AND (Emp_Leave_Entry.FrDate Between '" & strDate1 & "' And '" & strDate2 & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " 0 AS ELDays,Emp_Leave_Entry.LDays,0 AS SLDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry INNER JOIN Salary_And_Wages" _
                & " ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                & " AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'CL') AND (Emp_Leave_Entry.FrDate Between '" & strDate1 & "' And '" & strDate2 & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " 0 AS ELDays,0 AS CLDays,Emp_Leave_Entry.LDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry INNER JOIN Salary_And_Wages" _
                & " ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                & " AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'SL') AND (Emp_Leave_Entry.FrDate Between '" & strDate1 & "' And '" & strDate2 & "');"
            MainComm.Execute
            
        ElseIf Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " Emp_Leave_Entry.LDays,0 AS CLDays,0 AS SLDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry INNER JOIN Salary_And_Wages" _
                & " ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "')" _
                & " AND (Salary_And_Wages.Month = '" & cboMonth.Text & "') AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'EL') AND (Emp_Leave_Entry.FrDate Between '" & strDate1 & "' And '" & strDate2 & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " 0 AS ELDays,Emp_Leave_Entry.LDays,0 AS SLDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry INNER JOIN Salary_And_Wages" _
                & " ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "')" _
                & " AND (Salary_And_Wages.Month = '" & cboMonth.Text & "') AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'CL') AND (Emp_Leave_Entry.FrDate Between '" & strDate1 & "' And '" & strDate2 & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " 0 AS ELDays,0 AS CLDays,Emp_Leave_Entry.LDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry INNER JOIN Salary_And_Wages" _
                & " ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "')" _
                & " AND (Salary_And_Wages.Month = '" & cboMonth.Text & "') AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'SL') AND (Emp_Leave_Entry.FrDate Between '" & strDate1 & "' And '" & strDate2 & "');"
            MainComm.Execute
    
        ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " Emp_Leave_Entry.LDays,0 AS CLDays,0 AS SLDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry" _
                & " INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ")" _
                & " AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                & " AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'EL') AND (Emp_Leave_Entry.FrDate Between '" & strDate1 & "' And '" & strDate2 & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " 0 AS ELDays,Emp_Leave_Entry.LDays,0 AS SLDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry" _
                & " INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ")" _
                & " AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                & " AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'CL') AND (Emp_Leave_Entry.FrDate Between '" & strDate1 & "' And '" & strDate2 & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,EmpCode,ELDays,CLDays,SLDays,FrDate,ToDate,DayHalf,DeptName,SubDept) SELECT Salary_And_Wages.ComID,Salary_And_Wages.EmployeeCode," _
                & " 0 AS ELDays,0 AS CLDays,Emp_Leave_Entry.LDays,Emp_Leave_Entry.FrDate,Emp_Leave_Entry.ToDate,Emp_Leave_Entry.DayHalf,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Emp_Leave_Entry" _
                & " INNER JOIN Salary_And_Wages ON Emp_Leave_Entry.ComID = Salary_And_Wages.ComID AND Emp_Leave_Entry.EmpCode = Salary_And_Wages.EmployeeCode WHERE (Salary_And_Wages.ComID = " & CompanyID & ")" _
                & " AND (Salary_And_Wages.DeptName ='" & cboDept.Text & "') AND (Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "') AND (Salary_And_Wages.Month = '" & cboMonth.Text & "')" _
                & " AND (Salary_And_Wages.Year = '" & txtYear.Text & "') AND (Emp_Leave_Entry.LType= 'SL') AND (Emp_Leave_Entry.FrDate Between '" & strDate1 & "' And '" & strDate2 & "');"
            MainComm.Execute
        End If

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDays=0.5 WHERE ELDays=1 AND DayHalf='1';"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET CLDays=0.5 WHERE CLDays=1 AND DayHalf='1';"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET SLDays=0.5 WHERE SLDays=1 AND DayHalf='1';"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.DeptName = Employee_Information.Department,Temp_Leave_Register.SubDept = Employee_Information.Section" _
              & " FROM Employee_Information INNER JOIN Temp_Leave_Register ON Employee_Information.EmployeeCode = Temp_Leave_Register.EmpCode AND Employee_Information.ComID = Temp_Leave_Register.ComID;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(ComID,ELDue,ELDays,CLDays,SLDays,DeptName,SubDept,SubHeader) SELECT ComID,Count(EmpCode) AS TotalEmp,Sum(ELDays) AS TotalEL," _
              & " Sum(CLDays) AS TotalCL,Sum(SLDays) AS TotalSL,DeptName,SubDept,'N' AS NewR FROM Temp_Leave_Register GROUP BY ComID,DeptName,SubDept,SubHeader;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register WHERE SubHeader IS NULL;"
        MainComm.Execute

        If lstEmpCode.ListCount = 0 Then
            StrRecord = "SELECT Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName FROM Temp_Leave_Register INNER JOIN Salary_And_Wages" _
                  & " ON Temp_Leave_Register.ComID = Salary_And_Wages.ComID AND Temp_Leave_Register.DeptName = Salary_And_Wages.DeptName AND Temp_Leave_Register.SubDept = Salary_And_Wages.SubDeptName" _
                  & " WHERE (Salary_And_Wages.ComID = " & CompanyID & ") AND (Salary_And_Wages.Month = '" & cboMonth.Text & "') AND (Salary_And_Wages.Year = '" & txtYear.Text & "')" _
                  & " GROUP BY Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELAvail=" & r![TotalEmp] & " WHERE (DeptName='" & r![DeptName] & "') AND (SubDept='" & r![SubDeptName] & "');"
                    MainComm.Execute
                r.MoveNext
                Loop
            End If
            r.Close
        End If

        strDate1 = UCase("Selected Salary Month of " & cboMonth.Text & " - " & txtYear.Text)
        strDate1 = strDate1 & vbCrLf & UCase(" For the Year of " & CStr(CInt(cboPeriod.Text) - 1))
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET Temp_Leave_Register.ComName = Company_Information.Name,Temp_Leave_Register.ComAdd = Company_Information.Address," _
              & " SubHeader='" & strDate1 & "' FROM Company_Information WHERE Temp_Leave_Register.ComID = Company_Information.ID;"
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
    
    CrystalReport1.ReportFileName = ReportPath + "emp leave summary.rpt"
    CrystalReport1.PrintReport
    
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Employee Leave Register"
    Call DeptName(cboDept)
    Call addSalPeriod(cboPeriod)
    Call prcMonthName(cboMonth)
    txtYear.Text = PeriodYear
    
    ' Call prcConReport(CrystalReport1)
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
    
    DaysInMonth = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptEmpLeaveReg = Nothing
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

Private Sub txtYear_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
    DateFunc KeyAscii
End Sub

