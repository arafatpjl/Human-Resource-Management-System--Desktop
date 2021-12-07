VERSION 5.00
Begin VB.Form frmrptInsurance 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7590
   ClientLeft      =   3210
   ClientTop       =   2370
   ClientWidth     =   5790
   ControlBox      =   0   'False
   Icon            =   "frmrptInsurance.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7590
   ScaleWidth      =   5790
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Caption         =   "Attendance ID"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   615
      Left            =   120
      TabIndex        =   39
      Top             =   1680
      Width           =   5415
      Begin VB.CheckBox chkattnid 
         Caption         =   "Check Attendance ID"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   1560
         TabIndex        =   40
         Top             =   240
         Width           =   3135
      End
   End
   Begin VB.CheckBox chkAbsentReport 
      Caption         =   "Absent Report"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   195
      Left            =   240
      TabIndex        =   33
      Top             =   3840
      Width           =   1575
   End
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   645
      Left            =   120
      TabIndex        =   31
      Top             =   3720
      Width           =   5460
      Begin VB.TextBox txtAbsent 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   300
         Left            =   3240
         TabIndex        =   32
         Text            =   "0"
         Top             =   165
         Width           =   1005
      End
      Begin VB.Label Label5 
         Caption         =   "Absent Days :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1875
         TabIndex        =   34
         Top             =   180
         Width           =   1260
      End
   End
   Begin VB.CheckBox chkDept 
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
      ForeColor       =   &H00800080&
      Height          =   195
      Left            =   225
      TabIndex        =   30
      Top             =   4560
      Width           =   1455
   End
   Begin VB.Frame FrmDept 
      Height          =   1335
      Left            =   120
      TabIndex        =   23
      Top             =   4440
      Width           =   5460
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
         ItemData        =   "frmrptInsurance.frx":000C
         Left            =   1680
         List            =   "frmrptInsurance.frx":000E
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Top             =   840
         Width           =   2865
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
         ItemData        =   "frmrptInsurance.frx":0010
         Left            =   1695
         List            =   "frmrptInsurance.frx":0012
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   480
         Width           =   2865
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
         Left            =   1440
         TabIndex        =   29
         Top             =   840
         Width           =   255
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
         Height          =   225
         Left            =   315
         TabIndex        =   28
         Top             =   840
         Width           =   975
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
         Height          =   225
         Left            =   315
         TabIndex        =   27
         Top             =   480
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
         Index           =   1
         Left            =   1455
         TabIndex        =   26
         Top             =   480
         Width           =   255
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Category"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   120
      TabIndex        =   21
      Top             =   3000
      Width           =   5445
      Begin VB.CheckBox Chkcom 
         Caption         =   "Compliance"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   2880
         TabIndex        =   35
         Top             =   240
         Width           =   2175
      End
      Begin VB.CheckBox chkINC 
         Caption         =   "Insurance Report"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Width           =   1935
      End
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
      Height          =   570
      Left            =   120
      TabIndex        =   16
      Tag             =   "W"
      Top             =   1080
      Width           =   5445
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
         Left            =   150
         TabIndex        =   20
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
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
         Left            =   2760
         TabIndex        =   19
         Top             =   240
         Width           =   1035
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
         Left            =   4320
         TabIndex        =   18
         Top             =   240
         Width           =   1035
      End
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
         Left            =   1560
         TabIndex        =   17
         Top             =   240
         Width           =   885
      End
   End
   Begin VB.Frame FrmCatLeft 
      Caption         =   "Employee Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   525
      Left            =   120
      TabIndex        =   13
      Tag             =   "0"
      Top             =   2400
      Width           =   5445
      Begin VB.OptionButton ChkTempEmp 
         Caption         =   "Temporary Left"
         CausesValidation=   0   'False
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
         Left            =   3720
         TabIndex        =   41
         Top             =   180
         Width           =   1695
      End
      Begin VB.OptionButton ChkLeftEmp 
         Caption         =   "Left Employee"
         CausesValidation=   0   'False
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
         Left            =   2040
         TabIndex        =   15
         Top             =   180
         Width           =   1575
      End
      Begin VB.OptionButton ChkRegularEmp 
         Caption         =   "Regular Employee"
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
         TabIndex        =   14
         Top             =   180
         Value           =   -1  'True
         Width           =   1875
      End
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C0C000&
      Caption         =   "&z"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   2100
      TabIndex        =   7
      Top             =   8610
      Width           =   1155
   End
   Begin VB.ComboBox cmbMonth 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   8100
      Width           =   2265
   End
   Begin VB.TextBox txtYear 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   4
      ToolTipText     =   "Type Employee Code"
      Top             =   8010
      Width           =   2235
   End
   Begin VB.CommandButton cmdGenerate 
      BackColor       =   &H00C0C000&
      Caption         =   "Generate Data"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   3330
      TabIndex        =   3
      Top             =   8610
      Width           =   1425
   End
   Begin VB.TextBox txtFrom 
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
      Height          =   330
      Left            =   525
      TabIndex        =   0
      ToolTipText     =   "Type Date of Joining"
      Top             =   6045
      Width           =   2085
   End
   Begin VB.TextBox txtTo 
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
      Height          =   330
      Left            =   3150
      TabIndex        =   1
      ToolTipText     =   "Type Date of Joining"
      Top             =   6045
      Width           =   2085
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Preview"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   3960
      TabIndex        =   2
      Top             =   6840
      Width           =   1050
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
      Height          =   390
      Left            =   2640
      TabIndex        =   6
      Top             =   6840
      Width           =   1035
   End
   Begin VB.Label Label10 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   38
      Top             =   6600
      Width           =   5895
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Regular / Left Employee Information"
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
      Height          =   390
      Left            =   195
      TabIndex        =   37
      Top             =   240
      Width           =   5385
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   36
      Top             =   0
      Width           =   5895
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   45
      Left            =   30
      TabIndex        =   12
      Top             =   6570
      Width           =   5745
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Year  : "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   480
      TabIndex        =   11
      Top             =   8160
      Width           =   1245
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Month : "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   480
      TabIndex        =   10
      Top             =   8040
      Width           =   1245
   End
   Begin VB.Label Label9 
      Caption         =   "To Date  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   3150
      TabIndex        =   9
      Top             =   5775
      Width           =   1065
   End
   Begin VB.Label Label1 
      Caption         =   "From Date  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   525
      TabIndex        =   8
      Top             =   5790
      Width           =   1065
   End
End
Attribute VB_Name = "frmrptInsurance"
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

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkDept_Click()
    If chkDept.Value = 1 Then
    FrmDept.Enabled = True
    Else
    FrmDept.Enabled = False
    cboDept.ListIndex = -1
    cboSubDept.ListIndex = -1
    End If
End Sub

Private Sub ChkTempEmp_Click()
FrmCatLeft.Tag = 2
End Sub

'Dim StrManPower As Integer
Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub ChkLeftEmp_Click()
FrmCatLeft.Tag = 1
End Sub

Private Sub ChkRegularEmp_Click()
FrmCatLeft.Tag = 0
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
Private Sub cmdClose_Click()
    Unload Me
End Sub

'Private Sub cmdGenerate_Click()
'On Error GoTo x
'
'    If Len(txtFrom.Text) = 0 Then
'        MsgBox "Enter from joining date.", vbCritical
'        txtFrom.SetFocus
'    Exit Sub
'    End If
'
'    If Len(txtTo.Text) = 0 Then
'        MsgBox "Enter to joining date.", vbCritical
'        txtTo.SetFocus
'    Exit Sub
'    End If
'
'        '    If Month(txtFrom.Text) <> Month(txtTo.Text) Then
'        '        MsgBox "From Date & To Date Should be in same month.", vbCritical
'        '        txtFrom.SetFocus
'        '    Exit Sub
'        '    End If
'
'    If MsgBox("Do you want to generate data for insurance?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
'
'    Set MainComm = New ADODB.Command
'    MainComm.ActiveConnection = MainConn
'    MainComm.CommandTimeout = 500
'
'    MousePointer = 11
'    MainConn.BeginTrans
'        'Mysql = "Delete From Insurance_Data Where Comid = " & CompanyID & " And DataYear = " & Year(txtFrom.Text) & " And DataMonth = '" & UCase(MonthName(Month(txtTo))) & "'"
'        Mysql = "Delete From Insurance_Data Where Comid = " & CompanyID & " "    'And JoiningDate Between '" & txtFrom.Text & "' And '" & txtTo.Text & "'"
'        MainComm.CommandText = Mysql
'        MainComm.Execute
'
''        Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate, Designation, Religion, " & _
''            " Mleave, Mleft, BloodGroup, Sex, Wstatus, Status, DataYear, DataMonth) " & _
''            " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, A.HusbandName, A.JoiningDate, A.BirthDate, A.Designation, A.Religion, " & _
''            " A.Mleave, A.Mleft, A.BloodGroup, A.Sex, A.Wstatus, Case A.Wstatus  When 'W' Then 4 When 'F' Then 3 When 'J' Then 2 When 'S' Then 1 End AS Status, " & PeriodYear & " AS DataYear, '" & UCase(MonthName(Month(txtFrom.Text))) & "' AS DataMonth " & _
''            " From Employee_Information AS A Inner Join Company_Information AS B On A.Comid = B.Id Where ((A.Comid = " & CompanyID & ") And (A.JoiningDate Between '" & txtFrom.Text & "' And '" & txtTo.Text & "'))"
'
'            Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate, Designation, Religion, " & _
'            " Mleave, Mleft, BloodGroup, Sex, Wstatus, Status) " & _
'            " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, A.HusbandName, A.JoiningDate, A.BirthDate, A.Designation, A.Religion, " & _
'            " A.Mleave, A.Mleft, A.BloodGroup, A.Sex, A.Wstatus, Case A.Wstatus  When 'W' Then 4 When 'F' Then 3 When 'J' Then 2 When 'S' Then 1 End AS Status " & _
'            " From Employee_Information AS A Inner Join Company_Information AS B On A.Comid = B.Id Where ((A.Comid = " & CompanyID & ") And Mleft='" & FrmCatLeft.Tag & "' And (A.JoiningDate Between '" & txtFrom.Text & "' And '" & txtTo.Text & "'))"
'        MainComm.CommandText = Mysql
'        MainComm.Execute
'    MainConn.CommitTrans
'    MousePointer = 0
'
'    MsgBox "Successfully Generated Data For Insurance.", vbInformation
'    StrManPower = 1
'
'Exit Sub
'x:
'MousePointer = 0
'MainConn.RollbackTrans
'MsgBox Err.Description, vbCritical
'End Sub
Private Sub cmdPrint_Click()

    If Len(txtFrom.Text) = 0 Then
        MsgBox "Enter The Start Date..", vbCritical
        txtFrom.SetFocus
        Exit Sub
    End If
    If Len(txtTo.Text) = 0 Then
        MsgBox "Enter The End Date..", vbCritical
        txtTo.SetFocus
        Exit Sub
    End If
    'If StrManPower = 1 Then
    '    With CrystalReport1
    '        .ReportFileName = ReportPath & "rptInsurance.rpt"
    '        .PrintFileName = ReportPath & "rptInsurance.rpt"
    '        .SQLQuery = "Select * from viewEmpInsurance Where Comid = " & CompanyID & " And JoiningDate Between '" & txtFrom.Text & "'  And '" & txtTo.Text & "' And Mleft='" & FrmCatLeft.Tag & "'  Order By  Department,Section,Designation"
    '        .ReportTitle = "Insurance Information"
    '        .Destination = crptToWindow
    '        .PrintReport
    '    End With
    'End If
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    Set Rs_rpt = New ADODB.Recordset
    MainComm.CommandTimeout = 500
    MainConn.BeginTrans

    Mysql = "Delete From Insurance_Data Where Comid = " & CompanyID & " "
    MainComm.CommandText = Mysql
    MainComm.Execute
    If FrmCatLeft.Tag = 0 And chkAbsentReport.Value = 0 Then
        If chkINC.Value = 0 Then
            Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate, Designation, Religion, " & _
                " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
                " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, A.HusbandName, A.JoiningDate, A.BirthDate, A.Designation, A.Religion, " & _
                " A.Mleave, A.Mleft, A.BloodGroup, A.Sex, A.Wstatus " & _
                " From Employee_Information AS A Inner Join Company_Information AS B On A.Comid = B.Id Where ((A.Comid = " & CompanyID & ") And  A.JoiningDate Between '" & txtFrom.Text & "'  And '" & txtTo.Text & "'  And A.WStatus='" & FrameCategory.Tag & "' And A.Mleft=" & FrmCatLeft.Tag & " )"
                MainComm.CommandText = Mysql
        Else
            Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate, Designation, Religion, " & _
                " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
                " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, A.HusbandName, A.JoiningDate, A.BirthDate, A.Designation, A.Religion, " & _
                " A.Mleave, A.Mleft, A.BloodGroup, A.Sex, A.Wstatus " & _
                " From Employee_Information AS A Inner Join Company_Information AS B On A.Comid = B.Id Where ((A.Comid = " & CompanyID & ") And  A.JoiningDate Between '" & txtFrom.Text & "'  And '" & txtTo.Text & "'  And  A.Mleft=" & FrmCatLeft.Tag & " )"
                MainComm.CommandText = Mysql
        End If
    ElseIf FrmCatLeft.Tag = 1 And chkAbsentReport.Value = 0 Then
    If chkINC.Value = 0 Then
     
       Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate,LeftDate, BirthDate, Designation, Religion, " & _
            " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
            " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, A.HusbandName, A.JoiningDate,A.LeftDate, A.BirthDate, A.Designation, A.Religion, " & _
            " A.Mleave, A.Mleft, A.BloodGroup, A.Sex, A.Wstatus " & _
            " From Employee_Information AS A Inner Join Company_Information AS B On A.Comid = B.Id Where ((A.Comid = " & CompanyID & ") And  A.LeftDate Between '" & txtFrom.Text & "'  And '" & txtTo.Text & "'  And A.WStatus='" & FrameCategory.Tag & "' And A.Mleft=" & FrmCatLeft.Tag & " )"
            MainComm.CommandText = Mysql
            
     Else
         Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate,LeftDate, BirthDate, Designation, Religion, " & _
            " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
            " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, A.HusbandName, A.JoiningDate,A.LeftDate, A.BirthDate, A.Designation, A.Religion, " & _
            " A.Mleave, A.Mleft, A.BloodGroup, A.Sex, A.Wstatus " & _
            " From Employee_Information AS A Inner Join Company_Information AS B On A.Comid = B.Id Where ((A.Comid = " & CompanyID & ") And  A.LeftDate Between '" & txtFrom.Text & "'  And '" & txtTo.Text & "'  And A.Mleft=" & FrmCatLeft.Tag & " )"
            MainComm.CommandText = Mysql
    End If
    
    ElseIf FrmCatLeft.Tag = 2 And chkAbsentReport.Value = 0 Then
    
    Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate,LeftDate, BirthDate, Designation, Religion, " & _
            " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
            " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, A.HusbandName, A.JoiningDate,C.DailyDate, A.BirthDate, A.Designation, A.Religion, " & _
            " A.Mleave, A.Mleft, A.BloodGroup, A.Sex, A.Wstatus " & _
            " From Employee_Information AS A Inner Join Company_Information AS B On A.Comid = B.Id Inner Join Emp_Daily_Off_On as C On A.Comid=C.Comid AND A.Employeecode=C.Empcode Where ((A.Comid = " & CompanyID & ") And  C.DailyDate Between '" & txtFrom.Text & "'  And '" & txtTo.Text & "'  And A.WStatus='" & FrameCategory.Tag & "' And A.AttOff='Y' And A.Mleft=0 )"
            MainComm.CommandText = Mysql
    
    End If
    If chkDept.Value = 1 Then
        If FrmCatLeft.Tag = 0 Then
            Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate, Designation, Religion, " & _
               " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
               " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, A.HusbandName, A.JoiningDate, A.BirthDate, A.Designation, A.Religion, " & _
               " A.Mleave, A.Mleft, A.BloodGroup, A.Sex, A.Wstatus " & _
               " From Employee_Information AS A Inner Join Company_Information AS B On A.Comid = B.Id Where ((A.Comid = " & CompanyID & ") And  A.Department='" & cboDept.Text & "' And A.Section='" & cboSubDept.Text & "' And A.JoiningDate Between '" & txtFrom.Text & "'  And '" & txtTo.Text & "'  And A.WStatus='" & FrameCategory.Tag & "' And A.Mleft=" & FrmCatLeft.Tag & " )"
               MainComm.CommandText = Mysql
        Else
            Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate,LeftDate, BirthDate, Designation, Religion, " & _
               " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
               " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, A.HusbandName, A.JoiningDate,A.LeftDate, A.BirthDate, A.Designation, A.Religion, " & _
               " A.Mleave, A.Mleft, A.BloodGroup, A.Sex, A.Wstatus " & _
               " From Employee_Information AS A Inner Join Company_Information AS B On A.Comid = B.Id Where ((A.Comid = " & CompanyID & ") And  A.Department='" & cboDept.Text & "' And A.Section='" & cboSubDept.Text & "' And  A.LeftDate Between '" & txtFrom.Text & "'  And '" & txtTo.Text & "'  And A.WStatus='" & FrameCategory.Tag & "' And A.Mleft=" & FrmCatLeft.Tag & " )"
               MainComm.CommandText = Mysql
        End If
    End If
    MainComm.Execute
    MainConn.CommitTrans
    If chkAbsentReport.Value = 1 Then
        If Len(cboDept.Text) = 0 Then
            MsgBox "Select Department", vbCritical
'            cboDept.SetFocus
            Exit Sub
        End If
        If Len(cboSubDept.Text) = 0 Then
            MsgBox "Select Sub Department", vbCritical
'            cboSubDept.SetFocus
            Exit Sub
        End If
        Set R1 = New ADODB.Recordset
        '=== Absent =======
        Mysql = "Insert Into Insurance_Data (Comid,Name,Address,Department,Section,EmployeeCode,EmployeeName,Designation,Sex,Wstatus, " _
            & " JoiningDate,MLeave,MLeft) Select A.ComID,B.Name,B.Address,A.Department,A.Section,A.EmployeeCode,A.Name As EmployeeName,A.Designation,C.Status,A.Wstatus, " _
            & " c.prDate , 0, 1 From Employee_Information As A Inner Join Company_Information As B On A.ComID = B.ID " _
            & " Inner Join Daily_Process_Status As C On A.ComID = C.ComID Where A.ComID = " & CompanyID & " And A.MLeave = 0 " _
            & " and A.MLeft = 0 and A.AttOff = '" & "N" & "' And C.prDate Between '" & txtFrom & "' And '" & txtTo & "' And A.Department = '" & cboDept.Text & "' And A.Section = '" & cboSubDept.Text & "';"
        MainComm.CommandText = Mysql
        MainComm.Execute
        '=== Present =====
        Dim LVFromDate As Date
        Dim LVToDate As Date
        Dim PreviousDate As Date
        Dim NextDate As Date
        Dim txtMinDate As Date
        Dim txtMaxDate  As Date
        Dim intLDays As Integer
        intLDays = 0
        Mysql = "Update A Set A.MLeft = 0  From Insurance_Data As A Inner Join Emp_Daily_Attendance As B On A.ComID = B.ComID " _
            & " And A.Employeecode = B.Empcode And A.JoiningDate = B.DailyDate " _
            & " Where A.ComID = " & CompanyID & " And A.JoiningDate Between '" & txtFrom & "' And '" & txtTo & "' And A.Department = '" & cboDept.Text & "' And A.Section = '" & cboSubDept.Text & "';"
        MainComm.CommandText = Mysql
        MainComm.Execute
        '=== Leave ======
        Mysql = "Select A.ComID,B.Name,B.Address,A.Department,A.Section,A.EmployeeCode,A.Name As EmployeeName,A.Designation,A.Wstatus,C.LDays,C.FrDate,C.ToDate " _
            & " From Employee_Information As A Inner Join Company_Information As B On A.ComID = B.ID " _
            & " Inner Join Emp_Leave_Entry As C On A.ComID = C.ComID And A.EmployeeCode = C.EmpCode " _
            & " Where A.ComID = " & CompanyID & "  And A.MLeave = 0 and A.MLeft = 0 and A.AttOff = '" & "N" & "' And C.fRDate >='" & txtFrom & "' And C.ToDate <= '" & txtTo & "' And A.Department = '" & cboDept.Text & "' And A.Section = '" & cboSubDept.Text & "'; "
        MainComm.CommandText = Mysql
        Set r = MainComm.Execute
         If r.EOF = False And r.BOF = False Then
        While Not r.EOF
            LVFromDate = r.Fields("FrDate")
            LVToDate = r.Fields("ToDate")
            intLDays = r.Fields("LDays")
            For i = 1 To intLDays
            Mysql = "Update A Set A.MLeft = 0 From Insurance_Data As A Where A.ComID = " & CompanyID & " And A.JoiningDate = '" & LVFromDate & "' And A.EmployeeCode = '" & r.Fields(5) & "';"
            MainComm.CommandText = Mysql
            MainComm.Execute
            LVFromDate = LVFromDate + 1
            Next i
            r.MoveNext
        Wend
        End If
        r.Close
        
        intLDays = 0
        'MainConn.CommitTrans
        '=== Holy Day ======
        Mysql = "Select ComID,Department,Section,EmployeeCode,JoiningDate,Sex From Insurance_Data  " _
            & " Where ComID = " & CompanyID & "  And Sex = '" & "W" & "' Group By ComID,Department,Section,EmployeeCode,JoiningDate,Sex " _
            & " Order By JoiningDate;"
        MainComm.CommandText = Mysql
        Set r = MainComm.Execute
        If r.EOF = False And r.BOF = False Then
        
        While Not r.EOF
            LVFromDate = r.Fields("JoiningDate")
            PreviousDate = LVFromDate - 1
            NextDate = LVFromDate + 1
            Set R1 = New ADODB.Recordset
            MYSQL1 = "Select Employeecode,MLeft FROM Insurance_Data Where ComID = " & CompanyID & " And JoiningDate = '" & PreviousDate & "'And EmployeeCode = '" & r.Fields(3) & "';"
            R1.Open MYSQL1, MainConn, adOpenDynamic, adLockPessimistic
            intPreDayStatus = R1.Fields(1)
            Set R1 = Nothing
            Set R1 = New ADODB.Recordset
            MainComm.CommandText = "Select Employeecode,MLeft FROM Insurance_Data Where ComID = " & CompanyID & " And JoiningDate = '" & NextDate & "'And EmployeeCode = '" & r.Fields("EmployeeCode") & "';"
            Set R1 = MainComm.Execute
            intNextDayStatus = R1.Fields("MLeft")
            Set R1 = Nothing
            If intPreDayStatus = False Or intNextDayStatus = False Then
            Mysql = "Update A Set A.MLeft = 0 From Insurance_Data As A Where A.ComID = " & CompanyID & " And A.JoiningDate = '" & LVFromDate & "' And A.EmployeeCode = '" & r.Fields("EmployeeCode") & "';"
            MainComm.CommandText = Mysql
            MainComm.Execute
            End If
            r.MoveNext
        Wend
        End If
        r.Close
        
        MainComm.CommandText = "Delete From Insurance_Data Where MLeft = 0"
        MainComm.Execute
        '=====      ======
        
        Mysql = "SELECT EMPLOYEECODE, MIN(JOININGDATE) AS MINJDATE, MAX(jOININGdATE) AS MAXJDATE FROM Insurance_Data WHERE COMID = " & CompanyID & " GROUP BY EMPLOYEECODE;"
        MainComm.CommandText = Mysql
        Set r = MainComm.Execute
         If r.EOF = False And r.BOF = False Then
        
        While Not r.EOF
            LVFromDate = r.Fields(1)
            intAbsentDay = 0
            txtMinDate = r.Fields(1)
            For i = r.Fields(1) To r.Fields(2)
                Set R1 = New ADODB.Recordset
                    MYSQL1 = "Select Employeecode,JoiningDate FROM Insurance_Data Where ComID = " & CompanyID & " And JoiningDate = '" & LVFromDate & "'And EmployeeCode = '" & r.Fields(0) & "';"
                    R1.Open MYSQL1, MainConn, adOpenDynamic, adLockPessimistic
                    If R1.EOF = False And R1.BOF = False Then
                    intAbsentDay = intAbsentDay + 1
                    txtMaxDate = i
                    Else
                        If intAbsentDay > 0 Then
                            Mysql = "Insert Into Insurance_Data (Comid,Name,Address,Department,Section,EmployeeCode,EmployeeName,Designation,Wstatus,Status,MLeave,MLeft,JoiningDate,LeftDate)" _
                                & " Select A.ComID,A.Name,A.Address,A.Department,A.Section,A.EmployeeCode,A.EmployeeName,A.Designation,A.Wstatus, " & intAbsentDay & ", 0, 0,'" & txtMinDate & "','" & txtMaxDate & "' From Insurance_Data As A " _
                                & " Where A.ComID = " & CompanyID & " And A.EmployeeCode = '" & r.Fields(0) & "' Group By A.ComID,A.Name,A.Address,A.Department,A.Section,A.EmployeeCode,A.EmployeeName,A.Designation,A.Wstatus ;"
                            MainComm.CommandText = Mysql
                            MainComm.Execute
                        End If
                        txtMinDate = i
                        intAbsentDay = 0
                    End If
                    LVFromDate = LVFromDate + 1
                Set R1 = Nothing
            Next i
            If intAbsentDay > 0 Then
                Mysql = "Insert Into Insurance_Data (Comid,Name,Address,Department,Section,EmployeeCode,EmployeeName,Designation,Wstatus,Status,MLeave,MLeft,JoiningDate,LeftDate)" _
                    & " Select A.ComID,A.Name,A.Address,A.Department,A.Section,A.EmployeeCode,A.EmployeeName,A.Designation,A.Wstatus, " & intAbsentDay & ", 0, 0,'" & txtMinDate & "','" & txtMaxDate & "' From Insurance_Data As A " _
                    & " Where A.ComID = " & CompanyID & " And A.EmployeeCode = '" & r.Fields(0) & "' Group By A.ComID,A.Name,A.Address,A.Department,A.Section,A.EmployeeCode,A.EmployeeName,A.Designation,A.Wstatus ;"
                MainComm.CommandText = Mysql
                MainComm.Execute
            End If
            intAbsentDay = 0
            r.MoveNext
        Wend
        End If
        r.Close
        
        MainComm.CommandText = "Delete From Insurance_Data Where MLeft = 1"
        MainComm.Execute
    End If
    MousePointer = 0
    
    '===== For Crystal Report Viewer =============
'    With CrystalReport1
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
        If chkINC.Value = 0 And chkAbsentReport.Value = 0 And FrmCatLeft.Tag = 0 Then
 
            
            If chkattnid.Value = 0 Then
            
'            Report.FormulaFields(1).Text = ""
'            Report.FormulaFields(2).Text = ""
'            report.FormulaFields(0).Text = ""
'            .Formulas(1) = ""
    Set Report = Appl.OpenReport(ReportPath & "rptInsurance.rpt")
            Report.FormulaFields(4).Text = "'" & txtFrom.Text & "'"
            Report.FormulaFields(5).Text = "'" & txtTo.Text & "'"
            Report.ReportTitle = "Employee Information"
'            .ReportFileName = ReportPath & "rptInsurance.rpt"
'            .PrintFileName = ReportPath & "rptInsurance.rpt"
'            report.FormulaFields(0).Text = "MINDOJ = '" & txtFrom.Text & "'"
'            .Formulas(1) = "MAXDOJ = '" & txtTo.Text & "'"
'            .ReportTitle = "Employee Information"
'            .Destination = crptToWindow

        
        ElseIf chkattnid.Value = 1 And chkDept.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\Attendance ID.rpt")
''        MainComm.CommandText = "DELETE FROM Temp_ATTIDOFF_2"
''        MainComm.Execute ---off
        
         
        StrRecord = "Select * From ATTIDOFF Where JoiningDate= '" & txtFrom & "' And Department='" & cboDept & "' and Section='" & cboSubDept & "' and ComID=" & CompanyID & " "
        Rs_rpt.Open StrRecord, MainConn, 3, 3

'        MainComm.CommandText = "Insert into Temp_ATTIDOFF_2 " & StrRecord & ""
'        MainComm.Execute --off



'            .ReportFileName = ReportPath & "Attendance\Attendance ID.rpt"
'            .PrintFileName = ReportPath & "Attendance\Attendance ID.rpt"
'            .SQLQuery = "Select * From ATTIDOFF Where JoiningDate= '" & txtFrom & "' And Department='" & cboDept & "' and Section='" & cboSubDept & "' and ComID=" & CompanyID & " "
            '.ReportTitle = "Employee Information"
            '.Destination = crptToWindow
        End If
        
'        rptInsuranceTempLeftEmp.rpt
        
        ElseIf FrmCatLeft.Tag = 1 Then
'        Report.FormulaFields(1).Text = ""
'        Report.FormulaFields(2).Text = ""
'            report.FormulaFields(0).Text = ""
'            .Formulas(1) = ""
Set Report = Appl.OpenReport(ReportPath & "rptInsuranceLeftEmp.rpt")
'            .ReportFileName = ReportPath & "rptInsuranceLeftEmp.rpt"
'            .PrintFileName = ReportPath & "rptInsuranceLeftEmp.rpt"

            Report.ReportTitle = "Employee Information"
            Report.FormulaFields(4).Text = "'" & txtFrom.Text & "'"
            Report.FormulaFields(5).Text = "'" & txtTo.Text & "'"
        
'            report.FormulaFields(0).Text = "MINDOL = '" & txtFrom.Text & "'"
'            .Formulas(1) = "MAXDOL = '" & txtTo.Text & "'"
'            .Destination = crptToWindow

ElseIf FrmCatLeft.Tag = 2 Then

Set Report = Appl.OpenReport(ReportPath & "rptInsuranceTempLeftEmp.rpt")

            Report.ReportTitle = "Employee Information"
            Report.FormulaFields(4).Text = "'" & txtFrom.Text & "'"
            Report.FormulaFields(5).Text = "'" & txtTo.Text & "'"

        ElseIf chkINC.Value = 1 And chkAbsentReport.Value = 0 Then
            
            If Chkcom.Value = 0 Then
            
'            Report.FormulaFields(4).Text = ""
'            Report.FormulaFields(5).Text = ""
        Set Report = Appl.OpenReport(ReportPath & "rptallInsurance.rpt")

            Report.ReportTitle = "Insurance Information"
            Report.FormulaFields(4).Text = "'" & txtFrom.Text & "'"
            Report.FormulaFields(5).Text = "'" & txtTo.Text & "'"
            
'            .ReportFileName = ReportPath & "rptallInsurance.rpt"
'            .PrintFileName = ReportPath & "rptallInsurance.rpt"
'            report.FormulaFields(0).Text = "MINDOJ = '" & txtFrom.Text & "'"
'            .Formulas(1) = "MAXDOJ = '" & txtTo.Text & "'"
'            .ReportTitle = "Insurance Information"
'            .Destination = crptToWindow
        
           Else
'           Report.FormulaFields(4).Text = ""
'            Report.FormulaFields(5).Text = ""
        Set Report = Appl.OpenReport(ReportPath & "rptallcom.rpt")

            Report.ReportTitle = "Insurance Information"
            Report.FormulaFields(4).Text = "'" & txtFrom.Text & "'"
            Report.FormulaFields(5).Text = "'" & txtTo.Text & "'"
            
           
'           report.FormulaFields(0).Text = ""
'            .Formulas(1) = ""
'            .ReportFileName = ReportPath & "rptallcom.rpt"
'            .PrintFileName = ReportPath & "rptallcom.rpt"
'            report.FormulaFields(0).Text = "MINDOJ = '" & txtFrom.Text & "'"
'            .Formulas(1) = "MAXDOJ = '" & txtTo.Text & "'"
'            .ReportTitle = "Insurance Information"
'            .Destination = crptToWindow
           
           
        End If
        
        
        ElseIf chkINC.Value = 0 And chkAbsentReport.Value = 1 Then
        
        Set Report = Appl.OpenReport(ReportPath & "Attendance\rptAbsent.rpt")
'        MainComm.CommandText = "DELETE FROM Temp_Insurance_Data_2"
'        MainComm.Execute --off
        StrRecord = "Select * From Insurance_Data Where Comid = " & CompanyID & " And Status >=" & txtAbsent.Text & "  Order By Department,Section,EmployeeCode"
        Rs_rpt.Open StrRecord, MainConn, 3, 3
        
'        MainComm.CommandText = "Insert into Temp_Insurance_Data_2 " & StrRecord & ""
'        MainComm.Execute --off
'            .ReportFileName = ReportPath & "Attendance\rptAbsent.rpt"
'            .PrintFileName = ReportPath & "Attendance\rptAbsent.rpt"
'            .SQLQuery = "Select * From Insurance_Data Where Comid = " & CompanyID & " And Status >=" & txtAbsent.Text & "  Order By Department,Section,EmployeeCode"
            '.ReportTitle = "Employee Information"
            '.Destination = crptToWindow
         
        
        
        End If
'            ElseIf FrmCatLeft.Tag = 1 Then
'            .ReportFileName = ReportPath & "rptInsuranceLeftEmp.rpt"
'            .PrintFileName = ReportPath & "rptInsuranceLeftEmp.rpt"
'            .ReportTitle = "Employee Information"
'            .Destination = crptToWindow
'            End If
'        .PrintReport
'            report.FormulaFields(0).Text = ""
'            .Formulas(1) = ""

    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1




'Report.FormulaFields(4).Text = ""
'            Report.FormulaFields(5).Text = ""
'    End With
    '=======Delete The Insurance Data==============
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    MousePointer = 11
    MainConn.BeginTrans
        MainComm.CommandText = "Delete From Insurance_Data Where Comid = " & CompanyID & " "
        MainComm.Execute
    MainConn.CommitTrans
    MousePointer = 0
    StrManPower = 0
    txtFrom.Enabled = True
    txtTo.Enabled = True
End Sub

Private Sub Command2_Click()
    If strUserlogvar <> cnstUserlogvar Then Exit Sub
    
    If Height = 4950 Then
        Height = 2955
        cmdGenerate.Enabled = False
        cmbMonth.SetFocus
    Else
        Height = 4950
        cmdGenerate.Enabled = True
        txtFrom.SetFocus
    End If
End Sub

Private Sub Form_Load()
    
    Call prcMakeCenter(Me)
    Call DeptName(cboDept)
    MDIfrmMain.lblCaption.Caption = "Report - Insurance Information"
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"

    txtYear.Text = PeriodYear
    Call prcMonthName(cmbMonth)
    cmbMonth.ListIndex = Month(Date) - 1
    
    ' ' Call prcConReport(CrystalReport1)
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
    'StrManPower = 0
    'cmdGenerate.Enabled = True '
    txtYear.Enabled = False
    cmbMonth.Enabled = False
    FrmDept.Enabled = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmrptInsurance = Nothing
End Sub

Private Sub txtFrom_GotFocus()
    Call fncGotFocus(txtFrom)
End Sub

Private Sub txtFrom_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFrom_LostFocus()
    Call FormatDate(txtFrom)
End Sub

Private Sub txtTo_GotFocus()
    Call fncGotFocus(txtTo)
End Sub

Private Sub txtTo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtTo_LostFocus()
    Call FormatDate(txtTo)
End Sub

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


