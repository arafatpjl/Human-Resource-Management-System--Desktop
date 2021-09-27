VERSION 5.00
Begin VB.Form frmOTPaidEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   9480
   ClientLeft      =   2040
   ClientTop       =   2430
   ClientWidth     =   11700
   ControlBox      =   0   'False
   Icon            =   "frmOTPaidEntry.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9480
   ScaleWidth      =   11700
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      Height          =   3495
      Left            =   120
      TabIndex        =   17
      Top             =   1200
      Width           =   4815
      Begin VB.ComboBox cboMonthName 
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
         Height          =   315
         Left            =   2280
         Style           =   2  'Dropdown List
         TabIndex        =   23
         ToolTipText     =   "Select Name of Month"
         Top             =   360
         Width           =   2415
      End
      Begin VB.ComboBox cboEmpCode 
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
         Height          =   315
         Left            =   2280
         Sorted          =   -1  'True
         TabIndex        =   22
         ToolTipText     =   "Select Employee Code No."
         Top             =   2280
         Width           =   2415
      End
      Begin VB.ComboBox cboDept 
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
         Height          =   315
         Left            =   2280
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   21
         ToolTipText     =   "Select Name of Department"
         Top             =   840
         Width           =   2415
      End
      Begin VB.ComboBox cboSubDept 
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
         Height          =   315
         Left            =   2280
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   20
         ToolTipText     =   "Select Sub Department"
         Top             =   1320
         Width           =   2415
      End
      Begin VB.ComboBox cboFromCode 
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
         Height          =   315
         Left            =   2280
         Sorted          =   -1  'True
         TabIndex        =   19
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   2415
      End
      Begin VB.CheckBox chkShow 
         Caption         =   "Show Emp Code Department wise"
         Enabled         =   0   'False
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
         Height          =   405
         Left            =   240
         TabIndex        =   18
         Top             =   2760
         Width           =   1605
      End
      Begin VB.Label Label13 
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
         Left            =   2040
         TabIndex        =   33
         Top             =   360
         Width           =   255
      End
      Begin VB.Label Label29 
         Caption         =   "Name of Month"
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
         Left            =   240
         TabIndex        =   32
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label11 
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
         Height          =   255
         Left            =   2040
         TabIndex        =   31
         Top             =   2280
         Width           =   255
      End
      Begin VB.Label Label9 
         Caption         =   "To Emp Code"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   30
         Top             =   2280
         Width           =   1335
      End
      Begin VB.Label Label58 
         Caption         =   "Name of Department"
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
         Left            =   240
         TabIndex        =   29
         Top             =   840
         Width           =   1815
      End
      Begin VB.Label Label13 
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
         Left            =   2040
         TabIndex        =   28
         Top             =   840
         Width           =   255
      End
      Begin VB.Label Label60 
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
         Left            =   2040
         TabIndex        =   27
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label Label59 
         Caption         =   "Sub Department"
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
         Left            =   240
         TabIndex        =   26
         Top             =   1320
         Width           =   1455
      End
      Begin VB.Label lblFrom 
         Caption         =   "From Emp Code"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   25
         Top             =   1800
         Width           =   1335
      End
      Begin VB.Label lblFrom1 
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
         Left            =   2040
         TabIndex        =   24
         Top             =   1800
         Width           =   255
      End
   End
   Begin VB.TextBox txtDate 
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
      Height          =   315
      Left            =   360
      TabIndex        =   13
      Top             =   5220
      Width           =   1665
   End
   Begin VB.CommandButton cmdAddPresent 
      Caption         =   "Add Present Emp."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   360
      TabIndex        =   12
      Top             =   5640
      Width           =   1695
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H80000013&
      Caption         =   "&Paid"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6600
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H80000013&
      Caption         =   "&Unpaid"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   7110
      Width           =   1695
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H80000013&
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
      Height          =   415
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   7620
      Width           =   1695
   End
   Begin VB.CommandButton cmdRemoveAll 
      BackColor       =   &H00C0C000&
      Caption         =   "Remove &All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   2880
      TabIndex        =   2
      Top             =   5940
      Width           =   1695
   End
   Begin VB.CommandButton cmdRemove 
      BackColor       =   &H00C0C000&
      Caption         =   "&Remove"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   2880
      TabIndex        =   1
      Top             =   5430
      Width           =   1695
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add to List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   2880
      TabIndex        =   0
      Top             =   4920
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   2520
      TabIndex        =   10
      Top             =   4680
      Width           =   2415
   End
   Begin VB.Frame Frame2 
      Height          =   1815
      Left            =   2520
      TabIndex        =   11
      Top             =   6360
      Width           =   2415
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   315
      Left            =   9600
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   7
      Top             =   8160
      Width           =   1935
   End
   Begin VB.ListBox CodeList 
      BackColor       =   &H80000016&
      Columns         =   5
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   6780
      ItemData        =   "frmOTPaidEntry.frx":0442
      Left            =   5040
      List            =   "frmOTPaidEntry.frx":0444
      Sorted          =   -1  'True
      TabIndex        =   6
      Top             =   1320
      Width           =   6495
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   16
      Top             =   8520
      Width           =   11775
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   11775
   End
   Begin VB.Label Label4 
      Caption         =   "Present Date  : "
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
      Left            =   360
      TabIndex        =   14
      Top             =   4920
      Width           =   1305
   End
   Begin VB.Label Label1 
      Caption         =   "Total"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8520
      TabIndex        =   9
      Top             =   8160
      Width           =   495
   End
   Begin VB.Label lblFrom1 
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
      Left            =   9360
      TabIndex        =   8
      Top             =   8160
      Width           =   255
   End
End
Attribute VB_Name = "frmOTPaidEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
  chkShow.Enabled = True
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then cboSubDept.SetFocus
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  cmdAdd.SetFocus
End If
End Sub
Private Sub cboEmpCode_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub cboFromCode_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  cboEmpCode.SetFocus
End If
End Sub
Private Sub cboFromCode_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub cboFromCode_LostFocus()
  cboEmpCode.Text = cboFromCode.Text
End Sub
Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  cboDept.SetFocus
End If
End Sub
Private Sub cboSubDept_Click()
  cboFromCode.Clear
  cboEmpCode.Clear
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  cboFromCode.SetFocus
End If
End Sub
Private Sub cboSubDept_LostFocus()
If cboMonthName.Text <> "" And cboDept.Text <> "" And cboSubDept.Text <> "" Then
  If boJRMgt = True And boSRMgt = True Then
    EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
    EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
  ElseIf boJRMgt = True Then
    EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
    EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
  Else
    If Mid(cboDept.Text, 1, 5) = "STAFF" Then
        EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
        EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
    Else
        EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
        EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
    End If
  End If
End If
End Sub
Private Sub chkShow_Click()
  If chkShow.Value = 0 Then Exit Sub
  cboFromCode.Clear
  cboEmpCode.Clear
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  If boJRMgt = True Then
    StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
              & " AND (Employee_Information.ComID = Salary_And_Wages.ComID) WHERE (((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
              & " AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Employee_Information.WStatus)='J')) GROUP BY Salary_And_Wages.EmployeeCode;"
  Else
    StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
              & " AND (Employee_Information.ComID = Salary_And_Wages.ComID) WHERE (((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
              & " AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Employee_Information.WStatus)='W')) GROUP BY Salary_And_Wages.EmployeeCode;"
  End If
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      cboFromCode.AddItem r![EmployeeCode]
      cboEmpCode.AddItem r![EmployeeCode]
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing
  chkShow.Value = 0
End Sub
Private Sub cmdAdd_Click()
Screen.MousePointer = vbHourglass
Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM OverTime_Entry WHERE ComID=" & CompanyID & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'" _
          & " AND HeldUp=0 AND DeptName='" & cboDept.Text & "' AND EmployeeCode BETWEEN '" & cboFromCode.Text & "' AND '" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    CodeList.AddItem r![EmployeeCode]
    txtTotal.Text = CStr(CodeList.ListCount)
    r.MoveNext
  Loop
End If
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdAddPresent_Click()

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
CodeList.Clear
txtTotal.Text = ""
Screen.MousePointer = vbHourglass
Set r = New ADODB.Recordset
If boJRMgt = True Then
  StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
            & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
            & " AND (Employee_Information.WStatus = 'J') AND (Employee_Information.MLeave = 0) AND (Employee_Information.Department = '" & cboDept.Text & "')" _
            & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
Else
  StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
            & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
            & " AND (Employee_Information.WStatus = 'W') AND (Employee_Information.MLeave = 0) AND (Employee_Information.Department = '" & cboDept.Text & "')" _
            & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
End If
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    CodeList.AddItem r![EmpCode]
    txtTotal.Text = CStr(CodeList.ListCount)
    r.MoveNext
  Loop
Else
  MsgBox "No record found", vbInformation, cnstMsgInfo
End If
r.Close
Set r = Nothing
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdClose_Click()
Unload Me
End Sub
Private Sub cmdRemove_Click()
If CodeList.ListIndex >= 0 Then
  CodeList.RemoveItem (CodeList.ListIndex)
  txtTotal.Text = CStr(CodeList.ListCount)
End If
End Sub
Private Sub cmdRemoveAll_Click()
CodeList.Clear
txtTotal.Text = ""
End Sub
Private Sub cmdSave_Click()

If CodeList.ListCount = 0 Then
  MsgBox "Record not found to Paid", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Paid the overtime of existing employee", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then
  Exit Sub
End If

On Error GoTo ErrorHandler

Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command

MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

For intI = 1 To CodeList.ListCount

  CodeList.ListIndex = CodeList.ListIndex + 1
  
  MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET Paid = 1 WHERE ComID=" & CompanyID & "" _
      & " AND EmployeeCode='" & CodeList.Text & "'AND Month ='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND Paid = 0 ;"
  
  MainComm.Execute
  
Next intI

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

CodeList.Clear
txtTotal.Text = ""

Screen.MousePointer = vbDefault

End Sub
Private Sub Command1_Click()

If CodeList.ListCount = 0 Then
  MsgBox "Record not found to Unpaid", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Unpaid the overtime of existing employee", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then
  Exit Sub
End If

On Error GoTo ErrorHandler

Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command

MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

For intI = 1 To CodeList.ListCount

  CodeList.ListIndex = CodeList.ListIndex + 1
  
  MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET Paid = 0 WHERE ComID=" & CompanyID & "" _
      & " AND EmployeeCode='" & CodeList.Text & "'AND Month ='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND Paid = 1 ;"
  
  MainComm.Execute
  
Next intI

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

CodeList.Clear
txtTotal.Text = ""

Screen.MousePointer = vbDefault

End Sub
Private Sub Form_Load()

'Me.Height = 7020
'Me.width = 11940
'Me.Left = 0
'Me.Top = 0
Top = (frmOTPaidEntry.Height - Height) / 2
  Left = (frmOTPaidEntry.width - width) / 2 + 1600
  
MDIfrmMain.lblCaption.Caption = "Overtime Paid / Unpaid Entry"
prcMonthName cboMonthName
cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
DeptName cboDept

End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmOTPaidEntry = Nothing
End Sub

Private Sub txtDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtDate_LostFocus()
  If Len(txtDate) = 0 Then Exit Sub
  txtDate.Text = FormatDate(txtDate)
End Sub

