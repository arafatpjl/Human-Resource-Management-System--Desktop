VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form frmMonthlyProcess 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   2685
   ClientLeft      =   2970
   ClientTop       =   2895
   ClientWidth     =   4860
   Icon            =   "frmMonthlyProcess.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2685
   ScaleWidth      =   4860
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chk30Days 
      Caption         =   "Calculate 30 days Pay"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   225
      Left            =   1620
      TabIndex        =   18
      Top             =   1530
      Width           =   1995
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
      Left            =   2040
      TabIndex        =   17
      Top             =   1470
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton cmdOT 
      BackColor       =   &H00C0C000&
      Caption         =   "&OT"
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
      Left            =   4380
      TabIndex        =   16
      Top             =   1920
      Width           =   405
   End
   Begin VB.TextBox txtFrDate 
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
      Left            =   210
      TabIndex        =   15
      Top             =   1470
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
      Caption         =   "&S"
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
      Left            =   5070
      TabIndex        =   14
      Top             =   1920
      Width           =   345
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "&Preview"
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
      Left            =   540
      TabIndex        =   13
      Top             =   1920
      Width           =   1185
   End
   Begin VB.TextBox txtYear 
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
      Left            =   1620
      MaxLength       =   4
      TabIndex        =   0
      Top             =   120
      Width           =   885
   End
   Begin VB.ComboBox cboMonth 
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
      Left            =   2580
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   2085
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00C0C000&
      Caption         =   "&Update"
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
      Height          =   375
      Left            =   3120
      TabIndex        =   4
      Top             =   1920
      Width           =   1185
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
      Left            =   1830
      TabIndex        =   5
      Top             =   1920
      Width           =   1185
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
      Left            =   1620
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   600
      Width           =   3045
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
      Left            =   1620
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1080
      Width           =   3045
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   60
      Top             =   1890
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSComctlLib.ProgressBar ProgBar 
      Align           =   2  'Align Bottom
      Height          =   285
      Left            =   0
      TabIndex        =   10
      Top             =   2400
      Visible         =   0   'False
      Width           =   4860
      _ExtentX        =   8573
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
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
      Left            =   1380
      TabIndex        =   12
      Top             =   120
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Month Name"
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
      TabIndex        =   11
      Top             =   120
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
      Left            =   1350
      TabIndex        =   9
      Top             =   600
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
      Left            =   210
      TabIndex        =   8
      Top             =   600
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
      Left            =   210
      TabIndex        =   7
      Top             =   1080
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
      Left            =   1350
      TabIndex        =   6
      Top             =   1080
      Width           =   255
   End
End
Attribute VB_Name = "frmMonthlyProcess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdOT_Click()

'Dim V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One As Byte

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
If Len(cboSubDept) = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

MainComm.CommandText = "DELETE * FROM Temp_M_Process_Final;"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Temp_M_Process_Final(EmpCode,OTHrs,RestOt,OtFDay,OtExtF,DeptName,SubDept,SubHeader) SELECT EmpCode,OTHrs,RestOt,OtFDay,OtExtF,DeptName,SubDept," _
      & " UCase('For the month of  ' & [Emp_Monthly_Attend]![dtMonth] & ', ' & [Emp_Monthly_Attend]![dtYear]) AS SubHeader FROM Emp_Monthly_Attend WHERE ((ComID=" & CompanyID & ")" _
      & " AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
MainComm.Execute

StrRecord = "SELECT EmpCode From Temp_M_Process_Final GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount = 0 Then
  MsgBox "Attendance not found", vbInformation, cnstMsgInfo
  AttenDBConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
R.Close

MainComm.CommandText = "DELETE * FROM Temp_Emp_Info_Update;"
MainComm.Execute

''StrRecord = "SELECT ComID,EmployeeCode,[Name],Designation From Employee_Information Where ((ComID=" & CompanyID & ") AND (WStatus='W'));"
StrRecord = "SELECT EmployeeCode,[Name],Designation From Employee_Information Where ((ComID=" & CompanyID & ")" _
          & " And ([Section]='" & cboSubDept.Text & "') And (Department='" & cboDept.Text & "') And (WStatus='W'));"
''''StrRecord = "SELECT EmployeeCode,RatePay From Salary_And_Wages WHERE Month='" & cboMonth.Text & "' AND Year='2005' AND LEFT(EmployeeCode,3)='STF' AND ComID=" & CompanyID & ";"
''''StrRecord = "SELECT EmpCode,AbsPay FROM Temp_M_Process_Final;"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "INSERT INTO Temp_Emp_Info_Update(ComID,EmpCode,EmpName,EmpDesig)VALUES(" & R![ComID] & ",'" & R![EmployeeCode] & "','" & R![Name] & "','" & R![Designation] & "');"
    'MainComm.CommandText = "UPDATE Temp_M_Process_Final SET CurrPay=" & R![RatePay] & ",AbsPay=" & CInt((R![RatePay] / 30) * 2) & " WHERE EmpCode='" & R![EmployeeCode] & "' AND EmpNP > 0;"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'========================================
''StrRecord = "SELECT EmployeeCode From Employee_Information Where ((LEFT(EmployeeCode,3)='STF') AND (ComID=" & CompanyID & ") AND (JoiningDate >= '01-Feb-2005'));"
''R.Open StrRecord, MainConn, adOpenStatic
''If R.RecordCount > 0 Then
''  Do Until R.EOF
''    MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttBonus='D' WHERE EmpCode='" & R![EmployeeCode] & "';"
''    MainComm.Execute
''    R.MoveNext
''  Loop
''End If
''R.Close
''
''StrRecord = "SELECT EmpCode,AbsPay FROM Temp_M_Process_Final WHERE EmpNP > 0;"
''R.Open StrRecord, AttenDBConn, adOpenStatic
''If R.RecordCount > 0 Then
''  Do Until R.EOF
''    NoteCounting CInt(R![AbsPay]), V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
''    MainComm.CommandText = "UPDATE Temp_M_Process_Final SET D500=" & V_FiveH & ",D100=" & V_OneH & ",D50=" & V_Fifty & ",D20=" & V_Twenty & ",D10=" & V_Ten & ",D05=" & V_Five & ",D02=" & V_Two & ",D01=" & V_One & " WHERE EmpCode='" & R![EmpCode] & "';"
''    MainComm.Execute
''    R.MoveNext
''  Loop
''End If
''R.Close
''==========================================

MainComm.CommandText = "DELETE * FROM Temp_M_Process_Final WHERE RestOT=0;"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_M_Process_Final INNER JOIN Temp_Emp_Info_Update ON (Temp_M_Process_Final.EmpCode = Temp_Emp_Info_Update.EmpCode)" _
      & " SET Temp_M_Process_Final.EmpName = [Temp_Emp_Info_Update]![EmpName],Temp_M_Process_Final.EmpDesig = [Temp_Emp_Info_Update]![EmpDesig];"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_M_Process_Final SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "';"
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

CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\monthly process ot.rpt"
CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdPrint_Click()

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
If Len(cboSubDept) = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

MainComm.CommandText = "DELETE * FROM Temp_M_Process_Final;"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Temp_M_Process_Final(EmpCode,AttDay,LeaveDay,THoliDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP," _
      & " DeptName,SubDept,SubHeader) SELECT EmpCode,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept," _
      & " UCase('For the month of  ' & [Emp_Monthly_Attend]![dtMonth] & ', ' & [Emp_Monthly_Attend]![dtYear]) AS SubHeader FROM Emp_Monthly_Attend WHERE ((ComID=" & CompanyID & ")" _
      & " AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
MainComm.Execute

StrRecord = "SELECT EmpCode From Temp_M_Process_Final GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount = 0 Then
  MsgBox "Attendance not found", vbInformation, cnstMsgInfo
  AttenDBConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
R.Close

MainComm.CommandText = "UPDATE Temp_M_Process_Final SET FoodDay=[FoodDay]+[OtFDay],ExtFDay=[ExtFDay]+[OtExtF];"
MainComm.Execute

MainComm.CommandText = "DELETE * FROM Temp_Emp_Info_Update;"
MainComm.Execute

StrRecord = "SELECT EmployeeCode,[Name],Designation From Employee_Information Where ((ComID=" & CompanyID & ")" _
          & " And ([Section]='" & cboSubDept.Text & "') And (Department='" & cboDept.Text & "') And (WStatus='W'));"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "INSERT INTO Temp_Emp_Info_Update(EmpCode,EmpName,EmpDesig)VALUES('" & R![EmployeeCode] & "','" & R![Name] & "','" & R![Designation] & "');"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

MainComm.CommandText = "UPDATE Temp_M_Process_Final INNER JOIN Temp_Emp_Info_Update ON (Temp_M_Process_Final.EmpCode = Temp_Emp_Info_Update.EmpCode)" _
      & " SET Temp_M_Process_Final.EmpName = [Temp_Emp_Info_Update]![EmpName],Temp_M_Process_Final.EmpDesig = [Temp_Emp_Info_Update]![EmpDesig];"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_M_Process_Final SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "';"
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

CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\monthly process.rpt"
CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdShow_Click()
  cmdUpdate.Enabled = True
End Sub
Private Sub cmdUpdate_Click()

Dim bytMonth As Byte, strDate As String, strEmpSt As String
Dim boFullOT As Boolean, boShiftN As Boolean, dtMints As Date, sngAttDay As Single
Dim strJoinDt As String, strDept As String, strSubDept As String, strDaySt As String * 1

Dim dtSIn As Date, dtSLate As Date, dtSBreak As Date
Dim dtSRegHrs As Date, dtSOut As Date, dtAllowOT As Date
Dim dtIn As Date, dtOut As Date, dtLateHrs As Date
Dim dtTotalHrs As Date, dtOTHrs As Date, dtExtOT As Date, dtRestOT As Date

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
If Len(cboSubDept) = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

Screen.MousePointer = vbHourglass
Set R = New ADODB.Recordset
StrRecord = "SELECT DeptName,SubDeptName FROM Salary_And_Wages WHERE (([Month]='" & cboMonth.Text & "') AND ([Year]='" & txtYear.Text & "')" _
          & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
  Screen.MousePointer = vbDefault
  'Exit Sub
End If
R.Close
Screen.MousePointer = vbDefault

bytMonth = 0
StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & cboMonth.Text & "' GROUP BY SLNo;"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then bytMonth = R![SLNo]
R.Close

StrRecord = "SELECT prMonth From Daily_Process_Status Where ((prYear=" & txtYear.Text & ")" _
          & " And (ComID=" & CompanyID & ") And (Status Is Null)) GROUP BY prMonth HAVING prMonth=" & bytMonth & ";"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Daily Process Status is Empty", vbInformation, cnstMsgInfo
  Exit Sub
End If
R.Close

StrRecord = "SELECT Min(prDate) AS FirstDt From Daily_Process_Status GROUP BY prMonth,prYear" _
          & " HAVING ((prMonth=" & bytMonth & ") AND (prYear=" & txtYear.Text & "));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then txtFrDate.Text = Format(R![FirstDt], cnstDtFrmtI)
R.Close

StrRecord = "SELECT Max(prDate) AS LastDt From Daily_Process_Status GROUP BY prMonth,prYear" _
          & " HAVING ((prMonth=" & bytMonth & ") AND (prYear=" & txtYear.Text & "));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then txtToDate.Text = Format(R![LastDt], cnstDtFrmtI)
R.Close

ProgBar.Visible = True
ProgBar.Min = 0
ProgBar.Value = 0

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R1 = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

'=== Add Current Employee from Payroll ==='

MainComm.CommandText = "DELETE * FROM Temp_Emp_Info_Update;"
MainComm.Execute
MainComm.CommandText = "DELETE * FROM Temp_Leave_Update;"
MainComm.Execute

StrRecord = "SELECT ComID,EmployeeCode,[Name],Designation,Department,[Section],JoiningDate,BusAvail From Employee_Information Where (([Section]='" & cboSubDept.Text & "')" _
          & " And (Department='" & cboDept.Text & "') And (MLeft=0) And (WStatus='W')) GROUP BY ComID,EmployeeCode,[Name],Designation,Department,[Section],JoiningDate,BusAvail HAVING ComID=" & CompanyID & ";"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    MainComm.CommandText = "INSERT INTO Temp_Emp_Info_Update(ComID,EmpCode,JoinDate,EmpName,EmpDesig,DeptName,SubDept,BusAvail)" _
          & " VALUES(" & R![ComID] & ",'" & R![EmployeeCode] & "','" & Format(R![JoiningDate], cnstDtFrmtI) & "'," _
          & " '" & R![Name] & "','" & R![Designation] & "','" & R![Department] & "','" & R![Section] & "','" & R![BusAvail] & "');"
    MainComm.Execute
    ProgBar.Value = ProgBar.Value + 1
    R.MoveNext
  Loop
End If
R.Close

strJoinDt = "#" + Format(txtToDate.Text, cnstDtFrmtI) + "#"
MainComm.CommandText = "DELETE * FROM Temp_Emp_Info_Update WHERE JoinDate > " & strJoinDt & ";"
MainComm.Execute

StrRecord = "SELECT DeptName From Temp_Emp_Info_Update GROUP BY DeptName;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount = 0 Then
  MsgBox "No Employee Found", vbInformation, cnstMsgInfo
  AttenDBConn.RollbackTrans
  Screen.MousePointer = vbDefault
  ProgBar.Visible = False
  Exit Sub
End If
R.Close

'=== Add In/Out Time ==='

MainComm.CommandText = "DELETE * FROM Temp_Daily_Time_Update;"
MainComm.Execute
MainComm.CommandText = "DELETE * FROM Temp_M_Process_Sub;"
MainComm.Execute

strDate = "#" + Format(txtFrDate.Text, cnstDtFrmtI) + "#"

MainComm.CommandText = "INSERT INTO Temp_Daily_Time_Update(ComID,DailyDate,EmpCode,DailyTime) SELECT Emp_Daily_Time.ComID,Emp_Daily_Time.DailyDate,Emp_Daily_Time.EmpCode,Emp_Daily_Time.DailyTime" _
      & " FROM Emp_Daily_Time INNER JOIN Temp_Emp_Info_Update ON (Emp_Daily_Time.ComID = Temp_Emp_Info_Update.ComID) AND (Emp_Daily_Time.EmpCode = Temp_Emp_Info_Update.EmpCode)" _
      & " WHERE (((Emp_Daily_Time.ComID)=" & CompanyID & ") AND ((Emp_Daily_Time.DailyDate) Between " & strDate & " And " & strJoinDt & "));"
MainComm.Execute

'=== Add Daily Date (if In/Out Nill but Extra OT not Nill) ==='

MainComm.CommandText = "DELETE * FROM Temp_Absent_Update;"
MainComm.Execute

dtIn = Format("00:00", "HH:mm")
MainComm.CommandText = "INSERT INTO Temp_Absent_Update(EmpCode,prDate) SELECT Emp_Daily_Extra_OT.EmpCode,Emp_Daily_Extra_OT.DailyDate FROM Emp_Daily_Extra_OT LEFT JOIN Temp_Daily_Time_Update" _
      & " ON Emp_Daily_Extra_OT.DailyDate = Temp_Daily_Time_Update.DailyDate WHERE (((Emp_Daily_Extra_OT.DailyDate) Between " & strDate & " And " & strJoinDt & ")" _
      & " AND ((Temp_Daily_Time_Update.DailyDate) Is Null) AND ((Emp_Daily_Extra_OT.ComID)=" & CompanyID & "))GROUP BY Emp_Daily_Extra_OT.EmpCode, Emp_Daily_Extra_OT.DailyDate;"
MainComm.Execute
MainComm.CommandText = "INSERT INTO Temp_Daily_Time_Update(ComID,DailyDate,EmpCode,DailyTime) SELECT " & CompanyID & " AS ComID,Temp_Absent_Update.prDate,Temp_Absent_Update.EmpCode,'" & CStr(dtIn) & "' AS DailyTime FROM Temp_Absent_Update;"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Temp_M_Process_Sub(ComID,DailyDate,EmpCode,TimeIn,TimeOut) SELECT Temp_Daily_Time_Update.ComID,Temp_Daily_Time_Update.DailyDate," _
      & " Temp_Daily_Time_Update.EmpCode,Min(Temp_Daily_Time_Update.DailyTime) AS TimeIn,Max(Temp_Daily_Time_Update.DailyTime) AS TimeOut FROM Temp_Daily_Time_Update INNER JOIN Temp_Emp_Info_Update" _
      & " ON Temp_Daily_Time_Update.EmpCode = Temp_Emp_Info_Update.EmpCode GROUP BY Temp_Daily_Time_Update.ComID,Temp_Daily_Time_Update.DailyDate,Temp_Daily_Time_Update.EmpCode;"
MainComm.Execute

'=== Update In/Out Time (Night Shift) ==='

'If chk30Days.Value = 0 Then
  MainComm.CommandText = "UPDATE Temp_M_Process_Sub INNER JOIN Emp_Daily_Shift_N ON (Temp_M_Process_Sub.EmpCode = Emp_Daily_Shift_N.EmpCode)" _
        & " AND (Temp_M_Process_Sub.DailyDate = Emp_Daily_Shift_N.DailyDate) AND (Temp_M_Process_Sub.ComID = Emp_Daily_Shift_N.ComID)" _
        & " SET Temp_M_Process_Sub.LateHrs = [Temp_M_Process_Sub]![TimeIn];"
  MainComm.Execute
  MainComm.CommandText = "UPDATE Temp_M_Process_Sub INNER JOIN Emp_Daily_Shift_N ON (Temp_M_Process_Sub.EmpCode = Emp_Daily_Shift_N.EmpCode)" _
        & " AND (Temp_M_Process_Sub.DailyDate = Emp_Daily_Shift_N.DailyDate) AND (Temp_M_Process_Sub.ComID = Emp_Daily_Shift_N.ComID)" _
        & " SET Temp_M_Process_Sub.TimeIn = [Temp_M_Process_Sub]![TimeOut];"
  MainComm.Execute
  MainComm.CommandText = "UPDATE Temp_M_Process_Sub INNER JOIN Emp_Daily_Shift_N ON (Temp_M_Process_Sub.EmpCode = Emp_Daily_Shift_N.EmpCode)" _
        & " AND (Temp_M_Process_Sub.DailyDate = Emp_Daily_Shift_N.DailyDate) AND (Temp_M_Process_Sub.ComID = Emp_Daily_Shift_N.ComID)" _
        & " SET Temp_M_Process_Sub.TimeOut = [Temp_M_Process_Sub]![LateHrs];"
  MainComm.Execute

  StrRecord = "SELECT Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate,Temp_M_Process_Sub.TimeIn,Temp_M_Process_Sub.TimeOut FROM Emp_Daily_Shift_N" _
            & " INNER JOIN Temp_M_Process_Sub ON (Emp_Daily_Shift_N.DailyDate = Temp_M_Process_Sub.DailyDate) AND (Emp_Daily_Shift_N.EmpCode = Temp_M_Process_Sub.EmpCode)" _
            & " AND (Emp_Daily_Shift_N.ComID = Temp_M_Process_Sub.ComID) GROUP BY Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate,Temp_M_Process_Sub.TimeIn,Temp_M_Process_Sub.TimeOut;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      strDate = "#" + Format(R![DailyDate], cnstDtFrmtI) + "#"
      dtIn = CDate(Format(R![TimeIn], "HH:mm"))
      dtOut = CDate(Format(R![TimeOut], "HH:mm"))
      
      If dtIn = dtOut And dtIn < "12:00" Then
        MainComm.CommandText = "DELETE * FROM Temp_M_Process_Sub WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"
        MainComm.Execute
      Else
        dtOut = Format("00:00", "HH:mm")
        strJoinDt = "#" + Format(CDate(R![DailyDate]) + 1, cnstDtFrmtI) + "#"
        StrRecord = "SELECT Min(DailyTime) AS TimeOut From Emp_Daily_Time WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strJoinDt & ")" _
                  & " AND (ComID=" & CompanyID & ")) HAVING Min(DailyTime) Is Not Null;"
        R1.Open StrRecord, AttenDBConn, adOpenStatic
        If R1.RecordCount > 0 Then dtOut = CDate(Format(R1![TimeOut], "HH:mm"))
        R1.Close
        
        MainComm.CommandText = "UPDATE Temp_M_Process_Sub SET TimeOut='" & CStr(dtOut) & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"
        MainComm.Execute
      End If
      R.MoveNext
    Loop
  End If
  R.Close
'End If

'=== Update All Status without Pure Absent ==='

StrRecord = "SELECT TimeIn,TimeLate,BreakHrs,RegHrs,AllowOT,TimeOut FROM Emp_Shift_Entry WHERE ShiftID=1 GROUP BY TimeIn,TimeLate,BreakHrs,RegHrs,AllowOT,TimeOut;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  dtSIn = CDate(Format(R![TimeIn], "HH:mm"))
  dtSLate = CDate(Format(R![TimeLate], "HH:mm"))
  dtSBreak = CDate(Format(R![BreakHrs], "HH:mm"))
  dtSRegHrs = CDate(Format(R![RegHrs], "HH:mm"))
  dtAllowOT = CDate(Format(R![AllowOT], "HH:mm"))
  'dtSOut = CDate(Format(R![TimeOut], "HH:mm"))
  dtSOut = dtSLate
End If
R.Close

MainComm.CommandText = "UPDATE Temp_M_Process_Sub SET TimeOut='00:00' WHERE [TimeIn]=[TimeOut];"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_M_Process_Sub INNER JOIN Temp_Emp_Info_Update ON (Temp_M_Process_Sub.EmpCode = Temp_Emp_Info_Update.EmpCode)" _
      & " AND (Temp_M_Process_Sub.ComID = Temp_Emp_Info_Update.ComID) SET Temp_M_Process_Sub.ShiftN = [Temp_Emp_Info_Update]![BusAvail];"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_M_Process_Sub INNER JOIN Daily_Process_Status ON (Temp_M_Process_Sub.ComID = Daily_Process_Status.ComID)" _
      & " AND (Temp_M_Process_Sub.DailyDate = Daily_Process_Status.prDate) SET Temp_M_Process_Sub.DayStatus = [Daily_Process_Status]![Status];"
MainComm.Execute

'strDept = "#" + Format("01-11-2004", cnstDtFrmtI) + "#"
'strSubDept = "#" + Format("12-11-2004", cnstDtFrmtI) + "#"

ProgBar.Min = 0
ProgBar.Value = 0
StrRecord = "SELECT EmpCode,DailyDate,TimeIn,TimeOut,DayStatus,ShiftN FROM Temp_M_Process_Sub ORDER BY EmpCode,DailyDate;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    strDate = "#" + Format(R![DailyDate], cnstDtFrmtI) + "#"
    dtIn = CDate(Format(R![TimeIn], "HH:mm"))
    dtOut = CDate(Format(R![TimeOut], "HH:mm"))
    strDaySt = UCase(R![DayStatus])
    
    '=== If Emp Night Shift ==='
    boShiftN = False
    StrRecord = "SELECT ShiftN From Emp_Daily_Shift_N Where ((EmpCode='" & R![EmpCode] & "')" _
              & " And (DailyDate=" & strDate & ") And (ComID=" & CompanyID & ")) GROUP BY ShiftN HAVING ShiftN=True;"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then boShiftN = True
    R1.Close
    '========================'
    
    dtSLate = dtSOut
    If R![ShiftN] = "Y" Then dtSLate = Format((dtSLate + "00:05"), "HH:mm")

    dtTotalHrs = "00:00"
    If Format(dtOut, "HH:mm") <> "00:00" Then
      If boShiftN = False Then
        'If dtOut >= "19:45" And dtOut <= "20:45" Then dtOut = dtOut + "00:30"
        dtMints = Format((dtIn - dtSLate), "HH:mm")
        If dtIn <= dtSLate Or dtMints < "00:45" Then
          dtTotalHrs = Format(dtSIn - dtOut, "HH:mm")
        Else
          dtTotalHrs = Format(dtIn - dtOut, "HH:mm")
        End If
        If (dtTotalHrs > "7:00") And (dtOut < "19:45" Or dtOut > "20:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
        
        'If strDate >= strDept And strDate <= strSubDept Then
        '  If (dtTotalHrs > "7:00") And (dtOut >= "19:45" And dtOut <= "20:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
        'End If
      Else
        'If dtOut >= "07:45" And dtOut <= "08:45" Then dtOut = dtOut + "00:30"
        If dtIn < dtOut Then dtTotalHrs = Format(dtIn - dtOut, "HH:mm")
        If dtIn > dtOut Then dtTotalHrs = CDate(Format("12:00", "HH:mm")) + CDate(Format("12:00", "HH:mm")) - dtIn + dtOut
      End If
      'If dtTotalHrs > "7:00" Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
      
      dtMints = "00:" & CStr(Format(dtTotalHrs, "nn"))
      If dtMints >= "00:45" And dtMints <= "00:59" Then
        dtTotalHrs = Format((dtTotalHrs + "01:00" - dtMints), "HH:mm")
      ElseIf dtMints >= "00:25" And dtMints <= "00:44" Then
        dtTotalHrs = Format((dtTotalHrs + "00:30" - dtMints), "HH:mm")
      ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
        dtTotalHrs = Format((dtTotalHrs + "00:00" - dtMints), "HH:mm")
      End If
    End If
    
    dtLateHrs = "00:00"
    strEmpSt = "-"
    
    If strDaySt = "G" Or strDaySt = "W" Then
      If Format(dtIn, "HH:mm") <> "00:00" Then strEmpSt = strDaySt
      If dtIn > dtSLate And boShiftN = False Then
        dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
      End If
    Else
      If dtIn <> "00:00" And dtOut <> "00:00" And dtTotalHrs > "00:00" Then strEmpSt = "P"
      If strDaySt = "S" And chk30Days.Value = 0 Then strEmpSt = strDaySt
      If dtIn > dtSLate And boShiftN = False Then
        dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
        strEmpSt = "L"
      End If
      If dtTotalHrs > "00:00" And dtTotalHrs < "06:00" Then strEmpSt = "H" 'Half Day
      If dtTotalHrs > "00:00" And dtTotalHrs < "04:00" Then strEmpSt = "A" 'Absent Day
    End If
    
    '=== Add Emp Extra OT/Days ==='
    
    dtExtOT = "00:00"
    If strDaySt = "F" And boShiftN = False Then dtExtOT = "02:00" 'Hartal
    
    StrRecord = "SELECT ExtOT From Emp_Daily_Extra_OT Where ((EmpCode='" & R![EmpCode] & "') And (DailyDate=" & strDate & ") And (ComID=" & CompanyID & "));"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then
      If (Format(R![DailyDate], cnstDtFrmtI) = Format("11-02-2005", cnstDtFrmtI)) Or (Format(R![DailyDate], cnstDtFrmtI) = Format("21-02-2005", cnstDtFrmtI)) Or (Format(R![DailyDate], cnstDtFrmtI) = Format("25-02-2005", cnstDtFrmtI)) Then
        If Format(R1![ExtOT], "HH:mm") < "04:00" Then
          dtExtOT = dtExtOT + CDate(Format(R1![ExtOT], "HH:mm"))
        End If
      Else
        dtExtOT = dtExtOT + CDate(Format(R1![ExtOT], "HH:mm"))
      End If
    End If
    R1.Close

    '=== If Allow Full OT ==='
    boFullOT = False
    StrRecord = "SELECT FullOT From Emp_Daily_Full_OT Where ((EmpCode='" & R![EmpCode] & "')" _
              & " And (DailyDate=" & strDate & ") And (ComID=" & CompanyID & ")) GROUP BY FullOT HAVING FullOT=True;"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then boFullOT = True
    R1.Close

    dtOTHrs = dtExtOT
    dtRestOT = "00:00"
    If boFullOT = True Or strDaySt = "G" Or strDaySt = "W" Then
      dtOTHrs = Format((dtOTHrs + dtTotalHrs), "HH:mm")
      dtTotalHrs = "00:00"
      If dtAllowOT <> "00:00" Then
        dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
        dtOTHrs = dtAllowOT
      End If
    Else
      If chk30Days.Value = 0 Then
        If dtTotalHrs > dtSRegHrs Then dtOTHrs = Format(dtExtOT + (dtTotalHrs - dtSRegHrs), "HH:mm")
        If dtAllowOT <> "00:00" And dtOTHrs > dtAllowOT Then
          dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
          dtOTHrs = dtAllowOT
        End If
      End If
    End If
        
    MainComm.CommandText = "UPDATE Temp_M_Process_Sub SET LateHrs='" & CStr(dtLateHrs) & "',DailyHrs='" & CStr(dtTotalHrs) & "',OTHrs='" & CStr(dtOTHrs) & "'," _
          & " ExtOT='" & CStr(dtExtOT) & "',RestOT='" & CStr(dtRestOT) & "',EmpStatus='" & strEmpSt & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"
    MainComm.Execute
    ProgBar.Value = ProgBar.Value + 1
    R.MoveNext
  Loop
End If
R.Close

'=== Update Total Hrs (if Process Time In is Changed, Day Status="G" or "W") ==='

'StrRecord = "SELECT Temp_M_Process_Sub.DailyDate,Temp_M_Process_Sub.EmpCode,Temp_M_Process_Sub.TimeIn,Temp_M_Process_Sub.TimeOut,Daily_Process_Others.InTime," _
          & " Daily_Process_Others.LateTime FROM Daily_Process_Others INNER JOIN Temp_M_Process_Sub ON (Daily_Process_Others.prDate = Temp_M_Process_Sub.DailyDate)" _
          & " AND (Daily_Process_Others.ComID = Temp_M_Process_Sub.ComID);"
StrRecord = "SELECT Temp_M_Process_Sub.DailyDate,Temp_M_Process_Sub.EmpCode,Temp_M_Process_Sub.TimeIn,Temp_M_Process_Sub.TimeOut,Temp_M_Process_Sub.DailyHrs,Temp_M_Process_Sub.OTHrs," _
          & " Temp_M_Process_Sub.RestOT,Temp_M_Process_Sub.ExtOT,Temp_M_Process_Sub.EmpStatus,Temp_M_Process_Sub.DayStatus,Daily_Process_Others.InTime FROM Daily_Process_Others" _
          & " INNER JOIN Temp_M_Process_Sub ON (Daily_Process_Others.prDate = Temp_M_Process_Sub.DailyDate) AND (Daily_Process_Others.ComID = Temp_M_Process_Sub.ComID);"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    strDate = "#" + Format(R![DailyDate], cnstDtFrmtI) + "#"
    dtIn = Format(R![InTime], "HH:mm")
    dtOut = Format(R![TimeOut], "HH:mm")
    dtSLate = Format(R![TimeIn], "HH:mm")
    dtTotalHrs = Format(R![DailyHrs], "HH:mm")
    dtOTHrs = Format((R![OTHrs] + R![RestOt]), "HH:mm")
    dtExtOT = Format(R![ExtOT], "HH:mm")
    strEmpSt = UCase(R![EmpStatus])
    strDaySt = UCase(R![DayStatus])
    
    '=== If Emp Night Shift ==='
    boShiftN = False
    StrRecord = "SELECT ShiftN From Emp_Daily_Shift_N Where ((EmpCode='" & R![EmpCode] & "')" _
              & " And (DailyDate=" & strDate & ") And (ComID=" & CompanyID & ")) GROUP BY ShiftN HAVING ShiftN=True;"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then boShiftN = True
    R1.Close
    '========================'
    
    dtRestOT = "00:00"
    If Format(dtOut, "HH:mm") <> "00:00" Then
      If boShiftN = False Then
        If dtIn <= dtSIn Then       'dtIn=Change Shift In, dtSLate=Emp In, dtSIn=Shift In
          If dtSLate < dtIn Then
            dtRestOT = Format(dtIn - dtSIn, "HH:mm")
          ElseIf dtSLate >= dtIn Then
            dtRestOT = Format(dtSLate - dtSIn, "HH:mm")
          End If
        Else
          dtRestOT = Format(dtSIn - dtIn, "HH:mm")
        End If
      End If
      
      dtMints = "00:" & CStr(Format(dtRestOT, "nn"))
      If dtMints >= "00:45" And dtMints <= "00:59" Then
        dtRestOT = Format((dtRestOT + "01:00" - dtMints), "HH:mm")
      ElseIf dtMints >= "00:25" And dtMints <= "00:44" Then
        dtRestOT = Format((dtRestOT + "00:30" - dtMints), "HH:mm")
      ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
        dtRestOT = Format((dtRestOT + "00:00" - dtMints), "HH:mm")
      End If
      
      If strDaySt = "G" Or strDaySt = "W" Then
        dtOTHrs = Format(dtOTHrs + dtRestOT, "HH:mm")
      Else
        If dtIn <= dtSIn Then
          dtTotalHrs = Format(dtTotalHrs + dtRestOT, "HH:mm")
        Else
          dtTotalHrs = Format(dtTotalHrs - dtRestOT, "HH:mm")
        End If
        If dtTotalHrs > dtSRegHrs Then dtOTHrs = Format(dtExtOT + (dtTotalHrs - dtSRegHrs), "HH:mm")
      End If
      dtRestOT = "00:00"
    End If
    
    If dtAllowOT <> "00:00" And dtOTHrs > dtAllowOT Then
      dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
      dtOTHrs = dtAllowOT
    End If
    
    If strEmpSt <> "L" Then
      strEmpSt = "-"
      If strDaySt = "G" Or strDaySt = "W" Then
        If Format(dtIn, "HH:mm") <> "00:00" Then strEmpSt = strDaySt
      Else
        If dtIn <> "00:00" And dtOut <> "00:00" And dtTotalHrs > "00:00" Then strEmpSt = "P"
        If strDaySt = "S" And chk30Days.Value = 0 Then strEmpSt = strDaySt
        If dtTotalHrs > "00:00" And dtTotalHrs < "06:00" Then strEmpSt = "H" 'Half Day
        If dtTotalHrs > "00:00" And dtTotalHrs < "04:00" Then strEmpSt = "A" 'Absent Day
      End If
    End If

''    dtSIn = CDate(Format(R![InTime], "HH:mm"))
''    dtSLate = CDate(Format(R![LateTime], "HH:mm"))
''    dtIn = CDate(Format(R![TimeIn], "HH:mm"))
''    dtOut = CDate(Format(R![TimeOut], "HH:mm"))
''    strDate = "#" + Format(R![DailyDate], cnstDtFrmtI) + "#"
''
''    dtTotalHrs = "00:00"
''    If Format(dtOut, "HH:mm") <> "00:00" Then
''      If dtOut >= "19:45" And dtOut <= "20:45" Then dtOut = dtOut + "00:30"
''      dtMints = Format((dtIn - dtSLate), "HH:mm")
''      If dtIn <= dtSLate Or dtMints < "00:45" Then
''        dtTotalHrs = Format(dtSIn - dtOut, "HH:mm")
''      Else
''        dtTotalHrs = Format(dtIn - dtOut, "HH:mm")
''      End If
''      If dtTotalHrs >= "7:00" Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
''
''      dtMints = "00:" & CStr(Format(dtTotalHrs, "nn"))
''      If dtMints >= "00:45" And dtMints <= "00:59" Then
''        dtTotalHrs = Format((dtTotalHrs + "01:00" - dtMints), "HH:mm")
''      ElseIf dtMints >= "00:25" And dtMints <= "00:44" Then
''        dtTotalHrs = Format((dtTotalHrs + "00:30" - dtMints), "HH:mm")
''      ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
''        dtTotalHrs = Format((dtTotalHrs + "00:00" - dtMints), "HH:mm")
''      End If
''    End If
''
''    dtOTHrs = dtTotalHrs
''    dtExtOT = "00:00"
''    dtRestOT = "00:00"
''
''    '=== Add Emp Extra OT ==='
''    StrRecord = "SELECT ExtOT From Emp_Daily_Extra_OT Where ((EmpCode='" & R![EmpCode] & "') And (DailyDate=" & strDate & ") And (ComID=" & CompanyID & "));"
''    R1.Open StrRecord, AttenDBConn, adOpenStatic
''    If R1.RecordCount > 0 Then dtExtOT = CDate(Format(R1![ExtOT], "HH:mm"))
''    R1.Close
''
''    dtOTHrs = Format(dtOTHrs + dtExtOT, "HH:mm")
''    If dtAllowOT <> "00:00" Then
''      dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
''      dtOTHrs = dtAllowOT
''    End If
    
''    MainComm.CommandText = "UPDATE Temp_M_Process_Sub SET OTHrs='" & CStr(dtOTHrs) & "',ExtOT='" & CStr(dtExtOT) & "'," _
''          & " RestOT='" & CStr(dtRestOT) & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"
    
    MainComm.CommandText = "UPDATE Temp_M_Process_Sub SET DailyHrs='" & CStr(dtTotalHrs) & "',OTHrs='" & CStr(dtOTHrs) & "'," _
          & " RestOT='" & CStr(dtRestOT) & "',EmpStatus='" & strEmpSt & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'=== Update Absent Days ==='

MainComm.CommandText = "DELETE * FROM Temp_Absent_Update;"
MainComm.Execute

strDate = "#" + Format(txtFrDate.Text, cnstDtFrmtI) + "#"
strJoinDt = "#" + Format(txtToDate.Text, cnstDtFrmtI) + "#"

MainComm.CommandText = "INSERT INTO Temp_Absent_Update(EmpCode,prDate,prStatus) SELECT Temp_Emp_Info_Update.EmpCode,Daily_Process_Status.prDate," _
      & " Daily_Process_Status.Status FROM Temp_Emp_Info_Update INNER JOIN Daily_Process_Status ON Temp_Emp_Info_Update.ComID = Daily_Process_Status.ComID" _
      & " WHERE Daily_Process_Status.prDate Between " & strDate & " And " & strJoinDt & ";"
MainComm.Execute

'MainComm.CommandText = "UPDATE Temp_Absent_Update INNER JOIN Emp_Daily_Off_On ON Temp_Absent_Update.EmpCode = Emp_Daily_Off_On.EmpCode" _
'      & " SET Temp_Absent_Update.EmpAttn = True WHERE (((Emp_Daily_Off_On.DailyDate)<=" & strDate & ") AND ((Emp_Daily_Off_On.EmpOff)=True));"
'MainComm.Execute

MainComm.CommandText = "UPDATE Temp_M_Process_Sub INNER JOIN Temp_Absent_Update ON (Temp_M_Process_Sub.EmpCode = Temp_Absent_Update.EmpCode)" _
      & " AND (Temp_M_Process_Sub.DailyDate = Temp_Absent_Update.prDate) SET Temp_Absent_Update.EmpAttn = True;"
MainComm.Execute

MainComm.CommandText = "DELETE Temp_Absent_Update.*,Temp_Absent_Update.EmpAttn From Temp_Absent_Update WHERE Temp_Absent_Update.EmpAttn=True;"
MainComm.Execute

ProgBar.Min = 0
ProgBar.Value = 0
StrRecord = "SELECT EmpCode FROM Temp_Absent_Update GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    'StrRecord = "SELECT prDate,prStatus FROM Temp_Absent_Update Where ((prDate >=" & strDate & ") AND (EmpCode='" & R![EmpCode] & "'));"
    StrRecord = "SELECT prDate,prStatus FROM Temp_Absent_Update Where EmpCode='" & R![EmpCode] & "';"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then
      Do Until R1.EOF
        If R1![prStatus] = "G" Then
          strEmpSt = "G"
        ElseIf R1![prStatus] = "W" Then
          strEmpSt = "W"
        Else
          strEmpSt = "A"
        End If
        MainComm.CommandText = "INSERT INTO Temp_M_Process_Sub(ComID,DailyDate,EmpCode,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,ExtOT," _
              & " RestOT,EmpStatus,DayStatus)VALUES(" & CompanyID & ",'" & Format(R1![prDate], cnstDtFrmtI) & "','" & R![EmpCode] & "'," _
              & " '00:00','00:00','00:00','00:00','00:00','00:00','00:00','" & strEmpSt & "','" & R1![prStatus] & "');"
        MainComm.Execute
        R1.MoveNext
      Loop
    End If
    R1.Close
    ProgBar.Value = ProgBar.Value + 1
    R.MoveNext
  Loop
End If
R.Close

If chk30Days.Value = 1 Then
  StrRecord = "SELECT EmpCode,JoinDate FROM Temp_Emp_Info_Update WHERE JoinDate Between " & strDate & " And " & strJoinDt & ";"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      strJoinDt = "#" + Format(R![JoinDate], cnstDtFrmtI) + "#"
      MainComm.CommandText = "DELETE FROM Temp_M_Process_Sub WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate < " & strJoinDt & "));"
      MainComm.Execute
      R.MoveNext
    Loop
  End If
  R.Close
End If

'=== Add Leave into Temp Table ==='

strDate = "#" + Format(txtFrDate.Text, cnstDtFrmtI) + "#"
strJoinDt = "#" + Format(txtToDate.Text, cnstDtFrmtI) + "#"

MainComm.CommandText = "INSERT INTO Temp_Leave_Update(ComID,EmpCode,LDate,LType,DayHalf,SalPerID) SELECT Emp_Leave_Entry.ComID,Emp_Leave_Entry.EmpCode," _
      & " Daily_Process_Status.prDate,Emp_Leave_Entry.LType,Emp_Leave_Entry.DayHalf,Emp_Leave_Entry.SalPerID FROM Temp_Emp_Info_Update INNER JOIN (Daily_Process_Status" _
      & " INNER JOIN Emp_Leave_Entry ON Daily_Process_Status.ComID = Emp_Leave_Entry.ComID) ON (Temp_Emp_Info_Update.ComID = Emp_Leave_Entry.ComID)" _
      & " AND (Temp_Emp_Info_Update.EmpCode = Emp_Leave_Entry.EmpCode) WHERE (((Emp_Leave_Entry.ComID)=" & CompanyID & ") AND ((Daily_Process_Status.prDate)" _
      & " Between [Emp_Leave_Entry]![FrDate] And [Emp_Leave_Entry]![ToDate] And (Daily_Process_Status.prDate) Between " & strDate & " And " & strJoinDt & "));"
MainComm.Execute

'=== Update Leave ==='

MainComm.CommandText = "UPDATE Temp_Leave_Update INNER JOIN Temp_M_Process_Sub ON (Temp_Leave_Update.LDate = Temp_M_Process_Sub.DailyDate)" _
      & " AND (Temp_Leave_Update.EmpCode = Temp_M_Process_Sub.EmpCode) AND (Temp_Leave_Update.ComID = Temp_M_Process_Sub.ComID)" _
      & " SET Temp_M_Process_Sub.EmpStatus=[Temp_Leave_Update]![LType],Temp_M_Process_Sub.TimeIn='00:00',Temp_M_Process_Sub.TimeOut='00:00'," _
      & " Temp_M_Process_Sub.LateHrs='00:00',Temp_M_Process_Sub.DailyHrs='00:00',Temp_M_Process_Sub.OTHrs='00:00',Temp_M_Process_Sub.RestOT='00:00'" _
      & " WHERE (((Temp_Leave_Update.LType)<>'NW') AND ((Temp_Leave_Update.DayHalf) = False));"
MainComm.Execute

StrRecord = "SELECT Temp_Leave_Update.EmpCode,Temp_Leave_Update.LDate,Temp_Leave_Update.LType FROM Temp_Leave_Update INNER JOIN Temp_M_Process_Sub" _
          & " ON (Temp_Leave_Update.ComID = Temp_M_Process_Sub.ComID) AND (Temp_Leave_Update.EmpCode = Temp_M_Process_Sub.EmpCode)" _
          & " AND (Temp_Leave_Update.LDate = Temp_M_Process_Sub.DailyDate) WHERE (((Temp_Leave_Update.LType) = 'NW') OR ((Temp_Leave_Update.DayHalf) = True))" _
          & " GROUP BY Temp_Leave_Update.EmpCode,Temp_Leave_Update.LDate,Temp_Leave_Update.LType;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_M_Process_Sub SET EmpStatus='" & R![LType] & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & "#" + Format(R![LDate], cnstDtFrmtI) + "#" & "));"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'=== Update TotalHrs=0 When Date='21-02-05' (for hide) ==='

strDate = "#" + Format("21-02-2005", cnstDtFrmtI) + "#"
MainComm.CommandText = "UPDATE Temp_M_Process_Sub SET TimeIn='00:00',TimeOut='00:00',LateHrs='00:00',DailyHrs='00:00',OTHrs='00:00',ExtOT='00:00',RestOT='00:00' WHERE DailyDate=" & strDate & ";"
MainComm.Execute

'=== Save into Temp Main Table ==='

MainComm.CommandText = "DELETE * FROM Temp_M_Process_Main;"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Temp_M_Process_Main(ComID,EmpCode,EmpStatus,AttDays,DailyHrsH,DailyHrsM,OTHrsH,OTHrsM,RestOtH,RestOtM)" _
      & " SELECT Temp_M_Process_Sub.ComID,Temp_M_Process_Sub.EmpCode,Temp_M_Process_Sub.EmpStatus,Count(Temp_M_Process_Sub.EmpStatus) AS AttDays," _
      & " Sum(Hour([Temp_M_Process_Sub]![DailyHrs])) AS DailyHrsH,Sum(Minute([Temp_M_Process_Sub]![DailyHrs])) AS DailyHrsM," _
      & " Sum(Hour([Temp_M_Process_Sub]![OTHrs])) AS OTHrsH,Sum(Minute([Temp_M_Process_Sub]![OTHrs])) AS OTHrsM,Sum(Hour([Temp_M_Process_Sub]![RestOT])) AS RestOtH," _
      & " Sum(Minute([Temp_M_Process_Sub]![RestOT])) AS RestOtM From Temp_M_Process_Sub GROUP BY Temp_M_Process_Sub.ComID,Temp_M_Process_Sub.EmpCode,Temp_M_Process_Sub.EmpStatus;"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_M_Process_Main SET DailyHrsH=[DailyHrsH]+([DailyHrsM]/60) WHERE DailyHrsM <>0;"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_M_Process_Main SET OTHrsH=[OTHrsH]+([OTHrsM]/60) WHERE OTHrsM <>0;"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_M_Process_Main SET RestOtH=[RestOtH]+([RestOtM]/60) WHERE RestOtM <>0;"
MainComm.Execute

'=== Less Half Day ==='

StrRecord = "SELECT ComID,EmpStatus,DayStatus,EmpCode,Count(DailyDate) AS THDay From Temp_M_Process_Sub GROUP BY ComID,EmpStatus,DayStatus,EmpCode" _
          & " HAVING ((EmpStatus='H') AND (DayStatus='R' Or (DayStatus='F') Or (DayStatus='S')));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    If chk30Days.Value = 1 Then
      MainComm.CommandText = "UPDATE Temp_M_Process_Main SET AttDays=[AttDays]+" & R![THDay] & "" _
            & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='P'));"
      MainComm.Execute
    End If
    MainComm.CommandText = "UPDATE Temp_M_Process_Main SET AttDays=[AttDays]-" & R![THDay] / 2 & "" _
          & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='P'));"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Temp_M_Process_Main(ComID,EmpCode,EmpStatus,AttDays,DailyHrsH,DailyHrsM,OTHrsH," _
          & " OTHrsM,RestOtH,RestOtM)VALUES(" & R![ComID] & ",'" & R![EmpCode] & "','A'," & R![THDay] / 2 & ",0,0,0,0,0,0);"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'=== Less Leave (if Half Day) ==='

strDate = "#" + Format("00:00", "HH:mm") + "#"
StrRecord = "SELECT EmpStatus,EmpCode,Count(DailyDate) AS TLDay From Temp_M_Process_Sub Where DailyHrs >" & strDate & "" _
          & " GROUP BY EmpStatus,EmpCode HAVING (EmpStatus='EL' Or (EmpStatus='CL'));" ' Or (EmpStatus='SL'));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    If chk30Days.Value = 1 Then
      MainComm.CommandText = "UPDATE Temp_M_Process_Main SET AttDays=[AttDays]-" & R![TLDay] / 2 & "" _
            & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='" & R![EmpStatus] & "'));"
      MainComm.Execute
      MainComm.CommandText = "UPDATE Temp_M_Process_Main SET AttDays=[AttDays]+" & R![TLDay] / 2 & "" _
            & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='P'));"
      MainComm.Execute
      'MainComm.CommandText = "INSERT INTO Temp_M_Process_Main(ComID,EmpCode,EmpStatus,AttDays,DailyHrsH,DailyHrsM,OTHrsH," _
      '      & " OTHrsM,RestOtH,RestOtM)VALUES(" & CompanyID & ",'" & R![EmpCode] & "','" & R![EmpStatus] & "'," & R![TLDay] / 2 & ",0,0,0,0,0,0);"
      'MainComm.Execute
    Else
      MainComm.CommandText = "UPDATE Temp_M_Process_Main SET AttDays=[AttDays]-" & R![TLDay] / 2 & "" _
             & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='" & R![EmpStatus] & "'));"
      MainComm.Execute
    End If
    R.MoveNext
  Loop
End If
R.Close

'=== Less Leave (if Leave include Weekly Holiday) ==='

If chk30Days.Value = 0 Then
  StrRecord = "SELECT ComID,EmpCode,EmpStatus,Count(DailyDate) AS WDay From Temp_M_Process_Sub Where DayStatus='W'" _
            & " GROUP BY ComID,EmpCode,EmpStatus HAVING (EmpStatus='EL' Or (EmpStatus='CL') Or (EmpStatus='SL') Or (EmpStatus='NP'));"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      MainComm.CommandText = "UPDATE Temp_M_Process_Main SET AttDays=[AttDays]-" & R![WDay] & "" _
            & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='" & R![EmpStatus] & "'));"
      MainComm.Execute
      MainComm.CommandText = "INSERT INTO Temp_M_Process_Main(ComID,EmpCode,EmpStatus,AttDays,DailyHrsH,DailyHrsM,OTHrsH," _
            & " OTHrsM,RestOtH,RestOtM)VALUES(" & R![ComID] & ",'" & R![EmpCode] & "','W'," & R![WDay] & ",0,0,0,0,0,0);"
      MainComm.Execute
      R.MoveNext
    Loop
  End If
  R.Close
End If

'=== Save into Temp Final Table ==='

MainComm.CommandText = "DELETE * FROM Temp_M_Process_Final;"
MainComm.Execute
MainComm.CommandText = "INSERT INTO Temp_M_Process_Final(ComID,EmpCode,WorkDay,OTHrs,RestOt)" _
      & " SELECT ComID,EmpCode,Sum(AttDays) AS WorkDay,Sum(OTHrsH) AS OtHrs,Sum(RestOtH) AS RestOT From Temp_M_Process_Main GROUP BY ComID,EmpCode;"
MainComm.Execute

'=== Update Attend/Late/Holiday/Absent/FoodDay ==='

StrRecord = "SELECT EmpCode,Sum(IIf([Temp_M_Process_Main]![EmpStatus]='P',[Temp_M_Process_Main]![AttDays],0)) AS PDay,Sum(IIf([Temp_M_Process_Main]![EmpStatus]='W'," _
          & " [Temp_M_Process_Main]![AttDays],0)) AS WDay,Sum(IIf([Temp_M_Process_Main]![EmpStatus]='G',[Temp_M_Process_Main]![AttDays],0)) AS GDay," _
          & " Sum(IIf([Temp_M_Process_Main]![EmpStatus]='L',[Temp_M_Process_Main]![AttDays],0)) AS LateDay,Sum(IIf([Temp_M_Process_Main]![EmpStatus]='A'," _
          & " [Temp_M_Process_Main]![AttDays],0)) AS AbsDay,Sum(IIf([Temp_M_Process_Main]![EmpStatus]='NW',[Temp_M_Process_Main]![AttDays],0)) AS NWDay From Temp_M_Process_Main GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then      'PDay=Pure Attend, WDay=Weekly Holiday, GDay=Govt. Holiday, HDay=Half Day, LDay=Late Day, AbsDay=Absent Day, NWDay=NoWork Day
  Do Until R.EOF
    If R![PDay] > 0 Then sngAttDay = (R![PDay] + R![GDay] + R![LateDay] + R![NWDay]) Else sngAttDay = 0
    MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttDay=" & sngAttDay & ",THoliDay=" & R![GDay] & ",AbsDay=" & R![AbsDay] & "," _
          & " FoodDay=" & R![LateDay] & ",OtExtF=" & R![LateDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    If chk30Days.Value = 1 Then
      MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttDay=[AttDay]+" & R![WDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
      MainComm.Execute
    End If
    R.MoveNext
  Loop
End If
R.Close

'=== Update Food Sub Day ==='

If chk30Days.Value = 0 Then
  ProgBar.Min = 0
  ProgBar.Value = 0
  StrRecord = "SELECT EmpCode,Count(DailyDate) AS TFDay From Temp_M_Process_Sub Where ((EmpStatus='P') OR EmpStatus='S') GROUP BY EmpCode;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    ProgBar.Max = R.RecordCount
    Do Until R.EOF
      MainComm.CommandText = "UPDATE Temp_M_Process_Final SET FoodDay=[FoodDay]+" & R![TFDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
      MainComm.Execute
      ProgBar.Value = ProgBar.Value + 1
      R.MoveNext
    Loop
  End If
  R.Close
End If

'''=== Update Absent ('3'Late='1'Absent) ==='
''
''MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AbsDay=[AbsDay]+([OtExtF]\3) WHERE OtExtF>=3;"
''MainComm.Execute
''If chk30Days.Value = 1 Then
''  MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttDay=[AttDay]-([OtExtF]\3) WHERE OtExtF>=3;"
''  MainComm.Execute
''End If
''MainComm.CommandText = "UPDATE Temp_M_Process_Final SET OtExtF=0;"
''MainComm.Execute

'=== Update CL/EL/SL/ML ==='

StrRecord = "SELECT EmpCode,Sum(IIf([Temp_M_Process_Main]![EmpStatus]='EL',[Temp_M_Process_Main]![AttDays],0)) AS EL," _
          & " Sum(IIf([Temp_M_Process_Main]![EmpStatus]='CL',[Temp_M_Process_Main]![AttDays],0)) AS CL," _
          & " Sum(IIf([Temp_M_Process_Main]![EmpStatus]='SL',[Temp_M_Process_Main]![AttDays],0)) AS SL," _
          & " Sum(IIf([Temp_M_Process_Main]![EmpStatus]='ML',[Temp_M_Process_Main]![AttDays],0)) AS ML," _
          & " Sum(IIf([Temp_M_Process_Main]![EmpStatus]='NP',[Temp_M_Process_Main]![AttDays],0)) AS NP From Temp_M_Process_Main GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_M_Process_Final SET EmpEL=" & R![EL] & ",EmpCL=" & R![CL] & ",EmpSL=" & R![SL] & ",EmpML=" & R![ML] & ",EmpNP=" & R![NP] & " WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close
MainComm.CommandText = "UPDATE Temp_M_Process_Final SET LeaveDay=[EmpEL]+[EmpCL]+([EmpSL]/2);"
MainComm.Execute

If chk30Days.Value = 1 Then
  MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttDay=[AttDay]+[LeaveDay];"
  MainComm.Execute
End If

'=== Update Attend Bonus ==='

If chk30Days.Value = 1 Then
  MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttBonus='-';"
  MainComm.Execute
  If cboMonth.Text = "FEBRUARY" Then
    MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttDay=28-([AbsDay]+([EmpSL]/2)+[EmpNP]) WHERE ((AttDay>0 OR (LeaveDay<>0)) AND (WorkDay>=28));"
  Else
    MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttDay=30-([AbsDay]+([EmpSL]/2)+[EmpNP]) WHERE ((AttDay>0 OR (LeaveDay<>0)) AND (WorkDay>=30));"
  End If
  MainComm.Execute
Else
  MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttDay=26-([AbsDay]+([EmpSL]/2)+[EmpNP]) WHERE ((AttDay>0 OR (LeaveDay<>0)) AND (WorkDay>=28));"
  MainComm.Execute
  MainComm.CommandText = "DELETE * FROM Temp_M_Process_Final WHERE ((AttDay=0) AND (LeaveDay=0));"
  MainComm.Execute

  MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttBonus='A' WHERE [AttDay]>=25.5;"
  MainComm.Execute
  MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttBonus='B' WHERE (([AttDay]>=24.5) And (([AbsDay]+[EmpEL]+[EmpCL]+[EmpSL]+[EmpNP])>=1));"
  MainComm.Execute
  MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttBonus='-' WHERE AttBonus IS NULL OR (([AbsDay]+[EmpEL]+[EmpCL]+[EmpSL]+[EmpNP])>1.5);"
  MainComm.Execute
End If

'=== Update Absent ('3'Late='1'Absent) ==='

MainComm.CommandText = "UPDATE Temp_M_Process_Final SET AttDay=[AttDay]-([OtExtF]\3),AbsDay=[AbsDay]+([OtExtF]\3) WHERE OtExtF>=3;"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_M_Process_Final SET OtExtF=0;"
MainComm.Execute

'=== Update Tiffin Allowences ==='

strDate = "#" + Format("12:00", "HH:mm") + "#"
'strJoinDt = "#" + Format("12:30", "HH:mm") + "#"
strEmpSt = "#" + Format("21:00", "HH:mm") + "#"

'strDept = "#" + Format("13-11-2004", cnstDtFrmtI) + "#"
'strSubDept = "#" + Format("30-11-2004", cnstDtFrmtI) + "#"
'StrRecord = "SELECT EmpCode,Count(DailyDate) AS TiffAllow From Temp_M_Process_Sub Where ((DailyHrs >=" & strDate & ") AND (TimeOut <" & strEmpSt & ")" _
          & " AND (DailyDate Between " & strDept & " And " & strSubDept & ") AND (DayStatus='R' OR (DayStatus='F'))) GROUP BY EmpCode;"

ProgBar.Min = 0
ProgBar.Value = 0
'StrRecord = "SELECT EmpCode,Count(DailyDate) AS TiffAllow From Temp_M_Process_Sub Where ((DailyHrs >=" & strDate & ") AND (DailyHrs <" & strJoinDt & ")" _
          & " AND (TimeOut <" & strEmpSt & ") AND (DayStatus='R' OR (DayStatus='F'))) GROUP BY EmpCode;"
StrRecord = "SELECT EmpCode,Count(DailyDate) AS TiffAllow From Temp_M_Process_Sub Where ((DailyHrs >=" & strDate & ") AND (TimeOut <" & strEmpSt & ") AND (DayStatus='R' OR (DayStatus='F'))) GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_M_Process_Final SET ExtFDay=" & R![TiffAllow] & " WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    ProgBar.Value = ProgBar.Value + 1
    R.MoveNext
  Loop
End If
R.Close

'=== Add Tiffin Allowences (Weekly or Govt. Holiday) ==='

strEmpSt = "#" + Format("20:00", "HH:mm") + "#"

MainComm.CommandText = "UPDATE Temp_M_Process_Sub SET RestOT=[OTHrs]-[ExtOT];"
MainComm.Execute

ProgBar.Min = 0
ProgBar.Value = 0
'StrRecord = "SELECT EmpCode,Count(DailyDate) AS TAllow From Temp_M_Process_Sub Where ((RestOT >=" & strDate & ") AND (RestOT <" & strJoinDt & ")" _
          & " AND (TimeOut <" & strEmpSt & ") AND (DayStatus='W' OR (DayStatus='G'))) GROUP BY EmpCode;"
StrRecord = "SELECT EmpCode,Count(DailyDate) AS TAllow From Temp_M_Process_Sub Where ((RestOT >=" & strDate & ") AND (TimeOut <" & strEmpSt & ") AND (DayStatus='W' OR (DayStatus='G'))) GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_M_Process_Final SET ExtFDay=[ExtFDay]+" & R![TAllow] & " WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    ProgBar.Value = ProgBar.Value + 1
    R.MoveNext
  Loop
End If
R.Close

'=== Update OT Food Days ==='

If chk30Days.Value = 0 Then
  ProgBar.Min = 0
  ProgBar.Value = 0
  strDate = "#" + Format("00:00", "HH:mm") + "#"
  strJoinDt = "#" + Format("7:00", "HH:mm") + "#"
  StrRecord = "SELECT EmpCode,Count(DailyDate) AS OtFDay From Temp_M_Process_Sub Where ((DayStatus='W' or (DayStatus='G'))" _
            & " And (TimeIn <>" & strDate & ") And (OTHrs >" & strJoinDt & ")) GROUP BY EmpCode;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    ProgBar.Max = R.RecordCount
    Do Until R.EOF
      MainComm.CommandText = "UPDATE Temp_M_Process_Final SET OtFDay=" & R![OtFDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
      MainComm.Execute
      ProgBar.Value = ProgBar.Value + 1
      R.MoveNext
    Loop
  End If
  R.Close
End If

'=== Update Extra Days (Staff) ==='

If chk30Days.Value = 1 Then
  MainComm.CommandText = "UPDATE Temp_M_Process_Final SET OTHrs=0,FoodDay=0,OtFDay=0;"
  MainComm.Execute

  ProgBar.Min = 0
  ProgBar.Value = 0
  strDate = "#" + Format("00:00", "HH:mm") + "#"
  strJoinDt = "#" + Format("05:00", "HH:mm") + "#"
  StrRecord = "SELECT EmpCode,Count(DailyDate) AS ExtDay From Temp_M_Process_Sub Where ((DayStatus='W' or (DayStatus='G'))" _
            & " And (TimeIn <>" & strDate & ") And (OTHrs >=" & strJoinDt & ")) GROUP BY EmpCode;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    ProgBar.Max = R.RecordCount
    Do Until R.EOF
      MainComm.CommandText = "UPDATE Temp_M_Process_Final SET OTHrs=" & R![ExtDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
      MainComm.Execute
      ProgBar.Value = ProgBar.Value + 1
      R.MoveNext
    Loop
  End If
  R.Close
End If

MainComm.CommandText = "UPDATE Temp_M_Process_Final INNER JOIN Temp_Emp_Info_Update ON (Temp_M_Process_Final.EmpCode = Temp_Emp_Info_Update.EmpCode)" _
      & " AND (Temp_M_Process_Final.ComID = Temp_Emp_Info_Update.ComID) SET Temp_M_Process_Final.DeptName = [Temp_Emp_Info_Update]![DeptName]," _
      & " Temp_M_Process_Final.SubDept = [Temp_Emp_Info_Update]![SubDept];"
MainComm.Execute

''MainComm.CommandText = "DELETE * FROM Emp_Monthly_Attend WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "')" _
''      & " AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
''MainComm.Execute

''MainComm.CommandText = "UPDATE Emp_Monthly_Attend SET WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "')" _
''      & " AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
''MainComm.Execute

''MainComm.CommandText = "INSERT INTO Emp_Monthly_Attend(ComID,dtMonth,dtYear,EmpCode,WorkDay,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,AttBonus,OTHrs,RestOt,OtFDay,OtExtF," _
''      & " EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept) SELECT ComID,'" & cboMonth.Text & "' AS dtMonth,'" & txtYear.Text & "' AS dtYear,EmpCode,WorkDay,AttDay,LeaveDay," _
''      & " THoliDay,AbsDay,FoodDay,ExtFDay,AttBonus,OTHrs,RestOt,OtFDay,OtExtF,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept FROM Temp_M_Process_Final;"
''MainComm.Execute

AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  AttenDBConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

Screen.MousePointer = vbDefault
Set R = Nothing
Set R1 = Nothing
ProgBar.Visible = False
cmdUpdate.Enabled = False
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Update Monthly Attendance"
  MonthName cboMonth
  DeptName cboDept
  txtYear.Text = PeriodYear
  
  ConnectAttendanceDB
  If boValidConn = False Then
    MsgBox "File/Path not found. Please check all the Connections", vbCritical, cnstMsgInfo
    cmdPrint.Enabled = False
  End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  If boValidConn = True Then
    AttenDBConn.Close
    Set AttenDBConn = Nothing
    boValidConn = False
  End If
  Set frmMonthlyProcess = Nothing
End Sub
Private Sub txtYear_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtYear_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtYear_LostFocus()
  If Len(txtYear) = 0 Then Exit Sub
  txtYear.Text = Trim(txtYear.Text)
  If CInt(txtYear.Text) < 2001 Or CInt(txtYear.Text) > 2010 Then
    MsgBox "Year must be between '2001' and '2010'", vbInformation, cnstMsgInfo
    txtYear.SetFocus
  End If
End Sub

