VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form frmRptEmpJobCard 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4995
   ClientLeft      =   2970
   ClientTop       =   2895
   ClientWidth     =   5460
   Icon            =   "frmRptEmpJobCard.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4995
   ScaleWidth      =   5460
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chk30Days 
      Caption         =   "Calculate  30 days Pay"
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
      Height          =   375
      Left            =   4140
      TabIndex        =   27
      Top             =   2640
      Width           =   1185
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
      Left            =   3600
      TabIndex        =   26
      Top             =   4410
      Visible         =   0   'False
      Width           =   1695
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
      TabIndex        =   25
      Top             =   4410
      Visible         =   0   'False
      Width           =   1695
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1350
      Width           =   3615
   End
   Begin VB.ComboBox cboToCode 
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1770
      Width           =   3615
   End
   Begin VB.ListBox lstEmpCode 
      Appearance      =   0  'Flat
      BackColor       =   &H80000016&
      Columns         =   3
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
      Height          =   1785
      ItemData        =   "frmRptEmpJobCard.frx":000C
      Left            =   210
      List            =   "frmRptEmpJobCard.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   19
      Top             =   2610
      Width           =   3795
   End
   Begin VB.CommandButton cmdRemoveAll 
      BackColor       =   &H00C0C000&
      Caption         =   "Re&move All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   210
      TabIndex        =   10
      Top             =   2220
      Width           =   1095
   End
   Begin VB.CommandButton cmdRemove 
      BackColor       =   &H00C0C000&
      Caption         =   "&Remove"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1380
      TabIndex        =   9
      Top             =   2220
      Width           =   1035
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add to List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2820
      TabIndex        =   6
      Top             =   2220
      Width           =   1185
   End
   Begin VB.TextBox txtTotal 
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
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   2970
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   18
      Top             =   4380
      Width           =   1035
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
      Left            =   2550
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   90
      Width           =   2655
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
      Left            =   1590
      MaxLength       =   4
      TabIndex        =   0
      Top             =   90
      Width           =   885
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Pre&view"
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
      Left            =   4140
      TabIndex        =   7
      Top             =   3360
      Width           =   1095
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
      Left            =   4140
      TabIndex        =   8
      Top             =   3840
      Width           =   1095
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   510
      Width           =   3615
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   930
      Width           =   3615
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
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
      TabIndex        =   15
      Top             =   4710
      Visible         =   0   'False
      Width           =   5460
      _ExtentX        =   9631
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
      Left            =   1350
      TabIndex        =   24
      Top             =   1350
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
      Left            =   210
      TabIndex        =   23
      Top             =   1350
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
      Index           =   2
      Left            =   1350
      TabIndex        =   22
      Top             =   1770
      Width           =   255
   End
   Begin VB.Label lblTo 
      Alignment       =   2  'Center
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
      Left            =   720
      TabIndex        =   21
      Top             =   1770
      Width           =   435
   End
   Begin VB.Label lblTotal 
      Caption         =   "Total : "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   2340
      TabIndex        =   20
      Top             =   4410
      Width           =   615
   End
   Begin VB.Label Label3 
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
      Left            =   210
      TabIndex        =   17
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
      Index           =   5
      Left            =   1350
      TabIndex        =   16
      Top             =   90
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
      Index           =   1
      Left            =   1350
      TabIndex        =   14
      Top             =   510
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
      TabIndex        =   13
      Top             =   510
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
      TabIndex        =   12
      Top             =   930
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
      TabIndex        =   11
      Top             =   930
      Width           =   255
   End
End
Attribute VB_Name = "frmRptEmpJobCard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboEmpCode_Click()
  If Len(cboEmpCode) = 0 Then Exit Sub
  cboToCode.Text = cboEmpCode.Text
End Sub
Private Sub cboSubDept_Click()
  If Len(cboSubDept) = 0 Then Exit Sub
  ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text
  ActiveEmpCode cboToCode, cboDept.Text, cboSubDept.Text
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
  Set R = New ADODB.Recordset
  
  '=== Don't Delete (Find Emp Code by searching Emp Name) ==='
  'StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='W') AND (Left([Name]," & Len(txtYear.Text) & ")='" & txtYear.Text & "'));"
  '=========================================================='
  
  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='W') AND (MLeave=0) AND (MLeft=0)) GROUP BY EmployeeCode" _
            & " HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      lstEmpCode.AddItem R![EmployeeCode]
      txtTotal.Text = CStr(lstEmpCode.ListCount)
      R.MoveNext
    Loop
  End If
  R.Close
  Set R = Nothing
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()

Dim bytMonth As Byte, strDate As String, strJoinDt As String
Dim boFullOT As Boolean, boShiftN As Boolean, dtMints As Date
Dim strDept As String, strSubDept As String, sngAttDay As Single
Dim strEmpSt As String, strDaySt As String * 1

Dim dtSIn As Date, dtSLate As Date, dtSBreak As Date
Dim dtSRegHrs As Date, dtSOut As Date, dtAllowOT As Date
Dim dtIn As Date, dtOut As Date, dtLateHrs As Date
Dim dtTotalHrs As Date, dtOTHrs As Date, dtExtOT As Date, dtRestOT As Date

''Dim boPrevHDay As Boolean, boNextHDay As Boolean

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
If lstEmpCode.ListCount = 0 Then
  MsgBox "Employee list is empty.", vbInformation, cnstMsgInfo
  Exit Sub
End If

bytMonth = 0
Set R = New ADODB.Recordset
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
If R.RecordCount > 0 Then
  'If Format(R![LastDt], cnstDtFrmtI) < Format(Date, cnstDtFrmtI) Then
    txtToDate.Text = Format(R![LastDt], cnstDtFrmtI)
  'Else
  '  txtToDate.Text = Format(Date, cnstDtFrmtI)
  'End If
End If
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

'=== Add Employee from Payroll ==='

MainComm.CommandText = "DELETE * FROM Temp_Emp_Info_JobCard;"
MainComm.Execute
MainComm.CommandText = "DELETE * FROM Temp_Leave_JobCard;"
MainComm.Execute

lstEmpCode.ListIndex = -1
ProgBar.Max = lstEmpCode.ListCount
For intI = 1 To lstEmpCode.ListCount
  lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
  StrRecord = "SELECT ComID,EmployeeCode,[Name],Designation,Department,[Section],JoiningDate,BusAvail From Employee_Information" _
            & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & lstEmpCode.Text & "'));"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    MainComm.CommandText = "INSERT INTO Temp_Emp_Info_JobCard(ComID,EmpCode,JoinDate,EmpName,EmpDesig,DeptName,SubDept,BusAvail)" _
          & " VALUES(" & R![ComID] & ",'" & R![EmployeeCode] & "','" & Format(R![JoiningDate], cnstDtFrmtI) & "'," _
          & " '" & R![Name] & "','" & R![Designation] & "','" & R![Department] & "','" & R![Section] & "','" & R![BusAvail] & "');"
    MainComm.Execute
  End If
  R.Close
  ProgBar.Value = ProgBar.Value + 1
Next intI
lstEmpCode.ListIndex = -1

StrRecord = "SELECT DeptName From Temp_Emp_Info_JobCard GROUP BY DeptName;"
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

MainComm.CommandText = "DELETE * FROM Temp_Daily_Time_JobCard;"
MainComm.Execute
MainComm.CommandText = "DELETE * FROM Temp_Job_Card_Sub;"
MainComm.Execute

strDate = "#" + Format(txtFrDate.Text, cnstDtFrmtI) + "#"
strJoinDt = "#" + Format(txtToDate.Text, cnstDtFrmtI) + "#"

MainComm.CommandText = "INSERT INTO Temp_Daily_Time_JobCard(ComID,DailyDate,EmpCode,DailyTime) SELECT Emp_Daily_Time.ComID,Emp_Daily_Time.DailyDate,Emp_Daily_Time.EmpCode,Emp_Daily_Time.DailyTime" _
      & " FROM Emp_Daily_Time INNER JOIN Temp_Emp_Info_JobCard ON (Emp_Daily_Time.ComID = Temp_Emp_Info_JobCard.ComID) AND (Emp_Daily_Time.EmpCode = Temp_Emp_Info_JobCard.EmpCode)" _
      & " WHERE (((Emp_Daily_Time.ComID)=" & CompanyID & ") AND ((Emp_Daily_Time.DailyDate) Between " & strDate & " And " & strJoinDt & "));"
MainComm.Execute

'=== Add Daily Date (if In/Out Nill but Extra OT/Days not Nill) ==='

MainComm.CommandText = "DELETE * FROM Temp_Absent_JobCard;"
MainComm.Execute

dtIn = Format("00:00", "HH:mm")
MainComm.CommandText = "INSERT INTO Temp_Absent_JobCard(EmpCode,prDate) SELECT Emp_Daily_Extra_OT.EmpCode,Emp_Daily_Extra_OT.DailyDate FROM Emp_Daily_Extra_OT LEFT JOIN Temp_Daily_Time_JobCard" _
      & " ON Emp_Daily_Extra_OT.DailyDate = Temp_Daily_Time_JobCard.DailyDate WHERE (((Emp_Daily_Extra_OT.DailyDate) Between " & strDate & " And " & strJoinDt & ")" _
      & " AND ((Temp_Daily_Time_JobCard.DailyDate) Is Null) AND ((Emp_Daily_Extra_OT.ComID)=" & CompanyID & "))GROUP BY Emp_Daily_Extra_OT.EmpCode, Emp_Daily_Extra_OT.DailyDate;"
MainComm.Execute
MainComm.CommandText = "INSERT INTO Temp_Daily_Time_JobCard(ComID,DailyDate,EmpCode,DailyTime) SELECT " & CompanyID & " AS ComID,Temp_Absent_JobCard.prDate,Temp_Absent_JobCard.EmpCode,'" & CStr(dtIn) & "' AS DailyTime FROM Temp_Absent_JobCard;"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Temp_Job_Card_Sub(ComID,DailyDate,EmpCode,TimeIn,TimeOut) SELECT Temp_Daily_Time_JobCard.ComID,Temp_Daily_Time_JobCard.DailyDate," _
      & " Temp_Daily_Time_JobCard.EmpCode,Min(Temp_Daily_Time_JobCard.DailyTime) AS TimeIn,Max(Temp_Daily_Time_JobCard.DailyTime) AS TimeOut FROM Temp_Daily_Time_JobCard INNER JOIN Temp_Emp_Info_JobCard" _
      & " ON Temp_Daily_Time_JobCard.EmpCode = Temp_Emp_Info_JobCard.EmpCode GROUP BY Temp_Daily_Time_JobCard.ComID,Temp_Daily_Time_JobCard.DailyDate,Temp_Daily_Time_JobCard.EmpCode;"
MainComm.Execute

'=== Update In/Out Time (Night Shift) ==='

'If chk30Days.Value = 0 Then
  MainComm.CommandText = "UPDATE Temp_Job_Card_Sub INNER JOIN Emp_Daily_Shift_N ON (Temp_Job_Card_Sub.EmpCode = Emp_Daily_Shift_N.EmpCode)" _
        & " AND (Temp_Job_Card_Sub.DailyDate = Emp_Daily_Shift_N.DailyDate) AND (Temp_Job_Card_Sub.ComID = Emp_Daily_Shift_N.ComID)" _
        & " SET Temp_Job_Card_Sub.LateHrs = [Temp_Job_Card_Sub]![TimeIn];"
  MainComm.Execute
  MainComm.CommandText = "UPDATE Temp_Job_Card_Sub INNER JOIN Emp_Daily_Shift_N ON (Temp_Job_Card_Sub.EmpCode = Emp_Daily_Shift_N.EmpCode)" _
        & " AND (Temp_Job_Card_Sub.DailyDate = Emp_Daily_Shift_N.DailyDate) AND (Temp_Job_Card_Sub.ComID = Emp_Daily_Shift_N.ComID)" _
        & " SET Temp_Job_Card_Sub.TimeIn = [Temp_Job_Card_Sub]![TimeOut];"
  MainComm.Execute
  MainComm.CommandText = "UPDATE Temp_Job_Card_Sub INNER JOIN Emp_Daily_Shift_N ON (Temp_Job_Card_Sub.EmpCode = Emp_Daily_Shift_N.EmpCode)" _
        & " AND (Temp_Job_Card_Sub.DailyDate = Emp_Daily_Shift_N.DailyDate) AND (Temp_Job_Card_Sub.ComID = Emp_Daily_Shift_N.ComID)" _
        & " SET Temp_Job_Card_Sub.TimeOut = [Temp_Job_Card_Sub]![LateHrs];"
  MainComm.Execute

  StrRecord = "SELECT Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate,Temp_Job_Card_Sub.TimeIn,Temp_Job_Card_Sub.TimeOut FROM Emp_Daily_Shift_N" _
            & " INNER JOIN Temp_Job_Card_Sub ON (Emp_Daily_Shift_N.DailyDate = Temp_Job_Card_Sub.DailyDate) AND (Emp_Daily_Shift_N.EmpCode = Temp_Job_Card_Sub.EmpCode)" _
            & " AND (Emp_Daily_Shift_N.ComID = Temp_Job_Card_Sub.ComID) GROUP BY Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate,Temp_Job_Card_Sub.TimeIn,Temp_Job_Card_Sub.TimeOut;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      strDate = "#" + Format(R![DailyDate], cnstDtFrmtI) + "#"
      dtIn = CDate(Format(R![TimeIn], "HH:mm"))
      dtOut = CDate(Format(R![TimeOut], "HH:mm"))
      
      If dtIn = dtOut And dtIn < "12:00" Then
        MainComm.CommandText = "DELETE * FROM Temp_Job_Card_Sub WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"
        MainComm.Execute
      Else
        dtOut = Format("00:00", "HH:mm")
        strJoinDt = "#" + Format(CDate(R![DailyDate]) + 1, cnstDtFrmtI) + "#"
        StrRecord = "SELECT Min(DailyTime) AS TimeOut From Emp_Daily_Time WHERE ((EmpCode='" & R![EmpCode] & "')" _
                  & " AND (DailyDate=" & strJoinDt & ") AND (ComID=" & CompanyID & ")) HAVING Min(DailyTime) Is Not Null;"
        R1.Open StrRecord, AttenDBConn, adOpenStatic
        If R1.RecordCount > 0 Then dtOut = CDate(Format(R1![TimeOut], "HH:mm"))
        R1.Close
        
        MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET TimeOut='" & CStr(dtOut) & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"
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

MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET TimeOut='00:00' WHERE [TimeIn]=[TimeOut];"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_Job_Card_Sub INNER JOIN Temp_Emp_Info_JobCard ON (Temp_Job_Card_Sub.EmpCode = Temp_Emp_Info_JobCard.EmpCode)" _
      & " AND (Temp_Job_Card_Sub.ComID = Temp_Emp_Info_JobCard.ComID) SET Temp_Job_Card_Sub.ShiftN = [Temp_Emp_Info_JobCard]![BusAvail];"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_Job_Card_Sub INNER JOIN Daily_Process_Status ON (Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID)" _
      & " AND (Temp_Job_Card_Sub.DailyDate = Daily_Process_Status.prDate) SET Temp_Job_Card_Sub.DayStatus = [Daily_Process_Status]![Status];"
MainComm.Execute

'strDept = "#" + Format("01-11-2004", cnstDtFrmtI) + "#"
'strSubDept = "#" + Format("12-11-2004", cnstDtFrmtI) + "#"

ProgBar.Min = 0
ProgBar.Value = 0
StrRecord = "SELECT EmpCode,DailyDate,TimeIn,TimeOut,DayStatus,ShiftN FROM Temp_Job_Card_Sub ORDER BY EmpCode,DailyDate;"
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
        If dtTotalHrs > dtSRegHrs Then dtOTHrs = Format(dtOTHrs + (dtTotalHrs - dtSRegHrs), "HH:mm")
        If dtAllowOT <> "00:00" And dtOTHrs > dtAllowOT Then
          dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
          dtOTHrs = dtAllowOT
        End If
      End If
    End If
    
    MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET LateHrs='" & CStr(dtLateHrs) & "',DailyHrs='" & CStr(dtTotalHrs) & "',OTHrs='" & CStr(dtOTHrs) & "'," _
          & " ExtOT='" & CStr(dtExtOT) & "',RestOT='" & CStr(dtRestOT) & "',EmpStatus='" & strEmpSt & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"
    MainComm.Execute
    ProgBar.Value = ProgBar.Value + 1
    R.MoveNext
  Loop
End If
R.Close

'=== Update Total OTHrs (if Process TimeIn is Changed) ==='

'StrRecord = "SELECT Temp_Job_Card_Sub.DailyDate,Temp_Job_Card_Sub.EmpCode,Temp_Job_Card_Sub.TimeIn,Temp_Job_Card_Sub.TimeOut,Daily_Process_Others.InTime," _
          & " Daily_Process_Others.LateTime FROM Daily_Process_Others INNER JOIN Temp_Job_Card_Sub ON (Daily_Process_Others.prDate = Temp_Job_Card_Sub.DailyDate)" _
          & " AND (Daily_Process_Others.ComID = Temp_Job_Card_Sub.ComID);"
StrRecord = "SELECT Temp_Job_Card_Sub.DailyDate,Temp_Job_Card_Sub.EmpCode,Temp_Job_Card_Sub.TimeIn,Temp_Job_Card_Sub.TimeOut,Temp_Job_Card_Sub.DailyHrs,Temp_Job_Card_Sub.OTHrs," _
          & " Temp_Job_Card_Sub.RestOT,Temp_Job_Card_Sub.ExtOT,Temp_Job_Card_Sub.EmpStatus,Temp_Job_Card_Sub.DayStatus,Daily_Process_Others.InTime FROM Daily_Process_Others" _
          & " INNER JOIN Temp_Job_Card_Sub ON (Daily_Process_Others.prDate = Temp_Job_Card_Sub.DailyDate) AND (Daily_Process_Others.ComID = Temp_Job_Card_Sub.ComID);"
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
    
    '=== If Allow Full OT ==='
    boFullOT = False
    StrRecord = "SELECT FullOT From Emp_Daily_Full_OT Where ((EmpCode='" & R![EmpCode] & "')" _
              & " And (DailyDate=" & strDate & ") And (ComID=" & CompanyID & ")) GROUP BY FullOT HAVING FullOT=True;"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then boFullOT = True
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
      
      If boFullOT = True Or strDaySt = "G" Or strDaySt = "W" Then
        dtOTHrs = Format(dtOTHrs + dtRestOT, "HH:mm")
        dtTotalHrs = "00:00"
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

''      dtSIn = CDate(Format(R![InTime], "HH:mm"))
''      dtSLate = CDate(Format(R![LateTime], "HH:mm"))
''      dtIn = CDate(Format(R![TimeIn], "HH:mm"))
''      dtOut = CDate(Format(R![TimeOut], "HH:mm"))
''      strDate = "#" + Format(R![DailyDate], cnstDtFrmtI) + "#"
''
''      dtTotalHrs = "00:00"
''      If Format(dtOut, "HH:mm") <> "00:00" Then
''        'If dtOut >= "19:45" And dtOut <= "20:45" Then dtOut = dtOut + "00:30"
''        dtMints = Format((dtIn - dtSLate), "HH:mm")
''        If dtIn <= dtSLate Or dtMints < "00:45" Then
''          dtTotalHrs = Format(dtSIn - dtOut, "HH:mm")
''        Else
''          dtTotalHrs = Format(dtIn - dtOut, "HH:mm")
''        End If
''        If (dtTotalHrs > "7:00") And (dtOut < "19:45" Or dtOut > "20:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
''        'If dtTotalHrs >= "7:00" Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
''
''        dtMints = "00:" & CStr(Format(dtTotalHrs, "nn"))
''        If dtMints >= "00:45" And dtMints <= "00:59" Then
''          dtTotalHrs = Format((dtTotalHrs + "01:00" - dtMints), "HH:mm")
''        ElseIf dtMints >= "00:25" And dtMints <= "00:44" Then
''          dtTotalHrs = Format((dtTotalHrs + "00:30" - dtMints), "HH:mm")
''        ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
''          dtTotalHrs = Format((dtTotalHrs + "00:00" - dtMints), "HH:mm")
''        End If
''      End If
''
''      dtOTHrs = dtTotalHrs
''      dtExtOT = "00:00"
''      dtRestOT = "00:00"
''
''      '=== Add Emp Extra OT ==='
''      StrRecord = "SELECT ExtOT From Emp_Daily_Extra_OT Where ((EmpCode='" & R![EmpCode] & "') And (DailyDate=" & strDate & ") And (ComID=" & CompanyID & "));"
''      R1.Open StrRecord, AttenDBConn, adOpenStatic
''      If R1.RecordCount > 0 Then dtExtOT = CDate(Format(R1![ExtOT], "HH:mm"))
''      R1.Close
''
''      dtOTHrs = Format(dtOTHrs + dtExtOT, "HH:mm")
''      If dtAllowOT <> "00:00" Then
''        dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
''        dtOTHrs = dtAllowOT
''      End If
''
''      MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET OTHrs='" & CStr(dtOTHrs) & "',ExtOT='" & CStr(dtExtOT) & "'," _
''            & " RestOT='" & CStr(dtRestOT) & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"

    MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET DailyHrs='" & CStr(dtTotalHrs) & "',OTHrs='" & CStr(dtOTHrs) & "'," _
          & " RestOT='" & CStr(dtRestOT) & "',EmpStatus='" & strEmpSt & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'=== Update Absent Days ==='

MainComm.CommandText = "DELETE * FROM Temp_Absent_JobCard;"
MainComm.Execute

strDate = "#" + Format(txtFrDate.Text, cnstDtFrmtI) + "#"
strJoinDt = "#" + Format(txtToDate.Text, cnstDtFrmtI) + "#"

MainComm.CommandText = "INSERT INTO Temp_Absent_JobCard(EmpCode,prDate,prStatus) SELECT Temp_Emp_Info_JobCard.EmpCode,Daily_Process_Status.prDate," _
      & " Daily_Process_Status.Status FROM Temp_Emp_Info_JobCard INNER JOIN Daily_Process_Status ON Temp_Emp_Info_JobCard.ComID = Daily_Process_Status.ComID" _
      & " WHERE Daily_Process_Status.prDate Between " & strDate & " And " & strJoinDt & ";"
MainComm.Execute

'MainComm.CommandText = "UPDATE Temp_Absent_JobCard INNER JOIN Emp_Daily_Off_On ON Temp_Absent_JobCard.EmpCode = Emp_Daily_Off_On.EmpCode" _
'      & " SET Temp_Absent_JobCard.EmpAttn = True WHERE (((Emp_Daily_Off_On.DailyDate)<=" & strDate & ") AND ((Emp_Daily_Off_On.EmpOff)=True));"
'MainComm.Execute

MainComm.CommandText = "UPDATE Temp_Job_Card_Sub INNER JOIN Temp_Absent_JobCard ON (Temp_Job_Card_Sub.EmpCode = Temp_Absent_JobCard.EmpCode)" _
      & " AND (Temp_Job_Card_Sub.DailyDate = Temp_Absent_JobCard.prDate) SET Temp_Absent_JobCard.EmpAttn = True;"
MainComm.Execute

MainComm.CommandText = "DELETE Temp_Absent_JobCard.*,Temp_Absent_JobCard.EmpAttn From Temp_Absent_JobCard WHERE Temp_Absent_JobCard.EmpAttn=True;"
MainComm.Execute

ProgBar.Min = 0
ProgBar.Value = 0
StrRecord = "SELECT EmpCode FROM Temp_Absent_JobCard GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    'StrRecord = "SELECT prDate,prStatus FROM Temp_Absent_JobCard Where ((prDate >=" & strDate & ") AND (EmpCode='" & R![EmpCode] & "'));"
    StrRecord = "SELECT prDate,prStatus FROM Temp_Absent_JobCard Where EmpCode='" & R![EmpCode] & "';"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then
      Do Until R1.EOF
        If R1![prStatus] = "W" Then
          strEmpSt = "W"
        ElseIf R1![prStatus] = "G" Then
          strEmpSt = "G"
        Else
          strEmpSt = "A"
        End If
        
        MainComm.CommandText = "INSERT INTO Temp_Job_Card_Sub(ComID,DailyDate,EmpCode,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,ExtOT," _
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
  StrRecord = "SELECT EmpCode,JoinDate FROM Temp_Emp_Info_JobCard WHERE JoinDate Between " & strDate & " And " & strJoinDt & ";"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      strJoinDt = "#" + Format(R![JoinDate], cnstDtFrmtI) + "#"
      MainComm.CommandText = "DELETE FROM Temp_Job_Card_Sub WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate < " & strJoinDt & "));"
      MainComm.Execute
      R.MoveNext
    Loop
  End If
  R.Close
End If

'=== Add Leave into Temp Table ==='

strDate = "#" + Format(txtFrDate.Text, cnstDtFrmtI) + "#"
strJoinDt = "#" + Format(txtToDate.Text, cnstDtFrmtI) + "#"

MainComm.CommandText = "INSERT INTO Temp_Leave_JobCard(ComID,EmpCode,LDate,LType,DayHalf,SalPerID) SELECT Emp_Leave_Entry.ComID,Emp_Leave_Entry.EmpCode," _
      & " Daily_Process_Status.prDate,Emp_Leave_Entry.LType,Emp_Leave_Entry.DayHalf,Emp_Leave_Entry.SalPerID FROM Temp_Emp_Info_JobCard INNER JOIN (Daily_Process_Status" _
      & " INNER JOIN Emp_Leave_Entry ON Daily_Process_Status.ComID = Emp_Leave_Entry.ComID) ON (Temp_Emp_Info_JobCard.ComID = Emp_Leave_Entry.ComID)" _
      & " AND (Temp_Emp_Info_JobCard.EmpCode = Emp_Leave_Entry.EmpCode) WHERE (((Emp_Leave_Entry.ComID)=" & CompanyID & ") AND (((Daily_Process_Status.prDate)" _
      & " Between [Emp_Leave_Entry]![FrDate] And [Emp_Leave_Entry]![ToDate]) And (Daily_Process_Status.prDate) Between " & strDate & " And " & strJoinDt & "));"
MainComm.Execute

'=== Update Leave ==='

MainComm.CommandText = "UPDATE Temp_Leave_JobCard INNER JOIN Temp_Job_Card_Sub ON (Temp_Leave_JobCard.LDate = Temp_Job_Card_Sub.DailyDate)" _
      & " AND (Temp_Leave_JobCard.EmpCode = Temp_Job_Card_Sub.EmpCode) AND (Temp_Leave_JobCard.ComID = Temp_Job_Card_Sub.ComID)" _
      & " SET Temp_Job_Card_Sub.EmpStatus=[Temp_Leave_JobCard]![LType],Temp_Job_Card_Sub.TimeIn='00:00',Temp_Job_Card_Sub.TimeOut='00:00'," _
      & " Temp_Job_Card_Sub.LateHrs='00:00',Temp_Job_Card_Sub.DailyHrs='00:00',Temp_Job_Card_Sub.OTHrs='00:00',Temp_Job_Card_Sub.RestOT='00:00'" _
      & " WHERE (((Temp_Leave_JobCard.LType)<>'NW') AND ((Temp_Leave_JobCard.DayHalf) = False));"
MainComm.Execute

StrRecord = "SELECT Temp_Leave_JobCard.EmpCode,Temp_Leave_JobCard.LDate,Temp_Leave_JobCard.LType FROM Temp_Leave_JobCard INNER JOIN Temp_Job_Card_Sub" _
          & " ON (Temp_Leave_JobCard.ComID = Temp_Job_Card_Sub.ComID) AND (Temp_Leave_JobCard.EmpCode = Temp_Job_Card_Sub.EmpCode)" _
          & " AND (Temp_Leave_JobCard.LDate = Temp_Job_Card_Sub.DailyDate) WHERE (((Temp_Leave_JobCard.LType) = 'NW') OR ((Temp_Leave_JobCard.DayHalf) = True))" _
          & " GROUP BY Temp_Leave_JobCard.EmpCode,Temp_Leave_JobCard.LDate,Temp_Leave_JobCard.LType;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET EmpStatus='" & R![LType] & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & "#" + Format(R![LDate], cnstDtFrmtI) + "#" & "));"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'''=== Update Long Absent ==='
''
''ProgBar.Min = 0
''ProgBar.Value = 0
''StrRecord = "SELECT EmpCode FROM Temp_Job_Card_Sub WHERE (EmpStatus='A' OR (EmpStatus='W' OR (EmpStatus='G'))) GROUP BY EmpCode;"
''R.Open StrRecord, AttenDBConn, adOpenStatic
''If R.RecordCount > 0 Then
''  ProgBar.Max = R.RecordCount
''  Do Until R.EOF
''    StrRecord = "SELECT DailyDate,EmpStatus FROM Temp_Job_Card_Sub WHERE EmpCode='" & R![EmpCode] & "' ORDER BY DailyDate;"
''    R1.Open StrRecord, AttenDBConn, adOpenStatic
''    If R1.RecordCount > 0 Then
''      bytMonth = 0
''      Do Until R1.EOF
''        strDate = "#" + Format(R1![DailyDate], cnstDtFrmtI) + "#"
''        bytMonth = bytMonth + 1
''
''        If R1![EmpStatus] = "G" Then
''          boPrevHDay = False
''          If bytMonth > 1 Then
''            R1.MovePrevious
''            If R1![EmpStatus] = "A" Then boPrevHDay = True
''            R1.MoveNext
''          End If
''
''          boNextHDay = False
''          If bytMonth <> R1.RecordCount Then
''            R1.MoveNext
''            If R1![EmpStatus] = "A" Then boNextHDay = True
''            R1.MovePrevious
''          End If
''          MsgBox Format(R1![DailyDate], cnstDtFrmtI) & " " & boPrevHDay & "  " & boNextHDay
''          If boPrevHDay = True And boNextHDay = True Then
''            MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET EmpStatus='A' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strDate & "));"
''            MainComm.Execute
''          End If
''        End If
''        R1.MoveNext
''      Loop
''    End If
''    R1.Close
''    ProgBar.Value = ProgBar.Value + 1
''    R.MoveNext
''  Loop
''End If
''R.Close

'=== Update TotalHrs=0 When Date='21-02-05' (for hide) ==='

strDate = "#" + Format("21-02-2005", cnstDtFrmtI) + "#"
MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET TimeIn='00:00',TimeOut='00:00',LateHrs='00:00',DailyHrs='00:00',OTHrs='00:00',ExtOT='00:00',RestOT='00:00' WHERE DailyDate=" & strDate & ";"
MainComm.Execute

'=== Save into Temp Main Table ==='

MainComm.CommandText = "DELETE * FROM Temp_Job_Card_Main;"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Temp_Job_Card_Main(ComID,EmpCode,EmpStatus,AttDays,DailyHrsH,DailyHrsM,OTHrsH,OTHrsM,RestOtH,RestOtM)" _
      & " SELECT Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Temp_Job_Card_Sub.EmpStatus,Count(Temp_Job_Card_Sub.EmpStatus) AS AttDays," _
      & " Sum(Hour([Temp_Job_Card_Sub]![DailyHrs])) AS DailyHrsH,Sum(Minute([Temp_Job_Card_Sub]![DailyHrs])) AS DailyHrsM," _
      & " Sum(Hour([Temp_Job_Card_Sub]![OTHrs])) AS OTHrsH,Sum(Minute([Temp_Job_Card_Sub]![OTHrs])) AS OTHrsM,Sum(Hour([Temp_Job_Card_Sub]![RestOT])) AS RestOtH," _
      & " Sum(Minute([Temp_Job_Card_Sub]![RestOT])) AS RestOtM From Temp_Job_Card_Sub GROUP BY Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Temp_Job_Card_Sub.EmpStatus;"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_Job_Card_Main SET DailyHrsH=[DailyHrsH]+([DailyHrsM]/60) WHERE DailyHrsM <>0;"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_Job_Card_Main SET OTHrsH=[OTHrsH]+([OTHrsM]/60) WHERE OTHrsM <>0;"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_Job_Card_Main SET RestOtH=[RestOtH]+([RestOtM]/60) WHERE RestOtM <>0;"
MainComm.Execute

'=== Less Half Day ==='

StrRecord = "SELECT ComID,EmpStatus,DayStatus,EmpCode,Count(DailyDate) AS THDay From Temp_Job_Card_Sub GROUP BY ComID,EmpStatus,DayStatus,EmpCode" _
          & " HAVING ((EmpStatus='H') AND (DayStatus='R' Or (DayStatus='F') Or (DayStatus='S')));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    If chk30Days.Value = 1 Then
      MainComm.CommandText = "UPDATE Temp_Job_Card_Main SET AttDays=[AttDays]+" & R![THDay] & "" _
            & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='P'));"
      MainComm.Execute
    End If
    MainComm.CommandText = "UPDATE Temp_Job_Card_Main SET AttDays=[AttDays]-" & R![THDay] / 2 & "" _
          & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='P'));"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Temp_Job_Card_Main(ComID,EmpCode,EmpStatus,AttDays,DailyHrsH,DailyHrsM,OTHrsH," _
          & " OTHrsM,RestOtH,RestOtM)VALUES(" & R![ComID] & ",'" & R![EmpCode] & "','A'," & R![THDay] / 2 & ",0,0,0,0,0,0);"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'=== Less Leave (if Half Day) ==='

strDate = "#" + Format("00:00", "HH:mm") + "#"
StrRecord = "SELECT ComID,EmpStatus,EmpCode,Count(DailyDate) AS TLDay From Temp_Job_Card_Sub Where DailyHrs >" & strDate & "" _
          & " GROUP BY ComID,EmpStatus,EmpCode HAVING (EmpStatus='EL' Or (EmpStatus='CL'));" ' Or (EmpStatus='SL'));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    If chk30Days.Value = 1 Then
      MainComm.CommandText = "UPDATE Temp_Job_Card_Main SET AttDays=[AttDays]-" & R![TLDay] / 2 & "" _
            & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='" & R![EmpStatus] & "'));"
      MainComm.Execute
      MainComm.CommandText = "UPDATE Temp_Job_Card_Main SET AttDays=[AttDays]+" & R![TLDay] / 2 & "" _
            & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='P'));"
      MainComm.Execute
      'MainComm.CommandText = "INSERT INTO Temp_Job_Card_Main(ComID,EmpCode,EmpStatus,AttDays,DailyHrsH,DailyHrsM,OTHrsH," _
      '      & " OTHrsM,RestOtH,RestOtM)VALUES(" & R![ComID] & ",'" & R![EmpCode] & "','" & R![EmpStatus] & "'," & R![TLDay] / 2 & ",0,0,0,0,0,0);"
      'MainComm.Execute
    Else
      MainComm.CommandText = "UPDATE Temp_Job_Card_Main SET AttDays=[AttDays]-" & R![TLDay] / 2 & "" _
            & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='" & R![EmpStatus] & "'));"
      MainComm.Execute
    End If
    R.MoveNext
  Loop
End If
R.Close

'=== Less Leave (if Leave include Weekly Holiday) ==='

If chk30Days.Value = 0 Then
  StrRecord = "SELECT ComID,EmpCode,EmpStatus,Count(DailyDate) AS WDay From Temp_Job_Card_Sub Where DayStatus='W'" _
            & " GROUP BY ComID,EmpCode,EmpStatus HAVING (EmpStatus='EL' Or (EmpStatus='CL') Or (EmpStatus='SL') Or (EmpStatus='NP'));"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      MainComm.CommandText = "UPDATE Temp_Job_Card_Main SET AttDays=[AttDays]-" & R![WDay] & "" _
            & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='" & R![EmpStatus] & "'));"
      MainComm.Execute
      MainComm.CommandText = "INSERT INTO Temp_Job_Card_Main(ComID,EmpCode,EmpStatus,AttDays,DailyHrsH,DailyHrsM,OTHrsH," _
            & " OTHrsM,RestOtH,RestOtM)VALUES(" & R![ComID] & ",'" & R![EmpCode] & "','W'," & R![WDay] & ",0,0,0,0,0,0);"
      MainComm.Execute
      R.MoveNext
    Loop
  End If
  R.Close
End If

'=== Save into Temp Final Table ==='

MainComm.CommandText = "DELETE * FROM Temp_Job_Card_Final;"
MainComm.Execute
MainComm.CommandText = "INSERT INTO Temp_Job_Card_Final(ComID,EmpCode,WorkDay,OTHrs,RestOt)" _
      & " SELECT ComID,EmpCode,Sum(AttDays) AS WorkDay,Sum(OTHrsH) AS OtHrs,Sum(RestOtH) AS RestOT From Temp_Job_Card_Main GROUP BY ComID,EmpCode;"
MainComm.Execute

'=== Update Attend/Late/Holiday/Absent/FoodDay ==='

StrRecord = "SELECT EmpCode,Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='P',[Temp_Job_Card_Main]![AttDays],0)) AS PDay,Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='W'," _
          & " [Temp_Job_Card_Main]![AttDays],0)) AS WDay,Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='G',[Temp_Job_Card_Main]![AttDays],0)) AS GDay," _
          & " Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='L',[Temp_Job_Card_Main]![AttDays],0)) AS LateDay,Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='A'," _
          & " [Temp_Job_Card_Main]![AttDays],0)) AS AbsDay,Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='NW',[Temp_Job_Card_Main]![AttDays],0)) AS NWDay From Temp_Job_Card_Main GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then      'PDay=Pure Attend, WDay=Weekly Holiday, GDay=Govt. Holiday, HDay=Half Day, LDay=Late Day, AbsDay=Absent Day, NWDay=NoWork Day
  'If chk30Days.Value = 1 Then
  '  Do Until R.EOF
  '    If R![PDay] > 0 Then sngAttDay = (R![PDay] + R![GDay] + R![WDay] + R![LateDay] + R![NWDay]) Else sngAttDay = 0
  '    MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=" & sngAttDay & ",THoliDay=" & R![GDay] & ",AbsDay=" & R![AbsDay] & "," _
  '          & " FoodDay=" & R![LateDay] & ",OtExtF=" & R![LateDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
  '    MainComm.Execute
  '    R.MoveNext
  '  Loop
  'Else
    Do Until R.EOF
      If R![PDay] > 0 Then sngAttDay = (R![PDay] + R![GDay] + R![LateDay] + R![NWDay]) Else sngAttDay = 0
      MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=" & sngAttDay & ",THoliDay=" & R![GDay] & ",AbsDay=" & R![AbsDay] & "," _
            & " FoodDay=" & R![LateDay] & ",OtExtF=" & R![LateDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
      MainComm.Execute
      If chk30Days.Value = 1 Then
        MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=[AttDay]+" & R![WDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
        MainComm.Execute
      End If
      R.MoveNext
    Loop
  'End If
End If
R.Close

'=== Update Food Sub Day ==='

If chk30Days.Value = 0 Then
  ProgBar.Min = 0
  ProgBar.Value = 0
  StrRecord = "SELECT EmpCode,Count(DailyDate) AS TFDay From Temp_Job_Card_Sub Where ((EmpStatus='P') OR EmpStatus='S') GROUP BY EmpCode;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    ProgBar.Max = R.RecordCount
    Do Until R.EOF
      MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET FoodDay=[FoodDay]+" & R![TFDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
      MainComm.Execute
      ProgBar.Value = ProgBar.Value + 1
      R.MoveNext
    Loop
  End If
  R.Close
End If

'''=== Update Absent ('3'Late='1'Absent) ==='
''
''MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AbsDay=[AbsDay]+([OtExtF]\3) WHERE OtExtF>=3;"
''MainComm.Execute
''If chk30Days.Value = 1 Then
''  MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=[AttDay]-([OtExtF]\3) WHERE OtExtF>=3;"
''  MainComm.Execute
''End If
''MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET OtExtF=0;"
''MainComm.Execute

'=== Update CL/EL/SL/ML/NP ==='

StrRecord = "SELECT EmpCode,Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='EL',[Temp_Job_Card_Main]![AttDays],0)) AS EL," _
          & " Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='CL',[Temp_Job_Card_Main]![AttDays],0)) AS CL," _
          & " Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='SL',[Temp_Job_Card_Main]![AttDays],0)) AS SL," _
          & " Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='ML',[Temp_Job_Card_Main]![AttDays],0)) AS ML," _
          & " Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='NP',[Temp_Job_Card_Main]![AttDays],0)) AS NP From Temp_Job_Card_Main GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET EmpEL=" & R![EL] & ",EmpCL=" & R![CL] & ",EmpSL=" & R![SL] & ",EmpML=" & R![ML] & ",EmpNP=" & R![NP] & " WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close
MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET LeaveDay=[EmpEL]+[EmpCL]+([EmpSL]/2);"
MainComm.Execute

If chk30Days.Value = 1 Then
  MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=[AttDay]+[LeaveDay];"
  MainComm.Execute
End If

'=== Update Attend Bonus ==='

If chk30Days.Value = 1 Then
  MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttBonus='-';"
  MainComm.Execute
  If cboMonth.Text = "FEBRUARY" Then
    MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=28-([AbsDay]+([EmpSL]/2)+[EmpNP]) WHERE ((AttDay>0 OR (LeaveDay<>0)) AND (WorkDay>=28));"
  Else
    MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=30-([AbsDay]+([EmpSL]/2)+[EmpNP]) WHERE ((AttDay>0 OR (LeaveDay<>0)) AND (WorkDay>=30));"
  End If
  MainComm.Execute
Else
  MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=26-([AbsDay]+([EmpSL]/2)+[EmpNP]) WHERE ((AttDay>0 OR (LeaveDay<>0)) AND (WorkDay>=28));"
  MainComm.Execute
  
  MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttBonus='A' WHERE [AttDay]>=25.5;"
  MainComm.Execute
  MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttBonus='B' WHERE (([AttDay]>=24.5) And (([AbsDay]+[EmpEL]+[EmpCL]+[EmpSL]+[EmpNP])>=1));" ' OR ([AbsDay]+[LeaveDay])=1.5));"
  MainComm.Execute
  MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttBonus='-' WHERE AttBonus IS NULL OR (([AbsDay]+[EmpEL]+[EmpCL]+[EmpSL]+[EmpNP])>1.5);"
  MainComm.Execute
End If

'=== Update Absent ('3'Late='1'Absent) ==='

MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=[AttDay]-([OtExtF]\3),AbsDay=[AbsDay]+([OtExtF]\3) WHERE OtExtF>=3;"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET OtExtF=0;"
MainComm.Execute

'=== Update Tiffin Allowences ==='

strDate = "#" + Format("12:00", "HH:mm") + "#"
'strJoinDt = "#" + Format("12:30", "HH:mm") + "#"
strEmpSt = "#" + Format("21:00", "HH:mm") + "#"

'strDept = "#" + Format("13-11-2004", cnstDtFrmtI) + "#"
'strSubDept = "#" + Format("30-11-2004", cnstDtFrmtI) + "#"
'StrRecord = "SELECT EmpCode,Count(DailyDate) AS TiffAllow From Temp_Job_Card_Sub Where ((DailyHrs >=" & strDate & ") AND (TimeOut <" & strEmpSt & ")" _
'          & " AND (DailyDate Between " & strDept & " And " & strSubDept & ") AND (DayStatus='R' OR (DayStatus='F'))) GROUP BY EmpCode;"

ProgBar.Min = 0
ProgBar.Value = 0
'StrRecord = "SELECT EmpCode,Count(DailyDate) AS TiffAllow From Temp_Job_Card_Sub Where ((DailyHrs >=" & strDate & ") AND (DailyHrs <" & strJoinDt & ")" _
          & " AND (TimeOut <" & strEmpSt & ") AND (DayStatus='R' OR (DayStatus='F'))) GROUP BY EmpCode;"
StrRecord = "SELECT EmpCode,Count(DailyDate) AS TiffAllow From Temp_Job_Card_Sub Where ((DailyHrs >=" & strDate & ") AND (TimeOut <" & strEmpSt & ") AND (DayStatus='R' OR (DayStatus='F'))) GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET ExtFDay=" & R![TiffAllow] & " WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    ProgBar.Value = ProgBar.Value + 1
    R.MoveNext
  Loop
End If
R.Close

'=== Add Tiffin Allowences (Weekly or Govt. Holiday) ==='

strEmpSt = "#" + Format("20:00", "HH:mm") + "#"

MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET RestOT=[OTHrs]-[ExtOT];"
MainComm.Execute

ProgBar.Min = 0
ProgBar.Value = 0
'StrRecord = "SELECT EmpCode,Count(DailyDate) AS TAllow From Temp_Job_Card_Sub Where ((RestOT >=" & strDate & ") AND (RestOT <" & strJoinDt & ")" _
          & " AND (TimeOut <" & strEmpSt & ") AND (DayStatus='W' OR (DayStatus='G'))) GROUP BY EmpCode;"
StrRecord = "SELECT EmpCode,Count(DailyDate) AS TAllow From Temp_Job_Card_Sub Where ((RestOT >=" & strDate & ") AND (TimeOut <" & strEmpSt & ") AND (DayStatus='W' OR (DayStatus='G'))) GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET ExtFDay=[ExtFDay]+" & R![TAllow] & " WHERE EmpCode='" & R![EmpCode] & "';"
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
  StrRecord = "SELECT EmpCode,Count(DailyDate) AS OtFDay From Temp_Job_Card_Sub Where ((DayStatus='W' or (DayStatus='G'))" _
            & " And (TimeIn <>" & strDate & ") And (OTHrs >=" & strJoinDt & ")) GROUP BY EmpCode;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    ProgBar.Max = R.RecordCount
    Do Until R.EOF
      MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET OtFDay=" & R![OtFDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
      MainComm.Execute
      ProgBar.Value = ProgBar.Value + 1
      R.MoveNext
    Loop
  End If
  R.Close
End If

'=== Update Extra Days (Staff) ==='

If chk30Days.Value = 1 Then
  MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET OTHrs=0,FoodDay=0,OtFDay=0;"
  MainComm.Execute

  ProgBar.Min = 0
  ProgBar.Value = 0
  strDate = "#" + Format("00:00", "HH:mm") + "#"
  strJoinDt = "#" + Format("05:00", "HH:mm") + "#"
  StrRecord = "SELECT EmpCode,Count(DailyDate) AS ExtDay From Temp_Job_Card_Sub Where ((DayStatus='W' or (DayStatus='G'))" _
            & " And (TimeIn <>" & strDate & ") And (OTHrs >=" & strJoinDt & ")) GROUP BY EmpCode;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    ProgBar.Max = R.RecordCount
    Do Until R.EOF
      MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET OTHrs=" & R![ExtDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
      MainComm.Execute
      ProgBar.Value = ProgBar.Value + 1
      R.MoveNext
    Loop
  End If
  R.Close
End If

'''=====================
'=== If see previous month report ==='

''MainComm.CommandText = "UPDATE Emp_Monthly_Attend INNER JOIN Temp_Job_Card_Final ON Emp_Monthly_Attend.EmpCode = Temp_Job_Card_Final.EmpCode" _
''      & " SET Temp_Job_Card_Final.WorkDay = [Emp_Monthly_Attend]![WorkDay],Temp_Job_Card_Final.AttDay = [Emp_Monthly_Attend]![AttDay]," _
''      & " Temp_Job_Card_Final.LeaveDay = [Emp_Monthly_Attend]![LVDay],Temp_Job_Card_Final.THoliDay = [Emp_Monthly_Attend]![GHDay]," _
''      & " Temp_Job_Card_Final.AbsDay = [Emp_Monthly_Attend]![AbsDay],Temp_Job_Card_Final.FoodDay = [Emp_Monthly_Attend]![FoodDay]," _
''      & " Temp_Job_Card_Final.ExtFDay = [Emp_Monthly_Attend]![ExtFDay],Temp_Job_Card_Final.OTHrs = [Emp_Monthly_Attend]![OTHrs]," _
''      & " Temp_Job_Card_Final.RestOt = [Emp_Monthly_Attend]![RestOt],Temp_Job_Card_Final.OtFDay = [Emp_Monthly_Attend]![OtFDay]," _
''      & " Temp_Job_Card_Final.OtExtF = [Emp_Monthly_Attend]![OtExtF],Temp_Job_Card_Final.AttBonus = [Emp_Monthly_Attend]![AttBonus]," _
''      & " Temp_Job_Card_Final.EmpEL = [Emp_Monthly_Attend]![EmpEL],Temp_Job_Card_Final.EmpCL = [Emp_Monthly_Attend]![EmpCL]," _
''      & " Temp_Job_Card_Final.EmpSL = [Emp_Monthly_Attend]![EmpSL],Temp_Job_Card_Final.EmpML = [Emp_Monthly_Attend]![EmpML]," _
''      & " Temp_Job_Card_Final.EmpNP = [Emp_Monthly_Attend]![EmpNP] WHERE (((Emp_Monthly_Attend.ComID)=" & CompanyID & ")" _
''      & " AND ((Emp_Monthly_Attend.dtMonth)='" & cboMonth.Text & "') AND ((Emp_Monthly_Attend.dtYear)='" & txtYear.Text & "'));"
''MainComm.Execute
'=====================

MainComm.CommandText = "UPDATE Temp_Job_Card_Final INNER JOIN Temp_Emp_Info_JobCard ON (Temp_Job_Card_Final.EmpCode = Temp_Emp_Info_JobCard.EmpCode)" _
      & " AND (Temp_Job_Card_Final.ComID = Temp_Emp_Info_JobCard.ComID) SET Temp_Job_Card_Final.EmpName = [Temp_Emp_Info_JobCard]![EmpName]," _
      & " Temp_Job_Card_Final.EmpDesig = [Temp_Emp_Info_JobCard]![EmpDesig],Temp_Job_Card_Final.DeptName = [Temp_Emp_Info_JobCard]![DeptName]," _
      & " Temp_Job_Card_Final.SubDept = [Temp_Emp_Info_JobCard]![SubDept],Temp_Job_Card_Final.JoinDate = [Temp_Emp_Info_JobCard]![JoinDate];"
MainComm.Execute

strEmpSt = UCase("For the month of  " & cboMonth.Text & ", " & txtYear.Text)
MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "',SubHeader='" & strEmpSt & "';"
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

If chk30Days.Value = 1 Then
  CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\emp job card staff.rpt"
Else
  CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\emp job card.rpt"
End If
CrystalReport1.PrintReport

ProgBar.Visible = False
Screen.MousePointer = vbDefault
Set R = Nothing
Set R1 = Nothing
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
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Employee Job Card"
  DeptName cboDept
  MonthName cboMonth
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
  Set frmRptEmpJobCard = Nothing
End Sub
Private Sub txtYear_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtYear_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
