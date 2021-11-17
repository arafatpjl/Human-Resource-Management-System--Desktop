VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.1#0"; "CRYSTL32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmRptEmpJobCard1 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3255
   ClientLeft      =   2970
   ClientTop       =   2895
   ClientWidth     =   4590
   Icon            =   "frmRptEmpJobCard1.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3255
   ScaleWidth      =   4590
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtDate 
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
      Left            =   3810
      TabIndex        =   18
      Top             =   1470
      Width           =   2145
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
      Left            =   1590
      TabIndex        =   4
      Top             =   1920
      Width           =   2145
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
      TabIndex        =   2
      Top             =   1020
      Width           =   2775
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
      Left            =   1590
      TabIndex        =   3
      Top             =   1470
      Width           =   2145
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
      Left            =   2070
      TabIndex        =   5
      Top             =   2490
      Width           =   1695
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
      Left            =   990
      TabIndex        =   6
      Top             =   2490
      Width           =   975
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
      TabIndex        =   0
      Top             =   120
      Width           =   2775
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
      TabIndex        =   1
      Top             =   570
      Width           =   2775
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
      TabIndex        =   12
      Top             =   2970
      Visible         =   0   'False
      Width           =   4590
      _ExtentX        =   8096
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
   End
   Begin VB.Label Label2 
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
      Left            =   840
      TabIndex        =   17
      Top             =   1920
      Width           =   345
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
      Left            =   1350
      TabIndex        =   16
      Top             =   1920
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
      Index           =   3
      Left            =   1350
      TabIndex        =   15
      Top             =   1020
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
      TabIndex        =   14
      Top             =   1020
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
      TabIndex        =   13
      Top             =   1470
      Width           =   255
   End
   Begin VB.Label Label4 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   210
      TabIndex        =   11
      Top             =   1470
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
      Left            =   1350
      TabIndex        =   10
      Top             =   120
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
      TabIndex        =   9
      Top             =   120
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
      TabIndex        =   8
      Top             =   570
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
      TabIndex        =   7
      Top             =   570
      Width           =   255
   End
End
Attribute VB_Name = "frmRptEmpJobCard1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboSubDept_Click()
  If Len(cboSubDept) = 0 Then Exit Sub
  ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()

Dim strHeader As String, strFrDate As String, strToDate As String

Dim boFullOT As Boolean, boShiftN As Boolean, dtMints As Date
Dim strDaySt As String * 1, strEmpSt As String

Dim dtSIn As Date, dtSLate As Date, dtSBreak As Date
Dim dtSRegHrs As Date, dtSOut As Date, dtAllowOT As Date
Dim dtIn As Date, dtOut As Date, dtLateHrs As Date
Dim dtTotalHrs As Date, dtOTHrs As Date, dtRestOT As Date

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

strFrDate = "#" + Format(txtFromDate.Text, cnstDtFrmtI) + "#"
strToDate = "#" + Format(txtToDate.Text, cnstDtFrmtI) + "#"
strHeader = UCase("Date From :  " & txtFromDate.Text & " To " & txtToDate.Text)

ProgBar.Visible = True
ProgBar.Min = 0
ProgBar.Value = 0

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
Set R1 = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

StrRecord = "SELECT prDate From Daily_Process_Status Where ((ComID=" & CompanyID & ") AND (Status Is Null))" _
          & " GROUP BY prDate HAVING prDate Between " & strFrDate & " And " & strToDate & ";"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Daily Process Status is Empty", vbInformation, cnstMsgInfo
  Screen.MousePointer = vbDefault
  ProgBar.Visible = False
  Exit Sub
End If
R.Close

StrRecord = "SELECT Min(prDate) AS FirstDt From Daily_Process_Status GROUP BY prMonth,prYear" _
          & " HAVING ((prMonth=" & Month(CDate(txtFromDate.Text)) & ") AND (prYear=" & Year(CDate(txtFromDate.Text)) & "));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then txtDate.Text = Format(R![FirstDt], cnstDtFrmtI)
R.Close

AttenDBConn.BeginTrans

'=== Add Current Employee from Payroll ==='

MainComm.CommandText = "DELETE * FROM Temp_Emp_Information;"
MainComm.Execute

If Len(cboEmpCode) = 0 Then
  StrRecord = "SELECT ComID,EmployeeCode,[Name],Designation,Department,[Section],JoiningDate From Employee_Information" _
            & " Where (([Section]='" & cboSubDept.Text & "') And (Department='" & cboDept.Text & "') And (MLeft=0) And (WStatus='W'))" _
            & " GROUP BY ComID,EmployeeCode,[Name],Designation,Department,[Section],JoiningDate HAVING ComID=" & CompanyID & ";"
Else
  StrRecord = "SELECT ComID,EmployeeCode,[Name],Designation,Department,[Section],JoiningDate From Employee_Information" _
            & " Where ((Department='" & cboDept.Text & "') And (MLeft=0) And (WStatus='W')) GROUP BY ComID,EmployeeCode,[Name]," _
            & " Designation,Department,[Section],JoiningDate HAVING ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
End If
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    MainComm.CommandText = "INSERT INTO Temp_Emp_Information(ComID,EmpCode,JoinDate,EmpName,EmpDesig,DeptName,SubDept)" _
          & " VALUES(" & R![ComID] & ",'" & R![EmployeeCode] & "','" & Format(R![JoiningDate], cnstDtFrmtI) & "'," _
          & " '" & R![Name] & "','" & R![Designation] & "','" & R![Department] & "','" & R![Section] & "');"
    MainComm.Execute
    ProgBar.Value = ProgBar.Value + 1
    R.MoveNext
  Loop
End If
R.Close

StrRecord = "SELECT DeptName From Temp_Emp_Information GROUP BY DeptName;"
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

MainComm.CommandText = "DELETE * FROM Temp_Job_Card_Sub;"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Temp_Job_Card_Sub(ComID,DailyDate,EmpCode,TimeIn,TimeOut) SELECT Emp_Daily_Time.ComID,Emp_Daily_Time.DailyDate," _
      & " Emp_Daily_Time.EmpCode,Min(Emp_Daily_Time.DailyTime) AS TimeIn,Max(Emp_Daily_Time.DailyTime) AS TimeOut FROM Emp_Daily_Time" _
      & " INNER JOIN Temp_Emp_Information ON (Emp_Daily_Time.EmpCode = Temp_Emp_Information.EmpCode) AND (Emp_Daily_Time.ComID = Temp_Emp_Information.ComID)" _
      & " GROUP BY Emp_Daily_Time.ComID,Emp_Daily_Time.DailyDate,Emp_Daily_Time.EmpCode HAVING (((Emp_Daily_Time.ComID)=" & CompanyID & ")" _
      & " AND ((Emp_Daily_Time.DailyDate) Between " & strFrDate & " And " & strToDate & "));"
MainComm.Execute

'''=== Delete If Emp Attend Off ==='
''
''StrRecord = "SELECT EmpCode,DailyDate From Emp_Daily_Off_On Where ((EmpOff=True) And (ComID=" & CompanyID & ")) GROUP BY EmpCode,DailyDate;"
''R.Open StrRecord, AttenDBConn, adOpenStatic
''If R.RecordCount > 0 Then
''  Do Until R.EOF
''    MainComm.CommandText = "DELETE * FROM Temp_Job_Card_Sub WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate>=" & "#" + Format(R![DailyDate], cnstDtFrmtI) + "#" & "));"
''    MainComm.Execute
''    R.MoveNext
''  Loop
''End If
''R.Close

'=== Update In/Out Time (Night Shift) ==='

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

StrRecord = "SELECT Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate FROM Emp_Daily_Shift_N INNER JOIN Temp_Job_Card_Sub" _
          & " ON (Emp_Daily_Shift_N.DailyDate = Temp_Job_Card_Sub.DailyDate) AND (Emp_Daily_Shift_N.EmpCode = Temp_Job_Card_Sub.EmpCode)" _
          & " AND (Emp_Daily_Shift_N.ComID = Temp_Job_Card_Sub.ComID) GROUP BY Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    strFrDate = "#" + Format(R![DailyDate], cnstDtFrmtI) + "#"
    dtOut = Format("00:00", "HH:mm")
    
    strToDate = "#" + Format(CDate(R![DailyDate]) + 1, cnstDtFrmtI) + "#"
    StrRecord = "SELECT Min(DailyTime) AS TimeOut From Emp_Daily_Time WHERE ((EmpCode='" & R![EmpCode] & "')" _
              & " AND (DailyDate=" & strToDate & ") AND (ComID=" & CompanyID & ")) HAVING Min(DailyTime) Is Not Null;"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then dtOut = CDate(Format(R1![TimeOut], "HH:mm"))
    R1.Close
    
    MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET TimeOut='" & CStr(dtOut) & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strFrDate & "));"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'=== Update All Status without Pure Absent ==='

StrRecord = "SELECT TimeIn,TimeLate,BreakHrs,RegHrs,AllowOT,TimeOut FROM Emp_Shift_Entry WHERE ShiftID=1 GROUP BY TimeIn,TimeLate,BreakHrs,RegHrs,AllowOT,TimeOut;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  dtSIn = CDate(Format(R![TimeIn], "HH:mm"))
  dtSLate = CDate(Format(R![TimeLate], "HH:mm"))
  dtSBreak = CDate(Format(R![BreakHrs], "HH:mm"))
  dtSRegHrs = CDate(Format(R![RegHrs], "HH:mm"))
  dtAllowOT = CDate(Format(R![AllowOT], "HH:mm"))
  dtSOut = CDate(Format(R![TimeOut], "HH:mm"))
End If
R.Close

MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET TimeOut='00:00' WHERE [TimeIn]=[TimeOut];"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_Job_Card_Sub INNER JOIN Daily_Process_Status ON Temp_Job_Card_Sub.DailyDate = Daily_Process_Status.prDate" _
      & " SET Temp_Job_Card_Sub.DayStatus = [Daily_Process_Status]![Status];"
MainComm.Execute

ProgBar.Min = 0
ProgBar.Value = 0
StrRecord = "SELECT EmpCode,DailyDate,TimeIn,TimeOut,DayStatus FROM Temp_Job_Card_Sub;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    strFrDate = "#" + Format(R![DailyDate], cnstDtFrmtI) + "#"
    dtIn = CDate(Format(R![TimeIn], "HH:mm"))
    dtOut = CDate(Format(R![TimeOut], "HH:mm"))
    strDaySt = UCase(R![DayStatus])
    
    '=== If Emp Night Shift ==='
    boShiftN = False
    StrRecord = "SELECT ShiftN From Emp_Daily_Shift_N Where ((EmpCode='" & R![EmpCode] & "')" _
              & " And (DailyDate=" & strFrDate & ") And (ComID=" & CompanyID & ")) GROUP BY ShiftN HAVING ShiftN=True;"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then boShiftN = True
    R1.Close
    '========================'
    dtTotalHrs = "00:00"
    If Format(dtOut, "HH:mm") <> "00:00" Then
      If boShiftN = False Then
        If dtOut >= "19:45" And dtOut < "20:30" Then dtOut = dtOut + "00:30"
        If dtIn <= dtSLate Then
          dtTotalHrs = Format((dtSIn + dtSBreak) - dtOut, "HH:mm")
        Else
          dtTotalHrs = Format((dtIn + dtSBreak) - dtOut, "HH:mm")
        End If
      Else
        If dtIn < dtOut Then dtTotalHrs = dtIn - dtOut
        If dtIn > dtOut Then dtTotalHrs = CDate(Format("12:00", "HH:mm")) + CDate(Format("12:00", "HH:mm")) - dtIn + dtOut
        dtIn = Format(dtIn, "HH:mm")
      End If
      
      dtMints = "00:" & CStr(Format(dtTotalHrs, "nn"))
      If dtMints >= "00:45" And dtMints <= "00:59" Then
        dtTotalHrs = dtTotalHrs + "01:00" - dtMints
      ElseIf dtMints >= "00:25" And dtMints <= "00:44" Then
        dtTotalHrs = dtTotalHrs + "00:30" - dtMints
      ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
        dtTotalHrs = dtTotalHrs + "00:00" - dtMints
      End If
    End If
    
    dtLateHrs = "00:00"
    strEmpSt = "-"
    If strDaySt = "H" Or strDaySt = "W" Then
      If dtIn <> "00:00" And dtOut <> "00:00" Then strEmpSt = strDaySt
      If dtIn > dtSLate And boShiftN = False Then
        dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
      End If
    Else
      If dtIn <> "00:00" And dtOut <> "00:00" Then strEmpSt = "P"
      If dtIn > dtSLate And boShiftN = False Then
        dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
        strEmpSt = "L"
      End If
      'If Format(dtTotalHrs, "HH:mm") > "00:00" And dtTotalHrs < "06:00" Then strEmpSt = "H"
      If Format(dtTotalHrs, "HH:mm") > "00:00" And dtTotalHrs < "04:00" Then strEmpSt = "A"
    End If
    
    '=== If Allow Full OT ==='
    boFullOT = False
    StrRecord = "SELECT FullOT From Emp_Daily_Full_OT Where ((EmpCode='" & R![EmpCode] & "')" _
              & " And (DailyDate=" & strFrDate & ") And (ComID=" & CompanyID & ")) GROUP BY FullOT HAVING FullOT=True;"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then boFullOT = True
    R1.Close
    '========================'
    
    dtOTHrs = "00:00"
    dtRestOT = "00:00"
    If boFullOT = True Or strDaySt = "H" Or strDaySt = "W" Then
      dtRestOT = dtTotalHrs
    Else
      If dtTotalHrs > dtSRegHrs Then dtOTHrs = Format(dtTotalHrs - dtSRegHrs, "HH:mm")
      If strDaySt = "F" Then dtOTHrs = dtOTHrs + "02:00" 'Hartal
      If dtAllowOT <> "00:00" And dtOTHrs > dtAllowOT Then
        dtOTHrs = dtAllowOT
        dtRestOT = Format(dtTotalHrs - (dtSRegHrs + dtAllowOT), "HH:mm")
        If strDaySt = "F" Then dtRestOT = dtRestOT + "02:00"
      End If
    End If

    MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET LateHrs='" & CStr(dtLateHrs) & "',DailyHrs='" & CStr(dtTotalHrs) & "',OTHrs='" & CStr(dtOTHrs) & "'," _
          & " RestOT='" & CStr(dtRestOT) & "',EmpStatus='" & strEmpSt & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strFrDate & "));"
    MainComm.Execute
    ProgBar.Value = ProgBar.Value + 1
    R.MoveNext
  Loop
End If
R.Close

'=== Update Absent Days ==='

MainComm.CommandText = "DELETE * FROM Temp_Emp_Absent;"
MainComm.Execute

strFrDate = "#" + Format(txtDate.Text, cnstDtFrmtI) + "#"
strToDate = "#" + Format(txtToDate.Text, cnstDtFrmtI) + "#"

MainComm.CommandText = "INSERT INTO Temp_Emp_Absent(EmpCode,prDate,prStatus) SELECT Temp_Emp_Information.EmpCode,Daily_Process_Status.prDate," _
      & " Daily_Process_Status.Status FROM Temp_Emp_Information INNER JOIN Daily_Process_Status ON Temp_Emp_Information.ComID = Daily_Process_Status.ComID" _
      & " WHERE (((Daily_Process_Status.prDate) Between " & strFrDate & " And " & strToDate & "));"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_Emp_Absent INNER JOIN Emp_Daily_Off_On ON Temp_Emp_Absent.EmpCode = Emp_Daily_Off_On.EmpCode" _
      & " SET Temp_Emp_Absent.EmpAttn = True WHERE (((Emp_Daily_Off_On.DailyDate)<=" & strFrDate & ") AND ((Emp_Daily_Off_On.EmpOff)=True));"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_Job_Card_Sub INNER JOIN Temp_Emp_Absent ON (Temp_Job_Card_Sub.EmpCode = Temp_Emp_Absent.EmpCode)" _
      & " AND (Temp_Job_Card_Sub.DailyDate = Temp_Emp_Absent.prDate) SET Temp_Emp_Absent.EmpAttn = True;"
MainComm.Execute

MainComm.CommandText = "DELETE Temp_Emp_Absent.*,Temp_Emp_Absent.EmpAttn From Temp_Emp_Absent WHERE (((Temp_Emp_Absent.EmpAttn)=True));"
MainComm.Execute

'''=== Delete If Emp Attend Off ==='
''
''StrRecord = "SELECT EmpCode,DailyDate From Emp_Daily_Off_On Where ((EmpOff=True) And (ComID=" & CompanyID & ")) GROUP BY EmpCode,DailyDate;"
''R.Open StrRecord, AttenDBConn, adOpenStatic
''If R.RecordCount > 0 Then
''  Do Until R.EOF
''    MainComm.CommandText = "DELETE * FROM Temp_Emp_Absent WHERE ((EmpCode='" & R![EmpCode] & "') AND (prDate>=" & "#" + Format(R![DailyDate], cnstDtFrmtI) + "#" & "));"
''    'MainComm.CommandText = "UPDATE Temp_Emp_Absent SET prStatus='NP' WHERE ((EmpCode='" & R![EmpCode] & "') AND (prDate>=" & "#" + Format(R![DailyDate], cnstDtFrmtI) + "#" & "));"
''    MainComm.Execute
''    R.MoveNext
''  Loop
''End If
''R.Close

ProgBar.Min = 0
ProgBar.Value = 0
StrRecord = "SELECT EmpCode FROM Temp_Emp_Absent GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    'StrRecord = "SELECT JoinDate FROM Temp_Emp_Information Where EmpCode='" & R![EmpCode] & "';"
    'R1.Open StrRecord, AttenDBConn, adOpenStatic
    'If R1.RecordCount > 0 Then strFrDate = "#" + Format(R1![JoinDate], cnstDtFrmtI) + "#"
    'R1.Close
    
    StrRecord = "SELECT prDate,prStatus FROM Temp_Emp_Absent Where ((prDate >=" & strFrDate & ") AND (EmpCode='" & R![EmpCode] & "'));"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then
      Do Until R1.EOF
        If R1![prStatus] = "H" Then
          strEmpSt = "H"
        ElseIf R1![prStatus] = "W" Then
          strEmpSt = "W"
        Else
          strEmpSt = "A"
        End If
        MainComm.CommandText = "INSERT INTO Temp_Job_Card_Sub(ComID,DailyDate,EmpCode,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs," _
              & " RestOT,EmpStatus,DayStatus)VALUES(" & CompanyID & ",'" & Format(R1![prDate], cnstDtFrmtI) & "','" & R![EmpCode] & "'," _
              & " '00:00','00:00','00:00','00:00','00:00','00:00','" & strEmpSt & "','" & R1![prStatus] & "');"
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

'=== Update Leave ==='

MainComm.CommandText = "UPDATE Emp_Leave_Entry INNER JOIN Temp_Job_Card_Sub ON (Emp_Leave_Entry.LDate = Temp_Job_Card_Sub.DailyDate)" _
      & " AND (Emp_Leave_Entry.EmpCode = Temp_Job_Card_Sub.EmpCode) AND (Emp_Leave_Entry.ComID = Temp_Job_Card_Sub.ComID)" _
      & " SET Temp_Job_Card_Sub.EmpStatus=[Emp_Leave_Entry]![LType],Temp_Job_Card_Sub.TimeIn='00:00',Temp_Job_Card_Sub.TimeOut='00:00'," _
      & " Temp_Job_Card_Sub.LateHrs='00:00',Temp_Job_Card_Sub.DailyHrs='00:00',Temp_Job_Card_Sub.OTHrs='00:00',Temp_Job_Card_Sub.RestOT='00:00' WHERE Emp_Leave_Entry.DayHalf=False;"
MainComm.Execute

StrRecord = "SELECT Emp_Leave_Entry.EmpCode,Emp_Leave_Entry.LDate,Emp_Leave_Entry.LType FROM Emp_Leave_Entry INNER JOIN Temp_Job_Card_Sub" _
          & " ON (Emp_Leave_Entry.ComID = Temp_Job_Card_Sub.ComID) AND (Emp_Leave_Entry.EmpCode = Temp_Job_Card_Sub.EmpCode) AND (Emp_Leave_Entry.LDate = Temp_Job_Card_Sub.DailyDate)" _
          & " Where (((Emp_Leave_Entry.DayHalf) = True)) GROUP BY Emp_Leave_Entry.EmpCode,Emp_Leave_Entry.LDate,Emp_Leave_Entry.LType;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET EmpStatus='" & R![LType] & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & "#" + Format(R![LDate], cnstDtFrmtI) + "#" & "));"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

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

strFrDate = "#" + Format("04:00", "HH:mm") + "#"
strToDate = "#" + Format("06:00", "HH:mm") + "#"
StrRecord = "SELECT ComID,EmpStatus,DayStatus,EmpCode,Count(DailyDate) AS THDay From Temp_Job_Card_Sub Where ((DailyHrs >=" & strFrDate & ") AND (DailyHrs <" & strToDate & "))" _
          & " GROUP BY ComID,EmpStatus,DayStatus,EmpCode HAVING ((EmpStatus='P') AND (DayStatus='R' Or (DayStatus='F')));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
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

strFrDate = "#" + Format("00:00", "HH:mm") + "#"
StrRecord = "SELECT EmpStatus,EmpCode,Count(DailyDate) AS TLDay From Temp_Job_Card_Sub Where DailyHrs >" & strFrDate & "" _
          & " GROUP BY EmpStatus,EmpCode HAVING (EmpStatus='EL' Or (EmpStatus='CL') Or (EmpStatus='SL'));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_Job_Card_Main SET AttDays=[AttDays]-" & R![TLDay] / 2 & "" _
          & " WHERE ((EmpCode='" & R![EmpCode] & "') AND (EmpStatus='" & R![EmpStatus] & "'));"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'=== Less Leave (if Leave include Weekly Holiday) ==='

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

'=== Save into Temp Final Table ==='

MainComm.CommandText = "DELETE * FROM Temp_Job_Card_Final;"
MainComm.Execute
MainComm.CommandText = "INSERT INTO Temp_Job_Card_Final(ComID,EmpCode,WorkDay,OTHrs,RestOt)" _
      & " SELECT ComID,EmpCode,Sum(AttDays) AS WorkDay,Sum(OTHrsH) AS OtHrs,Sum(RestOtH) AS RestOT From Temp_Job_Card_Main GROUP BY ComID,EmpCode;"
MainComm.Execute

'=== Update Attend/Late/Holiday/Absent/FoodDay ==='

StrRecord = "SELECT EmpCode,Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='P',[Temp_Job_Card_Main]![AttDays],0)) AS PDay,Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='W'," _
          & " [Temp_Job_Card_Main]![AttDays],0)) AS WDay,Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='H',[Temp_Job_Card_Main]![AttDays],0)) AS HDay," _
          & " Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='L',[Temp_Job_Card_Main]![AttDays],0)) AS LateDay,Sum(IIf([Temp_Job_Card_Main]![EmpStatus]='A'," _
          & " [Temp_Job_Card_Main]![AttDays],0)) AS AbsDay From Temp_Job_Card_Main GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=" & R![PDay] + R![HDay] + R![LateDay] & ",THoliDay=" & R![HDay] & "," _
          & " AbsDay=" & R![AbsDay] & ",FoodDay=" & R![PDay] + R![LateDay] & ",OtExtF=" & R![LateDay] & " WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'=== Update Absent ('3'Late='1'Absent) ==='

MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AbsDay=[AbsDay]+([OtExtF]\3) WHERE OtExtF>=3;"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET OtExtF=0;"
MainComm.Execute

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

'=== Update Attend Bonus ==='

MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttDay=26-([AbsDay]+([EmpSL]/2)+[EmpNP]) WHERE WorkDay>=28;"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttBonus='A' WHERE [AttDay]>=25.5;"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttBonus='B' WHERE (([AttDay]>=25) And (([AbsDay]+[LeaveDay])=1));"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET AttBonus='-' WHERE AttBonus IS NULL OR (([AbsDay]+[LeaveDay])>1);"
MainComm.Execute

'=== Update Tiffin Allowences ==='

ProgBar.Min = 0
ProgBar.Value = 0
strFrDate = "#" + Format("12:00", "HH:mm") + "#"
strToDate = "#" + Format("12:30", "HH:mm") + "#"
StrRecord = "SELECT EmpCode,Count(DailyDate) AS TiffAllow From Temp_Job_Card_Sub Where ((DailyHrs >=" & strFrDate & ") AND (DailyHrs <" & strToDate & ")) GROUP BY EmpCode;"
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

'=== Update OT Food Days ==='

ProgBar.Min = 0
ProgBar.Value = 0
strFrDate = "#" + Format("00:00", "HH:mm") + "#"
StrRecord = "SELECT EmpCode,Count(DailyDate) AS OtFDay From Temp_Job_Card_Sub Where ((DayStatus='W' or (DayStatus='H')) And (TimeIn <>" & strFrDate & ")) GROUP BY EmpCode;"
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

MainComm.CommandText = "UPDATE Temp_Job_Card_Final INNER JOIN Temp_Emp_Information ON (Temp_Job_Card_Final.EmpCode = Temp_Emp_Information.EmpCode)" _
      & " AND (Temp_Job_Card_Final.ComID = Temp_Emp_Information.ComID) SET Temp_Job_Card_Final.EmpName = [Temp_Emp_Information]![EmpName]," _
      & " Temp_Job_Card_Final.EmpDesig = [Temp_Emp_Information]![EmpDesig],Temp_Job_Card_Final.DeptName = [Temp_Emp_Information]![DeptName]," _
      & " Temp_Job_Card_Final.SubDept = [Temp_Emp_Information]![SubDept],Temp_Job_Card_Final.JoinDate = [Temp_Emp_Information]![JoinDate];"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_Job_Card_Final SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "',SubHeader='" & strHeader & "';"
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

CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\emp job card.rpt"
CrystalReport1.PrintReport

ProgBar.Visible = False
Screen.MousePointer = vbDefault
Set R = Nothing
Set R1 = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Employee Job Card"
  DeptName cboDept
  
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
  End If
  Set frmRptEmpJobCard = Nothing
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
End Sub
