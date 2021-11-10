VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form frmRptEmpAttendanceT 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3810
   ClientLeft      =   2970
   ClientTop       =   2895
   ClientWidth     =   6390
   Icon            =   "frmRptEmpAttendanceT.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3810
   ScaleWidth      =   6390
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Height          =   1005
      Left            =   1920
      TabIndex        =   19
      Top             =   1800
      Width           =   1365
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
         Height          =   225
         Left            =   180
         TabIndex        =   21
         Top             =   630
         Width           =   885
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
         Height          =   225
         Left            =   180
         TabIndex        =   20
         Top             =   330
         Width           =   885
      End
   End
   Begin VB.ListBox lstSubDept 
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
      ForeColor       =   &H00C00000&
      Height          =   1425
      ItemData        =   "frmRptEmpAttendanceT.frx":000C
      Left            =   3360
      List            =   "frmRptEmpAttendanceT.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   18
      Top             =   1380
      Width           =   2865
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
      Height          =   1995
      Left            =   120
      TabIndex        =   17
      Top             =   840
      Width           =   1725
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
         Height          =   285
         Left            =   240
         TabIndex        =   9
         Top             =   1590
         Width           =   1065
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
         Height          =   285
         Left            =   240
         TabIndex        =   8
         Top             =   1260
         Width           =   915
      End
      Begin VB.OptionButton optMisOut 
         Caption         =   "Missing Out"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   7
         Top             =   930
         Width           =   1305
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
         Height          =   285
         Left            =   240
         TabIndex        =   6
         Top             =   600
         Width           =   975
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
         Height          =   285
         Left            =   240
         TabIndex        =   5
         Top             =   270
         Value           =   -1  'True
         Width           =   975
      End
   End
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
      Left            =   3360
      TabIndex        =   0
      Top             =   120
      Width           =   1665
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
      Left            =   4440
      TabIndex        =   3
      Top             =   3060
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
      Left            =   3360
      TabIndex        =   4
      Top             =   3060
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
      Left            =   3360
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   540
      Width           =   2865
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
      Left            =   3360
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   960
      Width           =   2865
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
      Top             =   3525
      Visible         =   0   'False
      Width           =   6390
      _ExtentX        =   11271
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
      Index           =   2
      Left            =   3120
      TabIndex        =   16
      Top             =   120
      Width           =   255
   End
   Begin VB.Label Label4 
      Caption         =   "Date"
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
      TabIndex        =   14
      Top             =   120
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
      TabIndex        =   13
      Top             =   540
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
      TabIndex        =   12
      Top             =   540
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
      TabIndex        =   11
      Top             =   960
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
      TabIndex        =   10
      Top             =   960
      Width           =   255
   End
End
Attribute VB_Name = "frmRptEmpAttendanceT"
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
  lstSubDept.AddItem cboSubDept.Text
End Sub
Private Sub chkShiftA_Click()
  If chkShiftA.Value = 1 Then chkShiftB.Value = 0
End Sub
Private Sub chkShiftB_Click()
  If chkShiftB.Value = 1 Then chkShiftA.Value = 0
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()

Dim strAttDate As String, strEmpSt As String
Dim dtIn As Date, dtOut As Date
Dim strHeader As String, strHeader1 As String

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

strAttDate = "#" + Format(txtDate.Text, cnstDtFrmtI) + "#"
strHeader = UCase("Date :  " & txtDate.Text)

If optPresent.Value = True Then
  strHeader1 = "Employee Attendance - Daily Present List"
ElseIf optAbsent.Value = True Then
  strHeader1 = "Employee Attendance - Daily Absent List"
ElseIf optMisOut.Value = True Then
  strHeader1 = "Employee Attendance - Daily Missing Out List"
ElseIf optIn.Value = True Then
  strHeader1 = "Employee Attendance - Daily List (Time In only)"
ElseIf optOut.Value = True Then
  strHeader1 = "Employee Attendance - Daily List (Time Out only)"
End If

ProgBar.Visible = True

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
Set R1 = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = TempConn

TempConn.BeginTrans

MainComm.CommandText = "DELETE * FROM Temp_Emp_Information;"
MainComm.Execute
MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten;"
MainComm.Execute
MainComm.CommandText = "DELETE * FROM Temp_Emp_Leave;"
MainComm.Execute

'=== Add Current Employee from Payroll ==='

lstSubDept.ListIndex = -1
For intI = 1 To lstSubDept.ListCount
  ProgBar.Min = 0
  ProgBar.Value = 0
  lstSubDept.ListIndex = lstSubDept.ListIndex + 1
  StrRecord = "SELECT ComID,EmployeeCode,[Name],Designation,Department,[Section] From Employee_Information Where (([Section]='" & lstSubDept.Text & "')" _
            & " And (Department='" & cboDept.Text & "') And (MLeft=0) And (WStatus='W')) GROUP BY ComID,EmployeeCode,[Name],Designation,Department,[Section] HAVING ComID=" & CompanyID & ";"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    ProgBar.Max = R.RecordCount
    Do Until R.EOF
      MainComm.CommandText = "INSERT INTO Temp_Emp_Information(ComID,EmpCode,EmpName,EmpDesig,DeptName,SubDept)VALUES(" & R![ComID] & ",'" & R![EmployeeCode] & "'," _
            & " '" & R![Name] & "','" & R![Designation] & "','" & R![Department] & "','" & R![Section] & "');"
      MainComm.Execute
      ProgBar.Value = ProgBar.Value + 1
      R.MoveNext
    Loop
  End If
  R.Close
Next intI

If chkShiftA.Value = 1 Then
  MainComm.CommandText = "DELETE FROM Temp_Emp_Information WHERE Mid([EmpCode],3,1)='B';"
  MainComm.Execute
ElseIf chkShiftB.Value = 1 Then
  MainComm.CommandText = "DELETE FROM Temp_Emp_Information WHERE Mid([EmpCode],3,1)='A';"
  MainComm.Execute
End If

ProgBar.Visible = False

'=== Add In/Out Time ==='

MainComm.CommandText = "INSERT INTO Temp_Emp_Daily_Atten(ComID,DailyDate,EmpCode,TimeIn,TimeOut,EmpName,EmpDesig,DeptName,SubDept)SELECT Emp_Daily_Time.ComID,Emp_Daily_Time.DailyDate," _
      & " Emp_Daily_Time.EmpCode,Min(Emp_Daily_Time.DailyTime) AS TimeIn,Max(Emp_Daily_Time.DailyTime) AS TimeOut,Temp_Emp_Information.EmpName,Temp_Emp_Information.EmpDesig," _
      & " Temp_Emp_Information.DeptName,Temp_Emp_Information.SubDept FROM Emp_Daily_Time INNER JOIN Temp_Emp_Information ON (Emp_Daily_Time.ComID = Temp_Emp_Information.ComID)" _
      & " AND (Emp_Daily_Time.EmpCode = Temp_Emp_Information.EmpCode) GROUP BY Emp_Daily_Time.ComID,Emp_Daily_Time.DailyDate,Emp_Daily_Time.EmpCode,Temp_Emp_Information.EmpName," _
      & " Temp_Emp_Information.EmpDesig,Temp_Emp_Information.DeptName,Temp_Emp_Information.SubDept HAVING (((Emp_Daily_Time.DailyDate)=" & strAttDate & "));"
MainComm.Execute

'=== Delete & Add Others Info ==='

MainComm.CommandText = "DELETE * FROM Emp_Daily_Shift_N;"
MainComm.Execute

StrRecord = "SELECT * FROM Emp_Daily_Shift_N WHERE ((ComID=" & CompanyID & ") AND (DailyDate=" & strAttDate & "));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "INSERT INTO Emp_Daily_Shift_N(ComID,EmpCode,DailyDate,ShiftN)VALUES(" & R![ComID] & ",'" & R![EmpCode] & "','" & Format(R![DailyDate], cnstDtFrmtI) & "'," & R![ShiftN] & ");"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

MainComm.CommandText = "DELETE * FROM Emp_Leave_Entry;"
MainComm.Execute

StrRecord = "SELECT * FROM Emp_Leave_Entry WHERE ((ComID=" & CompanyID & ") AND (FrDate=" & strAttDate & "));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "INSERT INTO Emp_Leave_Entry(ComID,EmpCode,LType,LDays,FrDate,ToDate,DayHalf)VALUES(" & R![ComID] & ",'" & R![EmpCode] & "','" & R![LType] & "'," & R![LDays] & "," _
          & " '" & Format(R![FrDate], cnstDtFrmtI) & "','" & Format(R![ToDate], cnstDtFrmtI) & "'," & R![DayHalf] & ");"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

'=== Update In/Out Time (Night Shift) ==='

MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten INNER JOIN Emp_Daily_Shift_N ON (Temp_Emp_Daily_Atten.EmpCode = Emp_Daily_Shift_N.EmpCode)" _
      & " AND (Temp_Emp_Daily_Atten.DailyDate = Emp_Daily_Shift_N.DailyDate) AND (Temp_Emp_Daily_Atten.ComID = Emp_Daily_Shift_N.ComID)" _
      & " SET Temp_Emp_Daily_Atten.LateHrs = [Temp_Emp_Daily_Atten]![TimeIn];"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten INNER JOIN Emp_Daily_Shift_N ON (Temp_Emp_Daily_Atten.EmpCode = Emp_Daily_Shift_N.EmpCode)" _
      & " AND (Temp_Emp_Daily_Atten.DailyDate = Emp_Daily_Shift_N.DailyDate) AND (Temp_Emp_Daily_Atten.ComID = Emp_Daily_Shift_N.ComID)" _
      & " SET Temp_Emp_Daily_Atten.TimeIn = [Temp_Emp_Daily_Atten]![TimeOut];"
MainComm.Execute
MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten INNER JOIN Emp_Daily_Shift_N ON (Temp_Emp_Daily_Atten.EmpCode = Emp_Daily_Shift_N.EmpCode)" _
      & " AND (Temp_Emp_Daily_Atten.DailyDate = Emp_Daily_Shift_N.DailyDate) AND (Temp_Emp_Daily_Atten.ComID = Emp_Daily_Shift_N.ComID)" _
      & " SET Temp_Emp_Daily_Atten.TimeOut = [Temp_Emp_Daily_Atten]![LateHrs];"
MainComm.Execute

StrRecord = "SELECT Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate,Temp_Emp_Daily_Atten.TimeIn,Temp_Emp_Daily_Atten.TimeOut FROM Emp_Daily_Shift_N" _
          & " INNER JOIN Temp_Emp_Daily_Atten ON (Emp_Daily_Shift_N.DailyDate = Temp_Emp_Daily_Atten.DailyDate) AND (Emp_Daily_Shift_N.EmpCode = Temp_Emp_Daily_Atten.EmpCode)" _
          & " AND (Emp_Daily_Shift_N.ComID = Temp_Emp_Daily_Atten.ComID) GROUP BY Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate,Temp_Emp_Daily_Atten.TimeIn,Temp_Emp_Daily_Atten.TimeOut;"
R.Open StrRecord, TempConn, adOpenStatic
If R.RecordCount > 0 Then
  strEmpSt = "#" + Format(CDate(txtDate.Text) + 1, cnstDtFrmtI) + "#"
  Do Until R.EOF
    dtIn = CDate(Format(R![TimeIn], "HH:mm"))
    dtOut = Format("00:00", "HH:mm")
    StrRecord = "SELECT Min(DailyTime) AS TimeOut FROM Emp_Daily_Time WHERE ((EmpCode='" & R![EmpCode] & "')" _
              & " AND (DailyDate=" & strEmpSt & ") AND (ComID=" & CompanyID & ")) HAVING Min(DailyTime) Is Not Null;"
    R1.Open StrRecord, TempConn, adOpenStatic
    If R1.RecordCount > 0 Then dtOut = CDate(Format(R1![TimeOut], "HH:mm"))
    R1.Close
    
    MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET TimeOut='" & CStr(dtOut) & "' WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET TimeOut='00:00' WHERE [TimeIn]=[TimeOut];"
MainComm.Execute

If optAbsent.Value = True Then GoTo goUpdateAbsent

'=== Delete If Emp Attend Off ==='
StrRecord = "SELECT EmpCode FROM Emp_Daily_Off_On Where ((EmpOff=True) And (DailyDate<=" & strAttDate & ") And (ComID=" & CompanyID & ")) GROUP BY EmpCode;"
R.Open StrRecord, TempConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close
'================================'

strEmpSt = "#" + Format("00:00", "HH:mm") + "#"
MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET EmpStatus='P' WHERE TimeIn <> " & strEmpSt & ";"
MainComm.Execute

goUpdateAbsent:

'=== Add Leave into Temp Table ==='

MainComm.CommandText = "INSERT INTO Temp_Emp_Leave(ComID,EmpCode,LDate,LType,DayHalf) SELECT Emp_Leave_Entry.ComID,Emp_Leave_Entry.EmpCode," _
      & " Daily_Process_Status.prDate,Emp_Leave_Entry.LType,Emp_Leave_Entry.DayHalf FROM Temp_Emp_Information INNER JOIN (Daily_Process_Status" _
      & " INNER JOIN Emp_Leave_Entry ON Daily_Process_Status.ComID = Emp_Leave_Entry.ComID) ON (Temp_Emp_Information.ComID = Emp_Leave_Entry.ComID)" _
      & " AND (Temp_Emp_Information.EmpCode = Emp_Leave_Entry.EmpCode) WHERE (((Emp_Leave_Entry.ComID)=" & CompanyID & ") AND ((Daily_Process_Status.prDate)" _
      & " Between [Emp_Leave_Entry]![FrDate] And [Emp_Leave_Entry]![ToDate] And (Daily_Process_Status.prDate)=" & strAttDate & "));"
MainComm.Execute

'=== Update Absent Employee ==='

If optAbsent.Value = True Then
  StrRecord = "SELECT Temp_Emp_Information.ComID,Temp_Emp_Information.EmpCode,Temp_Emp_Information.EmpName,Temp_Emp_Information.EmpDesig,Temp_Emp_Information.DeptName," _
            & " Temp_Emp_Information.SubDept FROM Temp_Emp_Daily_Atten RIGHT JOIN Temp_Emp_Information ON (Temp_Emp_Daily_Atten.EmpCode = Temp_Emp_Information.EmpCode)" _
            & " AND (Temp_Emp_Daily_Atten.ComID = Temp_Emp_Information.ComID) Where (((Temp_Emp_Daily_Atten.EmpCode) Is Null)) GROUP BY Temp_Emp_Information.ComID," _
            & " Temp_Emp_Information.EmpCode,Temp_Emp_Information.EmpName,Temp_Emp_Information.EmpDesig,Temp_Emp_Information.DeptName,Temp_Emp_Information.SubDept;"
  R.Open StrRecord, TempConn, adOpenStatic
  If R.RecordCount > 0 Then
    ProgBar.Min = 0
    ProgBar.Value = 0
    ProgBar.Max = R.RecordCount
    strAttDate = Format(txtDate.Text, cnstDtFrmtI)
    Do Until R.EOF
      MainComm.CommandText = "INSERT INTO Temp_Emp_Daily_Atten(ComID,DailyDate,EmpCode,TimeIn,TimeOut,EmpStatus,EmpName,EmpDesig,DeptName,SubDept)" _
            & " VALUES(" & R![ComID] & ",'" & strAttDate & "','" & R![EmpCode] & "','00:00','00:00','A','" & R![EmpName] & "','" & R![EmpDesig] & "','" & R![DeptName] & "','" & R![SubDept] & "');"
      MainComm.Execute
      ProgBar.Value = ProgBar.Value + 1
      R.MoveNext
    Loop
  End If
  R.Close
  
  '=== Delete If Emp Attend Off ==='
  strAttDate = "#" + Format(txtDate.Text, cnstDtFrmtI) + "#"
  StrRecord = "SELECT EmpCode FROM Emp_Daily_Off_On Where ((EmpOff=True) And (DailyDate<=" & strAttDate & ") And (ComID=" & CompanyID & ")) GROUP BY EmpCode;"
  R.Open StrRecord, TempConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE EmpCode='" & R![EmpCode] & "';"
      MainComm.Execute
      R.MoveNext
    Loop
  End If
  R.Close
  '================================'
  
  MainComm.CommandText = "UPDATE Temp_Emp_Leave INNER JOIN Temp_Emp_Daily_Atten ON (Temp_Emp_Leave.LDate = Temp_Emp_Daily_Atten.DailyDate)" _
        & " AND (Temp_Emp_Leave.EmpCode = Temp_Emp_Daily_Atten.EmpCode) AND (Temp_Emp_Leave.ComID = Temp_Emp_Daily_Atten.ComID)" _
        & " SET Temp_Emp_Daily_Atten.EmpStatus=[Temp_Emp_Leave]![LType];"
  MainComm.Execute
  
  MainComm.CommandText = "DELETE *,EmpStatus FROM Temp_Emp_Daily_Atten WHERE EmpStatus='P' Or EmpStatus Is Null;"
  MainComm.Execute
End If

If optIn.Value = True Then
  strAttDate = "#" + Format("00:00", "HH:mm") + "#"
  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE TimeIn=" & strAttDate & ";"
  MainComm.Execute
ElseIf optOut.Value = True Then
  strAttDate = "#" + Format("00:00", "HH:mm") + "#"
  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE TimeOut=" & strAttDate & ";"
  MainComm.Execute
ElseIf optMisOut.Value = True Then
  strAttDate = "#" + Format("00:00", "HH:mm") + "#"
  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE TimeOut<>" & strAttDate & ";"
  MainComm.Execute
End If

MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & strHeader1 & "',SubHeder='" & strHeader & "';"
MainComm.Execute

TempConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  TempConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

If optIn.Value = True Then
  CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\temp daily time in.rpt"
Else
  CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\temp daily present.rpt"
End If
CrystalReport1.PrintReport

ProgBar.Visible = False
Screen.MousePointer = vbDefault
Set R = Nothing
Set R1 = Nothing
lstSubDept.Clear
End Sub
Private Sub Form_Load()

Dim strTConn As String

MDIfrmMain.lblCaption.Caption = "Report - Daily Attendance List from Temp. File"
DeptName cboDept
  
ConnectAttendanceDB
If boValidConn = False Then
  MsgBox "File/Path not found. Please check all the Connections", vbCritical, cnstMsgInfo
  cmdPrint.Enabled = False
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

boValidConn = True

strTConn = "\\SERVER2000\EXPORT$\Attendance\Temp Attend.mdb"
Set TempConn = New ADODB.Connection
TempConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Persist Security Info=False;Data Source='" & strTConn & "'"

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  cmdPrint.Enabled = False
  boValidConn = False
  Err.Number = 0
End If
Screen.MousePointer = vbDefault
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  If boValidConn = True Then
    AttenDBConn.Close
    Set AttenDBConn = Nothing
    TempConn.Close
    Set TempConn = Nothing
    boValidConn = False
  End If
  Set frmRptEmpAttendanceT = Nothing
End Sub
Private Sub lstSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyDelete Then
    If lstSubDept.ListIndex >= 0 Then
      lstSubDept.RemoveItem (lstSubDept.ListIndex)
    End If
  End If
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
