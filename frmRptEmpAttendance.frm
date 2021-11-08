VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form frmRptEmpAttendance 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4215
   ClientLeft      =   2970
   ClientTop       =   2895
   ClientWidth     =   6390
   Icon            =   "frmRptEmpAttendance.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4215
   ScaleWidth      =   6390
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Left            =   3360
      TabIndex        =   1
      Top             =   540
      Width           =   1935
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
      Height          =   225
      Left            =   120
      TabIndex        =   26
      Top             =   3330
      Width           =   3165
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
      Height          =   1035
      Left            =   1920
      TabIndex        =   23
      Top             =   2190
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
         TabIndex        =   25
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
         TabIndex        =   24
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
      ItemData        =   "frmRptEmpAttendance.frx":000C
      Left            =   3360
      List            =   "frmRptEmpAttendance.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   22
      Top             =   1800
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
      Height          =   3195
      Left            =   120
      TabIndex        =   21
      Top             =   30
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
         TabIndex        =   11
         Top             =   2100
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
         TabIndex        =   10
         Top             =   1740
         Width           =   915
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
         Height          =   285
         Left            =   240
         TabIndex        =   12
         Top             =   2460
         Width           =   1005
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
         Height          =   285
         Left            =   240
         TabIndex        =   13
         Top             =   2820
         Width           =   1095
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
         Height          =   285
         Left            =   240
         TabIndex        =   8
         Top             =   1020
         Width           =   1155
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
         TabIndex        =   9
         Top             =   1380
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
         TabIndex        =   7
         Top             =   660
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
         TabIndex        =   6
         Top             =   300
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
      Width           =   1935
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
      TabIndex        =   4
      Top             =   3450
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
      TabIndex        =   5
      Top             =   3450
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
      TabIndex        =   2
      Top             =   960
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
      TabIndex        =   3
      Top             =   1380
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
      TabIndex        =   19
      Top             =   3930
      Visible         =   0   'False
      Width           =   6390
      _ExtentX        =   11271
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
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
      Top             =   540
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
      Top             =   540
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
      Top             =   120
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
      TabIndex        =   18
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
      TabIndex        =   17
      Top             =   960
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
      TabIndex        =   16
      Top             =   960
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
      TabIndex        =   15
      Top             =   1380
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
      TabIndex        =   14
      Top             =   1380
      Width           =   255
   End
End
Attribute VB_Name = "frmRptEmpAttendance"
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

Dim boFullOT As Boolean, boShiftN As Boolean
Dim strHeader As String, strHeader1 As String, strFrDate As String, strToDate As String, strEmpSt As String, strDaySt As String
Dim dtSIn As Date, dtSLate As Date, dtSBreak As Date, dtSRegHrs As Date, dtSOut As Date, dtAllowOT As Date
Dim dtIn As Date, dtOut As Date, dtLateHrs As Date, dtTotalHrs As Date, dtOTHrs As Date, dtRestOT As Date
Dim dtMints As Date

'Dim strDate1 As String, strDate2 As String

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

If Len(txtToDate) = 0 Then txtToDate.Text = txtDate.Text
'If Not (optAbsent.Value = True Or optLate.Value = True Or optMisOut.Value = True) Then
  txtToDate.Text = txtDate.Text
'End If
txtToDate.Refresh

strFrDate = "#" + Format(txtDate.Text, cnstDtFrmtI) + "#"
strToDate = "#" + Format(txtToDate.Text, cnstDtFrmtI) + "#"
strHeader = UCase("Date :  " & txtDate.Text)

'strDate1 = "#" + Format("01-11-2004", cnstDtFrmtI) + "#"
'strDate2 = "#" + Format("14-11-2004", cnstDtFrmtI) + "#"

If optPresent.Value = True Then
  strHeader1 = "Employee Attendance - Daily Present List"
ElseIf optAbsent.Value = True Then
  strHeader1 = "Employee Attendance - Daily Absent List"
ElseIf optLate.Value = True Then
  strHeader1 = "Employee Attendance - Daily Late List"
ElseIf optMisOut.Value = True Then
  strHeader1 = "Employee Attendance - Daily Missing Out List"
ElseIf optIn.Value = True Then
  strHeader1 = "Employee Attendance - Daily List (Time In only)"
ElseIf optOut.Value = True Then
  strHeader1 = "Employee Attendance - Daily List (Time Out only)"
ElseIf optInOut.Value = True Then
  strHeader1 = "Employee Attendance - Daily In & Out List"
ElseIf optOT.Value = True Then
  strHeader1 = "Employee Attendance - Daily Overtime List"
End If

ProgBar.Visible = True

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
Set R1 = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

MainComm.CommandText = "DELETE * FROM Temp_Emp_Information;"
MainComm.Execute
MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Time;"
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
  StrRecord = "SELECT ComID,EmployeeCode,[Name],Designation,Department,[Section],BusAvail From Employee_Information Where (([Section]='" & lstSubDept.Text & "')" _
            & " And (Department='" & cboDept.Text & "') And (MLeft=0) And (WStatus='W')) GROUP BY ComID,EmployeeCode,[Name],Designation,Department,[Section],BusAvail HAVING ComID=" & CompanyID & ";"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    ProgBar.Max = R.RecordCount
    Do Until R.EOF
      MainComm.CommandText = "INSERT INTO Temp_Emp_Information(ComID,EmpCode,EmpName,EmpDesig,DeptName,SubDept,BusAvail) VALUES(" & R![ComID] & ",'" & R![EmployeeCode] & "'," _
            & " '" & R![Name] & "','" & R![Designation] & "','" & R![Department] & "','" & R![Section] & "','" & R![BusAvail] & "');"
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
      & " Temp_Emp_Information.EmpDesig,Temp_Emp_Information.DeptName,Temp_Emp_Information.SubDept HAVING (((Emp_Daily_Time.DailyDate)=" & strFrDate & "));"
MainComm.Execute

''MainComm.CommandText = "INSERT INTO Temp_Emp_Daily_Time(ComID,DailyDate,EmpCode,DailyTime) SELECT Emp_Daily_Time.ComID,Emp_Daily_Time.DailyDate,Emp_Daily_Time.EmpCode,Emp_Daily_Time.DailyTime" _
''      & " FROM Emp_Daily_Time INNER JOIN Temp_Emp_Information ON (Emp_Daily_Time.ComID = Temp_Emp_Information.ComID) AND (Emp_Daily_Time.EmpCode = Temp_Emp_Information.EmpCode)" _
''      & " WHERE (((Emp_Daily_Time.ComID)=" & CompanyID & ") AND ((Emp_Daily_Time.DailyDate) Between " & strFrDate & " And " & strToDate & "));"
''MainComm.Execute
''
''MainComm.CommandText = "INSERT INTO Temp_Emp_Daily_Atten(ComID,DailyDate,EmpCode,TimeIn,TimeOut,EmpName,EmpDesig,DeptName,SubDept) SELECT Temp_Emp_Daily_Time.ComID,Temp_Emp_Daily_Time.DailyDate," _
''      & " Temp_Emp_Daily_Time.EmpCode,Min(Temp_Emp_Daily_Time.DailyTime) AS TimeIn,Max(Temp_Emp_Daily_Time.DailyTime) AS TimeOut,Temp_Emp_Information.EmpName,Temp_Emp_Information.EmpDesig,Temp_Emp_Information.DeptName," _
''      & " Temp_Emp_Information.SubDept FROM Temp_Emp_Daily_Time INNER JOIN Temp_Emp_Information ON Temp_Emp_Daily_Time.EmpCode = Temp_Emp_Information.EmpCode GROUP BY Temp_Emp_Daily_Time.ComID," _
''      & " Temp_Emp_Daily_Time.DailyDate,Temp_Emp_Daily_Time.EmpCode,Temp_Emp_Information.EmpName,Temp_Emp_Information.EmpDesig,Temp_Emp_Information.DeptName,Temp_Emp_Information.SubDept;"
''MainComm.Execute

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

''StrRecord = "SELECT Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate,Temp_Emp_Daily_Atten.TimeIn,Temp_Emp_Daily_Atten.TimeOut FROM Emp_Daily_Shift_N" _
''          & " INNER JOIN Temp_Emp_Daily_Atten ON (Emp_Daily_Shift_N.DailyDate = Temp_Emp_Daily_Atten.DailyDate) AND (Emp_Daily_Shift_N.EmpCode = Temp_Emp_Daily_Atten.EmpCode)" _
''          & " AND (Emp_Daily_Shift_N.ComID = Temp_Emp_Daily_Atten.ComID) GROUP BY Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate,Temp_Emp_Daily_Atten.TimeIn,Temp_Emp_Daily_Atten.TimeOut;"
''R.Open StrRecord, AttenDBConn, adOpenStatic
''If R.RecordCount > 0 Then
''  strEmpSt = "#" + Format(CDate(txtDate.Text) + 1, cnstDtFrmtI) + "#"
''  Do Until R.EOF
''    dtIn = CDate(Format(R![TimeIn], "HH:mm"))
''    'dtOut = CDate(Format(R![TimeOut], "HH:mm"))
''
''    'If dtIn = dtOut And dtIn < "12:00" Then
''    '  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE EmpCode='" & R![EmpCode] & "';"
''    '  MainComm.Execute
''    'Else
''      dtOut = Format("00:00", "HH:mm")
''      StrRecord = "SELECT Min(DailyTime) AS TimeOut From Emp_Daily_Time WHERE ((EmpCode='" & R![EmpCode] & "')" _
''                & " AND (DailyDate=" & strEmpSt & ") AND (ComID=" & CompanyID & ")) HAVING Min(DailyTime) Is Not Null;"
''      R1.Open StrRecord, AttenDBConn, adOpenStatic
''      If R1.RecordCount > 0 Then dtOut = CDate(Format(R1![TimeOut], "HH:mm"))
''      R1.Close
''
''      MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET TimeOut='" & CStr(dtOut) & "' WHERE EmpCode='" & R![EmpCode] & "';"
''      MainComm.Execute
''    'End If
''    R.MoveNext
''  Loop
''End If
''R.Close

StrRecord = "SELECT Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate,Temp_Emp_Daily_Atten.TimeIn,Temp_Emp_Daily_Atten.TimeOut FROM Emp_Daily_Shift_N" _
          & " INNER JOIN Temp_Emp_Daily_Atten ON (Emp_Daily_Shift_N.DailyDate = Temp_Emp_Daily_Atten.DailyDate) AND (Emp_Daily_Shift_N.EmpCode = Temp_Emp_Daily_Atten.EmpCode)" _
          & " AND (Emp_Daily_Shift_N.ComID = Temp_Emp_Daily_Atten.ComID) GROUP BY Emp_Daily_Shift_N.EmpCode,Emp_Daily_Shift_N.DailyDate,Temp_Emp_Daily_Atten.TimeIn,Temp_Emp_Daily_Atten.TimeOut;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    strEmpSt = "#" + Format(R![DailyDate], cnstDtFrmtI) + "#"
    dtIn = CDate(Format(R![TimeIn], "HH:mm"))
    'dtOut = CDate(Format(R![TimeOut], "HH:mm"))
    
    'If dtIn = dtOut And dtIn < "12:00" Then
    '  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strEmpSt & "));"
    '  MainComm.Execute
    'Else
      dtOut = Format("00:00", "HH:mm")
      strDaySt = "#" + Format(CDate(R![DailyDate]) + 1, cnstDtFrmtI) + "#"
      StrRecord = "SELECT Min(DailyTime) AS TimeOut From Emp_Daily_Time WHERE ((EmpCode='" & R![EmpCode] & "')" _
                & " AND (DailyDate=" & strDaySt & ") AND (ComID=" & CompanyID & ")) HAVING Min(DailyTime) Is Not Null;"
      R1.Open StrRecord, AttenDBConn, adOpenStatic
      If R1.RecordCount > 0 Then dtOut = CDate(Format(R1![TimeOut], "HH:mm"))
      R1.Close
    
      MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET TimeOut='" & CStr(dtOut) & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate=" & strEmpSt & "));"
      MainComm.Execute
    'End If
    R.MoveNext
  Loop
End If
R.Close

MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET TimeOut='00:00' WHERE [TimeIn]=[TimeOut];"
MainComm.Execute

MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten INNER JOIN Temp_Emp_Information ON (Temp_Emp_Daily_Atten.EmpCode = Temp_Emp_Information.EmpCode)" _
      & " AND (Temp_Emp_Daily_Atten.ComID = Temp_Emp_Information.ComID) SET Temp_Emp_Daily_Atten.ShiftN = [Temp_Emp_Information]![BusAvail];"
MainComm.Execute

If optAbsent.Value = True Then GoTo goUpdateAbsent

'=== Delete If Emp Attend Off ==='
StrRecord = "SELECT EmpCode From Emp_Daily_Off_On Where ((EmpOff=True) And (DailyDate<=" & strFrDate & ") And (ComID=" & CompanyID & ")) GROUP BY EmpCode;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close
'================================'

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

strDaySt = ""
StrRecord = "SELECT Status FROM Daily_Process_Status WHERE ((prDate=" & strFrDate & ") And (ComID=" & CompanyID & "));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then strDaySt = R![Status]
R.Close

''MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten INNER JOIN Daily_Process_Status ON (Temp_Emp_Daily_Atten.ComID = Daily_Process_Status.ComID)" _
''      & " AND (Temp_Emp_Daily_Atten.DailyDate = Daily_Process_Status.prDate) SET Temp_Emp_Daily_Atten.DayStatus = [Daily_Process_Status]![Status];"
''MainComm.Execute

ProgBar.Visible = True
ProgBar.Min = 0
ProgBar.Value = 0
strEmpSt = ""

StrRecord = "SELECT EmpCode,TimeIn,TimeOut,ShiftN FROM Temp_Emp_Daily_Atten;"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  ProgBar.Max = R.RecordCount
  Do Until R.EOF
    dtIn = CDate(Format(R![TimeIn], "HH:mm"))
    dtOut = CDate(Format(R![TimeOut], "HH:mm"))
    
    '=== If Emp Night Shift ==='
    boShiftN = False
    StrRecord = "SELECT ShiftN From Emp_Daily_Shift_N Where ((EmpCode='" & R![EmpCode] & "')" _
              & " And (DailyDate=" & strFrDate & ") And (ComID=" & CompanyID & ")) GROUP BY ShiftN HAVING ShiftN=True;"
    R1.Open StrRecord, AttenDBConn, adOpenStatic
    If R1.RecordCount > 0 Then boShiftN = True
    R1.Close
    '========================'
    
    If R![ShiftN] = "Y" Then dtSLate = Format((dtSLate + "00:05"), "HH:mm") Else dtSLate = dtSOut
    
    dtTotalHrs = "00:00"
    If (optInOut.Value = True Or optOT.Value = True) And dtOut <> "00:00" Then
      If boShiftN = False Then
        'If dtOut >= "19:45" And dtOut < "20:30" Then dtOut = dtOut + "00:30"
        dtMints = Format((dtIn - dtSLate), "HH:mm")
        If dtIn <= dtSLate Or dtMints < "00:45" Then
          dtTotalHrs = Format(dtSIn - dtOut, "HH:mm")
        Else
          dtTotalHrs = Format(dtIn - dtOut, "HH:mm")
        End If
        If (dtTotalHrs > "7:00") And (dtOut < "19:45" Or dtOut > "20:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
        
        'If strFrDate >= strDate1 And strFrDate <= strDate2 Then
        '  If (dtTotalHrs > "7:00") And (dtOut >= "19:45" And dtOut <= "20:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
        'End If
      Else
        'If dtOut >= "07:45" And dtOut < "08:45" Then dtOut = dtOut + "00:30"
        If dtIn < dtOut Then dtTotalHrs = Format(dtIn - dtOut, "HH:mm")
        If dtIn > dtOut Then dtTotalHrs = CDate(Format("12:00", "HH:mm")) + CDate(Format("12:00", "HH:mm")) - dtIn + dtOut
      End If
      'If dtTotalHrs > "7:00" Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
      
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
    If dtIn <> "00:00" Then strEmpSt = "P"
    If dtIn > dtSLate And boShiftN = False Then
      dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
      strEmpSt = "L"
    End If

    dtOTHrs = "00:00"
    dtRestOT = "00:00"
    If optInOut.Value = True Or optOT.Value = True Then
      If Not (strDaySt = "G" Or strDaySt = "W") Then
        If dtTotalHrs > "00:00" And dtTotalHrs < "06:00" Then strEmpSt = "H"
        If dtTotalHrs > "00:00" And dtTotalHrs < "04:00" Then strEmpSt = "A"
      End If
      If strDaySt = "F" And boShiftN = False Then dtOTHrs = "02:00" 'Hartal
      
      '=== If Allow Full OT ==='
      boFullOT = False
      StrRecord = "SELECT FullOT From Emp_Daily_Full_OT Where ((EmpCode='" & R![EmpCode] & "')" _
                & " And (DailyDate=" & strFrDate & ") And (ComID=" & CompanyID & ")) GROUP BY FullOT HAVING FullOT=True;"
      R1.Open StrRecord, AttenDBConn, adOpenStatic
      If R1.RecordCount > 0 Then boFullOT = True
      R1.Close
      
      '=== Add Emp Extra OT ==='
      StrRecord = "SELECT ExtOT From Emp_Daily_Extra_OT Where ((EmpCode='" & R![EmpCode] & "') And (DailyDate=" & strFrDate & ") And (ComID=" & CompanyID & "));"
      R1.Open StrRecord, AttenDBConn, adOpenStatic
      If R1.RecordCount > 0 Then dtOTHrs = dtOTHrs + CDate(Format(R1![ExtOT], "HH:mm"))
      R1.Close
      '========================'
            
      If boFullOT = True Or strDaySt = "G" Or strDaySt = "W" Then
        dtOTHrs = Format((dtTotalHrs + dtOTHrs), "HH:mm")
        dtTotalHrs = "00:00"
        If dtAllowOT <> "00:00" Then
          dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
          dtOTHrs = dtAllowOT
        End If
      Else
        If dtTotalHrs > dtSRegHrs Then dtOTHrs = Format(dtOTHrs + (dtTotalHrs - dtSRegHrs), "HH:mm")
        If dtAllowOT <> "00:00" And dtOTHrs > dtAllowOT Then
          dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
          dtOTHrs = dtAllowOT
        End If
      End If
    End If
    
    MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET LateHrs='" & CStr(dtLateHrs) & "',DailyHrs='" & CStr(dtTotalHrs) & "'," _
          & " OTHrs='" & CStr(dtOTHrs) & "',RestOT='" & CStr(dtRestOT) & "',EmpStatus='" & strEmpSt & "' WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    ProgBar.Value = ProgBar.Value + 1
    R.MoveNext
  Loop
End If
R.Close

'=== Update Total Hrs (if Process TimeIn is Changed, Day Status="G" or "W") ==='

StrRecord = "SELECT Temp_Emp_Daily_Atten.DailyDate,Temp_Emp_Daily_Atten.EmpCode,Temp_Emp_Daily_Atten.TimeIn,Temp_Emp_Daily_Atten.TimeOut,Temp_Emp_Daily_Atten.DailyHrs," _
          & " Temp_Emp_Daily_Atten.OTHrs,Temp_Emp_Daily_Atten.RestOT,Daily_Process_Others.InTime FROM Daily_Process_Others INNER JOIN Temp_Emp_Daily_Atten" _
          & " ON (Daily_Process_Others.prDate = Temp_Emp_Daily_Atten.DailyDate) AND (Daily_Process_Others.ComID = Temp_Emp_Daily_Atten.ComID);"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    dtIn = Format(R![InTime], "HH:mm")
    dtOut = Format(R![TimeOut], "HH:mm")
    dtSLate = Format(R![TimeIn], "HH:mm")
    dtTotalHrs = Format(R![DailyHrs], "HH:mm")
    dtOTHrs = Format((R![OTHrs] + R![RestOt]), "HH:mm")
    
    '=== If Emp Night Shift ==='
    boShiftN = False
    StrRecord = "SELECT ShiftN From Emp_Daily_Shift_N Where ((EmpCode='" & R![EmpCode] & "')" _
              & " And (DailyDate=" & strFrDate & ") And (ComID=" & CompanyID & ")) GROUP BY ShiftN HAVING ShiftN=True;"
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

''    If R![ShiftN] = False Then
''      dtSIn = CDate(Format(R![InTime], "HH:mm"))
''      dtSLate = CDate(Format(R![LateTime], "HH:mm"))
''
''      dtIn = CDate(Format(R![TimeIn], "HH:mm"))
''      dtOut = CDate(Format(R![TimeOut], "HH:mm"))
''
''      dtTotalHrs = "00:00"
''      If (optInOut.Value = True Or optOT.Value = True) And dtOut <> "00:00" Then
''        If dtOut >= "19:45" And dtOut < "20:30" Then dtOut = dtOut + "00:30"
''        dtMints = Format((dtIn - dtSLate), "HH:mm")
''        If dtIn <= dtSLate Or dtMints < "00:45" Then
''          dtTotalHrs = Format(dtSIn - dtOut, "HH:mm")
''        Else
''          dtTotalHrs = Format(dtIn - dtOut, "HH:mm")
''        End If
''        If dtTotalHrs >= "7:00" Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
''
''        dtMints = "00:" & CStr(Format(dtTotalHrs, "nn"))
''        If dtMints >= "00:45" And dtMints <= "00:59" Then
''          dtTotalHrs = dtTotalHrs + "01:00" - dtMints
''        ElseIf dtMints >= "00:25" And dtMints <= "00:44" Then
''          dtTotalHrs = dtTotalHrs + "00:30" - dtMints
''        ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
''          dtTotalHrs = dtTotalHrs + "00:00" - dtMints
''        End If
''
''        dtOTHrs = dtTotalHrs
''        dtRestOT = "00:00"
''        '=== Add Emp Extra OT ==='
''        StrRecord = "SELECT ExtOT From Emp_Daily_Extra_OT Where ((EmpCode='" & R![EmpCode] & "') And (DailyDate=" & strFrDate & ") And (ComID=" & CompanyID & "));"
''        R1.Open StrRecord, AttenDBConn, adOpenStatic
''        If R1.RecordCount > 0 Then dtOTHrs = dtOTHrs + CDate(Format(R1![ExtOT], "HH:mm"))
''        R1.Close
''        '========================'
''        If dtAllowOT <> "00:00" Then
''          dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
''          dtOTHrs = dtAllowOT
''        End If
''      End If
''
''      MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET OTHrs='" & CStr(dtOTHrs) & "',RestOT='" & CStr(dtRestOT) & "' WHERE EmpCode='" & R![EmpCode] & "';"
''      MainComm.Execute
''    End If
    
    MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET DailyHrs='" & CStr(dtTotalHrs) & "',OTHrs='" & CStr(dtOTHrs) & "'," _
          & " RestOT='" & CStr(dtRestOT) & "' WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

goUpdateAbsent:

'=== Add Leave into Temp Table ==='

MainComm.CommandText = "INSERT INTO Temp_Emp_Leave(ComID,EmpCode,LDate,LType,DayHalf,SalPerID) SELECT Emp_Leave_Entry.ComID,Emp_Leave_Entry.EmpCode," _
      & " Daily_Process_Status.prDate,Emp_Leave_Entry.LType,Emp_Leave_Entry.DayHalf,Emp_Leave_Entry.SalPerID FROM Temp_Emp_Information INNER JOIN (Daily_Process_Status" _
      & " INNER JOIN Emp_Leave_Entry ON Daily_Process_Status.ComID = Emp_Leave_Entry.ComID) ON (Temp_Emp_Information.ComID = Emp_Leave_Entry.ComID)" _
      & " AND (Temp_Emp_Information.EmpCode = Emp_Leave_Entry.EmpCode) WHERE (((Emp_Leave_Entry.ComID)=" & CompanyID & ") AND ((Daily_Process_Status.prDate)" _
      & " Between [Emp_Leave_Entry]![FrDate] And [Emp_Leave_Entry]![ToDate] And (Daily_Process_Status.prDate)=" & strFrDate & "));"
MainComm.Execute

'=== Update Absent Employee ==='

If optAbsent.Value = True Then
  StrRecord = "SELECT Temp_Emp_Information.ComID,Temp_Emp_Information.EmpCode,Temp_Emp_Information.EmpName,Temp_Emp_Information.EmpDesig,Temp_Emp_Information.DeptName," _
            & " Temp_Emp_Information.SubDept FROM Temp_Emp_Daily_Atten RIGHT JOIN Temp_Emp_Information ON (Temp_Emp_Daily_Atten.EmpCode = Temp_Emp_Information.EmpCode)" _
            & " AND (Temp_Emp_Daily_Atten.ComID = Temp_Emp_Information.ComID) Where (((Temp_Emp_Daily_Atten.EmpCode) Is Null)) GROUP BY Temp_Emp_Information.ComID," _
            & " Temp_Emp_Information.EmpCode,Temp_Emp_Information.EmpName,Temp_Emp_Information.EmpDesig,Temp_Emp_Information.DeptName,Temp_Emp_Information.SubDept;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    ProgBar.Min = 0
    ProgBar.Value = 0
    ProgBar.Max = R.RecordCount
    strFrDate = Format(txtDate.Text, cnstDtFrmtI)
    Do Until R.EOF
      MainComm.CommandText = "INSERT INTO Temp_Emp_Daily_Atten(ComID,DailyDate,EmpCode,TimeIn,TimeOut,LateHrs,DailyHrs,OTHrs,EmpStatus,EmpName,EmpDesig,DeptName,SubDept)" _
            & " VALUES(" & R![ComID] & ",'" & strFrDate & "','" & R![EmpCode] & "','00:00','00:00','00:00','00:00','00:00','A','" & R![EmpName] & "'," _
            & " '" & R![EmpDesig] & "','" & R![DeptName] & "','" & R![SubDept] & "');"
      MainComm.Execute
      ProgBar.Value = ProgBar.Value + 1
      R.MoveNext
    Loop
  End If
  R.Close
  
  '=== Delete If Emp Attend Off ==='
  strFrDate = "#" + Format(txtDate.Text, cnstDtFrmtI) + "#"
  StrRecord = "SELECT EmpCode From Emp_Daily_Off_On Where ((EmpOff=True) And (DailyDate<=" & strFrDate & ") And (ComID=" & CompanyID & ")) GROUP BY EmpCode;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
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
  
  MainComm.CommandText = "DELETE *,EmpStatus FROM Temp_Emp_Daily_Atten WHERE EmpStatus='P' Or EmpStatus='L' Or EmpStatus='H' Or EmpStatus Is Null;"
  MainComm.Execute
End If

If optIn.Value = True Then
  strFrDate = "#" + Format("00:00", "HH:mm") + "#"
  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE TimeIn=" & strFrDate & ";"
  MainComm.Execute
ElseIf optOut.Value = True Then
  strFrDate = "#" + Format("00:00", "HH:mm") + "#"
  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE TimeOut=" & strFrDate & ";"
  MainComm.Execute
ElseIf optLate.Value = True Then
  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE EmpStatus<>'L';"
  MainComm.Execute
ElseIf optMisOut.Value = True Then
  strFrDate = "#" + Format("00:00", "HH:mm") + "#"
  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE TimeOut<>" & strFrDate & ";"
  MainComm.Execute
ElseIf optOT.Value = True Then
  strFrDate = "#" + Format("00:00", "HH:mm") + "#"
  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten WHERE OTHrs=" & strFrDate & ";"
  MainComm.Execute
'ElseIf optInOut.Value = True Then
'  MainComm.CommandText = "UPDATE Temp_Emp_Leave INNER JOIN Temp_Emp_Daily_Atten ON (Temp_Emp_Leave.LDate = Temp_Emp_Daily_Atten.DailyDate)" _
        & " AND (Temp_Emp_Leave.EmpCode = Temp_Emp_Daily_Atten.EmpCode) AND (Temp_Emp_Leave.ComID = Temp_Emp_Daily_Atten.ComID)" _
        & " SET Temp_Emp_Daily_Atten.EmpStatus=[Temp_Emp_Leave]![LType],Temp_Emp_Daily_Atten.TimeIn='00:00',Temp_Emp_Daily_Atten.TimeOut='00:00'," _
        & " Temp_Emp_Daily_Atten.LateHrs='00:00',Temp_Emp_Daily_Atten.DailyHrs='00:00',Temp_Emp_Daily_Atten.OTHrs='00:00',Temp_Emp_Daily_Atten.RestOT='00:00';"
'  MainComm.Execute
End If

If chkEmpSL.Value = 1 Then
  MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET SubDept='';"
  MainComm.Execute
End If

MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & strHeader1 & "',SubHeder='" & strHeader & "';"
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

If optInOut.Value = True Or optOT.Value = True Then
  CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\daily list inout.rpt"
ElseIf optIn.Value = True Then
  CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\daily list time in.rpt"
Else
  CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\daily list present.rpt"
End If
CrystalReport1.PrintReport

ProgBar.Visible = False
Screen.MousePointer = vbDefault
Set R = Nothing
lstSubDept.Clear
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Daily Attendance List"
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
    boValidConn = False
  End If
  Set frmRptEmpAttendance = Nothing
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
