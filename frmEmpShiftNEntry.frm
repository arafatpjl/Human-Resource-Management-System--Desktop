VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form frmEmpShiftNEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5205
   ClientLeft      =   6975
   ClientTop       =   2505
   ClientWidth     =   5865
   Icon            =   "frmEmpShiftNEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5205
   ScaleWidth      =   5865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkList 
      Caption         =   "Employee List"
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
      Left            =   210
      TabIndex        =   31
      Top             =   4830
      Width           =   1365
   End
   Begin VB.Frame Frame1 
      Height          =   2355
      Left            =   4110
      TabIndex        =   25
      Top             =   1320
      Width           =   1515
      Begin VB.TextBox txtToDate 
         Alignment       =   2  'Center
         BackColor       =   &H80000016&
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
         Height          =   315
         Left            =   120
         TabIndex        =   6
         Top             =   1920
         Width           =   1275
      End
      Begin VB.OptionButton optShiftN 
         Caption         =   "Transfer to Night Shift"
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
         Height          =   525
         Left            =   150
         TabIndex        =   28
         Top             =   1140
         Width           =   1245
      End
      Begin VB.OptionButton optOff 
         Caption         =   "Emp Attend. Off"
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
         Height          =   375
         Left            =   150
         TabIndex        =   27
         Top             =   240
         Value           =   -1  'True
         Width           =   1245
      End
      Begin VB.OptionButton optOn 
         Caption         =   "Emp Attend. On"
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
         Height          =   375
         Left            =   150
         TabIndex        =   26
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label lblToDate 
         Caption         =   "To Date : "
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   1650
         Width           =   765
      End
   End
   Begin VB.CommandButton cmdIDPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "&ID Print"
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
      Left            =   4290
      TabIndex        =   29
      Top             =   60
      Width           =   1215
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
      Caption         =   "&Delete"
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
      Left            =   4290
      TabIndex        =   9
      Top             =   4710
      Width           =   1215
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
      TabIndex        =   23
      Top             =   4770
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
      TabIndex        =   5
      Top             =   2220
      Width           =   1185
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
      TabIndex        =   10
      Top             =   2220
      Width           =   1035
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
      TabIndex        =   11
      Top             =   2220
      Width           =   1095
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
      Height          =   2175
      ItemData        =   "frmEmpShiftNEntry.frx":000C
      Left            =   210
      List            =   "frmEmpShiftNEntry.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   22
      Top             =   2610
      Width           =   3795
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
      TabIndex        =   4
      Top             =   1770
      Width           =   2385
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
      TabIndex        =   2
      Top             =   930
      Width           =   4035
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
      TabIndex        =   1
      Top             =   510
      Width           =   4035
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
      TabIndex        =   3
      Top             =   1350
      Width           =   2385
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
      Left            =   1590
      TabIndex        =   0
      Top             =   90
      Width           =   2385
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
      Left            =   4290
      TabIndex        =   7
      Top             =   3870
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
      Left            =   4290
      TabIndex        =   8
      Top             =   4290
      Width           =   1215
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   210
      Top             =   1680
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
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
      TabIndex        =   24
      Top             =   4800
      Width           =   615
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
      TabIndex        =   21
      Top             =   930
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
      Height          =   255
      Left            =   210
      TabIndex        =   20
      Top             =   930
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
      Height          =   255
      Left            =   210
      TabIndex        =   19
      Top             =   510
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
      TabIndex        =   18
      Top             =   510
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
      TabIndex        =   17
      Top             =   1770
      Width           =   435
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
      TabIndex        =   16
      Top             =   1770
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
      TabIndex        =   15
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
      Index           =   3
      Left            =   1350
      TabIndex        =   14
      Top             =   1350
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
      Index           =   4
      Left            =   1350
      TabIndex        =   13
      Top             =   60
      Width           =   255
   End
   Begin VB.Label Label2 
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
      Left            =   210
      TabIndex        =   12
      Top             =   90
      Width           =   765
   End
End
Attribute VB_Name = "frmEmpShiftNEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim TempComm As ADODB.Command
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboEmpCode_Click()
  If Len(cboEmpCode) = 0 Then Exit Sub
  cboToCode.Text = cboEmpCode.Text
End Sub
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
  cboToCode.Clear
End Sub
Private Sub cboSubDept_LostFocus()
  If Len(cboSubDept) = 0 Then Exit Sub
  cboEmpCode.Clear
  cboToCode.Clear
  Screen.MousePointer = vbHourglass
  Set R = New ADODB.Recordset
  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0));"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      cboEmpCode.AddItem R![EmployeeCode]
      cboToCode.AddItem R![EmployeeCode]
      R.MoveNext
    Loop
  End If
  R.Close
  Screen.MousePointer = vbDefault
  Set R = Nothing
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
Private Sub cmdDelete_Click()

Dim strDate As String, strMonth As String, strYear As String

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

strDate = "#" & Format(txtDate.Text, cnstDtFrmtI) & "#"
strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
strYear = Format(CDate(txtDate.Text), "YYYY")

Screen.MousePointer = vbHourglass
Set R = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "')" _
          & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
  Screen.MousePointer = vbDefault
  'Exit Sub
End If
R.Close
Screen.MousePointer = vbDefault

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

Set TempComm = New ADODB.Command
TempComm.ActiveConnection = TempConn

AttenDBConn.BeginTrans
TempConn.BeginTrans

For intI = 1 To lstEmpCode.ListCount
  lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1

  If optOff.Value = True Or optOn.Value = True Then
    MainComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    TempComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    TempComm.Execute
    
  ElseIf optShiftN.Value = True Then
    MainComm.CommandText = "DELETE * FROM Emp_Daily_Shift_N WHERE ((EmpCode='" & lstEmpCode.Text & "')" _
          & " AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
    MainComm.Execute
  End If
Next intI

TempConn.CommitTrans
AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  AttenDBConn.RollbackTrans
  TempConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

MsgBox "Successfully Deleted", vbInformation, cnstsmginfo

lstEmpCode.Clear
txtTotal.Text = ""
Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdIDPrint_Click()

If lstEmpCode.ListCount = 0 Then
  MsgBox "Empty Employee List", vbInformation, cnstMsgInfo
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

MainComm.CommandText = "DELETE * FROM Temp_Emp_Job_Card;"
MainComm.Execute
  
AttenDBConn.BeginTrans

''If chkList.Value = 1 Then
''  StrRecord = "SELECT EmployeeCode,[Name],Designation,Department,[Section],JoiningDate,FathersName,HusbandName" _
''            & " FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
''            & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='W') AND (MLeave=0) AND (MLeft=0));"
''  'StrRecord = "SELECT EmployeeCode,[Name],Designation,Department,[Section],JoiningDate,FathersName,HusbandName" _
''            & " FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (WStatus='W') AND (MLeave=0) AND (MLeft=0));"
''  'StrRecord = "SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department," _
''            & " Employee_Information.Section,Employee_Information.JoiningDate,Employee_Information.FathersName,Employee_Information.HusbandName" _
''            & " FROM Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
''            & " AND (Employee_Information.ComID = Salary_And_Wages.ComID) WHERE (((Employee_Information.ComID)=" & CompanyID & ")" _
''            & " AND ((Employee_Information.WStatus)='W') AND ((Employee_Information.MLeave)=0) AND ((Employee_Information.MLeft)=0)" _
''            & " AND ((Salary_And_Wages.Month)='NOVEMBER') AND ((Salary_And_Wages.Year)='2004'));"
''  R.Open StrRecord, MainConn, adOpenStatic
''  If R.RecordCount > 0 Then
''    Do Until R.EOF
''      MainComm.CommandText = "INSERT INTO Temp_Emp_Job_Card(EmpCode,DailyDate,EmpName,EmpDesig,DeptName,SubDept,EmpStatus,SubHeder)" _
''            & " VALUES('" & R![EmployeeCode] & "','" & R![JoiningDate] & "','" & R![Name] & "','" & R![Designation] & "'," _
''            & " '" & R![Department] & "','" & R![Section] & "','" & R![FathersName] & "','" & R![HusbandName] & "');"
''      MainComm.Execute
''      R.MoveNext
''    Loop
''  End If
''  R.Close
''
''Else
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    StrRecord = "SELECT EmployeeCode,[Name],Designation,Department,[Section],JoiningDate,BloodGroup From Employee_Information Where ComID=" & CompanyID & "" _
              & " GROUP BY EmployeeCode,[Name],Designation,Department,[Section],JoiningDate,BloodGroup HAVING EmployeeCode='" & lstEmpCode.Text & "';"
    R.Open StrRecord, MainConn, adOpenStatic
    If R.RecordCount > 0 Then
      MainComm.CommandText = "INSERT INTO Temp_Emp_Job_Card(EmpCode,DailyDate,EmpName,EmpDesig,EmpStatus,DeptName,SubDept)" _
            & " VALUES('" & R![EmployeeCode] & "','" & R![JoiningDate] & "','" & R![Name] & "','" & R![Designation] & "','" & R![BloodGroup] & "','" & R![Department] & "','" & R![Section] & "');"
      MainComm.Execute
    End If
    R.Close
  Next intI
''End If

MainComm.CommandText = "UPDATE Temp_Emp_Job_Card SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "';"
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

If chkList.Value = 1 Then
  'CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\employee list.rpt"
  CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\employee list1.rpt"
Else
  If CompanyID = 1 Or CompanyID = 3 Then
    CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\emp id card PJL.rpt"
  ElseIf CompanyID = 2 Or CompanyID = 5 Then
    CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\emp id card J2L.rpt"
  'ElseIf CompanyID = 3 Then
  '  CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\emp id card PAL.rpt"
  End If
End If
CrystalReport1.PrintReport

lstEmpCode.Clear
txtTotal.Text = ""
Screen.MousePointer = vbDefault
Set R = Nothing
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
Private Sub cmdSave_Click()

Dim strDate As String, strToDate As String, strMonth As String, strYear As String

If Len(txtDate) = 0 Then
  MsgBox "Enter Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If lstEmpCode.ListCount = 0 Then
  MsgBox "Empty Employee List", vbInformation, cnstMsgInfo
  Exit Sub
End If

If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

strDate = "#" & Format(txtDate.Text, cnstDtFrmtI) & "#"
If Len(txtToDate) <> 0 Then strToDate = "#" & Format(txtToDate.Text, cnstDtFrmtI) & "#"
strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
strYear = Format(CDate(txtDate.Text), "YYYY")

Screen.MousePointer = vbHourglass
Set R = New ADODB.Recordset
If optShiftN.Value = True Then
  StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
    Screen.MousePointer = vbDefault
    Exit Sub
  End If
  R.Close
Else
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & lstEmpCode.Text & "';"
    R.Open StrRecord, MainConn, adOpenStatic
    If R.RecordCount > 0 Then
      MsgBox "Employee Code No. '" & lstEmpCode.Text & "'" & vbCrLf & "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    R.Close
  Next intI
  lstEmpCode.ListIndex = -1
End If
Screen.MousePointer = vbDefault

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R1 = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

Set TempComm = New ADODB.Command
TempComm.ActiveConnection = TempConn

AttenDBConn.BeginTrans
TempConn.BeginTrans

For intI = 1 To lstEmpCode.ListCount
  lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1

  If optOff.Value = True Then
    MainComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Emp_Daily_Off_On(ComID,EmpCode,DailyDate,EmpOff)" _
          & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "',TRUE);"
    MainComm.Execute
  
    TempComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    TempComm.Execute
    TempComm.CommandText = "INSERT INTO Emp_Daily_Off_On(ComID,EmpCode,DailyDate,EmpOff)" _
          & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "',TRUE);"
    TempComm.Execute
    
  ElseIf optOn.Value = True Then
    MainComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
  
    TempComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    TempComm.Execute

  ElseIf optShiftN.Value = True Then
    If Len(txtToDate) <> 0 Then
      StrRecord = "SELECT prDate FROM Daily_Process_Status WHERE ((prDate Between " & strDate & " And " & strToDate & ") AND (ComID=" & CompanyID & "));"
      R.Open StrRecord, AttenDBConn, adOpenStatic
      If R.RecordCount > 0 Then
        Do Until R.EOF
          'StrRecord = "SELECT EmpCode FROM Emp_Daily_Attendance WHERE ((EmpCode='" & lstEmpCode.Text & "')" _
                    & " AND (DailyDate=" & "#" & Format(R![prDate], cnstDtFrmtI) & "#" & ") AND (ComID=" & CompanyID & "));"
          'R1.Open StrRecord, AttenDBConn, adOpenStatic
          'If R1.RecordCount = 0 Then
            MainComm.CommandText = "DELETE * FROM Emp_Daily_Shift_N WHERE ((EmpCode='" & lstEmpCode.Text & "')" _
                  & " AND (DailyDate=" & "#" & Format(R![prDate], cnstDtFrmtI) & "#" & ") AND (ComID=" & CompanyID & "));"
            MainComm.Execute
            MainComm.CommandText = "INSERT INTO Emp_Daily_Shift_N(ComID,EmpCode,DailyDate,ShiftN)" _
                  & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(R![prDate], cnstDtFrmtI) & "',TRUE);"
            MainComm.Execute
            
            TempComm.CommandText = "DELETE * FROM Emp_Daily_Shift_N WHERE ((EmpCode='" & lstEmpCode.Text & "')" _
                  & " AND (DailyDate=" & "#" & Format(R![prDate], cnstDtFrmtI) & "#" & ") AND (ComID=" & CompanyID & "));"
            TempComm.Execute
            TempComm.CommandText = "INSERT INTO Emp_Daily_Shift_N(ComID,EmpCode,DailyDate,ShiftN)" _
                  & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(R![prDate], cnstDtFrmtI) & "',TRUE);"
            TempComm.Execute
          'End If
          'R1.Close
          R.MoveNext
        Loop
      Else
        MsgBox "Date not found in 'Daily Process Status'", vbInformation, cnstMsgInfo
        AttenDBConn.RollbackTrans
        Screen.MousePointer = vbDefault
        lstEmpCode.ListIndex = -1
        Exit Sub
      End If
      R.Close
    
    Else
      'StrRecord = "SELECT EmpCode FROM Emp_Daily_Attendance WHERE ((EmpCode='" & lstEmpCode.Text & "')" _
      '          & " AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
      'R1.Open StrRecord, AttenDBConn, adOpenStatic
      'If R1.RecordCount = 0 Then
        MainComm.CommandText = "DELETE * FROM Emp_Daily_Shift_N WHERE ((EmpCode='" & lstEmpCode.Text & "')" _
              & " AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
        MainComm.Execute
        MainComm.CommandText = "INSERT INTO Emp_Daily_Shift_N(ComID,EmpCode,DailyDate,ShiftN)" _
              & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "',TRUE);"
        MainComm.Execute
        
        TempComm.CommandText = "DELETE * FROM Emp_Daily_Shift_N WHERE ((EmpCode='" & lstEmpCode.Text & "')" _
              & " AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
        TempComm.Execute
        TempComm.CommandText = "INSERT INTO Emp_Daily_Shift_N(ComID,EmpCode,DailyDate,ShiftN)" _
              & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "',TRUE);"
        TempComm.Execute
      'End If
      'R1.Close
    End If
  End If
Next intI

TempConn.CommitTrans
AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  AttenDBConn.RollbackTrans
  TempConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If
Screen.MousePointer = vbDefault
Set R = Nothing
Set R = Nothing
MsgBox "Successfully Updated", vbInformation, cnstMsgQ
lstEmpCode.Clear
txtTotal.Text = ""
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub Form_Load()

Dim strTConn As String

MDIfrmMain.lblCaption.Caption = "Emp Off/On or Night Shift Entry"
DeptName cboDept

ConnectAttendanceDB
If boValidConn = False Then
  MsgBox "File/Path not found. Please check all the Connections", vbCritical, cnstMsgInfo
  cboEmpCode.Enabled = False
  cboToCode.Enabled = False
  cmdSave.Enabled = False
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
  Err.Number = 0
  boValidConn = False
  cboEmpCode.Enabled = False
  cboToCode.Enabled = False
  cmdSave.Enabled = False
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
  Set frmEmpShiftNEntry = Nothing
End Sub
Private Sub optOff_Click()
  lblToDate.Enabled = False
  txtToDate.Enabled = False
End Sub
Private Sub optOn_Click()
  lblToDate.Enabled = False
  txtToDate.Enabled = False
End Sub
Private Sub optShiftN_Click()
  If optShiftN.Value = True Then
    lblToDate.Enabled = True
    txtToDate.Enabled = True
  Else
    lblToDate.Enabled = False
    txtToDate.Enabled = False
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
  If ValidDate = False Then Exit Sub
  Set R = New ADODB.Recordset
  StrRecord = "SELECT prDate FROM Daily_Process_Status WHERE ((prDate=" & "#" & Format(txtDate.Text, cnstDtFrmtI) & "#" & ") AND (ComID=" & CompanyID & "));"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount = 0 Then
    MsgBox "Date not found in 'Daily Process Status'", vbInformation, cnstMsgInfo
    txtDate.SetFocus
  End If
  R.Close
  Set R = Nothing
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
  If ValidDate = False Then Exit Sub
  Set R = New ADODB.Recordset
  StrRecord = "SELECT prDate FROM Daily_Process_Status WHERE ((prDate=" & "#" & Format(txtToDate.Text, cnstDtFrmtI) & "#" & ") AND (ComID=" & CompanyID & "));"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount = 0 Then
    MsgBox "Date not found in 'Daily Process Status'", vbInformation, cnstMsgInfo
    txtToDate.SetFocus
  End If
  R.Close
  Set R = Nothing
End Sub
