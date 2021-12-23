VERSION 5.00
Begin VB.Form frmRptPFInformation 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5535
   ClientLeft      =   2820
   ClientTop       =   2895
   ClientWidth     =   4515
   ControlBox      =   0   'False
   Icon            =   "frmRptPFInformation.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5535
   ScaleWidth      =   4515
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   2655
      Left            =   120
      TabIndex        =   13
      Top             =   1800
      Width           =   4215
      Begin VB.TextBox txtyear 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         TabIndex        =   0
         Top             =   240
         Width           =   1815
      End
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   120
         Sorted          =   -1  'True
         TabIndex        =   3
         Top             =   1920
         Width           =   3975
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1230
         Width           =   3975
      End
      Begin VB.ComboBox cboMonth 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   600
         Width           =   2295
      End
      Begin VB.CheckBox chkMemberList 
         Caption         =   "Show PF Member List."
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
         Height          =   225
         Left            =   690
         TabIndex        =   14
         Top             =   2340
         Width           =   3165
      End
      Begin VB.Label Label9 
         Caption         =   "Year :"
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
         Left            =   240
         TabIndex        =   21
         Top             =   240
         Width           =   1335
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
         Left            =   120
         TabIndex        =   20
         Top             =   1650
         Width           =   1395
      End
      Begin VB.Label Label58 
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
         Left            =   120
         TabIndex        =   19
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label1 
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
         Left            =   120
         TabIndex        =   18
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label3 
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
         Left            =   1560
         TabIndex        =   17
         Top             =   600
         Width           =   255
      End
      Begin VB.Label Label4 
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
         Left            =   1560
         TabIndex        =   16
         Top             =   960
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
         Height          =   255
         Left            =   1560
         TabIndex        =   15
         Top             =   1650
         Width           =   255
      End
   End
   Begin VB.Frame Frame1 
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
      Height          =   525
      Left            =   120
      TabIndex        =   8
      Top             =   1170
      Width           =   4215
      Begin VB.OptionButton OptSummary 
         Caption         =   "Summary"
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
         Left            =   1320
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   180
         Width           =   1215
      End
      Begin VB.OptionButton OptDetail 
         Caption         =   "Details"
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
         Left            =   240
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   180
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.Label Label5 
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
         Left            =   1200
         TabIndex        =   9
         Top             =   2160
         Width           =   255
      End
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
      Left            =   2280
      TabIndex        =   4
      Top             =   4920
      Width           =   1815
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
      Left            =   720
      TabIndex        =   5
      Top             =   4920
      Width           =   1455
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   12
      Top             =   4560
      Width           =   4695
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Employee PF Information"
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
      Left            =   90
      TabIndex        =   11
      Top             =   240
      Width           =   3795
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   4695
   End
End
Attribute VB_Name = "frmRptPFInformation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboMonth_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub cboSubDept_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()
Dim strStatus As String
Set Rs_rpt = New ADODB.Recordset
If Len(txtYear) = 0 Then
MsgBox "Insert Period Year", vbInformation, cnstMsgInfo
txtYear.SetFocus
End If
If Len(cboMonth) = 0 Then
  If chkMemberList.Value = 1 Then
    MsgBox "Select Effect Month", vbInformation, cnstMsgInfo
  Else
    MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  End If
  cboMonth.SetFocus
  Exit Sub
End If
'If Len(cboDept) = 0 Then
'  MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
'  cboDept.SetFocus
'  Exit Sub
'End If

'If OptSummary.Value = True Then
'  strStatus = "EMPLOYEE PF INFORMATION - SUMMARY"
'Else
  If chkMemberList.Value = 1 Then
    strStatus = "EMPLOYEE PF MEMBER LIST"
  Else
    strStatus = "EMPLOYEE PF INFORMATION - DETAILS"
  End If
'End If

If chkMemberList.Value = 1 Then
''  Call ConnectPFDataBase      ''Not Used
''  If boValidConn = False Then Exit Sub    ''Not Used
End If

On Error GoTo ErrorHandler
'Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute

If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
  If chkMemberList.Value = 1 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,[Year],[Month],ComName,Address)" _
          & " SELECT New_Emp_PF_Member.EmpCode,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department,Employee_Information.Section," _
          & " New_Emp_PF_Member.PFYear,New_Emp_PF_Member.PFMonth,Company_Information.Name AS CompName,Company_Information.Address FROM New_Emp_PF_Member INNER JOIN (Employee_Information" _
          & " INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID) ON (New_Emp_PF_Member.EmpCode = Employee_Information.EmployeeCode)" _
          & " AND (New_Emp_PF_Member.ComID = Employee_Information.ComID) WHERE (((Employee_Information.Department)='" & cboDept.Text & "') AND ((New_Emp_PF_Member.PFYear)='" & txtYear & "')" _
          & " AND ((New_Emp_PF_Member.PFMonth)='" & cboMonth.Text & "') AND ((New_Emp_PF_Member.ComID)=" & CompanyID & "));"
  Else
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,[Year],[Month],Basic,WEarned,NetPayTK,ComName,Address,AttenDays)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Salary_And_Wages.Year,Salary_And_Wages.Month,Salary_And_Wages.Basic,Salary_And_Wages.Subs,Salary_And_Wages.Subs AS Contribution,Company_Information.Name AS CompName," _
          & " Company_Information.Address,1 AS EmpNo FROM Salary_And_Wages INNER JOIN (Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID)" _
          & " ON (Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode) AND (Salary_And_Wages.ComID = Employee_Information.ComID) WHERE (((Salary_And_Wages.DeptName)='" & cboDept.Text & "')" _
          & " AND ((Salary_And_Wages.Year)='" & txtYear & "') AND ((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "));"
  End If

ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
  If chkMemberList.Value = 1 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,[Year],[Month],ComName,Address)" _
          & " SELECT New_Emp_PF_Member.EmpCode,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department,Employee_Information.Section," _
          & " New_Emp_PF_Member.PFYear,New_Emp_PF_Member.PFMonth,Company_Information.Name AS CompName,Company_Information.Address FROM New_Emp_PF_Member INNER JOIN (Employee_Information" _
          & " INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID) ON (New_Emp_PF_Member.EmpCode = Employee_Information.EmployeeCode)" _
          & " AND (New_Emp_PF_Member.ComID = Employee_Information.ComID) WHERE (((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.Section)='" & cboSubDept.Text & "')" _
          & " AND ((New_Emp_PF_Member.PFYear)='" & txtYear & "') AND ((New_Emp_PF_Member.PFMonth)='" & cboMonth.Text & "') AND ((New_Emp_PF_Member.ComID)=" & CompanyID & "));"
  Else
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,[Year],[Month],Basic,WEarned,NetPayTK,ComName,Address,AttenDays)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Salary_And_Wages.Year,Salary_And_Wages.Month,Salary_And_Wages.Basic,Salary_And_Wages.Subs,Salary_And_Wages.Subs AS Contribution,Company_Information.Name AS CompName," _
          & " Company_Information.Address,1 AS EmpNo FROM Salary_And_Wages INNER JOIN (Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID)" _
          & " ON (Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode) AND (Salary_And_Wages.ComID = Employee_Information.ComID) WHERE (((Salary_And_Wages.DeptName)='" & cboDept.Text & "')" _
          & " AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_Wages.Year)='" & txtYear & "') AND ((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "));"
  End If
End If

''MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,[Year],[Month],Basic,WEarned,NetPayTK,ComName,Address,AttenDays)" _
      & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
      & " Salary_And_Wages.Year,Salary_And_Wages.Month,Salary_And_Wages.Basic,Salary_And_Wages.Subs,Salary_And_Wages.Subs AS Contribution,Company_Information.Name AS CompName," _
      & " Company_Information.Address,1 AS EmpNo FROM Salary_And_Wages INNER JOIN (Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID)" _
      & " ON (Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode) AND (Salary_And_Wages.ComID = Employee_Information.ComID) WHERE (((Salary_And_Wages.Year)='" & PeriodYear & "')" _
      & " AND ((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "));"
MainComm.Execute

If chkMemberList.Value = 0 Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE WEarned=0;"
  MainComm.Execute
End If

'StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
'r.Open StrRecord, MainConn, adOpenStatic
'If r.RecordCount = 0 Then
'  MsgBox "Record Not Found", vbInformation, cnstMsgInfo
'  MainConn.RollbackTrans
'  Screen.MousePointer = vbDefault
'  Exit Sub
'End If
'r.Close

If chkMemberList.Value = 1 And Len(cboDept) <> 0 Then
  StrRecord = "SELECT EmpCode,PFCode,FinalSettle FROM Acc_New_Ledger WHERE comID = " & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic     ''Not Used PFDBConn
'    r.Open StrRecord, PFDBConn, adOpenStatic
  If r.RecordCount > 0 Then
    Do Until r.EOF
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET SubSubDept = '" & r![PFCode] & "' WHERE EmployeeCode = '" & r![empcode] & "';"
      MainComm.Execute
      r.MoveNext
    Loop
  End If
  r.Close
End If

If boJRMgt = False Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE Left(EmployeeCode,2)='JR';"
  MainComm.Execute
End If

If chkMemberList.Value = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Status='" & strStatus & "';"
Else
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FoodPay=[WEarned]*2,Status='" & strStatus & "';"
End If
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

If chkMemberList.Value = 1 Then
'  PFDBConn.Close       ''Not Used
'  Set PFDBConn = Nothing   ''Not Used
End If
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
''MainComm.CommandText = "DELETE FROM TEMP_PF_MEMBER_2"
''MainComm.Execute --off
If chkMemberList.Value = 1 Then
  
  If Len(cboDept) = 0 And Len(cboSubDept) = 0 And Len(txtYear) <> 0 Then
  Set Report = Appl.OpenReport(ReportPath & "PFAccounting\pf member list.rpt")
    StrRecord = "SELECT * FROM PF_MEMBER WHERE PFYEAR=" & txtYear & " AND PFMONTH='" & cboMonth & "' AND FinalSettle = 'N'"
    Rs_rpt.Open StrRecord, MainConn, 3, 3
'    MainComm.CommandText = "INSERT INTO TEMP_PF_MEMBER_2 " & StrRecord & ""
'MainComm.Execute
'  CrystalReport1.ReportFileName = ReportPath + "PFAccounting\pf member list.rpt"
'  CrystalReport1.SQLQuery = "SELECT * FROM PF_MEMBER WHERE PFYEAR=" & txtyear & " AND PFMONTH='" & cboMonth & "'"
  Else
  Set Report = Appl.OpenReport(ReportPath & "pf member list.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "pf member list.rpt"
  End If
Else
Set Report = Appl.OpenReport(ReportPath & "emp monthly pf list.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "emp monthly pf list.rpt"
End If

Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'CrystalReport1.PrintReport
'
Screen.MousePointer = vbDefault

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute

End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Employee PF Information"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
  DeptName cboDept
  prcMonthName cboMonth
  cboMonth.Text = UCase(Format(Date, "MMMM"))
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptPFInformation = Nothing
End Sub

