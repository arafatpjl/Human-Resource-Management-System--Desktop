VERSION 5.00
Begin VB.Form frmRptIncrementDetail 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5745
   ClientLeft      =   2730
   ClientTop       =   2805
   ClientWidth     =   5670
   ControlBox      =   0   'False
   Icon            =   "frmRptIncrementDetail.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   5670
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkEmpSL 
      Caption         =   "Show Employee Code Serial."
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
      Height          =   195
      Left            =   2400
      TabIndex        =   23
      Top             =   4440
      Width           =   2985
   End
   Begin VB.CommandButton cmdHistory 
      BackColor       =   &H00C0C000&
      Caption         =   "Show History"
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
      Left            =   150
      TabIndex        =   21
      Top             =   5040
      Width           =   1725
   End
   Begin VB.Frame Frame1 
      Caption         =   "Show"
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
      Height          =   1695
      Left            =   120
      TabIndex        =   16
      Top             =   2610
      Width           =   5415
      Begin VB.ComboBox cboEmpCodeTo 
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
         Left            =   3990
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   750
         Width           =   1275
      End
      Begin VB.TextBox txtIncrDate 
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
         Left            =   2310
         TabIndex        =   7
         Top             =   1170
         Width           =   2955
      End
      Begin VB.OptionButton optIncrDate 
         Caption         =   "Particular Incr. Date"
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
         Left            =   180
         TabIndex        =   20
         Top             =   1170
         Width           =   2025
      End
      Begin VB.TextBox txtFirstDate 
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
         Left            =   2310
         TabIndex        =   3
         Top             =   330
         Width           =   1275
      End
      Begin VB.TextBox txtLastDate 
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
         Left            =   3990
         TabIndex        =   4
         Top             =   330
         Width           =   1275
      End
      Begin VB.OptionButton optJoinDate 
         Caption         =   "From Joining Date"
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
         Left            =   180
         TabIndex        =   18
         Top             =   360
         Width           =   1845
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
         Left            =   2310
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   750
         Width           =   1275
      End
      Begin VB.OptionButton optEmp 
         Caption         =   "Particular Employee"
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
         Left            =   180
         TabIndex        =   17
         Top             =   750
         Width           =   1995
      End
      Begin VB.Label lblEmpTo 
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
         Left            =   3630
         TabIndex        =   22
         Top             =   750
         Width           =   315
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
         Left            =   3630
         TabIndex        =   19
         Top             =   330
         Width           =   315
      End
   End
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
      Left            =   2040
      TabIndex        =   0
      ToolTipText     =   "Select Name of Month"
      Top             =   1200
      Width           =   3495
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
      Left            =   2040
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1680
      Width           =   3495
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
      Left            =   2040
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2160
      Width           =   3495
   End
   Begin VB.CommandButton cmdReport 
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
      Left            =   3720
      TabIndex        =   8
      Top             =   5040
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
      Left            =   2040
      TabIndex        =   9
      Top             =   5040
      Width           =   1575
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Increment Detail"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   240
      TabIndex        =   26
      Top             =   240
      Width           =   2505
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   25
      Top             =   4800
      Width           =   5775
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   24
      Top             =   0
      Width           =   5775
   End
   Begin VB.Label Label29 
      Caption         =   "Drawn in the Month"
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
      Left            =   150
      TabIndex        =   15
      Top             =   1200
      Width           =   1665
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
      Left            =   1800
      TabIndex        =   14
      Top             =   1680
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
      Left            =   1800
      TabIndex        =   13
      Top             =   1200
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
      Height          =   255
      Left            =   150
      TabIndex        =   12
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label lblSubDept 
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
      Height          =   255
      Left            =   150
      TabIndex        =   11
      Top             =   2160
      Width           =   1455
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
      Left            =   1800
      TabIndex        =   10
      Top             =   2160
      Width           =   255
   End
End
Attribute VB_Name = "frmRptIncrementDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  
  If optEmp.Value = True And Len(cboSubDept) = 0 Then
  
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept

'-----------------------------

If Len(cboDept) = 0 Then Exit Sub
  If Len(cboMonthName) = 0 Then Exit Sub
  cboEmpCode.Clear
  cboEmpCodeTo.Clear
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
            & " AND (Employee_Information.ComID = Salary_And_Wages.ComID) WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
            & " AND ((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & "));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      cboEmpCode.AddItem r![EmployeeCode]
      cboEmpCodeTo.AddItem r![EmployeeCode]
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing




'-----------------




Else

If Len(cboDept) = 0 Then Exit Sub
SubDeptName cboSubDept, cboDept


End If




End Sub


Private Sub cboSubDept_Click()
  If Len(cboSubDept) = 0 Then Exit Sub
  If Len(cboMonthName) = 0 Then Exit Sub
  cboEmpCode.Clear
  cboEmpCodeTo.Clear
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
            & " AND (Employee_Information.ComID = Salary_And_Wages.ComID) WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
            & " AND ((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.Section)='" & cboSubDept.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & "));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      cboEmpCode.AddItem r![EmployeeCode]
      cboEmpCodeTo.AddItem r![EmployeeCode]
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdHistory_Click()

If optEmp.Value = False Then Exit Sub

If Len(cboMonthName) = 0 Then
  MsgBox "Select drawing Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If Len(cboEmpCode) = 0 Then
  MsgBox "Select From Emp Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If
If Len(cboEmpCodeTo) = 0 Then
  MsgBox "Select To Emp Code", vbInformation, cnstMsgInfo
  cboEmpCodeTo.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Incr_Information;"
MainComm.Execute

MainConn.BeginTrans

'MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Incr_Information(EmpCode,Name,JoiningDate,Department,[Section],Designation,IncrDate,IncrRate,ComName,Address,OpenRate,CurrRate)" _
      & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
      & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address," _
      & " Employee_Information.OpenRate,Employee_Information.CurrRate FROM Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information" _
      & " ON (Employee_Information.ComID = Increment_Information.ComID) AND (Employee_Information.EmployeeCode = Increment_Information.EmpCode))" _
      & " ON Company_Information.ID = Employee_Information.ComID WHERE (((Increment_Information.EmpCode) BETWEEN '" & cboEmpCode.Text & "' AND '" & cboEmpCodeTo.Text & "')" _
      & " AND ((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.Section)='" & cboSubDept.Text & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"




If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then


MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Incr_Information(EmpCode,Name,JoiningDate,Department,[Section],Designation,IncrDate,IncrRate,ComName,Address,OpenRate,CurrRate)" _
      & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
      & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address,Employee_Information.OpenRate," _
      & " Employee_Information.CurrRate FROM (Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information ON (Employee_Information.EmployeeCode = Increment_Information.EmpCode)" _
      & " AND (Employee_Information.ComID = Increment_Information.ComID)) ON Company_Information.ID = Employee_Information.ComID) INNER JOIN Salary_And_Wages" _
      & " ON (Increment_Information.EmpCode = Salary_And_Wages.EmployeeCode) AND (Increment_Information.ComID = Salary_And_Wages.ComID) WHERE (((Increment_Information.EmpCode)" _
      & " Between '" & cboEmpCode.Text & "' And '" & cboEmpCodeTo.Text & "') AND ((Employee_Information.Department)='" & cboDept.Text & "')" _
      & " AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"
MainComm.Execute

ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Incr_Information(EmpCode,Name,JoiningDate,Department,[Section],Designation,IncrDate,IncrRate,ComName,Address,OpenRate,CurrRate)" _
      & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
      & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address,Employee_Information.OpenRate," _
      & " Employee_Information.CurrRate FROM (Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information ON (Employee_Information.EmployeeCode = Increment_Information.EmpCode)" _
      & " AND (Employee_Information.ComID = Increment_Information.ComID)) ON Company_Information.ID = Employee_Information.ComID) INNER JOIN Salary_And_Wages" _
      & " ON (Increment_Information.EmpCode = Salary_And_Wages.EmployeeCode) AND (Increment_Information.ComID = Salary_And_Wages.ComID) WHERE (((Increment_Information.EmpCode)" _
      & " Between '" & cboEmpCode.Text & "' And '" & cboEmpCodeTo.Text & "') AND ((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.Section)='" & cboSubDept.Text & "')" _
      & " AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"
MainComm.Execute



End If




If boJRMgt = False Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Incr_Information WHERE Left(EmpCode,2)='JR';"
  MainComm.Execute
End If

'MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Incr_Information SET CurrBasic=[CurrRate]*" & V_rateBasic / 100 & ",IncrBasic=0,IncrSPAllow=0;"
'MainComm.Execute
'MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Incr_Information SET OpenBasic=[CurrBasic]*" & V_rateHRent / 100 & ";"
'MainComm.Execute
'MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Incr_Information SET IncrBasic=200,IncrSPAllow=100 WHERE CurrRate>1499;"
'MainComm.Execute


MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Incr_Information SET CurrBasic=[CurrRate]*" & V_rateBasic / 100 & ",IncrBasic=0,IncrSPAllow=0;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Incr_Information SET OpenBasic=[CurrRate]*" & V_rateHRent / 100 & ";"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Incr_Information SET IncrBasic=[CurrRate]*0.10;"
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
Set Report = Appl.OpenReport(ReportPath & "\Increment Info all.rpt")
'CrystalReport1.ReportFileName = ReportPath + "Increment Info all.rpt"
'CrystalReport1.PrintReport
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Incr_Information;"
MainComm.Execute
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdReport_Click()

Dim strFirstDate As String, strLastDate As String

If optIncrDate.Value = False And Len(cboMonthName) = 0 Then
  MsgBox "Select Drawing Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If Len(cboDept) = 0 Then
  MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If optJoinDate.Value = True Then
  If Len(txtFirstDate) = 0 Then
    MsgBox "Type From Date", vbInformation, cnstMsgInfo
    txtFirstDate.SetFocus
    Exit Sub
  End If
  If Len(txtLastDate) = 0 Then
    MsgBox "Type To Date", vbInformation, cnstMsgInfo
    txtLastDate.SetFocus
    Exit Sub
  End If
  strFirstDate = Format(txtFirstDate.Text, cnstDtFrmtQ)
  strLastDate = Format(txtLastDate.Text, cnstDtFrmtQ)
ElseIf optIncrDate.Value = True Then
  If Len(txtIncrDate) = 0 Then
    MsgBox "Type Incr Date", vbInformation, cnstMsgInfo
    txtIncrDate.SetFocus
    Exit Sub
  End If
  strFirstDate = Format(txtIncrDate.Text, cnstDtFrmtQ)
ElseIf optEmp.Value = True Then
  If Len(cboEmpCode) = 0 Then
    MsgBox "Select From Emp Code", vbInformation, cnstMsgInfo
    cboEmpCode.SetFocus
    Exit Sub
  End If
  If Len(cboEmpCodeTo) = 0 Then
    MsgBox "Select To Emp Code", vbInformation, cnstMsgInfo
    cboEmpCodeTo.SetFocus
    Exit Sub
  End If
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute

If Len(cboMonthName) > 0 Then
  If optJoinDate.Value = True Then
    If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Status,JoiningDate,DeptName,SubDeptName,Designation,IncrDate,Basic,ComName,Address,RatePay,Month,Year)" _
            & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.District,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
            & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address,Salary_And_Wages.RatePay,Salary_And_Wages.Month,Salary_And_Wages.Year" _
            & " FROM (Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information ON (Employee_Information.ComID = Increment_Information.ComID) AND (Employee_Information.EmployeeCode = Increment_Information.EmpCode))" _
            & " ON Company_Information.ID = Employee_Information.ComID) INNER JOIN Salary_And_Wages ON (Increment_Information.EmpCode = Salary_And_Wages.EmployeeCode) AND (Increment_Information.ComID = Salary_And_Wages.ComID)" _
            & " WHERE (((Employee_Information.JoiningDate) BETWEEN '" & strFirstDate & "' AND '" & strLastDate & "') AND ((Employee_Information.Department)='" & cboDept.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
            & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"
    ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Status,JoiningDate,DeptName,SubDeptName,Designation,IncrDate,Basic,ComName,Address,RatePay,Month,Year)" _
            & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.District,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
            & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address,Salary_And_Wages.RatePay,Salary_And_Wages.Month,Salary_And_Wages.Year" _
            & " FROM (Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information ON (Employee_Information.ComID = Increment_Information.ComID) AND (Employee_Information.EmployeeCode = Increment_Information.EmpCode))" _
            & " ON Company_Information.ID = Employee_Information.ComID) INNER JOIN Salary_And_Wages ON (Increment_Information.EmpCode = Salary_And_Wages.EmployeeCode) AND (Increment_Information.ComID = Salary_And_Wages.ComID)" _
            & " WHERE (((Employee_Information.JoiningDate) BETWEEN '" & strFirstDate & "' AND '" & strLastDate & "') AND ((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.Section)='" & cboSubDept.Text & "')" _
            & " AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"
    End If

  ElseIf optIncrDate.Value = True Then
    If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Status,JoiningDate,DeptName,SubDeptName,Designation,IncrDate,Basic,ComName,Address,RatePay,Month,Year)" _
            & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.District,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
            & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address,Salary_And_Wages.RatePay,Salary_And_Wages.Month,Salary_And_Wages.Year" _
            & " FROM (Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information ON (Employee_Information.ComID = Increment_Information.ComID) AND (Employee_Information.EmployeeCode = Increment_Information.EmpCode))" _
            & " ON Company_Information.ID = Employee_Information.ComID) INNER JOIN Salary_And_Wages ON (Increment_Information.EmpCode = Salary_And_Wages.EmployeeCode) AND (Increment_Information.ComID = Salary_And_Wages.ComID)" _
            & " WHERE (((Employee_Information.Department)='" & cboDept.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
            & " AND ((Increment_Information.IncrDate)='" & strFirstDate & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"
    ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Status,JoiningDate,DeptName,SubDeptName,Designation,IncrDate,Basic,ComName,Address,RatePay,Month,Year)" _
            & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.District,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
            & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address,Salary_And_Wages.RatePay,Salary_And_Wages.Month,Salary_And_Wages.Year" _
            & " FROM (Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information ON (Employee_Information.ComID = Increment_Information.ComID) AND (Employee_Information.EmployeeCode = Increment_Information.EmpCode))" _
            & " ON Company_Information.ID = Employee_Information.ComID) INNER JOIN Salary_And_Wages ON (Increment_Information.EmpCode = Salary_And_Wages.EmployeeCode) AND (Increment_Information.ComID = Salary_And_Wages.ComID)" _
            & " WHERE (((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.Section)='" & cboSubDept.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
            & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Increment_Information.IncrDate)='" & strFirstDate & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"
    End If

  ElseIf optEmp.Value = True Then
    
    If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
    
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Status,JoiningDate,DeptName,SubDeptName,Designation,IncrDate,Basic,ComName,Address,RatePay,Month,Year)" _
          & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.District,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
          & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address,Salary_And_Wages.RatePay,Salary_And_Wages.Month,Salary_And_Wages.Year" _
          & " FROM (Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information ON (Employee_Information.ComID = Increment_Information.ComID) AND (Employee_Information.EmployeeCode = Increment_Information.EmpCode))" _
          & " ON Company_Information.ID = Employee_Information.ComID) INNER JOIN Salary_And_Wages ON (Increment_Information.EmpCode = Salary_And_Wages.EmployeeCode) AND (Increment_Information.ComID = Salary_And_Wages.ComID)" _
          & " WHERE (((Increment_Information.EmpCode) BETWEEN '" & cboEmpCode.Text & "' AND '" & cboEmpCodeTo.Text & "') AND ((Employee_Information.Department)='" & cboDept.Text & "') " _
          & " AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"
    

   ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
   
   
   MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Status,JoiningDate,DeptName,SubDeptName,Designation,IncrDate,Basic,ComName,Address,RatePay,Month,Year)" _
          & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.District,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
          & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address,Salary_And_Wages.RatePay,Salary_And_Wages.Month,Salary_And_Wages.Year" _
          & " FROM (Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information ON (Employee_Information.ComID = Increment_Information.ComID) AND (Employee_Information.EmployeeCode = Increment_Information.EmpCode))" _
          & " ON Company_Information.ID = Employee_Information.ComID) INNER JOIN Salary_And_Wages ON (Increment_Information.EmpCode = Salary_And_Wages.EmployeeCode) AND (Increment_Information.ComID = Salary_And_Wages.ComID)" _
          & " WHERE (((Increment_Information.EmpCode) BETWEEN '" & cboEmpCode.Text & "' AND '" & cboEmpCodeTo.Text & "') AND ((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.Section)='" & cboSubDept.Text & "')" _
          & " AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"
   
   
   
   End If
   
  
  
  
  
  
  End If

Else 'If Len(cboMonthName) = 0 Then
  If optIncrDate.Value = True Then
    If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Status,JoiningDate,DeptName,SubDeptName,Designation,IncrDate,Basic,ComName,Address,RatePay)" _
            & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.District,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
            & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address,Employee_Information.CurrRate" _
            & " FROM Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information ON (Employee_Information.EmployeeCode = Increment_Information.EmpCode)" _
            & " AND (Employee_Information.ComID = Increment_Information.ComID)) ON Company_Information.ID = Employee_Information.ComID WHERE (((Employee_Information.Department)='" & cboDept.Text & "')" _
            & " AND ((Increment_Information.IncrDate)='" & strFirstDate & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"
    ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Status,JoiningDate,DeptName,SubDeptName,Designation,IncrDate,Basic,ComName,Address,RatePay)" _
            & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.District,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
            & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address,Employee_Information.CurrRate" _
            & " FROM Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information ON (Employee_Information.EmployeeCode = Increment_Information.EmpCode)" _
            & " AND (Employee_Information.ComID = Increment_Information.ComID)) ON Company_Information.ID = Employee_Information.ComID WHERE (((Employee_Information.Department)='" & cboDept.Text & "')" _
            & " AND ((Employee_Information.Section)='" & cboSubDept.Text & "') AND ((Increment_Information.IncrDate)='" & strFirstDate & "') AND ((Increment_Information.ComID)=" & CompanyID & "));"
    End If
  End If
End If
MainComm.Execute

StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Record not found", vbInformation, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

If chkEmpSL.Value = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET SubDeptName='ALL SUB DEPT';"
  MainComm.Execute
End If
If boJRMgt = False Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE Left(EmployeeCode,2)='JR';"
  MainComm.Execute
End If

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If
Set Report = Appl.OpenReport(ReportPath & "\increment sheet.rpt")
'CrystalReport1.ReportFileName = ReportPath + "increment sheet.rpt"
'CrystalReport1.PrintReport
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
Screen.MousePointer = vbDefault
Set r = Nothing
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Increment Information(Detail)"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"

  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  DeptName cboDept
  optJoinDate.Value = True
'  prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptIncrementDetail = Nothing
End Sub
Private Sub optEmp_Click()
  If optEmp.Value = True Then
    cboEmpCode.Enabled = True
    txtFirstDate.Text = ""
    txtFirstDate.Enabled = False
    txtLastDate.Text = ""
    txtLastDate.Enabled = False
    lblTo.Enabled = False
    txtIncrDate.Text = ""
    txtIncrDate.Enabled = False
    cmdHistory.Enabled = True
  ElseIf optJoinDate.Value = True Then
    cboEmpCode.ListIndex = -1
    cboEmpCode.Enabled = False
    txtFirstDate.Enabled = True
    txtLastDate.Enabled = True
    lblTo.Enabled = True
    txtIncrDate.Text = ""
    txtIncrDate.Enabled = False
    cmdHistory.Enabled = False
  ElseIf optIncrDate.Value = True Then
    cboEmpCode.ListIndex = -1
    cboEmpCode.Enabled = False
    txtFirstDate.Text = ""
    txtFirstDate.Enabled = False
    txtLastDate.Text = ""
    txtLastDate.Enabled = False
    lblTo.Enabled = False
    txtIncrDate.Enabled = True
    cmdHistory.Enabled = False
  End If
End Sub
Private Sub optIncrDate_Click()
  optEmp_Click
End Sub
Private Sub optJoinDate_Click()
  optEmp_Click
End Sub
Private Sub txtFirstDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtFirstDate_LostFocus()
  txtFirstDate.Text = FormatDate(txtFirstDate)
End Sub
Private Sub txtIncrDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtIncrDate_LostFocus()
  txtIncrDate.Text = FormatDate(txtIncrDate)
End Sub
Private Sub txtLastDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtLastDate_LostFocus()
  txtLastDate.Text = FormatDate(txtLastDate)
End Sub

