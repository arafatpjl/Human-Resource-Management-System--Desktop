VERSION 5.00
Begin VB.Form frmRptEmployeeList 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4251
   ClientLeft      =   2964
   ClientTop       =   2509
   ClientWidth     =   5187
   ControlBox      =   0   'False
   Icon            =   "frmRptEmployeeList.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4251
   ScaleWidth      =   5187
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboMonthName 
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2160
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "Select Name of Month"
      Top             =   1920
      Width           =   2775
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   615
      Left            =   2160
      TabIndex        =   5
      Top             =   1080
      Width           =   2775
      Begin VB.OptionButton OptDetail 
         Caption         =   "Detail"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   240
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton OptSummary 
         Caption         =   "Summary"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   1440
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Generate &Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   3240
      TabIndex        =   3
      Top             =   3600
      Width           =   1695
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00C0C000&
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   2160
      TabIndex        =   4
      Top             =   3600
      Width           =   975
   End
   Begin VB.ComboBox cboDept 
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2160
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2400
      Width           =   2775
   End
   Begin VB.ComboBox cboSubDept 
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2160
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2880
      Width           =   2775
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   16
      Top             =   3360
      Width           =   5295
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Designation Wise List"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   255
      TabIndex        =   15
      Top             =   240
      Width           =   3225
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   5295
   End
   Begin VB.Label Label29 
      Caption         =   "Name of Month"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   360
      TabIndex        =   13
      Top             =   1920
      Width           =   1335
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   0
      Left            =   1920
      TabIndex        =   12
      Top             =   1920
      Width           =   255
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   1
      Left            =   1920
      TabIndex        =   11
      Top             =   2400
      Width           =   255
   End
   Begin VB.Label lblDept 
      Caption         =   "Department"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   360
      TabIndex        =   10
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Label lblSubDept 
      Caption         =   "Sub Department"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   360
      TabIndex        =   9
      Top             =   2880
      Width           =   1455
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   0
      Left            =   1920
      TabIndex        =   8
      Top             =   2880
      Width           =   255
   End
End
Attribute VB_Name = "frmRptEmployeeList"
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
Private Sub cmdPrint_Click()

If cboMonthName.Text = "" Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If OptDetail.Value = True And cboDept.Text = "" Then
  MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
'Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Information;"
MainComm.Execute

If OptDetail.Value = True Then

  If cboDept.Text <> "" And cboSubDept.Text <> "" Then

    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
          & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
          & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE Salary_And_Wages.DeptName='" & cboDept.Text & "'AND Salary_And_Wages.SubDeptName='" & cboSubDept.Text & "'" _
          & " AND Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Salary_And_Wages.Year='" & PeriodYear & "'AND Salary_And_Wages.ComID=" & CompanyID & " AND Salary_And_Wages.HeldUp=0" _
          & " GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District," _
          & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"
  Else

    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
          & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
          & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE Salary_And_Wages.DeptName='" & cboDept.Text & "'AND Salary_And_Wages.Month='" & cboMonthName.Text & "'" _
          & " AND Salary_And_Wages.Year='" & PeriodYear & "'AND Salary_And_Wages.ComID=" & CompanyID & " AND Salary_And_Wages.HeldUp=0 GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name," _
          & " Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address," _
          & " Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"

  End If

Else

  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(Designation,Department,Section,TotalEmp,ComName,Address,Month,Year)" _
          & " SELECT Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode)AS TotalEmp," _
          & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year FROM (Employee_Information INNER JOIN Salary_And_Wages" _
          & " ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)) INNER JOIN Company_Information" _
          & " ON Salary_And_Wages.ComID = Company_Information.ID WHERE Salary_And_Wages.ComID=" & CompanyID & " AND Salary_And_Wages.Month='" & cboMonthName.Text & "'" _
          & " AND Salary_And_Wages.Year='" & PeriodYear & "'AND Salary_And_Wages.HeldUp=0 GROUP BY Employee_Information.Designation,Salary_And_Wages.DeptName," _
          & " Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year;"
End If
MainComm.Execute

''MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,TotalEmp,ComName,Address)" _
''      & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department,Employee_Information.Section," _
''      & " Count(Employee_Information.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address FROM Employee_Information INNER JOIN Company_Information" _
''      & " ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & " AND Employee_Information.WStatus='S' GROUP BY Employee_Information.EmployeeCode," _
''      & " Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department,Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.ComID;"
''MainComm.Execute

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
If OptDetail.Value = True Then
Set Report = Appl.OpenReport(ReportPath & "employee list detail.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "employee list detail.rpt"
Else
Set Report = Appl.OpenReport(ReportPath & "employee list summary.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "employee list summary.rpt"
End If

'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
    
'CrystalReport1.PrintReport

Screen.MousePointer = vbDefault

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Information;"
MainComm.Execute

End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Designation wise Employee List"
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  DeptName cboDept
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptEmployeeList = Nothing
End Sub

