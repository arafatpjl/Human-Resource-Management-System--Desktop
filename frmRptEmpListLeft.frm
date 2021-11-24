VERSION 5.00
Begin VB.Form frmRptEmpListLeft 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5505
   ClientLeft      =   2970
   ClientTop       =   2505
   ClientWidth     =   4920
   ControlBox      =   0   'False
   Icon            =   "frmRptEmpListLeft.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   4920
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Height          =   615
      Left            =   90
      TabIndex        =   9
      Top             =   1050
      Width           =   4695
      Begin VB.OptionButton OptMLeave 
         Caption         =   "Maternity Leave"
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
         Left            =   360
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.OptionButton OptLeft 
         Caption         =   "Finally Left"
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
         Left            =   2520
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Frame Frame2 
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
      Height          =   615
      Left            =   90
      TabIndex        =   16
      Top             =   1545
      Width           =   4695
      Begin VB.OptionButton optAll 
         Caption         =   "All"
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
         Left            =   2520
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optDetails 
         Caption         =   "Department Wise"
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
         Left            =   360
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1935
      End
   End
   Begin VB.ComboBox cboMonthName 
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
      Height          =   315
      Left            =   1770
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "Select Name of Month"
      Top             =   2490
      Width           =   2775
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
      Height          =   415
      Left            =   2850
      TabIndex        =   3
      Top             =   4770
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
      Height          =   415
      Left            =   1770
      TabIndex        =   4
      Top             =   4770
      Width           =   975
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
      Height          =   315
      Left            =   1770
      Sorted          =   -1  'True
      TabIndex        =   1
      Top             =   2970
      Width           =   2775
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
      Height          =   315
      Left            =   1770
      Sorted          =   -1  'True
      TabIndex        =   2
      Top             =   3450
      Width           =   2775
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   19
      Top             =   4560
      Width           =   4935
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Left Employee List"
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
      Left            =   60
      TabIndex        =   18
      Top             =   240
      Width           =   3015
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   4935
   End
   Begin VB.Shape Shape2 
      Height          =   1815
      Left            =   240
      Top             =   2400
      Width           =   4455
   End
   Begin VB.Shape Shape1 
      Height          =   2055
      Left            =   120
      Top             =   2280
      Width           =   4695
   End
   Begin VB.Label Label29 
      Caption         =   "Month"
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
      TabIndex        =   15
      Top             =   2490
      Width           =   855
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
      Left            =   1530
      TabIndex        =   14
      Top             =   2490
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
      Left            =   1530
      TabIndex        =   13
      Top             =   2970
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
      Left            =   360
      TabIndex        =   12
      Top             =   2970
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
      Left            =   360
      TabIndex        =   11
      Top             =   3450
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
      Left            =   1530
      TabIndex        =   10
      Top             =   3450
      Width           =   255
   End
End
Attribute VB_Name = "frmRptEmpListLeft"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboDept_KeyPress(KeyAscii As Integer)
  KeyAscii = 0
End Sub
Private Sub cboSubDept_KeyPress(KeyAscii As Integer)
  KeyAscii = 0
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()

If Len(cboMonthName) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If optDetails.Value = True And Len(cboDept) = 0 Then
  MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

StrRecord = "SELECT Name FROM Temp_Emp_Information;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

MainConn.BeginTrans

If OptMLeave.Value = True Then
  
  If OptAll.Value = True Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year,NetPay)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK" _
          & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
          & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
          & " AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Employee_Information.MLeave)=1)) GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
          & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK,Salary_And_Wages.ComID;"

''    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,TotalEmp,ComName,Address)" _
''          & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department,Employee_Information.Section," _
''          & " Count(Employee_Information.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address FROM Employee_Information INNER JOIN Company_Information" _
''          & " ON Employee_Information.ComID = Company_Information.ID WHERE (((Employee_Information.ComID)=" & CompanyID & ") AND ((Employee_Information.MLeave)=1) AND ((Employee_Information.MLeft)=0))" _
''          & " GROUP BY Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department,Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.ComID;"
  Else
    If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year,NetPay)" _
            & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
            & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK" _
            & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
            & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "')" _
            & " AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Employee_Information.MLeave)=1))" _
            & " GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District," _
            & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK,Salary_And_Wages.ComID;"
    Else
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year,NetPay)" _
            & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
            & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK" _
            & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
            & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
            & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Employee_Information.MLeave)=1)) GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name," _
            & " Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address," _
            & " Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK,Salary_And_Wages.ComID;"
    End If
  End If

ElseIf optleft.Value = True Then

  If OptAll.Value = True Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year,NetPay)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK" _
          & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
          & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
          & " AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Employee_Information.MLeft)=1)) GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
          & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK,Salary_And_Wages.ComID;"

  Else
    If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year,NetPay)" _
            & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
            & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK" _
            & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
            & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "')" _
            & " AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Employee_Information.MLeft)=1))" _
            & " GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District," _
            & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK,Salary_And_Wages.ComID;"
    Else
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year,NetPay)" _
            & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
            & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK" _
            & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
            & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
            & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Employee_Information.MLeft)=1)) GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name," _
            & " Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address," _
            & " Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.NetPayTK,Salary_And_Wages.ComID;"
    End If
  End If

End If

MainComm.Execute

''If boJRMgt = False Then
''  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Information WHERE Left(EmpCode,2)='JR';"
''  MainComm.Execute
''End If

If OptMLeave.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Information SET District='';"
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
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    
    
    

If OptMLeave.Value = True Then
Set Report = Appl.OpenReport(ReportPath & "employee list of mleave.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "employee list of mleave.rpt"
Else
Set Report = Appl.OpenReport(ReportPath & "employee list of mleft1.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "employee list of mleft1.rpt"
End If
'CrystalReport1.PrintReport

'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Information;"
MainComm.Execute

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Monthly List of Left/M Leave Employee"
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  DeptName cboDept
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptEmployeeList = Nothing
End Sub
