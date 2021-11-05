VERSION 5.00
Begin VB.Form frmRptEmpAbsentList 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5025
   ClientLeft      =   2970
   ClientTop       =   2505
   ClientWidth     =   4995
   ControlBox      =   0   'False
   Icon            =   "frmRptEmpAbsentList.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5025
   ScaleWidth      =   4995
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   1935
      Left            =   120
      TabIndex        =   11
      Top             =   2160
      Width           =   4695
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
         Left            =   1680
         Sorted          =   -1  'True
         TabIndex        =   14
         Top             =   1320
         Width           =   2775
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
         Left            =   1680
         Sorted          =   -1  'True
         TabIndex        =   13
         Top             =   840
         Width           =   2775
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
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   12
         ToolTipText     =   "Select Name of Month"
         Top             =   360
         Width           =   2775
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
         Left            =   1440
         TabIndex        =   20
         Top             =   1320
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
         Left            =   240
         TabIndex        =   19
         Top             =   1320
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
         Left            =   240
         TabIndex        =   18
         Top             =   840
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
         Left            =   1440
         TabIndex        =   17
         Top             =   840
         Width           =   255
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
         Left            =   1440
         TabIndex        =   16
         Top             =   360
         Width           =   255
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
         Left            =   240
         TabIndex        =   15
         Top             =   360
         Width           =   855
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
      Height          =   615
      Left            =   120
      TabIndex        =   6
      Top             =   960
      Width           =   4695
      Begin VB.OptionButton OptAbsent 
         Caption         =   "Absent List"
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
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.OptionButton OptPresent 
         Caption         =   "Present List"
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
         TabIndex        =   3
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
      Left            =   120
      TabIndex        =   7
      Top             =   1455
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
         TabIndex        =   5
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
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1935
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
      Height          =   415
      Left            =   2880
      TabIndex        =   0
      Top             =   4320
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
      Left            =   1800
      TabIndex        =   1
      Top             =   4320
      Width           =   975
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   855
      Left            =   0
      TabIndex        =   10
      Top             =   4200
      Width           =   5295
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Monthly Absent\Present List"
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
      Left            =   75
      TabIndex        =   9
      Top             =   240
      Width           =   4425
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   855
      Left            =   -120
      TabIndex        =   8
      Top             =   0
      Width           =   5295
   End
End
Attribute VB_Name = "frmRptEmpAbsentList"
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

Dim intTTLPresent As Integer
Dim intTTLAbsent As Integer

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
'Screen.MousePointer = vbHourglass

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

If optAbsent.Value = True Then
  
  If optAll.Value = True Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year)" _
          & " SELECT Emp_Absent_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Emp_Absent_Entry.DeptName,Emp_Absent_Entry.SubDeptName," _
          & " Employee_Information.District,Count(Emp_Absent_Entry.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Emp_Absent_Entry.Month,Emp_Absent_Entry.Year" _
          & " FROM (Employee_Information INNER JOIN Emp_Absent_Entry ON (Employee_Information.ComID = Emp_Absent_Entry.ComID) AND (Employee_Information.EmployeeCode = Emp_Absent_Entry.EmployeeCode))" _
          & " INNER JOIN Company_Information ON Emp_Absent_Entry.ComID = Company_Information.ID WHERE (((Emp_Absent_Entry.Month)='" & cboMonthName.Text & "') AND ((Emp_Absent_Entry.Year)='" & PeriodYear & "')" _
          & " AND ((Emp_Absent_Entry.ComID)=" & CompanyID & ") AND ((Emp_Absent_Entry.Absent)=1)) GROUP BY Emp_Absent_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
          & " Emp_Absent_Entry.DeptName,Emp_Absent_Entry.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address,Emp_Absent_Entry.Month,Emp_Absent_Entry.Year,Emp_Absent_Entry.ComID;"
  Else
    If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year)" _
            & " SELECT Emp_Absent_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Emp_Absent_Entry.DeptName,Emp_Absent_Entry.SubDeptName," _
            & " Employee_Information.District,Count(Emp_Absent_Entry.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Emp_Absent_Entry.Month,Emp_Absent_Entry.Year" _
            & " FROM (Employee_Information INNER JOIN Emp_Absent_Entry ON (Employee_Information.ComID = Emp_Absent_Entry.ComID) AND (Employee_Information.EmployeeCode = Emp_Absent_Entry.EmployeeCode))" _
            & " INNER JOIN Company_Information ON Emp_Absent_Entry.ComID = Company_Information.ID WHERE (((Emp_Absent_Entry.DeptName)='" & cboDept.Text & "') AND ((Emp_Absent_Entry.SubDeptName)='" & cboSubDept.Text & "')" _
            & " AND ((Emp_Absent_Entry.Month)='" & cboMonthName.Text & "') AND ((Emp_Absent_Entry.Year)='" & PeriodYear & "') AND ((Emp_Absent_Entry.ComID)=" & CompanyID & ") AND ((Emp_Absent_Entry.Absent)=1))" _
            & " GROUP BY Emp_Absent_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Emp_Absent_Entry.DeptName,Emp_Absent_Entry.SubDeptName,Employee_Information.District," _
            & " Company_Information.Name,Company_Information.Address,Emp_Absent_Entry.Month,Emp_Absent_Entry.Year,Emp_Absent_Entry.ComID;"
    Else
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year)" _
            & " SELECT Emp_Absent_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Emp_Absent_Entry.DeptName,Emp_Absent_Entry.SubDeptName," _
            & " Employee_Information.District,Count(Emp_Absent_Entry.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Emp_Absent_Entry.Month,Emp_Absent_Entry.Year" _
            & " FROM (Employee_Information INNER JOIN Emp_Absent_Entry ON (Employee_Information.ComID = Emp_Absent_Entry.ComID) AND (Employee_Information.EmployeeCode = Emp_Absent_Entry.EmployeeCode))" _
            & " INNER JOIN Company_Information ON Emp_Absent_Entry.ComID = Company_Information.ID WHERE (((Emp_Absent_Entry.DeptName)='" & cboDept.Text & "') AND ((Emp_Absent_Entry.Month)='" & cboMonthName.Text & "')" _
            & " AND ((Emp_Absent_Entry.Year)='" & PeriodYear & "') AND ((Emp_Absent_Entry.ComID)=" & CompanyID & ") AND ((Emp_Absent_Entry.Absent)=1)) GROUP BY Emp_Absent_Entry.EmployeeCode,Employee_Information.Name," _
            & " Employee_Information.Designation,Emp_Absent_Entry.DeptName,Emp_Absent_Entry.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address,Emp_Absent_Entry.Month,Emp_Absent_Entry.Year,Emp_Absent_Entry.ComID;"
    End If
  End If

ElseIf optPresent.Value = True Then
  If optAll.Value = True Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
          & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
          & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
          & " AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.HeldUp)=0)) GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
          & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"
  Else
    If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year)" _
            & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
            & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
            & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
            & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "')" _
            & " AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.HeldUp)=0))" _
            & " GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District," _
            & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"
    Else
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,District,TotalEmp,ComName,Address,Month,Year)" _
            & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
            & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
            & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
            & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
            & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.HeldUp)=0)) GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name," _
            & " Employee_Information.Designation,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"
    End If
  End If

End If

MainComm.Execute

'---------------- Total Present Employee and Total Absent Employee ---------------------'
  
If optAll.Value = True Then
  StrRecord = "SELECT Count(Salary_And_Wages.EmployeeCode) AS TotalPresent FROM Company_Information INNER JOIN Salary_And_Wages ON Company_Information.ID = Salary_And_Wages.ComID" _
              & " WHERE Salary_And_Wages.Year='" & PeriodYear & "'AND Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Salary_And_Wages.HeldUp=0 AND Salary_And_Wages.ComID=" & CompanyID & ";"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then intTTLPresent = r![TotalPresent]
  r.Close
  
  StrRecord = "SELECT Count(Emp_Absent_Entry.EmployeeCode) AS TotalAbsent FROM Company_Information INNER JOIN Emp_Absent_Entry ON Company_Information.ID = Emp_Absent_Entry.ComID" _
              & " WHERE Emp_Absent_Entry.Year='" & PeriodYear & "'AND Emp_Absent_Entry.Month='" & cboMonthName.Text & "'AND Emp_Absent_Entry.Absent=1 AND Emp_Absent_Entry.ComID=" & CompanyID & ";"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then intTTLAbsent = r![TotalAbsent]
  r.Close
Else
  If cboDept.Text <> "" And cboSubDept.Text = "" Then
    StrRecord = "SELECT Count(Salary_And_Wages.EmployeeCode) AS TotalPresent FROM Company_Information INNER JOIN Salary_And_Wages ON Company_Information.ID = Salary_And_Wages.ComID" _
              & " WHERE Salary_And_Wages.Year='" & PeriodYear & "'AND Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Salary_And_Wages.DeptName='" & cboDept.Text & "'" _
              & " AND Salary_And_Wages.HeldUp=0 AND Salary_And_Wages.ComID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then intTTLPresent = r![TotalPresent]
    r.Close
  
    StrRecord = "SELECT Count(Emp_Absent_Entry.EmployeeCode) AS TotalAbsent FROM Company_Information INNER JOIN Emp_Absent_Entry ON Company_Information.ID = Emp_Absent_Entry.ComID" _
              & " WHERE Emp_Absent_Entry.Year='" & PeriodYear & "'AND Emp_Absent_Entry.Month='" & cboMonthName.Text & "'AND Emp_Absent_Entry.DeptName='" & cboDept.Text & "'" _
              & " AND Emp_Absent_Entry.Absent=1 AND Emp_Absent_Entry.ComID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then intTTLAbsent = r![TotalAbsent]
    r.Close
  Else 'If cboDept.Text <> "" And cboSubDept.Text <> "" Then
    StrRecord = "SELECT Count(Salary_And_Wages.EmployeeCode) AS TotalPresent FROM Company_Information INNER JOIN Salary_And_Wages ON Company_Information.ID = Salary_And_Wages.ComID" _
              & " WHERE Salary_And_Wages.Year='" & PeriodYear & "'AND Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Salary_And_Wages.DeptName='" & cboDept.Text & "'" _
              & " AND Salary_And_Wages.SubDeptName='" & cboSubDept.Text & "'AND Salary_And_Wages.HeldUp=0 AND Salary_And_Wages.ComID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then intTTLPresent = r![TotalPresent]
    r.Close
    
    StrRecord = "SELECT Count(Emp_Absent_Entry.EmployeeCode) AS TotalAbsent FROM Company_Information INNER JOIN Emp_Absent_Entry ON Company_Information.ID = Emp_Absent_Entry.ComID" _
              & " WHERE Emp_Absent_Entry.Year='" & PeriodYear & "'AND Emp_Absent_Entry.Month='" & cboMonthName.Text & "'AND Emp_Absent_Entry.DeptName='" & cboDept.Text & "'" _
              & " AND Emp_Absent_Entry.SubDeptName='" & cboSubDept.Text & "'AND Emp_Absent_Entry.Absent=1 AND Emp_Absent_Entry.ComID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then intTTLAbsent = r![TotalAbsent]
    r.Close
  End If
End If

StrRecord = "SELECT Name FROM Temp_Emp_Information;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Information SET NetPay=" & intTTLPresent & ",DollarRate=" & intTTLAbsent & ";"
Else
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(NetPay,DollarRate)VALUES(" & intTTLPresent & "," & intTTLAbsent & ");"
End If
r.Close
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
'-----Dim Appl As New CRAXDRT.Application
'-----Dim Report As New CRAXDRT.Report
    
If optAbsent.Value = True Then
Set Report = Appl.OpenReport(ReportPath & "\employee list of absent.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "employee list of absent.rpt"
Else
Set Report = Appl.OpenReport(ReportPath & "\employee list of present.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "employee list of present.rpt"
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
  MDIfrmMain.lblCaption.Caption = "Report - Employee Present/Absent List"
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  DeptName cboDept
'  prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptEmpAbsentList = Nothing
End Sub
