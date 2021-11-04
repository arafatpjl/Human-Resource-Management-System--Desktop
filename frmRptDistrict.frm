VERSION 5.00
Begin VB.Form frmRptDistrict 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4605
   ClientLeft      =   3195
   ClientTop       =   2805
   ClientWidth     =   4980
   ControlBox      =   0   'False
   Icon            =   "frmRptDistrict.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4605
   ScaleWidth      =   4980
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1815
      Left            =   120
      TabIndex        =   8
      Top             =   1800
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
         Left            =   1560
         Sorted          =   -1  'True
         TabIndex        =   11
         Top             =   1320
         Width           =   2895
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
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   10
         ToolTipText     =   "Select Name of Month"
         Top             =   360
         Width           =   2895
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
         Left            =   1560
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   840
         Width           =   2895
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
         Index           =   1
         Left            =   1200
         TabIndex        =   17
         Top             =   1320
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
         Left            =   1200
         TabIndex        =   16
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
         Index           =   5
         Left            =   1200
         TabIndex        =   15
         Top             =   360
         Width           =   255
      End
      Begin VB.Label Label1 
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
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   1320
         Width           =   1095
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
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   615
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
         Left            =   120
         TabIndex        =   12
         Top             =   840
         Width           =   1095
      End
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
      Top             =   3960
      Width           =   1095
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
      Left            =   3000
      TabIndex        =   0
      Top             =   3960
      Width           =   1695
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
      TabIndex        =   4
      Top             =   1080
      Width           =   4695
      Begin VB.OptionButton OptDept 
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
         Left            =   1440
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   240
         Width           =   1815
      End
      Begin VB.OptionButton OptAll 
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
         Left            =   120
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   615
      End
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   7
      Top             =   3720
      Width           =   5175
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "District Wise List"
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
      Left            =   -60
      TabIndex        =   6
      Top             =   240
      Width           =   3075
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   5175
   End
End
Attribute VB_Name = "frmRptDistrict"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboSubDept_KeyPress(KeyAscii As Integer)
  KeyAscii = 0
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()

If Len(cboMonthName) = 0 Then
  MsgBox "Type Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If Optdept.Value = True And Len(cboDept) = 0 Then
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

StrRecord = "SELECT District FROM Temp_District_Information;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

MainConn.BeginTrans

If optAll.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_District_Information(District,Department,Section,TotalEmp,ComName,Address,Month,Year)" _
        & " SELECT Employee_Information.District,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
        & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID)" _
        & " AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)) INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID" _
        & " WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
        & " AND ((Salary_And_Wages.HeldUp)=0) AND ((Salary_And_Wages.ComID)=" & CompanyID & ")) GROUP BY Employee_Information.District,Salary_And_Wages.DeptName," _
        & " Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"

ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_District_Information(District,Department,EmpCode,Name,Section,ComName,Address,Month,Year)" _
        & " SELECT Employee_Information.District,Salary_And_Wages.DeptName,Salary_And_Wages.EmployeeCode,Employee_Information.Name,Salary_And_Wages.SubDeptName," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year FROM (Employee_Information INNER JOIN Salary_And_Wages" _
        & " ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)) INNER JOIN Company_Information" _
        & " ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "')" _
        & " AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp)=0)" _
        & " AND ((Salary_And_Wages.ComID)=" & CompanyID & ")) GROUP BY Employee_Information.District,Salary_And_Wages.DeptName,Salary_And_Wages.EmployeeCode,Employee_Information.Name," _
        & " Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"
Else
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_District_Information(District,Department,Section,TotalEmp,ComName,Address,Month,Year)" _
        & " SELECT Employee_Information.District,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
        & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID)" _
        & " AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)) INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID" _
        & " WHERE (((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
        & " AND ((Salary_And_Wages.HeldUp)=0) AND ((Salary_And_Wages.ComID)=" & CompanyID & ")) GROUP BY Employee_Information.District,Salary_And_Wages.DeptName," _
        & " Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"
End If
MainComm.Execute

If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
  StrRecord = "SELECT District,Count(EmpCode) AS TotalEmp FROM Temp_District_Information GROUP BY District;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_District_Information SET TotalEmp=" & r![TotalEmp] & " WHERE District='" & r![District] & "';"
      MainComm.Execute
      r.MoveNext
    Loop
  End If
  r.Close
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
If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
Set Report = Appl.OpenReport(ReportPath & "\district information.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "district information.rpt"
Else
Set Report = Appl.OpenReport(ReportPath & "\district information all.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "district information all.rpt"
End If
'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'CrystalReport1.PrintReport

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_District_Information;"
MainComm.Execute

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - District wise Employee List"
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  DeptName cboDept
'  prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptDistrict = Nothing
End Sub

