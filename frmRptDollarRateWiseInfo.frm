VERSION 5.00
Begin VB.Form frmRptDollarRateWiseInfo 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5055
   ClientLeft      =   2970
   ClientTop       =   2505
   ClientWidth     =   5190
   ControlBox      =   0   'False
   Icon            =   "frmRptDollarRateWiseInfo.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5055
   ScaleWidth      =   5190
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   2175
      Left            =   120
      TabIndex        =   8
      Top             =   1800
      Width           =   4935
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
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1200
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
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   720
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
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   11
         ToolTipText     =   "Select Name of Month"
         Top             =   240
         Width           =   2775
      End
      Begin VB.TextBox txtFrom 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Left            =   1920
         MaxLength       =   12
         TabIndex        =   10
         ToolTipText     =   "Type Employee Code"
         Top             =   1680
         Width           =   1095
      End
      Begin VB.TextBox txtTo 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Left            =   3600
         MaxLength       =   12
         TabIndex        =   9
         ToolTipText     =   "Type Employee Code"
         Top             =   1680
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
         Index           =   0
         Left            =   1680
         TabIndex        =   22
         Top             =   1200
         Width           =   255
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   1200
         Width           =   1455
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
         Left            =   120
         TabIndex        =   20
         Top             =   720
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
         Left            =   1680
         TabIndex        =   19
         Top             =   720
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
         Left            =   1680
         TabIndex        =   18
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label29 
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
         TabIndex        =   17
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label9 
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
         Height          =   255
         Left            =   3120
         TabIndex        =   16
         Top             =   1680
         Width           =   375
      End
      Begin VB.Label lblFrom1 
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
         Left            =   1680
         TabIndex        =   15
         Top             =   1680
         Width           =   255
      End
      Begin VB.Label Label1 
         Caption         =   "From Dollar Rate"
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
         Top             =   1680
         Width           =   1455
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
      TabIndex        =   2
      Top             =   1080
      Width           =   4935
      Begin VB.OptionButton OptDetail 
         Caption         =   "Detail"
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
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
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
         TabIndex        =   3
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   3360
      TabIndex        =   0
      Top             =   4200
      Width           =   1575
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
      Left            =   2160
      TabIndex        =   1
      Top             =   4200
      Width           =   1095
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   7
      Top             =   4080
      Width           =   5295
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Dollar Rate Wise List"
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
      Left            =   225
      TabIndex        =   6
      Top             =   240
      Width           =   3105
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   5295
   End
End
Attribute VB_Name = "frmRptDollarRateWiseInfo"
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

If Len(cboMonthName) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If OptDetail.Value = True And Len(cboDept) = 0 Then
  MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If Len(txtFrom) = 0 Then
  MsgBox "Type From Dollar Rate", vbInformation, cnstMsgInfo
  txtFrom.SetFocus
  Exit Sub
End If
If Len(txtTo) = 0 Then
  MsgBox "Type To Dollar Rate", vbInformation, cnstMsgInfo
  txtTo.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

StrRecord = "SELECT DollarRate FROM Temp_Emp_Information;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

MainConn.BeginTrans

If OptDetail.Value = True Then

  If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
        
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,DollarRate,Department,Section,District,TotalEmp,ComName,Address,Month,Year)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.GrossPayD,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
          & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
          & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE (((Salary_And_Wages.GrossPayD) BETWEEN " & txtFrom.Text & " AND " & txtTo.Text & ")" _
          & " AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
          & " AND ((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.HeldUp)=0)) GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.GrossPayD," _
          & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"

  Else
    
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,DollarRate,Department,Section,District,TotalEmp,ComName,Address,Month,Year)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.GrossPayD,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Employee_Information.District,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
          & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode))" _
          & " INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID WHERE Salary_And_Wages.GrossPayD BETWEEN " & txtFrom.Text & " AND " & txtTo.Text & "" _
          & " AND Salary_And_Wages.DeptName='" & cboDept.Text & "'AND Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Salary_And_Wages.Year='" & PeriodYear & "'AND Salary_And_Wages.ComID=" & CompanyID & "" _
          & " AND Salary_And_Wages.HeldUp=0 GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_Wages.GrossPayD,Salary_And_Wages.DeptName," _
          & " Salary_And_Wages.SubDeptName,Employee_Information.District,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"
          
  End If

Else
  
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(DollarRate,Department,Section,TotalEmp,ComName,Address,Month,Year)" _
          & " SELECT Salary_And_Wages.GrossPayD,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode)AS TotalEmp," _
          & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year FROM Salary_And_Wages INNER JOIN Company_Information" _
          & " ON Salary_And_Wages.ComID = Company_Information.ID WHERE Salary_And_Wages.GrossPayD BETWEEN " & txtFrom.Text & " AND " & txtTo.Text & "" _
          & " AND Salary_And_Wages.ComID=" & CompanyID & " AND Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Salary_And_Wages.Year='" & PeriodYear & "'AND Salary_And_Wages.HeldUp=0" _
          & " GROUP BY Salary_And_Wages.GrossPayD,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year;"
End If

MainComm.Execute

If boJRMgt = False Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Information WHERE Left(EmpCode,2)='JR';"
  MainComm.Execute
End If

StrRecord = "SELECT DollarRate FROM Temp_Emp_Information GROUP BY DollarRate;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Information SET DollarRate=" & Fix(r![DollarRate]) & " WHERE (DollarRate=" & r![DollarRate] & ");"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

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
Set Report = Appl.OpenReport(ReportPath & "\DollarWise list detail.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "DollarWise list detail.rpt"
Else
Set Report = Appl.OpenReport(ReportPath & "\DollarWise list summary.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "DollarWise list summary.rpt"
End If
'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'CrystalReport1.PrintReport

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Information;"
MainComm.Execute

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Dollar Rate wise Employee List"
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  DeptName cboDept
'  prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptDollarRateWiseInfo = Nothing
End Sub

