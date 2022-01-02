VERSION 5.00
Begin VB.Form frmRptTransAvailerList 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4650
   ClientLeft      =   2970
   ClientTop       =   2505
   ClientWidth     =   5385
   ControlBox      =   0   'False
   Icon            =   "frmRptTransAvailerList.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4650
   ScaleWidth      =   5385
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1935
      Left            =   240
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
         TabIndex        =   11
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
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   10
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
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   9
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
         Left            =   1680
         TabIndex        =   17
         Top             =   1320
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
         TabIndex        =   16
         Top             =   1320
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
         TabIndex        =   15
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
         Left            =   1680
         TabIndex        =   14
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
         Left            =   1680
         TabIndex        =   13
         Top             =   360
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
         TabIndex        =   12
         Top             =   360
         Width           =   1335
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
      Left            =   240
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
         Left            =   1440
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
      Left            =   3240
      TabIndex        =   0
      Top             =   4020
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
      Left            =   2160
      TabIndex        =   1
      Top             =   4020
      Width           =   975
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   825
      Left            =   0
      TabIndex        =   7
      Top             =   3840
      Width           =   5415
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Transport Availer Report"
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
      Left            =   120
      TabIndex        =   6
      Top             =   240
      Width           =   3675
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   5415
   End
End
Attribute VB_Name = "frmRptTransAvailerList"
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

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

If OptDetail.Value = True Then
  If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,NetPay,TotalEmp,ComName,Address,Month,Year)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.BusStop,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Salary_And_Wages.TransPay,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month," _
          & " Salary_And_Wages.Year FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
          & " AND (Employee_Information.ComID = Salary_And_Wages.ComID)) INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID" _
          & " Where (((Salary_And_Wages.ComID) = " & CompanyID & ") And ((Salary_And_Wages.HeldUp) = 0)) GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name," _
          & " Employee_Information.BusStop,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Salary_And_Wages.TransPay,Company_Information.Name,Company_Information.Address," _
          & " Salary_And_Wages.Month,Salary_And_Wages.Year HAVING (((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "')" _
          & " AND ((Salary_And_Wages.TransPay)=0) AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "'));"
  Else
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(EmpCode,Name,Designation,Department,Section,NetPay,TotalEmp,ComName,Address,Month,Year)" _
          & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.BusStop,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
          & " Salary_And_Wages.TransPay,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month," _
          & " Salary_And_Wages.Year FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
          & " AND (Employee_Information.ComID = Salary_And_Wages.ComID)) INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID" _
          & " Where (((Salary_And_Wages.ComID) = " & CompanyID & ") And ((Salary_And_Wages.HeldUp) = 0)) GROUP BY Salary_And_Wages.EmployeeCode,Employee_Information.Name," _
          & " Employee_Information.BusStop,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Salary_And_Wages.TransPay,Company_Information.Name,Company_Information.Address," _
          & " Salary_And_Wages.Month,Salary_And_Wages.Year HAVING (((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.TransPay)=0)" _
          & " AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "'));"
  End If
  MainComm.Execute

Else
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Information(Designation,Department,Section,TotalEmp,NetPay,ComName,Address,Month,Year) SELECT Employee_Information.BusStop," _
        & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Sum(Salary_And_Wages.TransPay) AS TTransPay," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year FROM (Employee_Information INNER JOIN Salary_And_Wages" _
        & " ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages.ComID)) INNER JOIN Company_Information" _
        & " ON Salary_And_Wages.ComID = Company_Information.ID Where (((Salary_And_Wages.ComID) = " & CompanyID & ") And ((Salary_And_Wages.HeldUp) = 0))" _
        & " GROUP BY Employee_Information.BusStop,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month," _
        & " Salary_And_Wages.Year HAVING (((Sum(Salary_And_Wages.TransPay))=0) AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "'));"
  MainComm.Execute

  StrRecord = "SELECT Employee_Information.BusStop,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp FROM Employee_Information" _
            & " INNER JOIN Salary_And_Wages ON Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode AND Employee_Information.ComID = Salary_And_Wages.ComID" _
            & " Where (((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.TransPay)=0)" _
            & " AND ((Salary_And_Wages.ComID) = " & CompanyID & ") AND ((Salary_And_Wages.HeldUp) = 0)) GROUP BY Employee_Information.BusStop,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Information SET DollarRate=" & r![TotalEmp] & " WHERE ((Designation='" & r![BusStop] & "') AND (Department='" & r![DeptName] & "') AND (Section='" & r![SubDeptName] & "'));"
      MainComm.Execute
      r.MoveNext
    Loop
  End If
  r.Close
End If

If boJRMgt = False Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Information WHERE Left(EmpCode,2)='JR';"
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
    
If OptDetail.Value = True Then
Set Report = Appl.OpenReport(ReportPath & "trans avail list detail.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "trans avail list detail.rpt"
Else
Set Report = Appl.OpenReport(ReportPath & "\trans avail list summary.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "trans avail list summary.rpt"
End If

'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
'CrystalReport1.PrintReport
'
Screen.MousePointer = vbDefault
Set r = Nothing

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Information;"
MainComm.Execute

End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Transport Availer List"
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
  DeptName cboDept
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptTransAvailerList = Nothing
End Sub
