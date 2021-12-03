VERSION 5.00
Begin VB.Form frmRptIncrSheet 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4515
   ClientLeft      =   2655
   ClientTop       =   2895
   ClientWidth     =   6090
   ControlBox      =   0   'False
   Icon            =   "frmRptIncrSheet.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4515
   ScaleWidth      =   6090
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2415
      Left            =   240
      TabIndex        =   5
      Top             =   1080
      Width           =   5655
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
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1200
         Width           =   3495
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
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   720
         Width           =   3495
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
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   9
         ToolTipText     =   "Select Name of Month"
         Top             =   240
         Width           =   3495
      End
      Begin VB.TextBox txtLastDate 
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
         Left            =   4080
         TabIndex        =   8
         Top             =   1680
         Width           =   1455
      End
      Begin VB.TextBox txtFirstDate 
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
         Left            =   2040
         TabIndex        =   7
         Top             =   1680
         Width           =   1455
      End
      Begin VB.CheckBox chkDesig 
         Caption         =   "Show grouping in Designation wise"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   225
         Left            =   2040
         TabIndex        =   6
         Top             =   2130
         Width           =   3495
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
         TabIndex        =   20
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
         Height          =   255
         Left            =   120
         TabIndex        =   19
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
         Height          =   255
         Left            =   120
         TabIndex        =   18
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
         Left            =   1800
         TabIndex        =   17
         Top             =   240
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
         Left            =   1800
         TabIndex        =   16
         Top             =   720
         Width           =   255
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
         Left            =   120
         TabIndex        =   15
         Top             =   240
         Width           =   1695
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
         Left            =   1800
         TabIndex        =   14
         Top             =   1680
         Width           =   255
      End
      Begin VB.Label Label4 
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   1680
         Width           =   1575
      End
      Begin VB.Label Label1 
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
         Left            =   3600
         TabIndex        =   12
         Top             =   1680
         Width           =   375
      End
   End
   Begin VB.CommandButton cmdSave 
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
      Left            =   4020
      TabIndex        =   0
      Top             =   3810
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
      Height          =   415
      Left            =   2340
      TabIndex        =   1
      Top             =   3810
      Width           =   1575
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   4
      Top             =   3600
      Width           =   6255
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Increment Report"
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
      Left            =   360
      TabIndex        =   3
      Top             =   240
      Width           =   2565
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   6255
   End
End
Attribute VB_Name = "frmRptIncrSheet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdSave_Click()

Dim V_FirstDate As String
Dim V_LastDate As String
Dim V_LastEdu As String

If cboMonthName.Text = "" Then
  MsgBox "Select Drawing Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If cboDept.Text = "" Then
  MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If txtFirstDate.Text = "" Then
  MsgBox "Type From Date", vbInformation, cnstMsgInfo
  txtFirstDate.SetFocus
  Exit Sub
End If
If txtLastDate.Text = "" Then
  MsgBox "Type To Date", vbInformation, cnstMsgInfo
  txtLastDate.SetFocus
  Exit Sub
End If

V_FirstDate = Format(txtFirstDate, cnstDtFrmtQ)
V_LastDate = Format(txtLastDate, cnstDtFrmtQ)

On Error GoTo ErrorHandler

Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command

MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

Set r = New ADODB.Recordset
Set R1 = New ADODB.Recordset

StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"

r.Open StrRecord, MainConn, adOpenStatic

If r.EOF = False And r.BOF = False Then
  MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If

r.Close

If cboDept.Text <> "" And cboSubDept.Text = "" Then

  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,JoiningDate,RatePay,Basic,HouseRent,Medical," _
        & " Transport,SpAllow,OTHours,FoodDays,OTPay,FoodPay,NetPayTK,GrossPayD,DeptName,SubDeptName,ComName,Address,Month,Year)" _
        & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Employee_Information.JoiningDate," _
        & " Salary_And_Wages.RatePay,Salary_And_Wages.Basic,Salary_And_Wages.HouseRent,Salary_And_Wages.Medical,Salary_And_Wages.Transport," _
        & " Salary_And_Wages.SpAllow,Salary_And_Wages.OTHours,Salary_And_Wages.FoodDays,Salary_And_Wages.OTPay,Salary_And_Wages.FoodPay," _
        & " Salary_And_Wages.NetPayTK,Salary_And_Wages.GrossPayD,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name," _
        & " Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year FROM (Employee_Information INNER JOIN Salary_And_Wages" _
        & " ON Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) INNER JOIN Company_Information ON (Salary_And_Wages.ComID = Company_Information.ID)" _
        & " AND (Employee_Information.ComID = Company_Information.ID) WHERE Employee_Information.JoiningDate BETWEEN '" & V_FirstDate & "'AND'" & V_LastDate & "'AND Salary_And_Wages.DeptName='" & cboDept.Text & "'" _
        & " AND Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Salary_And_Wages.Year='" & PeriodYear & "'AND Salary_And_Wages.ComID=" & CompanyID & "" _
        & " AND Salary_And_Wages.HeldUp=0 ORDER BY Salary_And_Wages.EmployeeCode;"

ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" Then

  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,JoiningDate,RatePay,Basic,HouseRent,Medical," _
        & " Transport,SpAllow,OTHours,FoodDays,OTPay,FoodPay,NetPayTK,GrossPayD,DeptName,SubDeptName,ComName,Address,Month,Year)" _
        & " SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Employee_Information.JoiningDate," _
        & " Salary_And_Wages.RatePay,Salary_And_Wages.Basic,Salary_And_Wages.HouseRent,Salary_And_Wages.Medical,Salary_And_Wages.Transport," _
        & " Salary_And_Wages.SpAllow,Salary_And_Wages.OTHours,Salary_And_Wages.FoodDays,Salary_And_Wages.OTPay,Salary_And_Wages.FoodPay," _
        & " Salary_And_Wages.NetPayTK,Salary_And_Wages.GrossPayD,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name," _
        & " Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year FROM (Employee_Information INNER JOIN Salary_And_Wages" _
        & " ON Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) INNER JOIN Company_Information ON (Salary_And_Wages.ComID = Company_Information.ID)" _
        & " AND (Employee_Information.ComID = Company_Information.ID) WHERE Employee_Information.JoiningDate BETWEEN '" & V_FirstDate & "'AND'" & V_LastDate & "'" _
        & " AND Salary_And_Wages.DeptName='" & cboDept.Text & "' AND Salary_And_Wages.SubDeptName='" & cboSubDept.Text & "'AND Salary_And_Wages.Month='" & cboMonthName.Text & "'" _
        & " AND Salary_And_Wages.Year='" & PeriodYear & "'AND Salary_And_Wages.ComID=" & CompanyID & " AND Salary_And_Wages.HeldUp=0 ORDER BY Salary_And_Wages.EmployeeCode;"

End If

MainConn.BeginTrans

MainComm.Execute

If boJRMgt = False Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE Left(EmployeeCode,2)='JR';"
  MainComm.Execute
End If

StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
r.Open StrRecord, MainConn, adOpenStatic
Do Until r.EOF

   StrRecord = "SELECT ExamName FROM Emp_Edu_Qualification WHERE ComID=" & CompanyID & "" _
              & " AND EmployeeCode='" & r![EmployeeCode] & "'ORDER BY SLNo DESC;"
   R1.Open StrRecord, MainConn, adOpenStatic

   If R1.EOF = False And R1.BOF = False Then
     R1.MoveFirst
     V_LastEdu = R1![ExamName]
   Else
     V_LastEdu = "NONE"
   End If
   R1.Close
   
   StrRecord = "SELECT IncrDate,IncrRate FROM Increment_Information WHERE ComID=" & CompanyID & "" _
              & " AND EmpCode='" & r![EmployeeCode] & "'ORDER BY IncrDate DESC;"
   R1.Open StrRecord, MainConn, adOpenStatic
   
   If R1.EOF = False And R1.BOF = False Then
     R1.MoveFirst
     MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET IncrDate='" & Format(R1![IncrDate], cnstDtFrmtQ) & "'," _
           & " OthersD=" & R1![IncrRate] & ",Status='" & V_LastEdu & "' WHERE EmployeeCode='" & r![EmployeeCode] & "';"
     
   Else
     MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Status='" & V_LastEdu & "'WHERE EmployeeCode='" & r![EmployeeCode] & "';"
   End If
   
   MainComm.Execute
   
   R1.Close
   
   r.MoveNext
Loop
r.Close

StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND ComID=" & CompanyID & ";"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET DollarRate=" & r![Rate] & ";"
  MainComm.Execute
End If
r.Close

If chkDesig.Value = 1 Then
  'MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Temp_Salary_And_Wages.SubSubDept = Designation.Category FROM Designation" _
  '      & " INNER JOIN Temp_Salary_And_Wages ON Designation.Designation = Temp_Salary_And_Wages.Designation WHERE Designation.ComID = " & CompanyID & ";"
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET SubSubDept=[Designation];"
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

Screen.MousePointer = vbDefault

'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report

If chkDesig.Value = 1 Then
Set Report = Appl.OpenReport(ReportPath & "proposed increment sheet desig.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "proposed increment sheet desig.rpt"
Else
Set Report = Appl.OpenReport(ReportPath & "proposed increment sheet.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "proposed increment sheet.rpt"
End If
'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set r = Nothing

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute

End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Proposed Increment Sheet"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  DeptName cboDept
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptIncrSheet = Nothing
End Sub

Private Sub txtFirstDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtFirstDate_LostFocus()
  txtFirstDate.Text = FormatDate(txtFirstDate)
End Sub
Private Sub txtLastDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtLastDate_LostFocus()
  txtLastDate.Text = FormatDate(txtLastDate)
End Sub

