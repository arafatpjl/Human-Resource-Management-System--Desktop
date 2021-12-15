VERSION 5.00
Begin VB.Form frmRptOTAndSalarySheet 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4545
   ClientLeft      =   2295
   ClientTop       =   2085
   ClientWidth     =   6390
   ControlBox      =   0   'False
   Icon            =   "frmRptOTAndSalarySheet.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4545
   ScaleWidth      =   6390
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameDetails 
      Height          =   2415
      Left            =   240
      TabIndex        =   7
      Top             =   1080
      Width           =   5775
      Begin VB.ComboBox txtFrom 
         BackColor       =   &H00FFFFFF&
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
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   3
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.ComboBox txtTo 
         BackColor       =   &H00FFFFFF&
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
         Left            =   4080
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.CheckBox chkFromTo 
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   1800
         Width           =   255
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
         Top             =   1320
         Width           =   3495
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
         Style           =   2  'Dropdown List
         TabIndex        =   0
         ToolTipText     =   "Select Name of Month"
         Top             =   360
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
         Top             =   840
         Width           =   3495
      End
      Begin VB.Label lblTo 
         Alignment       =   2  'Center
         Caption         =   "To"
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
         Height          =   255
         Left            =   3480
         TabIndex        =   17
         Top             =   1800
         Width           =   615
      End
      Begin VB.Label lblFrom 
         Caption         =   "From Code  "
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   600
         TabIndex        =   16
         Top             =   1800
         Width           =   975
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
         Index           =   0
         Left            =   1800
         TabIndex        =   15
         Top             =   1800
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
         Index           =   0
         Left            =   1800
         TabIndex        =   14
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
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   1320
         Width           =   1455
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
         Left            =   240
         TabIndex        =   12
         Top             =   360
         Width           =   1335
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
         TabIndex        =   11
         Top             =   360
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
         Left            =   240
         TabIndex        =   10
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
         Left            =   1800
         TabIndex        =   9
         Top             =   840
         Width           =   255
      End
   End
   Begin VB.CommandButton cmdPrint 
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
      Left            =   4320
      TabIndex        =   5
      Top             =   3840
      Width           =   1935
   End
   Begin VB.CommandButton cmdClose 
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
      Left            =   2520
      TabIndex        =   6
      Top             =   3840
      Width           =   1695
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   20
      Top             =   3600
      Width           =   6375
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "OT and Salary Sheet"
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
      Left            =   195
      TabIndex        =   19
      Top             =   240
      Width           =   3045
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   6375
   End
End
Attribute VB_Name = "frmRptOTAndSalarySheet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub chkFromTo_Click()
If chkFromTo.Value = vbChecked Then
  If boJRMgt = True And boSRMgt = True Then
    EmpCodeMonthlySalary txtFrom, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
    EmpCodeMonthlySalary txtTo, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
  ElseIf boJRMgt = True Then
    EmpCodeMonthlySalary txtFrom, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
    EmpCodeMonthlySalary txtTo, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
  Else
    If Mid(cboDept.Text, 1, 5) = "STAFF" Then
        EmpCodeMonthlySalary txtFrom, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
        EmpCodeMonthlySalary txtTo, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
    Else
        EmpCodeMonthlySalary txtFrom, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
        EmpCodeMonthlySalary txtTo, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
    End If
  End If

  lblFrom.Enabled = True
  txtFrom.Enabled = True
  txtFrom.ListIndex = -1
  lblTo.Enabled = True
  txtTo.Enabled = True
  txtTo.ListIndex = -1
  txtFrom.SetFocus
Else
  lblFrom.Enabled = False
  txtFrom.ListIndex = -1
  txtFrom.Enabled = False
  lblTo.Enabled = False
  txtTo.ListIndex = -1
  txtTo.Enabled = False
End If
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
If cboDept.Text = "" Then
  MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
'Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
Set r = New ADODB.Recordset

MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

If cboDept.Text <> "" And cboSubDept.Text = "" And chkFromTo.Value = vbUnchecked Then

  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,AttenDays,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned," _
        & " OTPay,FoodPay,FoodAllow,AttenBonus,OthersE,TransportD,Subs,Loan,Interest,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,DeptName,SubDeptName,ComName,Address," _
        & " FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One)SELECT Salary_And_Wages.Year,Salary_And_Wages.Month,Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
        & " Salary_And_Wages.RatePay,Salary_And_Wages.AttenDays,Salary_And_Wages.OTHours,Salary_And_Wages.FoodDays,Salary_And_Wages.Basic,Salary_And_Wages.HouseRent,Salary_And_Wages.Medical," _
        & " Salary_And_Wages.Transport,Salary_And_Wages.SpAllow,Salary_And_Wages.WEarned,Salary_And_Wages.OTPay,Salary_And_Wages.FoodPay,Salary_And_Wages.FoodAllow,Salary_And_Wages.AttenBonus," _
        & " Salary_And_Wages.OthersE,Salary_And_Wages.TransportD,Salary_And_Wages.Subs,Salary_And_Wages.Loan,Salary_And_Wages.Interest,Salary_And_Wages.OthersD,Salary_And_Wages.NetPayTK," _
        & " Salary_And_Wages.GrossPayD,Salary_And_Wages.CasLeaveDay,Salary_And_Wages.MedLeaveDay,Salary_And_Wages.EarLeaveDay,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.OneT,Salary_And_Wages.FiveH,Salary_And_Wages.OneH,Salary_And_Wages.Fifty,Salary_And_Wages.Twenty,Salary_And_Wages.Ten,Salary_And_Wages.Five," _
        & " Salary_And_Wages.Two,Salary_And_Wages.One FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_Wages ON Company_Information.ID = Salary_And_Wages.ComID)" _
        & " ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) WHERE Salary_And_Wages.Year = '" & PeriodYear & "'" _
        & " AND Salary_And_Wages.Month ='" & cboMonthName.Text & "' AND Salary_And_Wages.DeptName ='" & cboDept.Text & "'AND Salary_And_Wages.HeldUp = 0 AND Salary_And_Wages.ComID = " & CompanyID & " ORDER BY Salary_And_Wages.EmployeeCode;"

ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo.Value = vbUnchecked Then

  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,AttenDays,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned," _
        & " OTPay,FoodPay,FoodAllow,AttenBonus,OthersE,TransportD,Subs,Loan,Interest,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,DeptName,SubDeptName,ComName,Address," _
        & " FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One)SELECT Salary_And_Wages.Year,Salary_And_Wages.Month,Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
        & " Salary_And_Wages.RatePay,Salary_And_Wages.AttenDays,Salary_And_Wages.OTHours,Salary_And_Wages.FoodDays,Salary_And_Wages.Basic,Salary_And_Wages.HouseRent,Salary_And_Wages.Medical," _
        & " Salary_And_Wages.Transport,Salary_And_Wages.SpAllow,Salary_And_Wages.WEarned,Salary_And_Wages.OTPay,Salary_And_Wages.FoodPay,Salary_And_Wages.FoodAllow,Salary_And_Wages.AttenBonus," _
        & " Salary_And_Wages.OthersE,Salary_And_Wages.TransportD,Salary_And_Wages.Subs,Salary_And_Wages.Loan,Salary_And_Wages.Interest,Salary_And_Wages.OthersD,Salary_And_Wages.NetPayTK," _
        & " Salary_And_Wages.GrossPayD,Salary_And_Wages.CasLeaveDay,Salary_And_Wages.MedLeaveDay,Salary_And_Wages.EarLeaveDay,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.OneT,Salary_And_Wages.FiveH,Salary_And_Wages.OneH,Salary_And_Wages.Fifty,Salary_And_Wages.Twenty,Salary_And_Wages.Ten,Salary_And_Wages.Five," _
        & " Salary_And_Wages.Two,Salary_And_Wages.One FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_Wages ON Company_Information.ID = Salary_And_Wages.ComID)" _
        & " ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) WHERE Salary_And_Wages.Year = '" & PeriodYear & "'" _
        & " AND Salary_And_Wages.Month ='" & cboMonthName.Text & "'AND Salary_And_Wages.DeptName ='" & cboDept.Text & "'AND Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "'" _
        & " AND Salary_And_Wages.HeldUp = 0 AND Salary_And_Wages.ComID = " & CompanyID & " ORDER BY Salary_And_Wages.EmployeeCode;"

ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo.Value = vbChecked Then

  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,AttenDays,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned," _
        & " OTPay,FoodPay,FoodAllow,AttenBonus,OthersE,TransportD,Subs,Loan,Interest,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,DeptName,SubDeptName,ComName,Address," _
        & " FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One)SELECT Salary_And_Wages.Year,Salary_And_Wages.Month,Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
        & " Salary_And_Wages.RatePay,Salary_And_Wages.AttenDays,Salary_And_Wages.OTHours,Salary_And_Wages.FoodDays,Salary_And_Wages.Basic,Salary_And_Wages.HouseRent,Salary_And_Wages.Medical," _
        & " Salary_And_Wages.Transport,Salary_And_Wages.SpAllow,Salary_And_Wages.WEarned,Salary_And_Wages.OTPay,Salary_And_Wages.FoodPay,Salary_And_Wages.FoodAllow,Salary_And_Wages.AttenBonus," _
        & " Salary_And_Wages.OthersE,Salary_And_Wages.TransportD,Salary_And_Wages.Subs,Salary_And_Wages.Loan,Salary_And_Wages.Interest,Salary_And_Wages.OthersD,Salary_And_Wages.NetPayTK," _
        & " Salary_And_Wages.GrossPayD,Salary_And_Wages.CasLeaveDay,Salary_And_Wages.MedLeaveDay,Salary_And_Wages.EarLeaveDay,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.OneT,Salary_And_Wages.FiveH,Salary_And_Wages.OneH,Salary_And_Wages.Fifty,Salary_And_Wages.Twenty,Salary_And_Wages.Ten,Salary_And_Wages.Five," _
        & " Salary_And_Wages.Two,Salary_And_Wages.One FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_Wages ON Company_Information.ID = Salary_And_Wages.ComID)" _
        & " ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) WHERE Salary_And_Wages.Year = '" & PeriodYear & "'" _
        & " AND Salary_And_Wages.Month ='" & cboMonthName.Text & "' AND Salary_And_Wages.EmployeeCode BETWEEN '" & txtFrom.Text & "' AND '" & txtTo.Text & "'AND Salary_And_Wages.DeptName ='" & cboDept.Text & "'" _
        & " AND Salary_And_Wages.SubDeptName = '" & cboSubDept.Text & "' AND Salary_And_Wages.HeldUp = 0 AND Salary_And_Wages.ComID = " & CompanyID & " ORDER BY Salary_And_Wages.EmployeeCode;"

End If

MainConn.BeginTrans

MainComm.Execute

StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

If boJRMgt = False Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE Left(EmployeeCode,2)='JR';"
  MainComm.Execute
End If

If cboDept.Text <> "" And cboSubDept.Text = "" And chkFromTo.Value = vbUnchecked Then

  StrRecord = "SELECT EmployeeCode,OTHours,FoodDays,OTPay,FoodPay,FoodAllow,OthersE,TransportD,OthersD,NetPayTK FROM OverTime_Entry" _
            & " WHERE ComID=" & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "'" _
            & " AND HeldUp=0 AND DeptName='" & cboDept.Text & "';"

ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo.Value = vbUnchecked Then

  StrRecord = "SELECT EmployeeCode,OTHours,FoodDays,OTPay,FoodPay,FoodAllow,OthersE,TransportD,OthersD,NetPayTK FROM OverTime_Entry" _
            & " WHERE ComID=" & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "'AND HeldUp = 0" _
            & " AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"

ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo.Value = vbChecked Then

  StrRecord = "SELECT EmployeeCode,OTHours,FoodDays,OTPay,FoodPay,FoodAllow,OthersE,TransportD,OthersD,NetPayTK FROM OverTime_Entry" _
            & " WHERE ComID=" & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "'AND HeldUp = 0" _
            & " AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "'AND EmployeeCode BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "';"

End If

r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then

  Do Until r.EOF
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET OTHours=[OTHours]+ " & r![OTHours] & ",FoodDays=[FoodDays]+ " & r![FoodDays] & "," _
          & " OTPay=[OTPay]+ " & r![OTPay] & ",FoodPay=[FoodPay]+ " & r![FoodPay] & ",FoodAllow=[FoodAllow]+ " & r![FoodAllow] & "," _
          & " OthersE=[OthersE]+ " & r![OthersE] & ",TransportD=[TransportD]+ " & r![TransportD] & ",OthersD=[OthersD]+ " & r![OthersD] & "," _
          & " NetPayTK=[NetPayTK]+ " & r![NetPayTK] & " WHERE EmployeeCode='" & r![EmployeeCode] & "';"

    MainComm.Execute
    
    r.MoveNext
  
  Loop

End If
r.Close

StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND ComID=" & CompanyID & ";"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET DollarRate=" & r![Rate] & ";"
  MainComm.Execute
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
    
    Set Report = Appl.OpenReport(ReportPath & "ot and salary sheet.rpt")
    
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'CrystalReport1.ReportFileName = ReportPath + "ot and salary sheet.rpt"
'CrystalReport1.PrintReport

Screen.MousePointer = vbDefault

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute

End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - OT + Salary Sheet(Consolidated)"
  DeptName cboDept
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptOTAndSalarySheet = Nothing
End Sub

Private Sub txtFrom_Click()
If txtFrom.Text <> "" Then
  txtTo.Text = txtFrom.Text
End If
End Sub
