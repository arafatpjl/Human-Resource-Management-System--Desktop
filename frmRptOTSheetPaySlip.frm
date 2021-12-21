VERSION 5.00
Begin VB.Form frmRptOTSheetPaySlip 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6750
   ClientLeft      =   2235
   ClientTop       =   2085
   ClientWidth     =   6705
   ControlBox      =   0   'False
   Icon            =   "frmRptOTSheetPaySlip.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6750
   ScaleWidth      =   6705
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkAcknowledgement 
      Caption         =   "Acknowledgment Sheet"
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
      Height          =   255
      Left            =   510
      TabIndex        =   31
      Top             =   4980
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   510
      TabIndex        =   3
      Top             =   5310
      Width           =   1605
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
      ForeColor       =   &H00404080&
      Height          =   1320
      Left            =   4185
      TabIndex        =   26
      Top             =   1320
      Width           =   2070
      Begin VB.OptionButton optPaid 
         Caption         =   "Paid"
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
         Left            =   1285
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   960
         Width           =   735
      End
      Begin VB.OptionButton optAll 
         Caption         =   "Without Held Up"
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
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.OptionButton optHeldUp 
         Caption         =   "Only Held Up"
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
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   600
         Width           =   1455
      End
      Begin VB.OptionButton optUnPaid 
         Caption         =   "Un Paid"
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
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   960
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Show Report"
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
      Height          =   735
      Left            =   480
      TabIndex        =   19
      Top             =   1320
      Width           =   3735
      Begin VB.OptionButton optJRManagement 
         Caption         =   "Staff"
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
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   360
         Width           =   1365
      End
      Begin VB.OptionButton optWorkForce 
         Caption         =   "Work Force"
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
         Left            =   2160
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   360
         Value           =   -1  'True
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
      ForeColor       =   &H00404080&
      Height          =   720
      Left            =   480
      TabIndex        =   22
      Top             =   1920
      Width           =   3735
      Begin VB.OptionButton optList 
         Caption         =   "List"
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
         Left            =   2880
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   285
         Width           =   615
      End
      Begin VB.OptionButton optPaySlip 
         Caption         =   "OT Pay Slip"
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
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   280
         Width           =   1335
      End
      Begin VB.OptionButton optSheet 
         Caption         =   "OT Sheet"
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
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   280
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.Frame FrameDetails 
      Height          =   2415
      Left            =   480
      TabIndex        =   8
      Top             =   2520
      Width           =   5775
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
         TabIndex        =   5
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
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
         TabIndex        =   4
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.CheckBox chkFromTo 
         Height          =   255
         Left            =   240
         TabIndex        =   9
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
         TabIndex        =   18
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
         Height          =   255
         Left            =   600
         TabIndex        =   17
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label lblFrom1 
         Alignment       =   2  'Center
         Caption         =   ":"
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
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   1800
         TabIndex        =   16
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
         TabIndex        =   15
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
         TabIndex        =   14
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
         TabIndex        =   13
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
         TabIndex        =   12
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
         TabIndex        =   11
         Top             =   840
         Width           =   1215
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
         TabIndex        =   10
         Top             =   840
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
      Height          =   415
      Left            =   4440
      TabIndex        =   6
      Top             =   5970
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
      Left            =   2550
      TabIndex        =   7
      Top             =   5970
      Width           =   1815
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   34
      Top             =   5760
      Width           =   6735
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "OT Sheet Pay Slip"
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
      Height          =   495
      Left            =   240
      TabIndex        =   33
      Top             =   240
      Width           =   4695
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   32
      Top             =   0
      Width           =   6735
   End
End
Attribute VB_Name = "frmRptOTSheetPaySlip"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboSubDept_Click()
  chkFromTo.Value = 0
End Sub
Private Sub chkFromTo_Click()
If chkFromTo.Value = vbChecked Then

  If boJRMgt = True And boSRMgt = True Then
    empcode txtFrom, cboDept.Text, cboSubDept.Text, ""
    empcode txtTo, cboDept.Text, cboSubDept.Text, ""
  ElseIf boJRMgt = True Then
    empcode txtFrom, cboDept.Text, cboSubDept.Text, "J"
    empcode txtTo, cboDept.Text, cboSubDept.Text, "J"
  Else
    If Mid(cboDept.Text, 1, 5) = "STAFF" Then
        empcode txtFrom, cboDept.Text, cboSubDept.Text, "F"
        empcode txtTo, cboDept.Text, cboSubDept.Text, "F"
    Else
        empcode txtFrom, cboDept.Text, cboSubDept.Text, "W"
        empcode txtTo, cboDept.Text, cboSubDept.Text, "W"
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

Dim V_Status As String
Dim V_TotalPaid As Integer
Dim V_TotalUnPaid As Integer

If Len(cboMonthName) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If Len(cboDept) = 0 Then
  MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If (Len(txtFrom) <> 0 And Len(txtTo) = 0) Or (Len(txtTo) <> 0 And Len(txtFrom) = 0) Then
  MsgBox "'From Emp Code' or 'To Emp Code' is Empty", vbInformation, cnstMsgInfo
  Exit Sub
End If

If optHeldUp.Value = True Then
  V_Status = "EMPLOYEE LIST (HELD UP - OT) FOR THE MONTH OF"
ElseIf optAll.Value = True Then
  V_Status = "EMPLOYEE LIST (OVERTIME) FOR THE MONTH OF"
ElseIf optPaid.Value = True Then
  V_Status = "EMPLOYEE LIST (PAID - OT) FOR THE MONTH OF"
ElseIf optUnPaid.Value = True Then
  V_Status = "EMPLOYEE LIST (UN PAID - OT) FOR THE MONTH OF"
End If

On Error GoTo ErrorHandler
'Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set R1 = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Click the button again, after 10 seconds", , "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'-------------------------------------- Employee List ----------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'

If optList.Value = True Then

  If optAll.Value = True Then   '--- without Held Up ---'
  
    If cboDept.Text <> "" And cboSubDept.Text = "" Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.NetPayTK" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & " AND OverTime_Entry.Year='" & PeriodYear & "'" _
               & " AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.HeldUp=0;"
    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbUnchecked Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.NetPayTK" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & "" _
               & " AND OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.HeldUp=0" _
               & " AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "';"
    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbChecked Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.NetPayTK" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & "" _
               & " AND OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'" _
               & " AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'" _
               & " AND OverTime_Entry.EmployeeCode BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND OverTime_Entry.HeldUp=0;"
    End If

  ElseIf optHeldUp.Value = True Then   '--- Only Held Up ---'
  
    If cboDept.Text <> "" And cboSubDept.Text = "" Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.NetPayTK" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " WHERE OverTime_Entry.ComID=" & CompanyID & " AND OverTime_Entry.Year='" & PeriodYear & "'" _
               & " AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.HeldUp=1;"
    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbUnchecked Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.NetPayTK" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & "" _
               & " AND OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.HeldUp=1" _
               & " AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "';"
    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbChecked Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.NetPayTK" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & "" _
               & " AND OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'" _
               & " AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'" _
               & " AND OverTime_Entry.EmployeeCode BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND OverTime_Entry.HeldUp=1;"
    End If

  ElseIf optPaid.Value = True Then    '--- Only Paid ---'
  
    If cboDept.Text <> "" And cboSubDept.Text = "" Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,NetPayTK,Month,Year)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.NetPayTK,OverTime_Entry.Month,OverTime_Entry.Year" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & " AND OverTime_Entry.Year='" & PeriodYear & "'" _
               & " AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.Paid=1;"
    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbUnchecked Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,NetPayTK,Month,Year)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.NetPayTK,OverTime_Entry.Month,OverTime_Entry.Year" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & "" _
               & " AND OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.Month='" & cboMonthName.Text & "'" _
               & " AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'AND OverTime_Entry.Paid=1;"
    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbChecked Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,NetPayTK,Month,Year)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.NetPayTK,OverTime_Entry.Month,OverTime_Entry.Year" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & "" _
               & " AND OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'" _
               & " AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'" _
               & " AND OverTime_Entry.EmployeeCode BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND OverTime_Entry.Paid=0 AND OverTime_Entry.HeldUp=1;"
    End If
  
  ElseIf optUnPaid.Value = True Then    '--- Only Un Paid ---'
  
    If cboDept.Text <> "" And cboSubDept.Text = "" Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,NetPayTK,Month,Year)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.NetPayTK,OverTime_Entry.Month,OverTime_Entry.Year" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & " AND OverTime_Entry.Year='" & PeriodYear & "'" _
               & " AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.Paid=0;"
    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbUnchecked Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,NetPayTK,Month,Year)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.NetPayTK,OverTime_Entry.Month,OverTime_Entry.Year" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & "" _
               & " AND OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.Month='" & cboMonthName.Text & "'" _
               & " AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'AND OverTime_Entry.Paid=0;"
    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbChecked Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,NetPayTK,Month,Year)" _
               & " SELECT OverTime_Entry.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
               & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,OverTime_Entry.NetPayTK,OverTime_Entry.Month,OverTime_Entry.Year" _
               & " FROM Employee_Information INNER JOIN OverTime_Entry ON Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode" _
               & " AND Employee_Information.ComID = OverTime_Entry.ComID WHERE OverTime_Entry.ComID=" & CompanyID & "" _
               & " AND OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'" _
               & " AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'" _
               & " AND OverTime_Entry.EmployeeCode BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND OverTime_Entry.Paid=0 AND OverTime_Entry.HeldUp=0;"
    End If

  End If

  MainComm.Execute
  
  StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.RecordCount = 0 Then
    MsgBox "Record not found", vbCritical, cnstMsgInfo
    Screen.MousePointer = vbDefault
    Exit Sub
  End If
  r.Close

  '---------------- Total Paid Employee and Total UnPaid Employee ---------------------'
  
  If cboDept.Text <> "" And cboSubDept.Text = "" Then
    
    StrRecord = "SELECT Count(OverTime_Entry.EmployeeCode) AS TotalPaid FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID" _
              & " WHERE OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'" _
              & " AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.Paid=1 AND OverTime_Entry.ComID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      V_TotalPaid = r![TotalPaid]
    End If
    r.Close
    
    StrRecord = "SELECT Count(OverTime_Entry.EmployeeCode) AS TotalUnPaid FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID" _
              & " WHERE OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'" _
              & " AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.Paid=0 AND OverTime_Entry.ComID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      V_TotalUnPaid = r![TotalUnPaid]
    End If
    r.Close
  
  ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbUnchecked Then
  
    StrRecord = "SELECT Count(OverTime_Entry.EmployeeCode) AS TotalPaid FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID" _
              & " WHERE OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'" _
              & " AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.Paid=1 AND OverTime_Entry.ComID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      V_TotalPaid = r![TotalPaid]
    End If
    r.Close
    
    StrRecord = "SELECT Count(OverTime_Entry.EmployeeCode) AS TotalUnPaid FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID" _
              & " WHERE OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'" _
              & " AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.Paid=0 AND OverTime_Entry.ComID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      V_TotalUnPaid = r![TotalUnPaid]
    End If
    r.Close
  
  ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbChecked Then

    StrRecord = "SELECT Count(OverTime_Entry.EmployeeCode) AS TotalPaid FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID" _
              & " WHERE OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.EmployeeCode" _
              & " BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'" _
              & " AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.Paid=1 AND OverTime_Entry.ComID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      V_TotalPaid = r![TotalPaid]
    End If
    r.Close
    
    StrRecord = "SELECT Count(OverTime_Entry.EmployeeCode) AS TotalUnPaid FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID" _
              & " WHERE OverTime_Entry.Year='" & PeriodYear & "'AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND OverTime_Entry.EmployeeCode" _
              & " BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'" _
              & " AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.Paid=0 AND OverTime_Entry.ComID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      V_TotalUnPaid = r![TotalUnPaid]
    End If
    r.Close
      
  End If
  
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Basic=" & V_TotalPaid & ",WEarned=" & V_TotalUnPaid & ";"
  MainComm.Execute
  
  '--------------------------------------------------------------------------------------'
  
  StrRecord = "SELECT Name,Address FROM Company_Information WHERE ID=" & CompanyID & ";"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET ComName='" & r![Name] & "',Address='" & r![Address] & "',Status='" & V_Status & "';"
    MainComm.Execute
  End If
  r.Close
    
  If boJRMgt = False Then
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE Left(EmployeeCode,2)='JR';"
    MainComm.Execute
  End If
  
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET GradeNo='OT';"  'NetPayTK without Stamp
  MainComm.Execute

  If Len(Trim(Text1.Text)) > 0 Then
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE Left(SubDeptName,3)<>'" & Text1.Text & "';"
    MainComm.Execute
  End If
  
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
  
  If optPaid.Value = True Or optUnPaid.Value = True Then
  Set Report = Appl.OpenReport(ReportPath & "list of un paid.rpt")
'    CrystalReport1.ReportFileName = ReportPath + "list of un paid.rpt"
  ElseIf optJRManagement.Value = True Then
  Set Report = Appl.OpenReport(ReportPath & "ot slip for staff.rpt")
'    CrystalReport1.ReportFileName = ReportPath + "ot slip for staff.rpt"
  Else
  Set Report = Appl.OpenReport(ReportPath & "employee list.rpt")
'    CrystalReport1.ReportFileName = ReportPath + "employee list.rpt"
  End If
'  Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'  CrystalReport1.PrintReport
'
  Screen.MousePointer = vbDefault

  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
  MainComm.Execute

  Exit Sub

End If

'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'----------------------------------- OT Sheet / Pay Slip -------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'

If cboDept.Text <> "" And cboSubDept.Text = "" And chkFromTo.Value = vbUnchecked Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,Basic,HouseRent," _
        & " Medical,Transport,SpAllow,OTHours,FoodDays,OTPay,FoodPay,FoodAllow,OthersE,TransportD,OthersD,NetPayTK,DeptName,SubDeptName,ComName,Address," _
        & " FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FracPay,FracPayD)SELECT OverTime_Entry.Year,OverTime_Entry.Month,OverTime_Entry.EmployeeCode," _
        & " Employee_Information.Name,Employee_Information.Designation,OverTime_Entry.RatePay,Salary_And_Wages.Basic,Salary_And_Wages.HouseRent," _
        & " Salary_And_Wages.Medical,Salary_And_Wages.Transport,Salary_And_Wages.SpAllow,OverTime_Entry.OTHours,OverTime_Entry.FoodDays,OverTime_Entry.OTPay," _
        & " OverTime_Entry.FoodPay,OverTime_Entry.FoodAllow,OverTime_Entry.OthersE,OverTime_Entry.TransportD,OverTime_Entry.OthersD,OverTime_Entry.NetPayTK," _
        & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.FiveH,OverTime_Entry.OneH," _
        & " OverTime_Entry.Fifty,OverTime_Entry.Twenty,OverTime_Entry.Ten,OverTime_Entry.Five,OverTime_Entry.Two,OverTime_Entry.One,OverTime_Entry.FracPayOT,OverTime_Entry.FracPayOTD" _
        & " FROM ((Employee_Information INNER JOIN OverTime_Entry ON (Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode) AND (Employee_Information.ComID = OverTime_Entry.ComID))" _
        & " INNER JOIN Company_Information ON OverTime_Entry.ComID = Company_Information.ID) INNER JOIN Salary_And_Wages ON (Salary_And_Wages.ComID = OverTime_Entry.ComID)" _
        & " AND (OverTime_Entry.EmployeeCode = Salary_And_Wages.EmployeeCode) WHERE (((OverTime_Entry.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
        & " AND ((OverTime_Entry.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((OverTime_Entry.DeptName)='" & cboDept.Text & "')" _
        & " AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.ComID)=" & CompanyID & "));"

ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo.Value = vbUnchecked Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,Basic,HouseRent," _
        & " Medical,Transport,SpAllow,OTHours,FoodDays,OTPay,FoodPay,FoodAllow,OthersE,TransportD,OthersD,NetPayTK,DeptName,SubDeptName,ComName,Address," _
        & " FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FracPay,FracPayD)SELECT OverTime_Entry.Year,OverTime_Entry.Month,OverTime_Entry.EmployeeCode," _
        & " Employee_Information.Name,Employee_Information.Designation,OverTime_Entry.RatePay,Salary_And_Wages.Basic,Salary_And_Wages.HouseRent," _
        & " Salary_And_Wages.Medical,Salary_And_Wages.Transport,Salary_And_Wages.SpAllow,OverTime_Entry.OTHours,OverTime_Entry.FoodDays,OverTime_Entry.OTPay," _
        & " OverTime_Entry.FoodPay,OverTime_Entry.FoodAllow,OverTime_Entry.OthersE,OverTime_Entry.TransportD,OverTime_Entry.OthersD,OverTime_Entry.NetPayTK," _
        & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.FiveH,OverTime_Entry.OneH," _
        & " OverTime_Entry.Fifty,OverTime_Entry.Twenty,OverTime_Entry.Ten,OverTime_Entry.Five,OverTime_Entry.Two,OverTime_Entry.One,OverTime_Entry.FracPayOT,OverTime_Entry.FracPayOTD" _
        & " FROM ((Employee_Information INNER JOIN OverTime_Entry ON (Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode) AND (Employee_Information.ComID = OverTime_Entry.ComID))" _
        & " INNER JOIN Company_Information ON OverTime_Entry.ComID = Company_Information.ID) INNER JOIN Salary_And_Wages ON (Salary_And_Wages.ComID = OverTime_Entry.ComID)" _
        & " AND (OverTime_Entry.EmployeeCode = Salary_And_Wages.EmployeeCode) WHERE (((OverTime_Entry.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
        & " AND ((OverTime_Entry.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((OverTime_Entry.DeptName)='" & cboDept.Text & "')" _
        & " AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((OverTime_Entry.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "')" _
        & " AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.ComID)=" & CompanyID & "));"
  
ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo.Value = vbChecked Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,Basic,HouseRent," _
        & " Medical,Transport,SpAllow,OTHours,FoodDays,OTPay,FoodPay,FoodAllow,OthersE,TransportD,OthersD,NetPayTK,DeptName,SubDeptName,ComName,Address," _
        & " FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FracPay,FracPayD)SELECT OverTime_Entry.Year,OverTime_Entry.Month,OverTime_Entry.EmployeeCode," _
        & " Employee_Information.Name,Employee_Information.Designation,OverTime_Entry.RatePay,Salary_And_Wages.Basic,Salary_And_Wages.HouseRent," _
        & " Salary_And_Wages.Medical,Salary_And_Wages.Transport,Salary_And_Wages.SpAllow,OverTime_Entry.OTHours,OverTime_Entry.FoodDays,OverTime_Entry.OTPay," _
        & " OverTime_Entry.FoodPay,OverTime_Entry.FoodAllow,OverTime_Entry.OthersE,OverTime_Entry.TransportD,OverTime_Entry.OthersD,OverTime_Entry.NetPayTK," _
        & " OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.FiveH,OverTime_Entry.OneH," _
        & " OverTime_Entry.Fifty,OverTime_Entry.Twenty,OverTime_Entry.Ten,OverTime_Entry.Five,OverTime_Entry.Two,OverTime_Entry.One,OverTime_Entry.FracPayOT,OverTime_Entry.FracPayOTD" _
        & " FROM ((Employee_Information INNER JOIN OverTime_Entry ON (Employee_Information.EmployeeCode = OverTime_Entry.EmployeeCode) AND (Employee_Information.ComID = OverTime_Entry.ComID))" _
        & " INNER JOIN Company_Information ON OverTime_Entry.ComID = Company_Information.ID) INNER JOIN Salary_And_Wages ON (Salary_And_Wages.ComID = OverTime_Entry.ComID)" _
        & " AND (OverTime_Entry.EmployeeCode = Salary_And_Wages.EmployeeCode)WHERE OverTime_Entry.Year='" & PeriodYear & "'AND Salary_And_Wages.Year='" & PeriodYear & "'" _
        & " AND OverTime_Entry.Month='" & cboMonthName.Text & "'AND Salary_And_Wages.Month='" & cboMonthName.Text & "'AND OverTime_Entry.EmployeeCode BETWEEN '" & txtFrom.Text & "'" _
        & " AND'" & txtTo.Text & "'AND OverTime_Entry.DeptName='" & cboDept.Text & "'AND Salary_And_Wages.DeptName='" & cboDept.Text & "'AND OverTime_Entry.SubDeptName='" & cboSubDept.Text & "'" _
        & " AND Salary_And_Wages.SubDeptName='" & cboSubDept.Text & "'AND OverTime_Entry.HeldUp=0 AND OverTime_Entry.ComID=" & CompanyID & " AND Salary_And_Wages.ComID=" & CompanyID & ";"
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

If Len(Trim(Text1.Text)) > 0 Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE Left(SubDeptName,3)<>'" & Text1.Text & "';"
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
''-----Dim Appl As New CRAXDRT.Application
'    '-----Dim Report As New CRAXDRT.Report
    
If optSheet.Value = True Then
Set Report = Appl.OpenReport(ReportPath & "OT Sheet.rpt")
'    CrystalReport1.ReportFileName = ReportPath + "OT Sheet.rpt"
ElseIf optWorkForce.Value = True And optPaySlip.Value = True Then
    If chkAcknowledgement.Value = 0 Then
    Set Report = Appl.OpenReport(ReportPath & "OT Pay Slip.rpt")
'        CrystalReport1.ReportFileName = ReportPath + "OT Pay Slip.rpt"
    Else
    Set Report = Appl.OpenReport(ReportPath & "rptOTAcknow.rpt")
'        CrystalReport1.ReportFileName = ReportPath + "rptOTAcknow.rpt"
    End If
ElseIf optJRManagement.Value = True And optPaySlip.Value = True Then
Set Report = Appl.OpenReport(ReportPath & "pay slip for ot.rpt")
'    CrystalReport1.ReportFileName = ReportPath + "pay slip for ot.rpt"
End If
'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'CrystalReport1.PrintReport
'
Screen.MousePointer = vbDefault
Set r = Nothing
Set R1 = Nothing

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute
 
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Overtime Sheet / OT Pay Slip"
  DeptName cboDept
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptOTSheetPaySlip = Nothing
End Sub

Private Sub optList_Click()
    chkAcknowledgement.Visible = False
End Sub

Private Sub optPaySlip_Click()
chkAcknowledgement.Visible = True
End Sub

Private Sub optSheet_Click()
    chkAcknowledgement.Visible = False
End Sub

Private Sub Text1_LostFocus()
  Text1.Text = UCase(Text1.Text)
End Sub
Private Sub txtFrom_Click()
If txtFrom.Text <> "" Then
  txtTo.Text = txtFrom.Text
End If
End Sub
