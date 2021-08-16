VERSION 5.00
Begin VB.Form frmEmpAbsentEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6474
   ClientLeft      =   1820
   ClientTop       =   1872
   ClientWidth     =   8333
   ControlBox      =   0   'False
   Icon            =   "frmEmpAbsentEntry.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6474
   ScaleWidth      =   8333
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameCategory 
      Caption         =   " Employee Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   1320
      TabIndex        =   31
      Tag             =   "W"
      Top             =   960
      Width           =   2655
      Begin VB.OptionButton optWorker 
         Caption         =   "Workers"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   210
         TabIndex        =   33
         Tag             =   "W"
         Top             =   270
         Value           =   -1  'True
         Width           =   1125
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   1560
         TabIndex        =   32
         Top             =   270
         Width           =   885
      End
   End
   Begin VB.CommandButton cmdPresent 
      BackColor       =   &H00C0C000&
      Caption         =   "&Present"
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
      Left            =   3360
      TabIndex        =   27
      Top             =   5040
      Width           =   1215
   End
   Begin VB.ComboBox cboEmpCode 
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
      Left            =   2280
      Sorted          =   -1  'True
      TabIndex        =   4
      ToolTipText     =   "Select Employee Code No."
      Top             =   3480
      Width           =   2415
   End
   Begin VB.ComboBox cboFromCode 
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
      Left            =   2280
      Sorted          =   -1  'True
      TabIndex        =   3
      ToolTipText     =   "Select Employee Code No."
      Top             =   3000
      Width           =   2415
   End
   Begin VB.CommandButton cmdRemoveAll 
      BackColor       =   &H00C0C000&
      Caption         =   "Remove &All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1385
      TabIndex        =   7
      Top             =   3960
      Width           =   1095
   End
   Begin VB.CommandButton cmdRemove 
      BackColor       =   &H00C0C000&
      Caption         =   "&Remove"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2490
      TabIndex        =   6
      Top             =   3960
      Width           =   1095
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add to List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3600
      TabIndex        =   5
      Top             =   3960
      Width           =   1095
   End
   Begin VB.ComboBox cboDrawnMonth 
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
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "Select Name of Month"
      Top             =   1560
      Width           =   2415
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
      Left            =   2280
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      ToolTipText     =   "Select Sub Department"
      Top             =   2520
      Width           =   2415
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
      Left            =   2280
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      ToolTipText     =   "Select Name of Department"
      Top             =   2040
      Width           =   2415
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   6720
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   13
      Top             =   5115
      Width           =   1455
   End
   Begin VB.ListBox CodeList 
      BackColor       =   &H8000000E&
      Columns         =   3
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   3692
      Left            =   4920
      Sorted          =   -1  'True
      TabIndex        =   12
      Top             =   1200
      Width           =   3255
   End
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
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   8
      ToolTipText     =   "Select Name of Month"
      Top             =   4560
      Width           =   2415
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
      Left            =   720
      TabIndex        =   10
      Top             =   5040
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Absent"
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
      Left            =   2040
      TabIndex        =   9
      Top             =   5040
      Width           =   1215
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Absent Entry"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Index           =   1
      Left            =   240
      TabIndex        =   30
      Top             =   240
      Width           =   4215
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   29
      Top             =   5520
      Width           =   9495
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   28
      Top             =   0
      Width           =   9495
   End
   Begin VB.Label Label11 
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
      Height          =   255
      Left            =   2040
      TabIndex        =   26
      Top             =   3480
      Width           =   255
   End
   Begin VB.Label Label9 
      Caption         =   "To Emp Code"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   25
      Top             =   3480
      Width           =   1335
   End
   Begin VB.Label lblFrom 
      Caption         =   "From Emp Code"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   24
      Top             =   3000
      Width           =   1335
   End
   Begin VB.Label lblFrom1 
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
      Left            =   2040
      TabIndex        =   23
      Top             =   3000
      Width           =   255
   End
   Begin VB.Label lblmonth 
      Caption         =   "Month of Drawing"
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
      Left            =   240
      TabIndex        =   22
      Top             =   1560
      Width           =   1575
   End
   Begin VB.Label Label2 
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
      Height          =   255
      Left            =   2040
      TabIndex        =   21
      Top             =   1560
      Width           =   255
   End
   Begin VB.Label Label25 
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
      Height          =   255
      Left            =   2040
      TabIndex        =   20
      Top             =   4560
      Width           =   255
   End
   Begin VB.Label Label60 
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
      Left            =   2040
      TabIndex        =   19
      Top             =   2520
      Width           =   255
   End
   Begin VB.Label Label59 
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
      Left            =   240
      TabIndex        =   18
      Top             =   2520
      Width           =   1455
   End
   Begin VB.Label Label58 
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
      Left            =   240
      TabIndex        =   17
      Top             =   2040
      Width           =   1215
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
      Index           =   2
      Left            =   2040
      TabIndex        =   16
      Top             =   2040
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Total"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4920
      TabIndex        =   15
      Top             =   5115
      Width           =   495
   End
   Begin VB.Label lblFrom1 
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
      Left            =   6480
      TabIndex        =   14
      Top             =   5115
      Width           =   255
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
      Left            =   240
      TabIndex        =   11
      Top             =   4560
      Width           =   1575
   End
End
Attribute VB_Name = "frmEmpAbsentEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboSubDept_Click()
  cboFromCode.Clear
  cboEmpCode.Clear
End Sub
Private Sub cboSubDept_LostFocus()
    If cboDrawnMonth.Text <> "" And cboDept.Text <> "" And cboSubDept.Text <> "" Then
        If boJRMgt = True And boSRMgt = True Then
            EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboDrawnMonth.Text, ""
            EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboDrawnMonth.Text, ""
        ElseIf boJRMgt = True Then
            EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboDrawnMonth.Text, "J"
            EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboDrawnMonth.Text, "J"
        Else
            If Mid(cboDept.Text, 1, 5) = "STAFF" Then
                EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboDrawnMonth.Text, "F"
                EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboDrawnMonth.Text, "F"
            Else
                EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboDrawnMonth.Text, "W"
                EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboDrawnMonth.Text, "W"
            End If
        End If
    End If
End Sub
Private Sub cmdAdd_Click()
Screen.MousePointer = vbHourglass
Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE ComID=" & CompanyID & " AND Month='" & cboDrawnMonth.Text & "'AND Year='" & PeriodYear & "'AND HeldUp=0" _
          & " AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "'AND EmployeeCode BETWEEN '" & cboFromCode.Text & "' AND '" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    CodeList.AddItem r![EmployeeCode]
    txtTotal.Text = CStr(CodeList.ListCount)
    r.MoveNext
  Loop
End If
Set r = Nothing
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPresent_Click()
    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
    Exit Sub
    End If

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
If cboSubDept.Text = "" Then
  MsgBox "Select Name of Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If
If CodeList.ListCount = 0 Then
  MsgBox "Record not found to Update", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to mark Present", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 2
MainConn.BeginTrans

For intI = 1 To CodeList.ListCount
  CodeList.ListIndex = CodeList.ListIndex + 1
    
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Absent_Entry_DelEdit Select ComID,EmployeeCode,[Month],[Year],Absent,DeptName,SubDeptName," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() from Emp_Absent_Entry WHERE ComID=" & CompanyID & "AND EmployeeCode='" & CodeList.Text & "'" _
        & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "' AND Absent=1"
  MainComm.Execute
  
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Absent_Entry SET Absent=0,DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ComID=" & CompanyID & "AND EmployeeCode='" & CodeList.Text & "'" _
        & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "' AND Absent=1"
  MainComm.Execute
Next intI

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Number & Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

MsgBox "Mark Present Successfully", vbInformation, cnstMsgInfo

Screen.MousePointer = vbDefault

CodeList.Clear
txtTotal.Text = ""
Set r = Nothing
End Sub
Private Sub cmdRemove_Click()
If CodeList.ListIndex >= 0 Then
  CodeList.RemoveItem (CodeList.ListIndex)
  txtTotal.Text = CStr(CodeList.ListCount)
End If
End Sub
Private Sub cmdRemoveAll_Click()
CodeList.Clear
txtTotal.Text = ""
End Sub
Private Sub cmdSave_Click()

    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
    Exit Sub
    End If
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
If cboSubDept.Text = "" Then
  MsgBox "Select Name of Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If
If CodeList.ListCount = 0 Then
  MsgBox "Record not found to Update", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to mark Absent", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 0
MainConn.BeginTrans

For intI = 1 To CodeList.ListCount
  CodeList.ListIndex = CodeList.ListIndex + 1
  StrRecord = "SELECT EmployeeCode FROM Emp_Absent_Entry WHERE ComID=" & CompanyID & "AND EmployeeCode='" & CodeList.Text & "'" _
            & " AND Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.RecordCount = 0 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Absent_Entry VALUES(" & CompanyID & ",'" & CodeList.Text & "','" & cboMonthName.Text & "','" & PeriodYear & " ',1,'" & cboDept.Text & "','" & cboSubDept.Text & "' , " & DeleteRow & " ," & bytUserID & " , " & getComVolID & " , '" & Date & "', GETDATE());"
    MainComm.Execute
  End If
  r.Close
Next intI

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Number & Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

MsgBox "Mark Absent Successfully", vbInformation, cnstMsgInfo

Screen.MousePointer = vbDefault

CodeList.Clear
txtTotal.Text = ""
Set r = Nothing
End Sub
Private Sub Form_Load()

MDIfrmMain.lblCaption.Caption = "Employee Absent Entry"

prcMonthName cboDrawnMonth
cboDrawnMonth.Text = UCase(Format(Date, "MMMM"))
prcMonthName cboMonthName
cboMonthName.Text = UCase(Format(Date, "MMMM"))
DeptName cboDept

End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpAbsentEntry = Nothing
End Sub


Private Sub optStaff_Click()
FrameCategory.Tag = "F"
End Sub

Private Sub optWorker_Click()
FrameCategory.Tag = "W"
End Sub
