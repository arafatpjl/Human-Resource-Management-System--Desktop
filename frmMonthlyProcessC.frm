VERSION 5.00
Begin VB.Form frmMonthlyProcessC 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4628
   ClientLeft      =   2964
   ClientTop       =   2509
   ClientWidth     =   4849
   ControlBox      =   0   'False
   Icon            =   "frmMonthlyProcessC.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4628
   ScaleWidth      =   4849
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkDept 
      Caption         =   "Update Full Department"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   1620
      TabIndex        =   27
      Top             =   2610
      Width           =   2145
   End
   Begin VB.CheckBox chkSummary 
      Caption         =   "Summary"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   225
      Left            =   3600
      TabIndex        =   23
      Top             =   3420
      Visible         =   0   'False
      Width           =   1065
   End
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
      Height          =   555
      Left            =   60
      TabIndex        =   22
      Tag             =   "W"
      Top             =   990
      Width           =   4605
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
         Left            =   1350
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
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
         Left            =   3480
         TabIndex        =   3
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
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
         Left            =   2340
         TabIndex        =   2
         Top             =   240
         Width           =   1035
      End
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
         Left            =   150
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1065
      End
   End
   Begin VB.CheckBox chk30Days 
      Caption         =   "Calculate 30 days Pay"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   225
      Left            =   1620
      TabIndex        =   21
      Top             =   3420
      Width           =   1995
   End
   Begin VB.TextBox txtToDate 
      Alignment       =   2  'Center
      BackColor       =   &H80000016&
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
      Left            =   2070
      TabIndex        =   20
      Top             =   3360
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton cmdOT 
      BackColor       =   &H00C0C000&
      Caption         =   "&OT"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4380
      TabIndex        =   19
      Top             =   4050
      Visible         =   0   'False
      Width           =   405
   End
   Begin VB.TextBox txtFrDate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Left            =   210
      TabIndex        =   18
      Top             =   3360
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
      Caption         =   "&S"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5070
      TabIndex        =   17
      Top             =   2880
      Width           =   345
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "&Preview"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   540
      TabIndex        =   9
      Top             =   4050
      Width           =   1185
   End
   Begin VB.TextBox txtYear 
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
      Height          =   315
      Left            =   1620
      MaxLength       =   4
      TabIndex        =   4
      Top             =   1710
      Width           =   885
   End
   Begin VB.ComboBox cboMonth 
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
      Left            =   2580
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1710
      Width           =   2085
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00C0C000&
      Caption         =   "&Update"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3120
      TabIndex        =   8
      Top             =   4050
      Visible         =   0   'False
      Width           =   1185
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
      Height          =   375
      Left            =   1830
      TabIndex        =   10
      Top             =   4050
      Width           =   1185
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
      Left            =   1620
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2190
      Width           =   3045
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
      Left            =   1620
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   2970
      Width           =   3045
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Monthly Attendence (C)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18.34
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   615
      Left            =   120
      TabIndex        =   26
      Top             =   240
      Width           =   4095
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   855
      Index           =   1
      Left            =   0
      TabIndex        =   25
      Top             =   3780
      Width           =   6855
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   24
      Top             =   0
      Width           =   6855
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
      Index           =   3
      Left            =   1380
      TabIndex        =   16
      Top             =   1710
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Month Name"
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
      TabIndex        =   15
      Top             =   1710
      Width           =   1095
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
      Left            =   1350
      TabIndex        =   14
      Top             =   2190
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
      Left            =   210
      TabIndex        =   13
      Top             =   2190
      Width           =   1095
   End
   Begin VB.Label lblSubDept 
      Caption         =   "Sub Dept."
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
      Left            =   210
      TabIndex        =   12
      Top             =   2970
      Width           =   975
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
      Left            =   1350
      TabIndex        =   11
      Top             =   2970
      Width           =   255
   End
End
Attribute VB_Name = "frmMonthlyProcessC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DaysInMonth As Integer

Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub cmdOT_Click()

Dim strHeader As String

If Len(txtYear) = 0 Then
  MsgBox "Enter Year", vbInformation, cnstMsgInfo
  txtYear.SetFocus
  Exit Sub
End If
If Len(cboMonth) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If

If chkSummary.Value = 0 Then
  If Len(cboDept) = 0 Then
    MsgBox "Select Department", vbInformation, cnstMsgInfo
    cboDept.SetFocus
    Exit Sub
  End If
  If Len(cboSubDept) = 0 And chkDept.Value = 0 Then
    MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
    cboSubDept.SetFocus
    Exit Sub
  End If
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass
    
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Final;"
MainComm.Execute

If chkSummary.Value = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,OTHrs,RestOt,OtFDay,OtExtF,DeptName,SubDept) SELECT ComID,EmpCode,OTHrs,RestOt,OtFDay,OtExtF,DeptName,SubDept" _
        & " FROM Emp_Monthly_AttendN WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "'));"
  Else
    If chkDept.Value = 1 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,OTHrs,RestOt,OtFDay,OtExtF,DeptName,SubDept) SELECT ComID,EmpCode,OTHrs,RestOt,OtFDay,OtExtF,DeptName,SubDept" _
            & " FROM Emp_Monthly_AttendN WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "'));"
    Else
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,OTHrs,RestOt,OtFDay,OtExtF,DeptName,SubDept) SELECT ComID,EmpCode,OTHrs,RestOt,OtFDay,OtExtF,DeptName,SubDept" _
            & " FROM Emp_Monthly_AttendN WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
    End If
End If
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Final WHERE RestOT=0;"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_M_Process_Final FROM Temp_M_Process_Final INNER JOIN Employee_Information ON Temp_M_Process_Final.ComID = Employee_Information.ComID" _
      & " AND Temp_M_Process_Final.EmpCode = Employee_Information.EmployeeCode WHERE Employee_Information.WStatus <> '" & FrameCategory.Tag & "';"
MainComm.Execute

If chk30Days.Value = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET OtFDay = 0,OtExtF = 0;"
  MainComm.Execute
End If

If optWorker.Value = False Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET FoodDay = 0,ExtFDay = 0;"
  MainComm.Execute
End If

If chkSummary.Value = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET WorkDay = 1;"
  MainComm.Execute
  
''  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,WorkDay,LeaveDay,OTHrs,RestOt,OtFDay,OtExtF,DeptName,SubDept)" _
          & " SELECT ComID,0,Count(EmpCode) AS TotalEmp,Sum(OTHrs) AS TOTHrs,Sum(RestOt) AS TRestOt,Sum(OtFDay) AS TOtFDay,Sum(OtExtF) AS TOtExtF,DeptName,SubDept FROM Temp_M_Process_Final GROUP BY ComID,DeptName,SubDept;"
        
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,WorkDay,LeaveDay,OTHrs,OtFDay,OtExtF,DeptName,SubDept)" _
        & " SELECT ComID,0,Count(EmpCode) AS TotalEmp,Sum(RestOt) AS TRestOt,Sum(OtFDay) AS TOtFDay,Sum(OtExtF) AS TOtExtF,DeptName,SubDept FROM Temp_M_Process_Final GROUP BY ComID,DeptName,SubDept;"
  MainComm.Execute
        
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Final WHERE WorkDay = 1;"
  MainComm.Execute
Else
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET Temp_M_Process_Final.EmpName = Employee_Information.Name,Temp_M_Process_Final.EmpDesig = Employee_Information.Designation" _
        & " FROM Employee_Information INNER JOIN Temp_M_Process_Final ON (Employee_Information.EmployeeCode = Temp_M_Process_Final.EmpCode) AND (Employee_Information.ComID = Temp_M_Process_Final.ComID);"
  MainComm.Execute
End If

strHeader = UCase("For the month of  " & cboMonth.Text & ", " & txtYear.Text)
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "',SubHeader='" & strHeader & "';"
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

If chkSummary.Value = 1 Then
  CrystalReport1.ReportFileName = ReportPath + "Attendance\monthly process summary.rpt"
Else
  CrystalReport1.ReportFileName = ReportPath + "Attendance\monthly process ot.rpt"
End If

cboSubDept.SetFocus
chkDept.Value = 0
CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
End Sub

Private Sub cmdPrint_Click()

Dim strHeader As String

If Len(txtYear) = 0 Then
  MsgBox "Enter Year", vbInformation, cnstMsgInfo
  txtYear.SetFocus
  Exit Sub
End If
If Len(cboMonth) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If optWorker.Value = True Then
If Len(cboDept) = 0 And chkSummary.Value = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
End If

If optWorker.Value = True Then
  strHeader = "W"
ElseIf optJrMgt.Value = True Then
  strHeader = "J"
ElseIf optSrMgt.Value = True Then
  strHeader = "S"
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Final;"
MainComm.Execute

If chkSummary.Value = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,AttDay,LeaveDay,THoliDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP," _
        & " DeptName,SubDept,TransAllow,DinnerAllow,TransDay) SELECT ComID,EmpCode,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept," _
        & " TransAllow,DinnerAllow,TransDay FROM Emp_Monthly_AttendN WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "'));"
Else
 If optWorker.Value = True Then
  If Len(cboSubDept) = 0 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,AttDay,LeaveDay,THoliDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP," _
          & " DeptName,SubDept,TransAllow,DinnerAllow,TransDay) SELECT ComID,EmpCode,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept," _
          & " TransAllow,DinnerAllow,TransDay FROM Emp_Monthly_AttendN WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "'));"
  Else
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,AttDay,LeaveDay,THoliDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP," _
          & " DeptName,SubDept,TransAllow,DinnerAllow,TransDay) SELECT ComID,EmpCode,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept,TransAllow,DinnerAllow,TransDay" _
          & " FROM Emp_Monthly_AttendN WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
  End If
 Else
  If Len(cboDept) <> 0 Then
   If Len(cboSubDept) = 0 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,AttDay,LeaveDay,THoliDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP," _
          & " DeptName,SubDept,TransAllow,DinnerAllow,TransDay) SELECT ComID,EmpCode,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept," _
          & " TransAllow,DinnerAllow,TransDay FROM Emp_Monthly_AttendN WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "')  AND (DeptName='" & cboDept.Text & "') AND (SUBDEPT IN (Select SubDeptName from VIEWstaffsecperm Where WSTATUS ='" & FrameCategory.Tag & "' AND UserName='" & strUser & "')));"
   Else
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,AttDay,LeaveDay,THoliDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP," _
          & " DeptName,SubDept,TransAllow,DinnerAllow,TransDay) SELECT ComID,EmpCode,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept," _
          & " TransAllow,DinnerAllow,TransDay FROM Emp_Monthly_AttendN WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "') AND (SUBDEPT IN (Select SubDeptName from VIEWstaffsecperm Where WSTATUS ='" & FrameCategory.Tag & "' AND UserName='" & strUser & "')));"
   End If
  Else
   MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,AttDay,LeaveDay,THoliDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP," _
          & " DeptName,SubDept,TransAllow,DinnerAllow,TransDay) SELECT ComID,EmpCode,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept," _
          & " TransAllow,DinnerAllow,TransDay FROM Emp_Monthly_AttendN WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "') AND (SUBDEPT IN (Select SubDeptName from VIEWstaffsecperm Where WSTATUS ='" & FrameCategory.Tag & "' AND UserName='" & strUser & "')));"
 End If
 End If
End If
MainComm.Execute

''If Len(cboSubDept) = 0 Then
''  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,AttDay,LeaveDay,THoliDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP," _
''        & " DeptName,SubDept,TransAllow,DinnerAllow,TransDay) SELECT ComID,EmpCode,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept," _
''        & " TransAllow,DinnerAllow,TransDay FROM Temp_Emp_Monthly_Attend WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "'));"
''Else
''  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,AttDay,LeaveDay,THoliDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP," _
''        & " DeptName,SubDept,TransAllow,DinnerAllow,TransDay) SELECT ComID,EmpCode,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,AttBonus,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept,TransAllow,DinnerAllow,TransDay _
''        & " FROM Temp_Emp_Monthly_Attend WHERE ((ComID=" & CompanyID & ") AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
''End If
''MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_M_Process_Final FROM Temp_M_Process_Final INNER JOIN Employee_Information ON Temp_M_Process_Final.ComID = Employee_Information.ComID" _
      & " AND Temp_M_Process_Final.EmpCode = Employee_Information.EmployeeCode WHERE Employee_Information.WStatus <> '" & FrameCategory.Tag & "';"
MainComm.Execute

If chk30Days.Value = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET FoodDay = [FoodDay]+[OtFDay],ExtFDay = [ExtFDay]+[OtExtF];"
  MainComm.Execute
End If
'If optWorker.Value = False Then
If FrameCategory.Tag = "J" Or FrameCategory.Tag = "S" Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET FoodDay = 0,ExtFDay = 0;"
  MainComm.Execute
End If

If chkSummary.Value = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET WorkDay = 1;"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,WorkDay,LeaveDay,AttDay,THoliDay,AbsDay,FoodDay,ExtFDay,OTHrs,RestOt,OtFDay,OtExtF,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,TransAllow,DinnerAllow,TransDay,DeptName,SubDept)" _
        & " SELECT ComID,0,Count(EmpCode) AS TotalEmp,Sum(AttDay) AS TAttDay,Sum(THoliDay) AS TTHoliDay,Sum(AbsDay) AS TAbsDay,Sum(FoodDay) AS TFoodDay,Sum(ExtFDay) AS TExtFDay,Sum(OTHrs) AS TOTHrs,Sum(RestOt) AS TRestOt,Sum(OtFDay) AS TOtFDay," _
        & " Sum(OtExtF) AS TOtExtF,Sum(EmpEL) AS TEmpEL,Sum(EmpCL) AS TEmpCL,Sum(EmpSL) AS TEmpSL,Sum(EmpML) AS TEmpML,Sum(EmpNP) AS TEmpNP,Sum(TransAllow) AS TransAll,Sum(DinnerAllow) AS DinnerAll,Sum(TransDay) AS TTransDay,DeptName,SubDept, FROM Temp_M_Process_Final GROUP BY ComID,DeptName,SubDept;"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Final WHERE WorkDay = 1;"
  MainComm.Execute
  
  ''MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Final WHERE RestOT = 0;"
  ''MainComm.Execute
Else
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET Temp_M_Process_Final.EmpName = Employee_Information.Name,Temp_M_Process_Final.EmpDesig = Employee_Information.Designation" _
        & " FROM Employee_Information INNER JOIN Temp_M_Process_Final ON (Employee_Information.EmployeeCode = Temp_M_Process_Final.EmpCode) AND (Employee_Information.ComID = Temp_M_Process_Final.ComID);"
  MainComm.Execute
End If

strHeader = UCase("For the month of  " & cboMonth.Text & ", " & txtYear.Text)

If optStaff.Value = True Then
  strHeader = strHeader + " - STAFF"
ElseIf optJrMgt.Value = True Then
  strHeader = strHeader + " - JR. MANAGEMENT"
ElseIf optSrMgt.Value = True Then
  strHeader = strHeader + " - SR. MANAGEMENT"
Else
  strHeader = strHeader + " - WORKER"
End If

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "',SubHeader='" & strHeader & "';"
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

cboSubDept.SetFocus
Screen.MousePointer = vbDefault

'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
'    Set Report = Appl.OpenReport(ReportPath & "\rptDetailsIDNoEntry.rpt")
'    Report.SQLQueryString = "SELECT * FROM vieBillDetails WHERE IDNO='" & strIDNo & "' And IDDate='" & txtIDDate.Text & "' And Status='C' And CompID = " & bytCompID & " Order By RowNO"
   
If chkSummary.Value = 1 Then
  
  Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\monthly process summary.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "Attendance\ORGIN\monthly process summary.rpt"
Else

'  Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\monthly process.rpt")
  
  If optStaff.Value = True Then
  Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\monthly process_STAFF.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "Attendance\ORGIN\monthly process_STAFF.rpt"
  Else
  Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\monthly process.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "Attendance\ORGIN\monthly process.rpt"
  End If
End If

' Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'CrystalReport1.PrintReport
'
'Screen.MousePointer = vbDefault
End Sub
Private Sub cmdShow_Click()
    If strUserlogvar <> cnstUserlogvar Then Exit Sub
    
    cmdUpdate.Enabled = True
    cmdUpdate.SetFocus
End Sub
Private Sub cmdUpdate_Click()

Dim bytMonth As Byte, strDate As String, strJoinDt As String
Dim strDept As String, strSubDept As String, sngAttDay As Single
Dim strEmpSt As String, strDaySt As String * 1

    If Len(txtYear) = 0 Then
        MsgBox "Enter Year", vbInformation, cnstMsgInfo
        txtYear.SetFocus
        Exit Sub
    End If
    If Len(cboMonth) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonth.SetFocus
        Exit Sub
    End If
    If Len(cboDept) = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
        Exit Sub
    End If
    If Len(cboSubDept) = 0 And chkDept.Value = 0 Then
        MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
        Exit Sub
    End If

    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    Set r = New ADODB.Recordset
    Screen.MousePointer = vbHourglass
    
    If optSrMgt.Value = False Then
        If chkDept.Value = 1 Then
          StrRecord = "SELECT DeptName,SubDeptName FROM Salary_And_WagesN WHERE (([Month]='" & cboMonth.Text & "') AND EntryStatus='A' AND ([Year]='" & txtYear.Text & "')" _
                    & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & cboDept.Text & "'));"
        Else
          StrRecord = "SELECT DeptName,SubDeptName FROM Salary_And_WagesN WHERE (([Month]='" & cboMonth.Text & "') AND EntryStatus='A' AND ([Year]='" & txtYear.Text & "')" _
                    & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
        End If
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        r.Close
    End If
    
    If optSrMgt.Value = False Then
        StrRecord = "SELECT SalaryData FROM Lock_Data_Editing WHERE (([LockMonth]=" & cboMonth.ListIndex + 1 & ") AND ([LockYear]='" & txtYear.Text & "') AND (ComID=" & CompanyID & "));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            If r.Fields("SalaryData") = 1 Then
                MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
                Screen.MousePointer = vbDefault
                r.Close
                Exit Sub
            End If
        End If
        r.Close
    End If
    
    bytMonth = 0
    StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & cboMonth.Text & "' GROUP BY SLNo;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        bytMonth = r![SLNO]
        DaysInMonth = fncTotalDay(r!SLNO, txtYear.Text)
    End If
    r.Close

    StrRecord = "SELECT prMonth From Daily_Process_Status Where ((prYear=" & txtYear.Text & ")" _
          & " And (ComID=" & CompanyID & ") And (Status Is Null)) GROUP BY prMonth HAVING prMonth=" & bytMonth & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Daily Process Status is Empty", vbInformation, cnstMsgInfo
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
    r.Close

    StrRecord = "SELECT Min(prDate) AS FirstDt From Daily_Process_Status GROUP BY prMonth,prYear" _
          & " HAVING ((prMonth=" & bytMonth & ") AND (prYear=" & txtYear.Text & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then txtFrDate.Text = Format(r![FirstDt], cnstDtFrmtI)
    r.Close

    StrRecord = "SELECT Max(prDate) AS LastDt From Daily_Process_Status GROUP BY prMonth,prYear" _
          & " HAVING ((prMonth=" & bytMonth & ") AND (prYear=" & txtYear.Text & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then txtToDate.Text = Format(r![LastDt], cnstDtFrmtI)
    r.Close

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 1000
    
    MainConn.BeginTrans
        'MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Final;"
        MainComm.CommandText = "TRUNCATE TABLE Temp_M_Process_Final;"
        MainComm.Execute
  
        'MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Sub;"
        MainComm.CommandText = "TRUNCATE TABLE Temp_M_Process_Sub;"
        MainComm.Execute
  
        strDate = Format(txtFrDate.Text, cnstDtFrmtQ)
        strJoinDt = Format(txtToDate.Text, cnstDtFrmtQ)

        If chkDept.Value = 1 Then
          MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow,TransDay) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode," _
                & " Emp_Daily_Attendance.DailyDate,Emp_Daily_Attendance.TimeIn,Emp_Daily_Attendance.TimeOut,Emp_Daily_Attendance.LateHrs,Emp_Daily_Attendance.DailyHrs,Emp_Daily_Attendance.ValidOT,Emp_Daily_Attendance.RestOT,Emp_Daily_Attendance.ExtraOT,Emp_Daily_Attendance.TiffAllow," _
                & " Emp_Daily_Attendance.ShiftN,Emp_Daily_Attendance.IfFullOT,Emp_Daily_Attendance.BusAvail,Emp_Daily_Attendance.EmpStatus,Emp_Daily_Attendance.DayStatus,Emp_Daily_Attendance.TransAllow,Emp_Daily_Attendance.DinnerAllow,Emp_Daily_Attendance.TransDay FROM Employee_Information LEFT OUTER JOIN Emp_Daily_Attendance" _
                & " ON Employee_Information.ComID = Emp_Daily_Attendance.ComID AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID=" & CompanyID & ") AND (Emp_Daily_Attendance.DailyDate BETWEEN  '" & strDate & "' And '" & strJoinDt & "')" _
                & " AND (Employee_Information.Department='" & cboDept.Text & "') AND (Employee_Information.MLeft=0) AND (Employee_Information.MLeave=0) AND (Employee_Information.WStatus='" & FrameCategory.Tag & "'));"
        Else
          MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow,TransDay) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode," _
                & " Emp_Daily_Attendance.DailyDate,Emp_Daily_Attendance.TimeIn,Emp_Daily_Attendance.TimeOut,Emp_Daily_Attendance.LateHrs,Emp_Daily_Attendance.DailyHrs,Emp_Daily_Attendance.ValidOT,Emp_Daily_Attendance.RestOT,Emp_Daily_Attendance.ExtraOT,Emp_Daily_Attendance.TiffAllow," _
                & " Emp_Daily_Attendance.ShiftN,Emp_Daily_Attendance.IfFullOT,Emp_Daily_Attendance.BusAvail,Emp_Daily_Attendance.EmpStatus,Emp_Daily_Attendance.DayStatus,Emp_Daily_Attendance.TransAllow,Emp_Daily_Attendance.DinnerAllow,Emp_Daily_Attendance.TransDay FROM Employee_Information LEFT OUTER JOIN Emp_Daily_Attendance" _
                & " ON Employee_Information.ComID = Emp_Daily_Attendance.ComID AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID=" & CompanyID & ") AND (Emp_Daily_Attendance.DailyDate BETWEEN  '" & strDate & "' And '" & strJoinDt & "')" _
                & " AND (Employee_Information.Section='" & cboSubDept.Text & "') AND (Employee_Information.Department='" & cboDept.Text & "') AND (Employee_Information.MLeft=0) AND (Employee_Information.MLeave=0) AND (Employee_Information.WStatus='" & FrameCategory.Tag & "'));"
        End If
        MainComm.Execute

''      Update Dinner Allowance = 0
'        MainComm.CommandText = "SET NOCOUNT ON Update Temp_M_Process_Sub Set DinnerAllow = 0"
'        MainComm.Execute

'''     === From Back_Up_Emp_Daily_Attend Table ==='
''      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow,TransDay) SELECT Employee_Information.ComID,Employee_Information.EmployeeCode," _
''          & " Back_Up_Emp_Daily_Attend.DailyDate,Back_Up_Emp_Daily_Attend.TimeIn,Back_Up_Emp_Daily_Attend.TimeOut,Back_Up_Emp_Daily_Attend.LateHrs,Back_Up_Emp_Daily_Attend.DailyHrs,Back_Up_Emp_Daily_Attend.ValidOT,Back_Up_Emp_Daily_Attend.RestOT,Back_Up_Emp_Daily_Attend.ExtraOT,Back_Up_Emp_Daily_Attend.TiffAllow," _
''          & " Back_Up_Emp_Daily_Attend.ShiftN,Back_Up_Emp_Daily_Attend.IfFullOT,Back_Up_Emp_Daily_Attend.BusAvail,Back_Up_Emp_Daily_Attend.EmpStatus,Back_Up_Emp_Daily_Attend.DayStatus,Back_Up_Emp_Daily_Attend.TransAllow,Back_Up_Emp_Daily_Attend.DinnerAllow,Back_Up_Emp_Daily_Attend.TransDay FROM Employee_Information" _
''          & " INNER JOIN Back_Up_Emp_Daily_Attend ON Employee_Information.ComID = Back_Up_Emp_Daily_Attend.ComID AND Employee_Information.EmployeeCode = Back_Up_Emp_Daily_Attend.EmpCode WHERE ((Employee_Information.ComID=" & CompanyID & ") AND (Back_Up_Emp_Daily_Attend.DailyDate" _
''          & " BETWEEN  '" & strDate & "' And '" & strJoinDt & "') AND (Employee_Information.Section='" & cboSubDept.Text & "') AND (Employee_Information.Department='" & cboDept.Text & "') AND (Employee_Information.MLeft=0) AND (Employee_Information.WStatus='" & FrameCategory.Tag & "'));"
''      MainComm.Execute

'       === For Hide/NoHide OT (without Extra OT) ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET Temp_M_Process_Sub.ValidOT = Temp_M_Process_Sub.ValidOT+Temp_M_Process_Sub.RestOT,Temp_M_Process_Sub.RestOT = 0 FROM Temp_M_Process_Sub" _
              & " INNER JOIN Daily_Process_Status ON Temp_M_Process_Sub.DailyDate = Daily_Process_Status.prDate AND Temp_M_Process_Sub.ComID = Daily_Process_Status.ComID WHERE Daily_Process_Status.DayHide = 'N';"
        MainComm.Execute

'       === For Absent Days (if whole month absent) ==='
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Sub(ComID,EmpCode,DailyDate,DayStatus) SELECT ComID,EmpCode,'" & strDate & "' AS DailyDate,'D' AS DayStatus FROM Temp_M_Process_Sub GROUP BY ComID,EmpCode;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET TimeIn='00:00', EmpStatus='A' WHERE (ShiftN='Y') AND (TimeIn < '12:00') AND (TimeOut = '00:00');"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Sub WHERE (TimeIn = '00:00') AND (TimeOut = '00:00');"
        MainComm.Execute

'       === Update Absent Days ==='
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Absent_Update;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Absent_Update(ComID,EmpCode,DailyDate,EmpStatus) SELECT DISTINCT Temp_M_Process_Sub.ComID,Temp_M_Process_Sub.EmpCode,Daily_Process_Status.prDate,Daily_Process_Status.Status" _
              & " FROM Temp_M_Process_Sub INNER JOIN Daily_Process_Status ON Temp_M_Process_Sub.ComID = Daily_Process_Status.ComID WHERE (Daily_Process_Status.prDate BETWEEN '" & strDate & "' And '" & strJoinDt & "')" _
              & " AND ((Daily_Process_Status.Status='W') OR (Daily_Process_Status.Status='G')) ;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Absent_Update(ComID,EmpCode,DailyDate,EmpStatus) SELECT DISTINCT Temp_M_Process_Sub.ComID,Temp_M_Process_Sub.EmpCode,Daily_Process_Status.prDate,'A' AS EmpStatus" _
              & " FROM Temp_M_Process_Sub INNER JOIN Daily_Process_Status ON Temp_M_Process_Sub.ComID = Daily_Process_Status.ComID WHERE (Daily_Process_Status.prDate BETWEEN '" & strDate & "' And '" & strJoinDt & "')" _
              & " AND (Daily_Process_Status.Status <> 'W') AND (Daily_Process_Status.Status <> 'G');"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Sub WHERE DayStatus = 'D';"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Absent_Update FROM Temp_Absent_Update INNER JOIN Temp_M_Process_Sub ON Temp_Absent_Update.DailyDate = Temp_M_Process_Sub.DailyDate" _
              & " AND Temp_Absent_Update.EmpCode = Temp_M_Process_Sub.EmpCode AND Temp_Absent_Update.ComID = Temp_M_Process_Sub.ComID;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,TransAllow,DinnerAllow) SELECT ComID,EmpCode,DailyDate," _
              & " '00:00' AS TimeIn,'00:00' AS TimeOut,'00:00' AS LateHrs,'00:00' AS DailyHrs,'00:00' AS ValidOT,'00:00' AS RestOT,'00:00' AS ExtraOT,'N' AS TiffAllow,'N' AS ShiftN,'N' AS IfFullOT,'N' AS BusAvail,EmpStatus,0 AS TransAllow,0 AS DinnerAllow FROM Temp_Absent_Update;"
        MainComm.Execute

        '=== Update Default Day Off ==='

        MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.EmpStatus = (CASE WHEN A.TimeIn = '00:00' AND A.TimeOut = '00:00' THEN 'A' WHEN A.DailyHrs >= '06:00' THEN 'P' WHEN A.DailyHrs BETWEEN '04:00' AND '05:59' THEN 'H' ELSE '-' END)," _
                             & " A.DayStatus = 'R' FROM Temp_M_Process_Sub A INNER JOIN Emp_Default_Day_Off B ON A.EmpCode = B.EmpCode AND A.ComID = B.ComID WHERE ((A.EmpStatus = 'W') AND (A.DailyDate > '01-MAR-2015'));"
        MainComm.Execute
        MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.EmpStatus = 'O',A.DayStatus = 'O' FROM Temp_M_Process_Sub A INNER JOIN Emp_Default_Day_Off B ON A.EmpCode = B.EmpCode AND A.ComID = B.ComID WHERE (UPPER(CONVERT(VARCHAR(3),DATENAME(DW,A.DailyDate))) = UPPER(CONVERT(VARCHAR(3),B.DayOff)) AND (A.DailyDate > '01-MAR-2015'));"
        MainComm.Execute

        '=== Update Day Off ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET Temp_M_Process_Sub.EmpStatus = Emp_Day_Off_Entry.Status FROM Emp_Day_Off_Entry WHERE ((Temp_M_Process_Sub.DailyDate = Emp_Day_Off_Entry.DateOff)" _
              & " AND (Temp_M_Process_Sub.EmpCode = Emp_Day_Off_Entry.EmpCode) AND (Temp_M_Process_Sub.ComID = Emp_Day_Off_Entry.ComID));"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET Temp_M_Process_Sub.EmpStatus = (CASE WHEN Temp_M_Process_Sub.TimeIn = '00:00' AND Temp_M_Process_Sub.TimeOut = '00:00' THEN 'A' WHEN Temp_M_Process_Sub.DailyHrs >= '06:00' THEN 'P' WHEN Temp_M_Process_Sub.DailyHrs BETWEEN '04:00' AND '05:59' THEN 'H' ELSE '-' END)," _
              & " Temp_M_Process_Sub.DayStatus = 'R' FROM Emp_Day_Off_Entry WHERE ((Temp_M_Process_Sub.DailyDate = Emp_Day_Off_Entry.DateWH) AND (Temp_M_Process_Sub.EmpCode = Emp_Day_Off_Entry.EmpCode) AND (Temp_M_Process_Sub.ComID = Emp_Day_Off_Entry.ComID));"
        MainComm.Execute
        
'       === Update 'NP' (If JoinDate > ToDate / Between From and ToDate) ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET Temp_M_Process_Sub.EmpStatus = 'NA' FROM Temp_M_Process_Sub INNER JOIN Employee_Information ON Temp_M_Process_Sub.EmpCode = Employee_Information.EmployeeCode" _
              & " AND Temp_M_Process_Sub.ComID = Employee_Information.ComID WHERE (Employee_Information.JoiningDate > '" & strJoinDt & "');"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET Temp_M_Process_Sub.EmpStatus = 'NA' FROM Temp_M_Process_Sub INNER JOIN Employee_Information ON Temp_M_Process_Sub.EmpCode = Employee_Information.EmployeeCode" _
              & " AND Temp_M_Process_Sub.ComID = Employee_Information.ComID WHERE (Employee_Information.JoiningDate Between '" & strDate & "' And '" & strJoinDt & "') AND (Temp_M_Process_Sub.DailyDate < Employee_Information.JoiningDate);"
        MainComm.Execute

'       === Update Leave Days ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET Temp_M_Process_Sub.EmpStatus = Emp_Leave_Entry.LType,Temp_M_Process_Sub.TimeIn='00:00',Temp_M_Process_Sub.TimeOut='00:00',Temp_M_Process_Sub.LateHrs='00:00',Temp_M_Process_Sub.DailyHrs='00:00'," _
              & " Temp_M_Process_Sub.ValidOT='00:00',Temp_M_Process_Sub.RestOT='00:00',Temp_M_Process_Sub.TransAllow=0,Temp_M_Process_Sub.DinnerAllow=0 FROM Emp_Leave_Entry WHERE ((Temp_M_Process_Sub.DailyDate Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate)" _
              & " AND (Temp_M_Process_Sub.EmpCode = Emp_Leave_Entry.EmpCode) AND (Temp_M_Process_Sub.ComID = Emp_Leave_Entry.ComID) AND (Emp_Leave_Entry.LType<>'NW') AND (Emp_Leave_Entry.DayHalf=0) AND (Emp_Leave_Entry.LateAtt=0));"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET Temp_M_Process_Sub.EmpStatus = Emp_Leave_Entry.LType,Temp_M_Process_Sub.DailyHrs='00:00',Temp_M_Process_Sub.ValidOT='00:00',Temp_M_Process_Sub.RestOT='00:00',Temp_M_Process_Sub.TransAllow=0," _
              & " Temp_M_Process_Sub.DinnerAllow=0 FROM Emp_Leave_Entry WHERE ((Temp_M_Process_Sub.DailyDate Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate) AND (Temp_M_Process_Sub.EmpCode = Emp_Leave_Entry.EmpCode) AND (Temp_M_Process_Sub.ComID = Emp_Leave_Entry.ComID)" _
              & " AND ((Emp_Leave_Entry.LType='NW') OR (Emp_Leave_Entry.DayHalf=1)));"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET Temp_M_Process_Sub.DayStatus = Daily_Process_Status.Status FROM Daily_Process_Status" _
              & " WHERE Temp_M_Process_Sub.DailyDate = Daily_Process_Status.prDate AND Temp_M_Process_Sub.ComID = Daily_Process_Status.ComID AND Temp_M_Process_Sub.DayStatus IS NULL;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET DayStatus = 'R' WHERE DayStatus IS NULL;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET Temp_M_Process_Sub.DayHide = Daily_Process_Status.DayHide FROM Daily_Process_Status" _
              & " INNER JOIN Temp_M_Process_Sub ON Daily_Process_Status.prDate = Temp_M_Process_Sub.DailyDate AND Daily_Process_Status.ComID = Temp_M_Process_Sub.ComID;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET DayHide = 'N' WHERE DayHide IS NULL;"
        MainComm.Execute
       
'       === TiffAllow = 'N' (Between 02-Sep-2008 and 30-Sep-2008) ==='
'        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Sub SET TiffAllow = 'N' WHERE DailyDate BETWEEN '02-Sep-2008' AND '30-Sep-2008';"
'        MainComm.Execute

'       === Save into Temp Final Table ==='
        strDaySt = "W"
        ''If chk30Days.Value = 1 Then strDaySt = "S"
        If optStaff.Value = True Then strDaySt = "F"
        If optJrMgt.Value = True Then strDaySt = "J"
        If optSrMgt.Value = True Then strDaySt = "A"

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_M_Process_Final(ComID,EmpCode,AttBonus) SELECT ComID,EmpCode,'" & strDaySt & "' AS WorS FROM Temp_M_Process_Sub GROUP BY ComID,EmpCode;"
        MainComm.Execute

        MainComm.CommandText = "Exec prcUpdateMProcessFinal " & PeriodYear & ""
        MainComm.Execute
       
        If cboDept = "TRANSPORT" Then
          MainComm.CommandText = "Exec prcUpdateMProcessFinalTrans " & PeriodYear & ""
          MainComm.Execute
        End If

'       === If No Hide OT (For Food Day, Food Allow) ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET FoodDay = ([FoodDay]+[OtFDay]),ExtFDay = ([ExtFDay]+[OtExtF]);"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_M_Process_Final SET OtFDay = 0,OtExtF = 0;"
        MainComm.Execute

'       === Delete & Update Main Table ==='
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_M_Process_Final WHERE (AttDay+LeaveDay) < 1;"
        MainComm.Execute

        If chkDept.Value = 1 Then
          MainComm.CommandText = "SET NOCOUNT ON DELETE Emp_Monthly_AttendN FROM Emp_Monthly_AttendN INNER JOIN Employee_Information ON Emp_Monthly_AttendN.ComID = Employee_Information.ComID" _
                & " AND Emp_Monthly_AttendN.EmpCode = Employee_Information.EmployeeCode WHERE ((Emp_Monthly_AttendN.ComID=" & CompanyID & ") AND (Emp_Monthly_AttendN.dtMonth='" & cboMonth.Text & "')" _
                & " AND (Emp_Monthly_AttendN.dtYear='" & txtYear.Text & "') AND (Emp_Monthly_AttendN.DeptName='" & cboDept.Text & "') AND (Emp_Monthly_AttendN.WStatus='" & FrameCategory.Tag & "'));"
        Else
          MainComm.CommandText = "SET NOCOUNT ON DELETE Emp_Monthly_AttendN FROM Emp_Monthly_AttendN INNER JOIN Employee_Information ON Emp_Monthly_AttendN.ComID = Employee_Information.ComID" _
                & " AND Emp_Monthly_AttendN.EmpCode = Employee_Information.EmployeeCode WHERE ((Emp_Monthly_AttendN.ComID=" & CompanyID & ") AND (Emp_Monthly_AttendN.dtMonth='" & cboMonth.Text & "')" _
                & " AND (Emp_Monthly_AttendN.dtYear='" & txtYear.Text & "') AND (Emp_Monthly_AttendN.DeptName='" & cboDept.Text & "') AND (Emp_Monthly_AttendN.SubDept='" & cboSubDept.Text & "') AND (Emp_Monthly_AttendN.WStatus='" & FrameCategory.Tag & "'));"
        End If
        MainComm.Execute
        
        ''Code off For General Salary Attendance
''        Dim strDeductDay As Integer
''        strDeductDay = 3    '' Deduct 3 Days For 1 Present + 2 Friday
''        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Monthly_AttendN(ComID,dtMonth,dtYear,EmpCode,WorkDay,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,AttBonus,OTHrs,RestOt,OtFDay,OtExtF," _
''            & " EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept,TransAllow,DinnerAllow, Wstatus) SELECT ComID,'" & cboMonth.Text & "' AS dtMonth,'" & txtYear.Text & "' AS dtYear,EmpCode,WorkDay,AttDay-" & strDeductDay & ",LeaveDay," _
''            & " THoliDay,AbsDay+" & strDeductDay & ",FoodDay,ExtFDay,AttBonus,OTHrs,RestOt,OtFDay,OtExtF,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept, TransAllow, DinnerAllow, '" & FrameCategory.Tag & "' FROM Temp_M_Process_Final;"
''        MainComm.Execute

        ''Code off For Advance Salary Attendance
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Monthly_AttendN(ComID,dtMonth,dtYear,EmpCode,WorkDay,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,AttBonus,OTHrs,RestOt,OtFDay,OtExtF," _
              & " EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept,TransAllow,DinnerAllow,Wstatus) SELECT ComID,'" & cboMonth.Text & "' AS dtMonth,'" & txtYear.Text & "' AS dtYear,EmpCode,WorkDay,AttDay,LeaveDay," _
              & " THoliDay,AbsDay,FoodDay,ExtFDay,AttBonus,OTHrs,RestOt,OtFDay,OtExtF,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept, TransAllow, DinnerAllow, '" & FrameCategory.Tag & "' FROM Temp_M_Process_Final;"
        MainComm.Execute

'''     === Delete & Update Temp Table ==='
''      MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Emp_Monthly_AttendN FROM Temp_Emp_Monthly_AttendN INNER JOIN Employee_Information ON Temp_Emp_Monthly_AttendN.ComID = Employee_Information.ComID" _
''          & " AND Temp_Emp_Monthly_Attend.EmpCode = Employee_Information.EmployeeCode WHERE ((Temp_Emp_Monthly_Attend.ComID=" & CompanyID & ") AND (Temp_Emp_Monthly_Attend.dtMonth='" & cboMonth.Text & "')" _
''          & " AND (Temp_Emp_Monthly_Attend.dtYear='" & txtYear.Text & "') AND (Temp_Emp_Monthly_Attend.DeptName='" & cboDept.Text & "') AND (Temp_Emp_Monthly_Attend.SubDept='" & cboSubDept.Text & "') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "'));"
''      MainComm.Execute

''      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Monthly_Attend(ComID,dtMonth,dtYear,EmpCode,WorkDay,AttDay,LVDay,GHDay,AbsDay,FoodDay,ExtFDay,AttBonus,OTHrs,RestOt,OtFDay,OtExtF," _
''          & " EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept,TransAllow,DinnerAllow) SELECT ComID,'" & cboMonth.Text & "' AS dtMonth,'" & txtYear.Text & "' AS dtYear,EmpCode,WorkDay,AttDay,LeaveDay," _
''          & " THoliDay,AbsDay,FoodDay,ExtFDay,AttBonus,OTHrs,RestOt,OtFDay,OtExtF,EmpEL,EmpCL,EmpSL,EmpML,EmpNP,DeptName,SubDept,TransAllow,DinnerAllow FROM Temp_M_Process_Final;"
''      MainComm.Execute
'''     =================================='
    MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
      MsgBox Err.Description, vbCritical, cnstMsgErDB
      MainConn.RollbackTrans
      Screen.MousePointer = vbDefault
      Err.Number = 0
      Exit Sub
    End If

    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo
    Screen.MousePointer = vbDefault
    Set r = Nothing
    chkDept.Value = 0
'    cmdUpdate.Enabled = False
    cboSubDept.SetFocus
End Sub

Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Monthly Attendance C"
  
  ''---------------------
'  Set r = New ADODB.Recordset
'StrRecord = "SELECT Editstatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
'r.Open StrRecord, MainConn, adOpenStatic
'If r![Editstatus] = 1 Then
'  cmdUpdate.Enabled = True
'  Else
'   cmdUpdate.Enabled = False
'   End If
'   r.Close

''-------------------

  Call prcMonthName(cboMonth)
  cboMonth.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
  
  Call DeptName(cboDept)
  txtYear.Text = PeriodYear
  ' Call prcConReport(CrystalReport1)
  
  If boRptBuyer = True Then cmdOT.Visible = False
  
  Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJrMgt.Enabled = True
    Else
    optJrMgt.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSrMgt.Enabled = True
    Else
    optSrMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
'  If boSRMgt = False And CompanyID = 1 Then
'    optJrMgt.Enabled = False
'    optSrMgt.Enabled = False
'  ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'         ElseIf boSRMgt = False And CompanyID = 3 Then
'  End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmMonthlyProcess = Nothing
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
    chk30Days.Value = 1
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
    chk30Days.Value = 0
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
    chk30Days.Value = 1
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
    chk30Days.Value = 1
End Sub

Private Sub txtYear_GotFocus()
  SendKeys "{Home}+{End}"
End Sub

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub

Private Sub txtYear_LostFocus()
  If Len(txtYear) = 0 Then Exit Sub
  txtYear.Text = Trim(txtYear.Text)
''  If CInt(txtYear.Text) < 2001 Or CInt(txtYear.Text) > 2015 Then
''    MsgBox "Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''    txtYear.SetFocus
''  End If
End Sub

