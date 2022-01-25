VERSION 5.00
Begin VB.Form frmrptYealyAttendanceSummary 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6585
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   5700
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6585
   ScaleWidth      =   5700
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   2415
      Left            =   240
      TabIndex        =   14
      Top             =   2640
      Width           =   5175
      Begin VB.CheckBox ChkHalf 
         Caption         =   "Half"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   375
         Left            =   4200
         TabIndex        =   25
         Top             =   240
         Width           =   855
      End
      Begin VB.ComboBox cmbSubDepartment 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   330
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   1500
         Width           =   2955
      End
      Begin VB.ComboBox cmbDepartment 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   330
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   1080
         Width           =   2955
      End
      Begin VB.ComboBox cmbYear 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   330
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Tag             =   "0"
         Top             =   240
         Width           =   2175
      End
      Begin VB.ComboBox cmbEmployeeCode 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   330
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1920
         Width           =   2955
      End
      Begin VB.ComboBox cmbMonth 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   330
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   660
         Width           =   2175
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Sub-Department  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   24
         Top             =   1530
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Department  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   23
         Top             =   1140
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Year  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   22
         Top             =   300
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Employee Code  : "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   21
         Top             =   1950
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Month  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   20
         Top             =   720
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   240
      TabIndex        =   9
      Top             =   1920
      Width           =   5175
      Begin VB.CheckBox Chkabs 
         Caption         =   "Absent Summary"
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
         TabIndex        =   10
         Top             =   240
         Width           =   3615
      End
   End
   Begin VB.CheckBox chkMonthlyAttend 
      Caption         =   "Monthly Attendance"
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
      Height          =   225
      Left            =   2280
      TabIndex        =   8
      Top             =   5160
      Width           =   2145
   End
   Begin VB.CommandButton cmdRefresh 
      BackColor       =   &H00C0C000&
      Caption         =   "&Refresh"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   120
      TabIndex        =   7
      Top             =   5820
      Width           =   1335
   End
   Begin VB.Frame FrameCategory 
      Caption         =   " :: Employee Category :: "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   675
      Left            =   270
      TabIndex        =   6
      Tag             =   "W"
      Top             =   1170
      Width           =   5145
      Begin VB.OptionButton optSM 
         Caption         =   "SR. Mgt"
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
         Height          =   315
         Left            =   3570
         TabIndex        =   3
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Worker"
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
         Height          =   315
         Left            =   300
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1125
      End
      Begin VB.OptionButton optStaff 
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
         Height          =   315
         Left            =   1410
         TabIndex        =   1
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton optJM 
         Caption         =   "JR. Mgt"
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
         Height          =   315
         Left            =   2310
         TabIndex        =   2
         Top             =   240
         Width           =   975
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
      Height          =   420
      Left            =   2880
      TabIndex        =   5
      Top             =   5820
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "&Preview"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   4290
      TabIndex        =   4
      Top             =   5820
      Width           =   1305
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   13
      Top             =   5640
      Width           =   6015
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   " Employee Attendance Summary"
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
      Left            =   105
      TabIndex        =   12
      Top             =   240
      Width           =   4815
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   6015
   End
End
Attribute VB_Name = "frmrptYealyAttendanceSummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub chkMonthlyAttend_Click()
    If chkMonthlyAttend.Value = 0 Then
        CmbMonth.Enabled = False
    Else
        CmbMonth.Enabled = True
    End If
End Sub

Private Sub cmbDepartment_Click()
    cmbEmployeeCode.Clear
    cmbSubDepartment.Clear

    If Len(CmbDepartment.Text) = 0 Then Exit Sub
    Call SubDeptName(cmbSubDepartment, CmbDepartment)
End Sub

Private Sub CmbMonth_Click()
    cmbYear.Tag = fncTotalDay(CmbMonth.ListIndex + 1, cmbYear.Text)
End Sub

Private Sub cmbSubDepartment_Click()
    cmbEmployeeCode.Clear
    If Len(cmbSubDepartment.Text) = 0 Then Exit Sub
    Call empcode(cmbEmployeeCode, CmbDepartment.Text, cmbSubDepartment.Text, FrameCategory.Tag)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
On Error GoTo x
    If fncBlank = True Then Exit Sub
    
'    Screen.MousePointer = vbHourglass
    
    Set r = New Recordset
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    Set Rs_rpt = New ADODB.Recordset
    MainComm.CommandTimeout = 500
    
'    With CrystalReport1

    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    If Chkabs.Value = 0 Then
    
        If chkMonthlyAttend.Value = 0 Then
            If Len(cmbEmployeeCode.Text) > 0 Then
            Set Report = Appl.OpenReport(ReportPath & "\rptYearlyAttendanceSummary_Ind.rpt")
'                .ReportFileName = ReportPath + "rptYearlyAttendanceSummary_Ind.rpt"
'                .PrintFileName = ReportPath + "rptYearlyAttendanceSummary_Ind.rpt"
'                 Report.SQLQueryString = "Select * from viewYearlyAttendanceSummary Where Comid = " & CompanyID & " and Department = '" & cmbDepartment.Text & "'  and Section = '" & cmbSubDepartment.Text & "' and EmpCode = '" & cmbEmployeeCode.Text & "' and dtYear = " & cmbYear.Text & "  AND WSTATUS = '" & FrameCategory.Tag & "' Order By MonthNo"
                
                
                
               Mysql = "Select * from viewYearlyAttendanceSummary Where Comid = " & CompanyID & " and Department = '" & CmbDepartment.Text & "'  and Section = '" & cmbSubDepartment.Text & "' and EmpCode = '" & cmbEmployeeCode.Text & "' and dtYear = " & cmbYear.Text & "  AND WSTATUS = '" & FrameCategory.Tag & "' Order By MonthNo"
               Rs_rpt.Open Mysql, MainConn, 3, 3
''             MainComm.CommandText = "Truncate TABLE Temp_YearlyAttendanceSummary_2"
''             MainComm.Execute--off
''             MainComm.CommandText = "INSERT INTO Temp_YearlyAttendanceSummary_2 " & Mysql & ";"
''            MainComm.Execute--off
            
            
            Else
            
            Set Report = Appl.OpenReport(ReportPath & "\rptYearlyAttendanceSummary_All.rpt")
'                 Report.SQLQueryString = "Select * from viewYearlyAttendanceSummary Where Comid = " & CompanyID & " and Department = '" & cmbDepartment.Text & "'  and Section = '" & cmbSubDepartment.Text & "' and dtYear = " & cmbYear.Text & " AND WSTATUS = '" & FrameCategory.Tag & "' Order By Department, Section, EmpCode"
'                .ReportFileName = ReportPath + "rptYearlyAttendanceSummary_All.rpt"
'                .PrintFileName = ReportPath + "rptYearlyAttendanceSummary_All.rpt"
            
                Mysql = "Select * from viewYearlyAttendanceSummary Where Comid = " & CompanyID & " and Department = '" & CmbDepartment.Text & "'  and Section = '" & cmbSubDepartment.Text & "' and dtYear = " & cmbYear.Text & " AND WSTATUS = '" & FrameCategory.Tag & "' Order By Department, Section, EmpCode"
                Rs_rpt.Open Mysql, MainConn, 3, 3
''            MainComm.CommandText = "Truncate TABLE Temp_YearlyAttendanceSummary_2"
''             MainComm.Execute--off
''            MainComm.CommandText = "INSERT INTO Temp_YearlyAttendanceSummary_2 " & Mysql & ";"
''            MainComm.Execute--off
             
            
            
            End If
        Else
            MainComm.CommandText = "Select Count(EmployeeCode) From Temp_Emp_Attendance_Sum"
            Set r = MainComm.Execute
            If r.Fields(0).Value > 0 Then
                MsgBox "Another Process Running. Please Wait...", vbCritical, App.Title
                Screen.MousePointer = vbNormal
                Set r = Nothing
                Set MainComm = Nothing
                Exit Sub
            End If
        
            MainComm.CommandText = "Exec prcEmpAttSum " & CompanyID & ", '" & CmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & FrameCategory.Tag & "'," & cmbYear.Text & ",'" & CmbMonth.Text & "', " & cmbYear.Tag & ""
            MainComm.Execute
            
            Set Report = Appl.OpenReport(ReportPath & "\rptMonthlyAttendSum.rpt")
'            Report.SQLQueryString = "Select * from Temp_Emp_Attendance_Sum Order By SubDeptName, EmployeeCode"
                
'            .ReportFileName = ReportPath + "rptMonthlyAttendSum.rpt"
'            .PrintFileName = ReportPath + "rptMonthlyAttendSum.rpt"
'
            Mysql = "Select * from Temp_Emp_Attendance_Sum Order By SubDeptName, EmployeeCode"
            Rs_rpt.Open Mysql, MainConn, 3, 3
            
''            MainComm.CommandText = "Truncate TABLE Temp_Emp_Attendance_Sum_2"
''             MainComm.Execute--off
''
''
''
''            MainComm.CommandText = "INSERT INTO Temp_Emp_Attendance_Sum_2 " & Mysql & ";"
''            MainComm.Execute--off
            
        
        
        End If
            
            
'          Mysql
            
        
        ElseIf Chkabs.Value = 1 Then
            
            If ChkHalf.Value = 1 Then
            
            Set Report = Appl.OpenReport(ReportPath & "\rptAbsentsummary_6m.rpt")
'            Report.SQLQueryString = "Select * from Rptabs_6m where year='" & cmbYear.Text & "' AND dept='" & cmbDepartment.Text & "' AND  subdept='" & cmbSubDepartment.Text & "' AND  WSTATUS = '" & FrameCategory.Tag & "' Order By dept,SubDept, EmpCode"
    
'            .ReportFileName = ReportPath + "rptAbsentsummary_6m.rpt"
'            .PrintFileName = ReportPath + "rptAbsentsummary_6m.rpt"
             Mysql = "Select * from Rptabs_6m where year='" & cmbYear.Text & "' AND dept='" & CmbDepartment.Text & "' AND  subdept='" & cmbSubDepartment.Text & "' AND  WSTATUS = '" & FrameCategory.Tag & "' Order By dept,SubDept, EmpCode"
            
            Rs_rpt.Open Mysql, MainConn, 3, 3
            
''             MainComm.CommandText = "Truncate Table Temp_Rptabs_6m_2"
''             MainComm.Execute--off
''
''
''            MainComm.CommandText = "INSERT INTO Temp_Rptabs_6m_2 " & Mysql & ";"
''            MainComm.Execute--off
            
            
            Else
            
            
            
            Set Report = Appl.OpenReport(ReportPath & "\rptAbsentsummary.rpt")
'            Report.SQLQueryString = "Select * from Rptabs where year='" & cmbYear.Text & "' AND dept='" & cmbDepartment.Text & "' AND  subdept='" & cmbSubDepartment.Text & "' AND  WSTATUS = '" & FrameCategory.Tag & "' Order By dept,SubDept, EmpCode"
            


'            .ReportFileName = ReportPath + "rptAbsentsummary.rpt"
'            .PrintFileName = ReportPath + "rptAbsentsummary.rpt"
             
             
             Mysql = "Select * from Rptabs where year='" & cmbYear.Text & "' AND dept='" & CmbDepartment.Text & "' AND  subdept='" & cmbSubDepartment.Text & "' AND  WSTATUS = '" & FrameCategory.Tag & "' Order By dept,SubDept, EmpCode"
             Rs_rpt.Open Mysql, MainConn, 3, 3
''             MainComm.CommandText = "Truncate Table Temp_Rptabs_2"
''                MainComm.Execute --off
''
''             MainComm.CommandText = "INSERT INTO Temp_Rptabs_2 " & Mysql & ";"
''             MainComm.Execute --off
            
             
             End If
        
        
        End If


    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
   Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    Report.DiscardSavedData
   
    frmMainReport.CRVIEWER.ViewReport
    
'    Set r = Nothing
'    Set MainComm = Nothing
'
    frmMainReport.Show 1
    
'        .SQLQuery = Mysql
'        .Destination = crptToWindow
'        .PrintReport
'    End With
    
    
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
    MainComm.CommandText = "Truncate Table Temp_Emp_Attendance_Sum"
     MainComm.Execute
'
    Set r = Nothing
    Set MainComm = Nothing
'    Screen.MousePointer = vbNormal
Exit Sub
x:
Screen.MousePointer = vbNormal
MsgBox Err.Description, App.Title
Set r = Nothing
Set MainComm = Nothing
End Sub

Private Sub cmdRefresh_Click()
    Call optWorker_Click
    cmbYear.ListIndex = -1
    CmbMonth.ListIndex = -1
    
    CmbDepartment.ListIndex = -1
    cmbSubDepartment.Clear
    cmbEmployeeCode.Clear
End Sub

Private Sub Form_Load()
    Call prcMakeCenter(Me)
'    ' Call prcConReport(CrystalReport1)
    
'    Call prcAddIncrementYear(cmbYear)
     Call prcYearName(cmbYear)
'    cmbYear.Text = PeriodYear
    Call prcMonthName(CmbMonth)
    
    Call DeptName(CmbDepartment)
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJM.Enabled = True
    Else
    optJM.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSM.Enabled = True
    Else
    optSM.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmrptYealyAttendanceSummary = Nothing
End Sub

Private Sub optJM_Click()
    FrameCategory.Tag = "J"
    
    optWorker.FontBold = False
    optStaff.FontBold = False
    optJM.FontBold = True
    optSM.FontBold = False
End Sub

Private Sub optJM_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSM_Click()
    FrameCategory.Tag = "S"
    
    optWorker.FontBold = False
    optStaff.FontBold = False
    optJM.FontBold = False
    optSM.FontBold = True
End Sub

Private Sub optSM_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
    
    optWorker.FontBold = False
    optStaff.FontBold = True
    optJM.FontBold = False
    optSM.FontBold = False
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
    
    optWorker.FontBold = True
    optStaff.FontBold = False
    optJM.FontBold = False
    optSM.FontBold = False
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Function fncBlank() As Boolean
fncBlank = True
    If chkMonthlyAttend.Value = 0 Then
        If Len(cmbYear.Text) = 0 Then
            MsgBox "You should provide year.", vbCritical, App.Title
            cmbYear.SetFocus
        Exit Function
        End If
    
        If Len(CmbDepartment.Text) = 0 Then
            MsgBox "You should provide department name.", vbCritical, App.Title
            CmbDepartment.SetFocus
        Exit Function
        End If
        
        If Len(cmbSubDepartment.Text) = 0 Then
            MsgBox "You should provide sub-department name.", vbCritical, App.Title
            cmbSubDepartment.SetFocus
        Exit Function
        End If
    
''      If Len(cmbEmployeeCode.Text) = 0 Then
''          MsgBox "You should provide employee code.", vbCritical, App.Title
''          cmbEmployeeCode.SetFocus
''      Exit Sub
''      End If
    Else
        If Len(cmbYear.Text) = 0 Then
            MsgBox "You should provide year.", vbCritical, App.Title
            cmbYear.SetFocus
        Exit Function
        End If
        
        If Len(CmbMonth.Text) = 0 Then
            MsgBox "You should provide month.", vbCritical, App.Title
            CmbMonth.SetFocus
        Exit Function
        End If
    
        If Len(CmbDepartment.Text) = 0 Then
            MsgBox "You should provide department name.", vbCritical, App.Title
            CmbDepartment.SetFocus
        Exit Function
        End If
    End If
fncBlank = False
End Function
