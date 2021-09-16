VERSION 5.00
Begin VB.Form frmMonthlyProcessdinner 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5733
   ClientLeft      =   2964
   ClientTop       =   2613
   ClientWidth     =   6084
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.51
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5733
   ScaleWidth      =   6084
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.CommandButton cmdshow2 
      Caption         =   "&B"
      Height          =   375
      Left            =   6480
      TabIndex        =   24
      Top             =   4680
      Width           =   375
   End
   Begin VB.CommandButton Beupdate 
      Caption         =   "&Before  Update"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1920
      TabIndex        =   23
      Top             =   5040
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      Height          =   735
      Left            =   240
      TabIndex        =   21
      Top             =   1800
      Width           =   5535
      Begin VB.CheckBox AllDept 
         Caption         =   "All Department Report"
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
         Height          =   345
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Width           =   2535
      End
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   240
      TabIndex        =   10
      Top             =   2640
      Width           =   5535
      Begin VB.ComboBox cboSubDept 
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
         Left            =   1770
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   1320
         Width           =   3045
      End
      Begin VB.ComboBox cboDept 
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
         Left            =   1770
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   840
         Width           =   3045
      End
      Begin VB.ComboBox cboMonth 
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
         Left            =   2730
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   360
         Width           =   2085
      End
      Begin VB.TextBox txtYear 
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
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   11
         Top             =   360
         Width           =   885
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
         Left            =   1500
         TabIndex        =   20
         Top             =   1320
         Width           =   255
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
         Left            =   360
         TabIndex        =   19
         Top             =   1320
         Width           =   975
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
         Left            =   360
         TabIndex        =   18
         Top             =   840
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
         Left            =   1500
         TabIndex        =   17
         Top             =   840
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
         Left            =   390
         TabIndex        =   16
         Top             =   360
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
         Index           =   3
         Left            =   1530
         TabIndex        =   15
         Top             =   360
         Width           =   255
      End
   End
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
      Caption         =   "&U"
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
      Left            =   6480
      TabIndex        =   8
      Top             =   5160
      Width           =   345
   End
   Begin VB.Frame FrameCategory 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   240
      TabIndex        =   7
      Tag             =   "W"
      Top             =   1080
      Width           =   5565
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
         Left            =   4080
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
         Left            =   2640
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
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00FFFFFF&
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
      Height          =   495
      Left            =   3360
      TabIndex        =   5
      Top             =   5040
      Width           =   1185
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00FFFFFF&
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
      Height          =   495
      Left            =   720
      TabIndex        =   4
      Top             =   5040
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00FFFFFF&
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
      Height          =   495
      Left            =   4560
      TabIndex        =   6
      Top             =   5040
      Width           =   1185
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Monthly Dinner Bill"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   495
      Left            =   120
      TabIndex        =   26
      Top             =   240
      Width           =   3615
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   25
      Top             =   0
      Width           =   7455
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   6240
      Y1              =   4800
      Y2              =   4800
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   6240
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      BeginProperty Font 
         Name            =   "Comic Sans MS"
         Size            =   14.27
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      TabIndex        =   9
      Top             =   4800
      Width           =   6375
   End
End
Attribute VB_Name = "frmMonthlyProcessdinner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DaysInMonth As Integer
Dim monthid As Integer
Private Sub Beupdate_Click()

If Len(TxtYear) = 0 Then
  MsgBox "Enter Year", vbInformation, cnstMsgInfo
  TxtYear.SetFocus
  Exit Sub
End If
If Len(cboMonth) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
Call CALLMonth


On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 1000
    
    MainConn.BeginTrans
        

        MainComm.CommandText = "Update dbo.Emp_Daily_Attendance  set dbo.Emp_Daily_Attendance.DinnerAllow=0 WHERE comid=" & CompanyID & " and datepart(mm,dailydate) = " & monthid & "  and datepart(yy,dailydate)=" & TxtYear.Text & "  ;"
        MainComm.Execute
        
        
        MainComm.CommandText = " Delete from dbo.EmpDinner" _
                             & " Where (dbo.EmpDinner.Sign = 0) And (dbo.EmpDinner.ComID = " & CompanyID & ") And (DatePart(mm, dbo.EmpDinner.DailyDate) = " & monthid & ")  and (DatePart(yy, dbo.EmpDinner.DailyDate) = " & TxtYear.Text & ");"
        
        MainComm.Execute
    
    
        MainComm.CommandText = " Update dbo.Emp_Daily_Attendance set dbo.Emp_Daily_Attendance.dinnerallow = 1" _
                             & " FROM dbo.EmpDinner INNER JOIN dbo.Emp_Daily_Attendance ON dbo.EmpDinner.DailyDate = dbo.Emp_Daily_Attendance.DailyDate AND " _
                             & " dbo.EmpDinner.ComID = dbo.Emp_Daily_Attendance.ComID And dbo.EmpDinner.EmployeeCode = dbo.Emp_Daily_Attendance.EmpCode" _
                             & " Where (dbo.EmpDinner.Sign = 2) And (dbo.EmpDinner.ComID = " & CompanyID & ") And (DatePart(mm, dbo.EmpDinner.DailyDate) = " & monthid & ")  and (DatePart(yy, dbo.EmpDinner.DailyDate) = " & TxtYear.Text & ");"
        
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

    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo
    Screen.MousePointer = vbDefault
    Set r = Nothing
    
   Beupdate.Visible = False


End Sub

Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub

Private Sub CALLMonth()
Set r = New ADODB.Recordset
    StrRecord = "SELECT SLNO, Month FROM Month_Name where month='" & cboMonth.Text & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do While Not r.EOF
            monthid = r!SLNO
           
        r.MoveNext
        Loop
    End If
    r.Close
    Set r = Nothing

End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub


Private Sub cmdPrint_Click()


If Len(TxtYear) = 0 Then
  MsgBox "Enter Year", vbInformation, cnstMsgInfo
  TxtYear.SetFocus
  Exit Sub
End If
If Len(cboMonth) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If

If AllDept.Value = 0 Then

If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
End If

On Error GoTo ErrorHandler
'Screen.MousePointer = vbHourglass
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

'---------
'With CrystalReport1
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
 Set Report = Appl.OpenReport(ReportPath & "\RptDinnerBill.rpt")
'   .ReportFileName = ReportPath + "RptDinnerBill.rpt"
'   .PrintFileName = ReportPath + "RptDinnerBill.rpt"

   
   If AllDept.Value = 1 Then
    
   Mysql = " Select * from MonthDinner where comid=" & CompanyID & " and (Month = '" & cboMonth.Text & "') AND (Year = " & TxtYear.Text & ") AND (DinnerAllow > 0) and (Wstatus = '" & FrameCategory.Tag & "') ORDER BY DEPTNAME,SUBDEPT,EMPCODE ;"
 
   Else
   
   If cboSubDept.Text = "" Then
   
   Mysql = " Select * from MonthDinner where  DEPTNAME= '" & cboDept.Text & "' AND  comid=" & CompanyID & " and (Month = '" & cboMonth.Text & "') AND (Year = " & TxtYear.Text & ") AND (DinnerAllow > 0) and (Wstatus = '" & FrameCategory.Tag & "') ORDER BY DEPTNAME,SUBDEPT,EMPCODE ;"
   
   
   Else
   
   Mysql = " Select * from MonthDinner where  DEPTNAME= '" & cboDept.Text & "' and SUBDEPT= '" & cboSubDept.Text & "'  AND  comid=" & CompanyID & " and (Month = '" & cboMonth.Text & "') AND (Year = " & TxtYear.Text & ") AND (DinnerAllow > 0) and (Wstatus = '" & FrameCategory.Tag & "') ORDER BY DEPTNAME,SUBDEPT,EMPCODE ;"
   
  
   End If
   End If
   Report.SQLQueryString = Mysql
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
   

'        .Destination = crptToWindow
'        .PrintReport
       
'    End With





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
End Sub
Private Sub cmdShow_Click()
'    If strUserPJL <> cnstUserPJL Then Exit Sub

    cmdUpdate.Visible = True
    'cmdUpdate.SetFocus
End Sub

Private Sub cmdshow2_Click()
'If strUserPJL <> cnstUserPJL Then Exit Sub

   Beupdate.Visible = True
   Beupdate.SetFocus
End Sub
Private Sub cmdUpdate_Click()
Dim bytMonth As Byte, strDate As String, strJoinDt As String
Dim strDept As String, strSubDept As String, sngAttDay As Single
Dim strEmpSt As String, strDaySt As String * 1

        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
    If Len(TxtYear) = 0 Then
        MsgBox "Enter Year", vbInformation, cnstMsgInfo
        TxtYear.SetFocus
        Exit Sub
    End If
    If Len(cboMonth) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonth.SetFocus
        Exit Sub
    End If
    

    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    Set r = New ADODB.Recordset
    If optSrMgt.Value = False Then
        Screen.MousePointer = vbHourglass
        StrRecord = "SELECT DeptName,SubDeptName FROM Salary_And_Wages WHERE (([Month]='" & cboMonth.Text & "') AND ([Year]='" & TxtYear.Text & "')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        r.Close
        Screen.MousePointer = vbDefault
    End If
    If optSrMgt.Value = False Then
        Screen.MousePointer = vbHourglass
        StrRecord = "SELECT SalaryData FROM Lock_Data_Editing WHERE (([LockMonth]=" & cboMonth.ListIndex + 1 & ") AND ([LockYear]='" & TxtYear.Text & "')" _
            & " AND (ComID=" & CompanyID & "));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            If r.Fields("SalaryData") = 1 Then
                MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
                Screen.MousePointer = vbDefault
                r.Close
            End If
            Exit Sub
        End If
        r.Close
        Screen.MousePointer = vbDefault
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 1000
    DeleteRow = 2
    MainConn.BeginTrans
        
        MainComm.CommandText = "SET NOCOUNT ON Insert Into MonthDinner_DelEdit Select ComId,[Month],[Year],Empcode,Name,DeptName,Subdept,DinnerAllow,Wstatus," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() FROM MonthDinner WHERE comid=" & CompanyID & " and Month='" & cboMonth.Text & "' and year=" & TxtYear.Text & " and wstatus='" & FrameCategory.Tag & "' ;"
        MainComm.Execute
        
        
        MainComm.CommandText = "SET NOCOUNT ON DELETE  FROM MonthDinner WHERE comid=" & CompanyID & " and Month='" & cboMonth.Text & "' and year=" & TxtYear.Text & " and wstatus='" & FrameCategory.Tag & "' ;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON Insert Into   MonthDinner ( ComId, [Month], [Year], Empcode, DeptName, Subdept, DinnerAllow, Wstatus," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE())" _
                               & " SELECT ComID, dtMonth, dtYear, EmpCode, DeptName, SubDept,DinnerAllow,Wstatus" _
                               & " From dbo.Emp_Monthly_AttendOT WHERE  comid= " & CompanyID & " and    (Wstatus = '" & FrameCategory.Tag & "') AND (dtMonth = '" & cboMonth.Text & "') AND (dtYear = " & TxtYear.Text & ") AND (DinnerAllow > 0);"
   
        MainComm.Execute


        MainComm.CommandText = " Update dbo.MonthDinner set dbo.MonthDinner.Name=dbo.Employee_Information.Name " _
                      & " FROM dbo.Employee_Information INNER JOIN dbo.MonthDinner ON dbo.Employee_Information.ComID = dbo.MonthDinner.ComId AND" _
                      & " dbo.Employee_Information.WStatus = dbo.MonthDinner.Wstatus AND dbo.Employee_Information.EmployeeCode = dbo.MonthDinner.Empcode AND" _
                      & " dbo.Employee_Information.Department = dbo.MonthDinner.DeptName And dbo.Employee_Information.[Section] = dbo.MonthDinner.subdept" _
                      & " WHERE     (dbo.MonthDinner.[Month] = '" & cboMonth.Text & "') AND (dbo.MonthDinner.[Year] = " & TxtYear.Text & ") and  (dbo.MonthDinner.comid= " & CompanyID & ") and    (dbo.MonthDinner.Wstatus = '" & FrameCategory.Tag & "');"
        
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

    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo
    Screen.MousePointer = vbDefault
    Set r = Nothing
    
    cmdUpdate.Visible = False
    cboSubDept.SetFocus
End Sub



Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Monthly Dinner Bill"
  
'  Set r = New ADODB.Recordset
'StrRecord = "SELECT Editstatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
'r.Open StrRecord, MainConn, adOpenStatic
'If r![Editstatus] = 1 Then
'  cmdUpdate.Enabled = True
'  Else
'   cmdUpdate.Enabled = False
'   End If
'
  Call prcMonthName(cboMonth)
  cboMonth.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
  
  Call DeptName(cboDept)
  TxtYear.Text = PeriodYear
'  Call prcConReport(CrystalReport1)
  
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
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmMonthlyProcess = Nothing
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"

End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"

End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"

End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"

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
  If Len(TxtYear) = 0 Then Exit Sub
  TxtYear.Text = Trim(TxtYear.Text)
''  If CInt(txtYear.Text) < 2001 Or CInt(txtYear.Text) > 2015 Then
''    MsgBox "Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''    txtYear.SetFocus
''  End If
End Sub

