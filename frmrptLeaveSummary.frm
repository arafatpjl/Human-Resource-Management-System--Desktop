VERSION 5.00
Begin VB.Form frmrptLeaveSummary 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6525
   ClientLeft      =   45
   ClientTop       =   -60
   ClientWidth     =   5895
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmrptLeaveSummary.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6525
   ScaleWidth      =   5895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1095
      Left            =   240
      TabIndex        =   21
      Top             =   1800
      Width           =   5415
      Begin VB.CheckBox ChkLeaveRegister 
         Caption         =   "Leave Register"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   23
         Top             =   600
         Width           =   2415
      End
      Begin VB.CheckBox ChkLeaveSummary 
         Caption         =   "Leave Summary"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   22
         Top             =   240
         Width           =   2775
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2415
      Left            =   240
      TabIndex        =   14
      Top             =   3000
      Width           =   5415
      Begin VB.ComboBox cboPeriod 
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
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   360
         Width           =   2325
      End
      Begin VB.ComboBox cmbMonth 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   2130
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   840
         Width           =   2415
      End
      Begin VB.ComboBox cmbDepartmnent 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   2130
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1380
         Width           =   2415
      End
      Begin VB.ComboBox cmbSubDepartment 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   2130
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   1860
         Width           =   2415
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Year :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   0
         TabIndex        =   25
         Top             =   360
         Width           =   1905
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Month :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   20
         Top             =   870
         Width           =   1905
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Department :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   19
         Top             =   1410
         Width           =   1905
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Sub- Department :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   18
         Top             =   1890
         Width           =   1905
      End
   End
   Begin VB.TextBox txtYear 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   2160
      TabIndex        =   10
      Text            =   "2006"
      Top             =   5760
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton cmdEL 
      Caption         =   "&EL"
      Height          =   345
      Left            =   1920
      TabIndex        =   9
      Top             =   6720
      Width           =   1125
   End
   Begin VB.CommandButton cmdELAmount 
      Caption         =   "EL Amount"
      Height          =   465
      Left            =   1050
      TabIndex        =   8
      Top             =   5730
      Visible         =   0   'False
      Width           =   885
   End
   Begin VB.CommandButton cmdELBalance 
      Caption         =   "EL Balance"
      Height          =   465
      Left            =   120
      TabIndex        =   4
      Top             =   5730
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton cmdPreview 
      Caption         =   "&Preview"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   4290
      TabIndex        =   5
      Top             =   5760
      Width           =   1155
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   3030
      TabIndex        =   6
      Top             =   5760
      Width           =   1185
   End
   Begin VB.Frame FrameCategory 
      Caption         =   "Employee Category"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   645
      Left            =   210
      TabIndex        =   7
      Tag             =   "W"
      Top             =   1080
      Width           =   5445
      Begin VB.OptionButton optSRMgt 
         BackColor       =   &H8000000A&
         Caption         =   "SR. MGT."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3840
         TabIndex        =   3
         Top             =   240
         Width           =   1185
      End
      Begin VB.OptionButton optJRMgt 
         BackColor       =   &H8000000A&
         Caption         =   "JR. MGT."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   2580
         TabIndex        =   2
         Top             =   240
         Width           =   1155
      End
      Begin VB.OptionButton optStaff 
         BackColor       =   &H8000000A&
         Caption         =   "STAFF"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1380
         TabIndex        =   1
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton optWorker 
         BackColor       =   &H8000000A&
         Caption         =   "WORKER"
         BeginProperty Font 
            Name            =   "Verdana"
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
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1155
      End
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   13
      Top             =   5520
      Width           =   5895
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Report :: Leave Summary "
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
      Left            =   180
      TabIndex        =   12
      Top             =   240
      Width           =   3765
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   5895
   End
End
Attribute VB_Name = "frmrptLeaveSummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmbDepartmnent_Click()
    Call SubDeptName(cmbSubDepartment, cmbDepartmnent)
End Sub

Private Sub cmbDepartmnent_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbMonth_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdEL_Click()
    If strUserlogvar <> cnstUserlogvar Then Exit Sub
    
    If cmdELBalance.Visible = True Then
        cmdELBalance.Visible = False
        cmdELAmount.Visible = False
        txtYear.Visible = False
    Else
        cmdELBalance.Visible = True
        cmdELAmount.Visible = True
        txtYear.Visible = True
    End If

End Sub

Private Sub cmdELBalance_Click()
    If Len(txtYear.Text) = 0 Then
        MsgBox "You should provide EL Year ", vbCritical, App.Title
        txtYear.SetFocus
    Exit Sub
    End If
    cmbSubDepartment.SetFocus
    With CrystalReport1
        .ReportFileName = ReportPath + "rptELBalanceDay.rpt"
        .PrintFileName = ReportPath + "rptELBalanceDay.rpt"
        
        If Len(cmbSubDepartment.Text) = 0 Then
            Mysql = "Select * from viewELBalanceDay Where Comid = " & CompanyID & " and ELYear = " & CInt(txtYear.Text) & " and DeptName ='" & cmbDepartmnent.Text & "' and WStatus = '" & FrameCategory.Tag & "'  Order By DeptName, SubDeptName, EmpCode"
        Else
            Mysql = "Select * from viewELBalanceDay Where Comid = " & CompanyID & " and ELYear = " & CInt(txtYear.Text) & " and DeptName ='" & cmbDepartmnent.Text & "' and SubDeptName = '" & cmbSubDepartment.Text & "' and WStatus = '" & FrameCategory.Tag & "'  Order By DeptName, SubDeptName, EmpCode"
        End If
        
        .SQLQuery = Mysql
        .Destination = crptToWindow
        .PrintReport
    End With

End Sub

Private Sub cmdPreview_Click()
''On Error GoTo x
    If Len(cmbMonth.Text) = 0 Then
        MsgBox "Please provide month.", vbCritical, App.Title
        cmbMonth.SetFocus
        Exit Sub
    End If
    
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
'    With CrystalReport1
        Set Rs_rpt = New ADODB.Recordset
        
         If ChkLeaveRegister.Value = 1 Then
         Set Report = Appl.OpenReport(ReportPath & "rptLeaveregisterall.rpt")
'        .ReportFileName = ReportPath & "rptLeaveregisterall.rpt"
'        .PrintFileName = ReportPath & "rptLeaveregisterall.rpt"
            
        If optWorker.Value = True Then
            Mysql = "Exec prcAlter_viewLeaveRegisterall " & CompanyID & ", " & PeriodYear & ", '" & cmbMonth.Text & "', 'WORKER'"
            MainComm.CommandText = Mysql
            MainComm.Execute

'            report.FormulaFields(0).Text = "Management = 'WORKER'"
        ElseIf optStaff.Value = True Then
            Mysql = "Exec prcAlter_viewLeaveRegisterall " & CompanyID & ", " & PeriodYear & ", '" & cmbMonth.Text & "', 'STAFF'"
            MainComm.CommandText = Mysql
            MainComm.Execute
        
'            report.FormulaFields(0).Text = "Management = 'STAFF'"
        ElseIf optJRMgt.Value = True Then
            Mysql = "Exec prcAlter_viewLeaveRegisterall " & CompanyID & ", " & PeriodYear & ", '" & cmbMonth.Text & "', 'JUNIOR'"
            MainComm.CommandText = Mysql
            MainComm.Execute

'            report.FormulaFields(0).Text = "Management = 'JUNIOR MANAGEMENT'"
        ElseIf optSRMgt.Value = True Then
            Mysql = "Exec prcAlter_viewLeaveRegisterall " & CompanyID & ", " & PeriodYear & ", '" & cmbMonth.Text & "', 'SENIOR'"
            MainComm.CommandText = Mysql
            MainComm.Execute
            
'            report.FormulaFields(0).Text = "Management = 'SENIOR MANAGEMENT'"
        End If
        If Len(cmbSubDepartment.Text) > 0 Then
            Mysql = "Select * from viewLeaveRegisterall Where  Department = '" & cmbDepartmnent.Text & "' and Section = '" & cmbSubDepartment.Text & "' Order By Department, Section"
        ElseIf Len(cmbDepartmnent.Text) > 0 And Len(cmbSubDepartment.Text) = 0 Then
            Mysql = "Select * from viewLeaveRegisterall Where Department = '" & cmbDepartmnent.Text & "' Order By Department, Section"
        Else
            Mysql = "Select * from viewLeaveRegisterall Order By Department, Section"
        End If

'        .SQLQuery = Mysql
'        .Destination = crptToWindow
'        .PrintReport
'
'
        Rs_rpt.Open Mysql, MainConn, 3, 3
''          MainComm.CommandText = "DELETE  FROM Temp_LeaveRegisterall_2 "
''          MainComm.Execute
''          MainComm.CommandText = "INSERT INTO  Temp_LeaveRegisterall_2 " & Mysql & ""
''          MainComm.Execute --off
         
         
         
         
         
         
         
         
         ElseIf ChkLeaveSummary.Value = 1 Then
         Set Report = Appl.OpenReport(ReportPath & "rptLeaveSummary.rpt")
         
'        .ReportFileName = ReportPath & "rptLeaveSummary.rpt"
'        .PrintFileName = ReportPath & "rptLeaveSummary.rpt"
            
        If optWorker.Value = True Then
            Mysql = "Exec prcAlter_viewLeaveCount " & CompanyID & ", " & PeriodYear & ", '" & cmbMonth.Text & "', 'WORKER'"
            MainComm.CommandText = Mysql
            MainComm.Execute

'            report.FormulaFields(0).Text = "Management = 'WORKER'"
        ElseIf optStaff.Value = True Then
            Mysql = "Exec prcAlter_viewLeaveCount " & CompanyID & ", " & PeriodYear & ", '" & cmbMonth.Text & "', 'STAFF'"
            MainComm.CommandText = Mysql
            MainComm.Execute
        
'            report.FormulaFields(0).Text = "Management = 'STAFF'"
        ElseIf optJRMgt.Value = True Then
            Mysql = "Exec prcAlter_viewLeaveCount " & CompanyID & ", " & PeriodYear & ", '" & cmbMonth.Text & "', 'JUNIOR'"
            MainComm.CommandText = Mysql
            MainComm.Execute

'            report.FormulaFields(0).Text = "Management = 'JUNIOR MANAGEMENT'"
        ElseIf optSRMgt.Value = True Then
            Mysql = "Exec prcAlter_viewLeaveCount " & CompanyID & ", " & PeriodYear & ", '" & cmbMonth.Text & "', 'SENIOR'"
            MainComm.CommandText = Mysql
            MainComm.Execute
            
'            report.FormulaFields(0).Text = "Management = 'SENIOR MANAGEMENT'"
        End If
        If Len(cmbSubDepartment.Text) > 0 Then
            Mysql = "Select * from viewLeaveCount Where  Department = '" & cmbDepartmnent.Text & "' and Section = '" & cmbSubDepartment.Text & "' Order By Department, Section"
        ElseIf Len(cmbDepartmnent.Text) > 0 And Len(cmbSubDepartment.Text) = 0 Then
            Mysql = "Select * from viewLeaveCount Where Department = '" & cmbDepartmnent.Text & "' Order By Department, Section"
        Else
            Mysql = "Select * from viewLeaveCount Order By Department, Section"
        End If
        
    Rs_rpt.Open Mysql, MainConn, 3, 3
        
''    MainComm.CommandText = "DELETE  FROM Temp_LeaveCount_2 "
''    MainComm.Execute
''    MainComm.CommandText = "INSERT INTO  Temp_LeaveCount_2 " & Mysql & ""
''    MainComm.Execute --off
        
        
        
        End If
'        Report.SQLQueryString = Mysql
'        Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'        .SQLQuery = Mysql
'        .Destination = crptToWindow
'        .PrintReport
        
        
'        report.FormulaFields(0).Text = ""
'    End With
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub



Private Sub Form_Load()
    
    Move (Screen.width - width) / 2, (Screen.Height - Height) / 2
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT SalPeriod FROM new_Sal_Period;"
    r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                cboPeriod.AddItem r![SalPeriod]
            r.MoveNext
            Loop
        End If
    r.Close
    Set r = Nothing
    
    
    
    ' Call prcConReport(CrystalReport1)
    
    Call prcMonthName(cmbMonth)
    Call DeptName(cmbDepartmnent)
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJRMgt.Enabled = True
    Else
    optJRMgt.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSRMgt.Enabled = True
    Else
    optSRMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
    
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
End Sub

Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
    Call prcNumCheck(KeyAscii)
End Sub
