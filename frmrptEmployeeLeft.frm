VERSION 5.00
Begin VB.Form frmrptEmployeeLeft 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5174
   ClientLeft      =   3549
   ClientTop       =   2561
   ClientWidth     =   5161
   ControlBox      =   0   'False
   Icon            =   "frmrptEmployeeLeft.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5174
   ScaleWidth      =   5161
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   240
      TabIndex        =   17
      Top             =   1920
      Width           =   4695
      Begin VB.CheckBox ChkAttan 
         Caption         =   "Attandance"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   240
         TabIndex        =   18
         Top             =   240
         Width           =   1935
      End
   End
   Begin VB.Frame FrameCategory 
      Caption         =   "  Employee Category  "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   675
      Left            =   240
      TabIndex        =   16
      Tag             =   "W"
      Top             =   1200
      Width           =   4755
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   1440
         TabIndex        =   1
         Top             =   270
         Width           =   915
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Worker"
         BeginProperty Font 
            Name            =   "Verdana"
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
         Top             =   270
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.OptionButton optJR 
         Caption         =   "JR. MGT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   2430
         TabIndex        =   2
         Top             =   270
         Width           =   1065
      End
      Begin VB.OptionButton optSR 
         Caption         =   "SR. MGT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   3540
         TabIndex        =   3
         Top             =   270
         Width           =   1155
      End
   End
   Begin VB.TextBox txtToDate 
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
      Left            =   3570
      TabIndex        =   7
      Top             =   3750
      Width           =   1275
   End
   Begin VB.TextBox txtFromDate 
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
      Left            =   1950
      TabIndex        =   6
      Top             =   3750
      Width           =   1275
   End
   Begin VB.CommandButton cmdRefresh 
      BackColor       =   &H00C0C000&
      Caption         =   "&Refresh"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   2400
      TabIndex        =   10
      Top             =   4590
      Width           =   1245
   End
   Begin VB.ComboBox cmbSubDepartment 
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
      Left            =   1950
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   3300
      Width           =   2925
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
      Height          =   450
      Left            =   3720
      TabIndex        =   8
      Top             =   4590
      Width           =   1245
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
      Height          =   450
      Left            =   180
      TabIndex        =   9
      Top             =   4560
      Width           =   1275
   End
   Begin VB.ComboBox cmbDepartment 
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
      Left            =   1950
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2760
      Width           =   2925
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   21
      Top             =   4440
      Width           =   5175
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Left Employee Report"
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
      Height          =   390
      Left            =   180
      TabIndex        =   20
      Top             =   240
      Width           =   3225
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   19
      Top             =   0
      Width           =   5175
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Left Date : "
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
      Left            =   180
      TabIndex        =   15
      Top             =   3780
      Width           =   1725
   End
   Begin VB.Label lblTo 
      Alignment       =   2  'Center
      Caption         =   "To"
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
      Left            =   3240
      TabIndex        =   14
      Top             =   3810
      Width           =   315
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   0
      TabIndex        =   13
      Top             =   4320
      Width           =   5145
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Sub Department :"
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
      Left            =   180
      TabIndex        =   12
      Top             =   3300
      Width           =   1725
   End
   Begin VB.Label lblDept 
      Alignment       =   1  'Right Justify
      Caption         =   "Department :"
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
      Left            =   180
      TabIndex        =   11
      Top             =   2760
      Width           =   1725
   End
End
Attribute VB_Name = "frmrptEmployeeLeft"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmbDepartment_Click()
    If Len(CmbDepartment.Text) = 0 Then Exit Sub
    Call SubDeptName(cmbSubDepartment, CmbDepartment)
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    If Len(txtFromDate.Text) = 0 Then
        MsgBox "You should provide From Date ", vbInformation, App.Title
        txtFromDate.SetFocus
    Exit Sub
    End If
    If Len(txtToDate.Text) = 0 Then
        MsgBox "You should provide To Date ", vbInformation, App.Title
        txtToDate.SetFocus
    Exit Sub
    End If
    
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn

'    With CrystalReport1
       
        If ChkAttan.Value = 1 Then
    
        Mysql = "Delete From Insurance_Data Where Comid = " & CompanyID & " "
            MainComm.CommandText = Mysql
            MainComm.Execute
     If Len(CmbDepartment.Text) <> 0 And Len(cmbSubDepartment.Text) <> 0 Then
                 Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate,LeftDate, Designation, Religion, " & _
                    " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
                    " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, " & _
                    " A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup, " & _
                    " A.Sex, A.Wstatus From Employee_Information AS A Inner Join Emp_Daily_Off_On As C On A.ComID=C.ComID And A.EmployeeCode=C.Empcode " & _
                    " Inner Join Company_Information AS B On A.Comid = B.Id Where (A.Comid = " & CompanyID & " And  A.Department='" & CmbDepartment.Text & "' And A.Section='" & cmbSubDepartment.Text & "' And A.WStatus='" & FrameCategory.Tag & "' And A.Mleft=0 And A.AttOff='Y') " & _
                    " Group By A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName,A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup,A.Sex, A.Wstatus ;"
                    MainComm.CommandText = Mysql
                    MainComm.Execute
      ElseIf Len(CmbDepartment.Text) <> 0 And Len(cmbSubDepartment.Text) = 0 Then
            Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate,LeftDate, Designation, Religion, " & _
                    " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
                    " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, " & _
                    " A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup, " & _
                    " A.Sex, A.Wstatus From Employee_Information AS A Inner Join Emp_Daily_Off_On As C On A.ComID=C.ComID And A.EmployeeCode=C.Empcode " & _
                    " Inner Join Company_Information AS B On A.Comid = B.Id Where (A.Comid = " & CompanyID & " And  A.Department='" & CmbDepartment.Text & "'  And A.WStatus='" & FrameCategory.Tag & "' And A.Mleft=0 And A.AttOff='Y') " & _
                    " Group By A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName,A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup,A.Sex, A.Wstatus ;"
                    MainComm.CommandText = Mysql
                    MainComm.Execute
    
         End If
         
        '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    Set Report = Appl.OpenReport(ReportPath & "rptEmpAttendOff.rpt")
    
    
    
'            .ReportFileName = ReportPath & "rptEmpAttendOff.rpt"
'            .PrintFileName = ReportPath & "rptEmpAttendOff.rpt"
'            .ReportTitle = "Insurance Information"
'            .Destination = crptToWindow
'            .PrintReport
        
        
        
        
        
        
        
        
        Else
    
        Mysql = "Exec prcAlterviewEmployeeInformation " & CompanyID & ", '" & CmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtToDate.Text & "', '" & FrameCategory.Tag & "', 1"
        MainComm.CommandText = Mysql
        MainComm.Execute
        
       
    
'        report.FormulaFields(0).Text = ""
           
            Set Report = Appl.OpenReport(ReportPath & "rptEmployeeLeft.rpt")
'            .ReportFileName = ReportPath + "rptEmployeeLeft.rpt"
'            .PrintFileName = ReportPath + "rptEmployeeLeft.rpt"
'
'            .WindowTitle = "Left Employee Information"
            Set r = New ADODB.Recordset
            Mysql = "Select * From viewEmployeeInformation Where (LeftDate Between '" & txtFromDate.Text & "' and '" & txtToDate.Text & "') Order By Department, Section, EmployeeCode"
'             .Destination = crptToWindow
        r.Open Mysql, MainConn, adOpenStatic
        Report.Database.SetDataSource r
'        report.FormulaFields(0).Text = "Param='DATE PERIOD FROM   " & txtFromDate.Text & "   TO   " & txtToDate.Text & "'"
'        .PrintReport
'        report.FormulaFields(0).Text = "''"
       
            
            
            
            
            
            End If
            
'
'            Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
            
           
'    End With
End Sub

Private Sub cmdRefresh_Click()
    CmbDepartment.ListIndex = -1
    cmbSubDepartment.Clear
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Left Employee Information"
    Call DeptName(CmbDepartment)
    ' Call prcConReport(CrystalReport1)
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJR.Enabled = True
    Else
    optJR.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSR.Enabled = True
    Else
    optSR.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
'    If boSRMgt = False And CompanyID = 1 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    End If


    
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmrptEmployeeLeft = Nothing
End Sub

Private Sub optJR_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJR_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSR_Click()
    FrameCategory.Tag = "S"
End Sub

Private Sub optSR_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub txtFromDate_GotFocus()
    Call fncGotFocus(txtFromDate)
End Sub

Private Sub txtFromDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFromDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtFromDate_LostFocus()
    Call FormatDate(txtFromDate)
End Sub

Private Sub txtToDate_GotFocus()
    Call fncGotFocus(txtToDate)
End Sub

Private Sub txtToDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtToDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtToDate_LostFocus()
    Call FormatDate(txtToDate)
End Sub
