VERSION 5.00
Begin VB.Form frmrptOTCalculationDaily 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5895
   ClientLeft      =   3210
   ClientTop       =   2370
   ClientWidth     =   5280
   ControlBox      =   0   'False
   Icon            =   "frmrptOTCalculationDaily.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5895
   ScaleWidth      =   5280
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   2055
      Left            =   240
      TabIndex        =   14
      Top             =   2040
      Width           =   4815
      Begin VB.ComboBox cmbDepartment 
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
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   240
         Width           =   2775
      End
      Begin VB.TextBox txtFrom 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Left            =   1920
         TabIndex        =   17
         ToolTipText     =   "Type Employee Code"
         Top             =   1170
         Width           =   2775
      End
      Begin VB.ComboBox cmbsubDepartment 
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
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   690
         Width           =   2775
      End
      Begin VB.TextBox txtTo 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Left            =   1920
         TabIndex        =   15
         ToolTipText     =   "Type Employee Code"
         Top             =   1590
         Width           =   2775
      End
      Begin VB.Label lblDept 
         Alignment       =   1  'Right Justify
         Caption         =   "Department  : "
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
         Left            =   150
         TabIndex        =   22
         Top             =   270
         Width           =   1695
      End
      Begin VB.Label lblSubDept 
         Alignment       =   1  'Right Justify
         Caption         =   "Sub Department  : "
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
         Left            =   150
         TabIndex        =   21
         Top             =   750
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "From Date  :"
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
         TabIndex        =   20
         Top             =   1170
         Width           =   1695
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "To Date  :"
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
         Top             =   1590
         Width           =   1695
      End
   End
   Begin VB.CheckBox chkOTSum 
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
      Left            =   2190
      TabIndex        =   10
      Top             =   4260
      Width           =   225
   End
   Begin VB.Frame Frame1 
      Caption         =   "       :: Overtime Summary ::"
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
      Height          =   585
      Left            =   2010
      TabIndex        =   7
      Top             =   4230
      Width           =   2805
      Begin VB.OptionButton optOTDaily 
         Caption         =   "Daily"
         BeginProperty Font 
            Name            =   "Verdana"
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
         TabIndex        =   9
         Top             =   240
         Value           =   -1  'True
         Width           =   1125
      End
      Begin VB.OptionButton optOTMonthly 
         Caption         =   "Monthly"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   1410
         TabIndex        =   8
         Top             =   240
         Width           =   1155
      End
   End
   Begin VB.Frame FrameCategory 
      Caption         =   " "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   675
      Left            =   225
      TabIndex        =   6
      Tag             =   "W"
      Top             =   1200
      Width           =   4740
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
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
         Top             =   300
         Width           =   855
      End
      Begin VB.OptionButton optSR 
         Caption         =   "SR. MGT"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   3510
         TabIndex        =   3
         Top             =   300
         Width           =   1185
      End
      Begin VB.OptionButton optJR 
         Caption         =   "JR. MGT"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   2340
         TabIndex        =   2
         Top             =   300
         Width           =   1095
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Worker"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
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
         Width           =   1125
      End
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Preview Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   3240
      TabIndex        =   4
      Top             =   5250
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
      Height          =   390
      Left            =   600
      TabIndex        =   5
      Top             =   5250
      Width           =   1095
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   " Employee Category "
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
      Left            =   165
      TabIndex        =   13
      Top             =   240
      Width           =   3045
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   12
      Top             =   4920
      Width           =   5415
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   5415
   End
End
Attribute VB_Name = "frmrptOTCalculationDaily"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub chkOTSum_Click()
    If chkOTSum.Value = 0 Then
        txtTo.Enabled = True
        Frame1.Enabled = False
    Else
        If optOTDaily.Value = True Then txtTo.Enabled = False Else txtTo.Enabled = True
        Frame1.Enabled = True
    End If
End Sub

Private Sub cmbDepartment_Click()
    If Len(cmbDepartment) = 0 Then Exit Sub
    Call SubDeptName(cmbSubDepartment, cmbDepartment)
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
On Error GoTo x
    Dim param As String
    
    If chkOTSum.Value = 1 Then
        If Len(txtFrom.Text) = 0 Then
            MsgBox "You should provide From Date.", vbCritical, App.Title
            txtFrom.SetFocus
            Exit Sub
        End If
        If Len(txtTo.Text) = 0 Then
            MsgBox "You should provide To Date.", vbCritical, App.Title
            txtFrom.SetFocus
            Exit Sub
        End If
        
        Set MainComm = New Command
        MainComm.ActiveConnection = MainConn
        
        If optOTDaily.Value = True Then
            param = "DAILY OT HOURS SUMMARY OF : " & Format(txtFrom.Text, "DD.MM.YY") & ""
            Mysql = "Exec prcDailyOT1 " & CompanyID & ", '" & txtFrom.Text & "', '" & txtFrom.Text & "', 0"
        Else
            param = "OVERTIME (HOURS) SUMMARY DATE FROM : " & Format(txtFrom.Text, "DD.MM.YY") & "  TO  " & Format(txtTo.Text, "DD.MM.YY") & ""
            Mysql = "Exec prcDailyOT1 " & CompanyID & ", '" & txtFrom.Text & "', '" & txtTo.Text & "', 1"
        End If
        MainComm.CommandText = Mysql
        MainComm.Execute
        
        '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
     Set Report = Appl.OpenReport(ReportPath & "rptDailyOTSum.rpt")
     Report.SQLQueryString = "Select * from viewDailyOT Order By Department, Section"
     
'        With CrystalReport1
'            report.FormulaFields(0).Text = ""
'            .ReportFileName = ReportPath + "rptDailyOTSum.rpt"
'            .PrintFileName = ReportPath + "rptDailyOTSum.rpt"
'
'            Mysql = "Select * from viewDailyOT Order By Department, Section"
'            .SQLQuery = Mysql
'
'
'            report.FormulaFields(0).Text = "Param = '" & param & "'"
'
'            .Destination = crptToWindow
'            .PrintReport
'            report.FormulaFields(0).Text = "''"
'        End With
 
 
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

        Set MainComm = Nothing
    Else
        Dim strFromDate As String, strToDate As String
        Dim strDeptName As String, strSubDeptName As String
        
        strFromDate = Format(txtFrom, cnstDtFrmtQ)
        strToDate = Format(txtTo, cnstDtFrmtQ)
        
        If Len(cmbDepartment.Text) = 0 Then
            'MsgBox "You should provide department.", vbCritical, App.Title
            'cmbDepartment.SetFocus
            'Exit Sub
            cmbDepartment.Tag = 0
        Else
            strDeptName = cmbDepartment.Text
            cmbDepartment.Tag = 1
        End If
    
        If Len(cmbSubDepartment.Text) = 0 Then
            'MsgBox "You should provide to joinig date.", vbCritical, App.Title
            'txtFrom.SetFocus
            'Exit Sub
            cmbSubDepartment.Tag = 0
        Else
            strSubDeptName = cmbSubDepartment.Text
            cmbSubDepartment.Tag = 1
        End If
    
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        
        Me.MousePointer = 11
            'Back_PacPay.dbo.Emp_Daily_Attend_0208 --Chagne for Required Month
            Mysql = "alter view viewOTCalculate" _
                    & " as" _
                    & " SELECT  DISTINCT (Company_Information.Name) AS ComName, (employee_information.Department) AS Department, employee_information.Section," _
                    & " count(distinct employee_information.EmployeeCode) as TotalEmpCode, Emp_Daily_Attendance.DayStatus," _
                    & " count(DISTINCT Emp_Daily_Attendance.DailyDate) as TotalWorkingDay," _
                    & " sum((datepart(hh,Emp_Daily_Attendance.ValidOT) + ROUND((datepart(n,Emp_Daily_Attendance.ValidOT)/60.0),2)))as TotalValidOT," _
                    & " sum((datepart(hh,Emp_Daily_Attendance.RestOT) +  round((datepart(mi,Emp_Daily_Attendance.RestOT)/60.0),2)))as TotalRestOT," _
                    & " sum((datepart(hh,Emp_Daily_Attendance.ExtraOT) + round((datepart(mi,Emp_Daily_Attendance.ExtraOT)/60.0),2))) as TotalExtraOT," _
                    & " ((sum(datepart(hh,Emp_Daily_Attendance.ValidOT) + ROUND((datepart(n,Emp_Daily_Attendance.ValidOT)/60.0),2)))" _
                    & " + (sum(datepart(hh,Emp_Daily_Attendance.RestOT) +  round((datepart(mi,Emp_Daily_Attendance.RestOT)/60.0),2)))" _
                    & " + (sum(datepart(hh,Emp_Daily_Attendance.ExtraOT) + round((datepart(mi,Emp_Daily_Attendance.ExtraOT)/60.0),2)))" _
                    & " )as TotalOT" _
                    & " FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID AND employee_information.EmployeeCode = Emp_Daily_Attendance.EmpCode " _
                    & " Inner Join Company_Information on Company_Information.Id = Emp_Daily_Attendance.ComID " _
                    & " WHERE Emp_Daily_Attendance.ComID = " & CompanyID & " and Employee_Information.MLEFT = 0 And Emp_Daily_Attendance.DAILYDATE BETWEEN '" & txtFrom.Text & "' AND '" & txtTo.Text & "'" _
                    & " Group By Emp_Daily_Attendance.ComID, Company_Information.Name, employee_information.Department,employee_information.Section," _
                    & " employee_information.WStatus , Emp_Daily_Attendance.DayStatus" _
                    & " Having employee_information.WStatus = 'w'"
                    '& " Order By employee_information.Department, employee_information.Section"
            MainComm.CommandText = Mysql
            MainComm.Execute
            
'            '-----Dim Appl As New CRAXDRT.Application
'    '-----Dim Report As New CRAXDRT.Report
'            With CrystalReport1

                If CDate(txtFrom.Text) <> CDate(txtTo.Text) Then
                    
                    param = "Date From : " + txtFrom.Text + " To " + txtTo.Text
                Else
                    param = "Date : " + txtFrom.Text
                End If
                Report.FORMULAFIELD(0).Text = ""
'                report.FormulaFields(0).Text = ""
                
                'rptOT_Calculate_Daily
                Set Report = Appl.OpenReport(ReportPath & "rptOT_Calculate_Daily.rpt")
'                .ReportFileName = ReportPath + "Attendance\" + "rptOT_Calculate_Daily.rpt"
'                .PrintFileName = ReportPath + "Attendance\" + "rptOT_Calculate_Daily.rpt"
                
                If cmbSubDepartment.Tag = 1 And cmbDepartment.Tag = 1 Then
                    Mysql = "Select * From viewOTCalculate Where Department = '" & cmbDepartment.Text & "' And Section = '" & cmbSubDepartment.Text & "' Order By Department, Section"
                ElseIf cmbDepartment.Tag = 1 And cmbSubDepartment.Tag = 0 Then
                    Mysql = "Select * From viewOTCalculate Where Department = '" & cmbDepartment.Text & "'Order By Department, Section"
                ElseIf cmbDepartment.Tag = 0 And cmbSubDepartment.Tag = 0 Then
                    Mysql = "Select * From viewOTCalculate Order By Department, Section"
                End If
                Report.SQLQueryString = Mysql
'                .SQLQuery = Mysql
'                .Destination = crptToWindow
                
                Report.FORMULAFIELD(0).Text = "Param = '" & param & "'"
'                .PrintReport
                
                Report.FORMULAFIELD(0).Text = "''"
'            End With
'        Me.MousePointer = 0

'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

    End If
Exit Sub
x:
    Me.MousePointer = 0
    MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
    Call prcMakeCenter(Me)
    
    MDIfrmMain.lblCaption.Caption = "Report - Employee OT Calculation"
    Call DeptName(cmbDepartment)
  
    ' Call prcConReport(CrystalReport1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmrptOTCalculationDaily = Nothing
End Sub

Private Sub optJR_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJR_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optOTDaily_Click()
    txtTo.Enabled = False
End Sub

Private Sub optOTDaily_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optOTMonthly_Click()
    txtTo.Enabled = True
End Sub

Private Sub optOTMonthly_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub txtFrom_GotFocus()
    Call fncGotFocus(txtFrom)
End Sub

Private Sub txtFrom_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFrom_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtFrom_LostFocus()
    txtFrom.Text = FormatDate(txtFrom)
    
    If Len(txtTo.Text) = 0 And Len(txtFrom.Text) > 0 Then
        txtTo.Text = txtFrom.Text
    End If
End Sub

Private Sub txtTo_GotFocus()
    Call fncGotFocus(txtTo)
End Sub

Private Sub txtTo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtTo_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtTo_LostFocus()
    txtTo.Text = FormatDate(txtTo)
End Sub
