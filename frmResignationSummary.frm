VERSION 5.00
Begin VB.Form frmResignationSummary 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5928
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   4550
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5928
   ScaleWidth      =   4550
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrmCatLeft 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   1035
      Left            =   150
      TabIndex        =   17
      Tag             =   "1"
      Top             =   1729
      Width           =   4245
      Begin VB.OptionButton optResign 
         Caption         =   "Final Resignation By Accounts"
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
         Height          =   195
         Left            =   270
         TabIndex        =   24
         Top             =   720
         Width           =   3030
      End
      Begin VB.OptionButton optNotResign 
         Caption         =   "Emp. Left But Not  Resign"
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
         Left            =   270
         TabIndex        =   23
         Top             =   375
         Value           =   -1  'True
         Width           =   2985
      End
      Begin VB.CheckBox chkEmpCategory 
         Caption         =   "Employee Category"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   22
         Top             =   15
         Width           =   2010
      End
   End
   Begin VB.ComboBox cboDesignation 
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
      ItemData        =   "frmResignationSummary.frx":0000
      Left            =   1620
      List            =   "frmResignationSummary.frx":0002
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   3945
      Width           =   2700
   End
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
      ItemData        =   "frmResignationSummary.frx":0004
      Left            =   1620
      List            =   "frmResignationSummary.frx":0006
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   3510
      Width           =   2700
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
      ItemData        =   "frmResignationSummary.frx":0008
      Left            =   1620
      List            =   "frmResignationSummary.frx":000A
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   3090
      Width           =   2700
   End
   Begin VB.Frame Frame1 
      Height          =   600
      Left            =   150
      TabIndex        =   7
      Top             =   832
      Width           =   4230
      Begin VB.CheckBox chkResignation 
         Caption         =   "Resignation Summary"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   195
         TabIndex        =   21
         Top             =   15
         Width           =   2325
      End
      Begin VB.OptionButton optCash 
         Caption         =   "Cash"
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
         Height          =   195
         Left            =   3150
         TabIndex        =   20
         Top             =   270
         Width           =   915
      End
      Begin VB.OptionButton optRequisition 
         Caption         =   "Requisition"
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
         Height          =   195
         Left            =   1590
         TabIndex        =   19
         Top             =   285
         Width           =   1380
      End
      Begin VB.OptionButton optGeneral 
         Caption         =   "General"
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
         Height          =   195
         Left            =   270
         TabIndex        =   18
         Top             =   285
         Value           =   -1  'True
         Width           =   990
      End
   End
   Begin VB.TextBox txtToDate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.51
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2400
      TabIndex        =   1
      Top             =   4725
      Width           =   1950
   End
   Begin VB.CommandButton cmdPreview 
      Caption         =   "&Preview"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   364
      Left            =   180
      TabIndex        =   2
      Top             =   5447
      Width           =   1035
   End
   Begin VB.CommandButton cmdExit 
      Cancel          =   -1  'True
      Caption         =   "E&xit"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   351
      Left            =   3390
      TabIndex        =   3
      Top             =   5434
      Width           =   1020
   End
   Begin VB.TextBox txtFromDate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.51
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   210
      TabIndex        =   0
      Top             =   4725
      Width           =   1905
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   637
      Left            =   0
      TabIndex        =   27
      Top             =   5330
      Width           =   4693
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Resignation Summary"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   234
      TabIndex        =   26
      Top             =   104
      Width           =   3289
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   585
      Left            =   0
      TabIndex        =   25
      Top             =   0
      Width           =   4693
   End
   Begin VB.Label Label4 
      Caption         =   "Designation"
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
      TabIndex        =   16
      Top             =   3960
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
      Index           =   2
      Left            =   1380
      TabIndex        =   15
      Top             =   3960
      Width           =   255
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
      Left            =   1380
      TabIndex        =   13
      Top             =   3525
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
      Left            =   240
      TabIndex        =   12
      Top             =   3525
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
      Left            =   240
      TabIndex        =   11
      Top             =   3105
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
      Left            =   1380
      TabIndex        =   10
      Top             =   3105
      Width           =   255
   End
   Begin VB.Label Label3 
      Caption         =   "To Date :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   2415
      TabIndex        =   6
      Top             =   4455
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   39
      Left            =   -234
      TabIndex        =   5
      Top             =   5304
      Width           =   4940
   End
   Begin VB.Label Label1 
      Caption         =   "From Date  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   210
      TabIndex        =   4
      Top             =   4455
      Width           =   1215
   End
End
Attribute VB_Name = "frmResignationSummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Check1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboSubDept_Click()
    If Len(cboSubDept) = 0 Then Exit Sub
    Call PrcDesignation(cboDesignation, cboSubDept, cboDept)
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdPreview_Click()
On Error GoTo x
    If chkResignation.Value = 0 And chkEmpCategory.Value = 0 Then
        MsgBox "Please check Employee Category or Resignation Summary", vbCritical
        Exit Sub
    End If
    If Len(Trim(txtFromDate.Text)) = 0 Then
        MsgBox "You should provide from date.", vbCritical, App.Title
        txtFromDate.SetFocus
        Exit Sub
    End If
    If Len(Trim(txtToDate.Text)) = 0 Then
        MsgBox "You should provide to date.", vbCritical, App.Title
        txtToDate.SetFocus
        Exit Sub
    End If
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    Set Rs_rpt = New ADODB.Recordset
    MainComm.CommandTimeout = 500
    MainConn.BeginTrans
    MousePointer = 11
    
    
''         MainComm.CommandText = "DELETE FROM Temp_ResignationSummary_2"
''         MainComm.Execute
''
''         MainComm.CommandText = "DELETE FROM Temp_ResignationRequisition_2"
''         MainComm.Execute
''         MainComm.CommandText = "DELETE FROM Temp_ResignationCash_2"
''         MainComm.Execute --off
    
    
    If chkResignation.Value = 1 And optGeneral.Value = True Then
        Mysql = "Exec prcResignationSummary " & CompanyID & ", '" & Format(txtFromDate.Text, "dd-mmm-yyyy") & "', '" & Format(txtToDate.Text, "dd-mmm-yyyy") & "'"
        MainComm.CommandText = Mysql
        MainComm.Execute
    'ElseIf FrmCatLeft.Tag = 1 And ChkResign.Value = 1 Then
    ElseIf chkEmpCategory.Value = 1 And optResign.Value = True Then
        MainComm.CommandText = "Delete From Temp_Resign_Calculate;"
        MainComm.Execute
        
        MainComm.CommandText = "Insert Into Temp_Resign_Calculate(ComID,Department,Section,Designation,Name,EmpCode,ResignDate) " _
            & " Select A.ComID,A.Department,A.Section,A.Designation,Ltrim(A.Name),A.EmployeeCode,'ResignDate'=B.Date From Employee_Information A " _
            & " Inner Join ResignationMain B On A.ComId=B.ComId And A.EmployeeCode=B.EmpCode " _
            & " Where A.ComID = " & CompanyID & " And A.MLeft = " & FrmCatLeft.Tag & " And A.Department='" & cboDept.Text & "' And A.Section='" & cboSubDept.Text & "' And A.Designation='" & cboDesignation.Text & "' And B.Date Between '" & Format(txtFromDate.Text, cnstDtFrmtQ) & "' And '" & Format(txtToDate.Text, cnstDtFrmtQ) & "' " _
            & " Group By A.ComID,A.Department,A.Section,A.Designation,A.Name,A.EmployeeCode,B.Date " _
            & " Order By A.ComID,A.Department,A.Section,A.Designation,A.Name,A.EmployeeCode,B.Date;"
        MainComm.Execute
        
        MainComm.CommandText = "Update A Set A.ComName=B.Name,A.ComAdd=B.Address From  Temp_Resign_Calculate A Inner Join " _
            & " Company_Information B On A.ComID=B.ID Where A.ComID=" & CompanyID & ";"
        MainComm.Execute
    ElseIf chkEmpCategory.Value = 1 And optNotResign.Value = True Then
        MainComm.CommandText = "Delete From Temp_Resign_Calculate;"
        MainComm.Execute
        
        MainComm.CommandText = " Insert Into Temp_Resign_Calculate(ComID,Department,Section,Designation,Name,EmpCode,ResignDate) " _
            & " Select ComID,Department,Section,Designation,Name,EmployeeCode,LeftDate From Employee_Information " _
            & " Where Mleft=" & FrmCatLeft.Tag & " And Department='" & cboDept.Text & "' And Section='" & cboSubDept.Text & "' And Designation='" & cboDesignation.Text & "' And LeftDate Between '" & Format(txtFromDate.Text, cnstDtFrmtQ) & "' And '" & Format(txtToDate.Text, cnstDtFrmtQ) & "' And EmployeeCode Not In (Select EmpCode From ResignationMain);"
        MainComm.Execute
        
        MainComm.CommandText = "Update A Set A.ComName=B.Name,A.ComAdd=B.Address From  Temp_Resign_Calculate A Inner Join " _
            & " Company_Information B On A.ComID=B.ID Where A.ComID=" & CompanyID & ";"
        MainComm.Execute
    End If
    MainConn.CommitTrans
    MousePointer = 0
    
'    With CrystalReport1
'-----Dim Appl As New CRAXDRT.Application
'-----Dim Report As New CRAXDRT.Report
        If chkResignation.Value = 1 And optGeneral.Value = True Then
'            Report.FormulaFields(0).Text = ""
'            .WindowTitle = "Resignation/Discharge Summary "
 Set Report = Appl.OpenReport(ReportPath & "rptResignationSummary.rpt")
'            .ReportFileName = ReportPath + "rptResignationSummary.rpt"
'            .PrintFileName = ReportPath + "rptResignationSummary.rpt"

             Mysql = "Select * from viewResignationSummary order by BRDATE, BRNO"
'            Report.SQLQueryString = Mysql
            
             Rs_rpt.Open Mysql, MainConn, 3, 3
''             MainComm.CommandText = "INSERT INTO  Temp_ResignationSummary_2 " & Mysql & ""
''             MainComm.Execute --off
        
            
            
            Report.FormulaFields(5).Text = "'Bill Ref Date : " & Format(txtFromDate.Text, "DD-MMM-YYYY") & "  To  " & Format(txtToDate.Text, "DD-MMM-YYYY") & "'"
            'report.FormulaFields(0).Text = "''"

        ElseIf chkResignation.Value = 1 And optRequisition.Value = True Then
'            Report.FormulaFields(1).Text = ""
'            .WindowTitle = "Requisition Statement Report"
Set Report = Appl.OpenReport(ReportPath & "rptResigRequisition.rpt")
'            .ReportFileName = ReportPath + "rptResigRequisition.rpt"
'            .PrintFileName = ReportPath + "rptResigRequisition.rpt"

'            .SubreportToChange = ""
'            .SubreportToChange = "rptGrandTotal"
            Mysql = "Select * from viewResignationRequisition Where Comid = " & CompanyID & " and BRDate Between '" & Format(txtFromDate.Text, "dd-mmm-yyyy") & "' and '" & Format(txtToDate.Text, "dd-mmm-yyyy") & "' Order By Status"
'            Report.SQLQueryString = Mysql

 Rs_rpt.Open Mysql, MainConn, 3, 3
''              MainComm.CommandText = "INSERT INTO  Temp_ResignationRequisition_2 " & Mysql & ""
''             MainComm.Execute --off
        



'            .SubreportToChange = ""
'            Mysql = "Select * from viewResignationRequisition Where Comid = " & CompanyID & " and BRDate Between '" & Format(txtFromDate.Text, "dd-mmm-yyyy") & "' and '" & Format(txtToDate.Text, "dd-mmm-yyyy") & "' Order By Department, Section, EmpCode, Status"
'             MainComm.CommandText = "INSERT INTO  Temp_ResignationRequisition_2 " & Mysql & ""
'             MainComm.Execute
'            Report.SQLQueryString = Mysql
            
            
            Report.FormulaFields(4).Text = "'Bill Ref Date : " & Format(txtFromDate.Text, "DD-MMM-YYYY") & "  To  " & Format(txtToDate.Text, "DD-MMM-YYYY") & "'"
            'report.FormulaFields(0).Text = "''"

        ElseIf chkResignation.Value = 1 And optCash.Value = True Then
'            Report.FormulaFields(1).Text = ""
'            .WindowTitle = "Cash Statement Report"
Set Report = Appl.OpenReport(ReportPath & "rptResigCash.rpt")
'            .ReportFileName = ReportPath + "rptResigCash.rpt"
'            .PrintFileName = ReportPath + "rptResigCash.rpt"

'            .SubreportToChange = ""
'            .SubreportToChange = "rptGrandTotal"
            Mysql = "Select * from viewResignationCash Where Comid = " & CompanyID & " and BRDate Between '" & Format(txtFromDate.Text, "dd-mmm-yyyy") & "' and '" & Format(txtToDate.Text, "dd-mmm-yyyy") & "' Order By Status"
''             MainComm.CommandText = "INSERT INTO  Temp_ResignationCash_2 " & Mysql & ""
''             MainComm.Execute --off
        Rs_rpt.Open Mysql, MainConn, 3, 3
            
            
'            Report.SQLQueryString = Mysql

'            .SubreportToChange = ""
'            Mysql = "Select * from viewResignationCash Where Comid = " & CompanyID & " and BRDate Between '" & Format(txtFromDate.Text, "dd-mmm-yyyy") & "' and '" & Format(txtToDate.Text, "dd-mmm-yyyy") & "' Order By Department, Section, EmpCode, Status"
'            MainComm.CommandText = "INSERT INTO  Temp_ResignationCash_2 " & Mysql & ""
'             MainComm.Execute
            
'            Report.SQLQueryString = Mysql
            
            
            Report.FormulaFields(6).Text = "'Bill Ref Date : " & Format(txtFromDate.Text, "DD-MMM-YYYY") & "  To  " & Format(txtToDate.Text, "DD-MMM-YYYY") & "'"
            'report.FormulaFields(0).Text = "''"

        ElseIf chkEmpCategory.Value = 1 And optNotResign.Value = True Then
Set Report = Appl.OpenReport(ReportPath & "rptResignationInfo.rpt")
'            Mysql = "Select * from Temp_Resign_Calculate "
'            Report.SQLQueryString = Mysql
'            .ReportFileName = ReportPath & "rptResignationInfo.rpt"
'            .PrintFileName = ReportPath & "rptResignationInfo.rpt"

        ElseIf chkEmpCategory.Value = 1 And optResign.Value = True Then
Set Report = Appl.OpenReport(ReportPath & "rptResignationExceptInfo.rpt")
'            Mysql = "Select * from Temp_Resign_Calculate "
'            Report.SQLQueryString = Mysql
'            .ReportFileName = ReportPath & "rptResignationExceptInfo.rpt"
'            .PrintFileName = ReportPath & "rptResignationExceptInfo.rpt"

        End If
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1


'        .Destination = crptToWindow
'        .PrintReport
'        Report.FormulaFields(1).Text = "''"
'    End With
    Exit Sub
x:
    MainConn.RollbackTrans
    MousePointer = 0
    MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
On Error GoTo x
    Move (Screen.width - width) / 2, (Screen.Height - Height) / 2
    ' Call prcConReport(CrystalReport1)
    Call DeptName(cboDept)

Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub optCash_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optGeneral_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optRequisition_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtFromDate_GotFocus()
    txtFromDate.SelStart = 0
    txtFromDate.SelLength = Len(txtFromDate.Text)
End Sub

Private Sub txtFromDate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtFromDate_KeyPress(KeyAscii As Integer)
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtFromDate_LostFocus()
    Call FormatDate(txtFromDate)
    If Len(txtToDate.Text) = 0 Then txtToDate.Text = txtFromDate.Text
End Sub

Private Sub txtToDate_GotFocus()
    txtToDate.SelStart = 0
    txtToDate.SelLength = Len(txtToDate.Text)
End Sub

Private Sub txtToDate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtToDate_KeyPress(KeyAscii As Integer)
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtToDate_LostFocus()
    Call FormatDate(txtToDate)
End Sub
