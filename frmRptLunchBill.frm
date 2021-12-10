VERSION 5.00
Begin VB.Form frmRptLunchBill 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5499
   ClientLeft      =   2964
   ClientTop       =   2509
   ClientWidth     =   5629
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.15
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmRptLunchBill.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5499
   ScaleWidth      =   5629
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   240
      TabIndex        =   12
      Top             =   1800
      Width           =   5175
      Begin VB.ComboBox cboSubDept 
         BackColor       =   &H8000000E&
         Height          =   315
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   780
         Width           =   3015
      End
      Begin VB.ComboBox cboDept 
         BackColor       =   &H8000000E&
         Height          =   315
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   240
         Width           =   3015
      End
      Begin VB.ComboBox cboMonth 
         BackColor       =   &H8000000E&
         Height          =   315
         Left            =   3000
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1290
         Width           =   2055
      End
      Begin VB.TextBox txtYear 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Height          =   315
         Left            =   2010
         MaxLength       =   4
         TabIndex        =   15
         Top             =   1290
         Width           =   885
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
         Left            =   2010
         TabIndex        =   14
         Top             =   2280
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.TextBox txtReportCaption 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Height          =   345
         Left            =   2010
         TabIndex        =   13
         Top             =   1800
         Width           =   3045
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   ":"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   1620
         TabIndex        =   26
         Top             =   810
         Width           =   135
      End
      Begin VB.Label lblSubDept 
         Caption         =   "Sub Dept."
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   810
         Width           =   975
      End
      Begin VB.Label lblDept 
         Caption         =   "Department"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   270
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   ":"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   1620
         TabIndex        =   23
         Top             =   270
         Width           =   135
      End
      Begin VB.Label Label1 
         Caption         =   "Month  /Year"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   1320
         Width           =   1125
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   ":"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   3
         Left            =   1620
         TabIndex        =   21
         Top             =   1320
         Width           =   135
      End
      Begin VB.Label Label2 
         Caption         =   "Report Caption"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   1860
         Width           =   1485
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   ":"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   2
         Left            =   1620
         TabIndex        =   19
         Top             =   1830
         Width           =   135
      End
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
      Height          =   615
      Left            =   240
      TabIndex        =   4
      Tag             =   "W"
      Top             =   1110
      Width           =   5175
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   1470
         TabIndex        =   6
         Top             =   300
         Width           =   735
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   3720
         TabIndex        =   8
         Top             =   300
         Width           =   1035
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   2460
         TabIndex        =   7
         Top             =   300
         Width           =   975
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Workers"
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   150
         TabIndex        =   5
         Top             =   300
         Value           =   -1  'True
         Width           =   1065
      End
   End
   Begin VB.TextBox txtToDate 
      Alignment       =   2  'Center
      BackColor       =   &H80000016&
      Height          =   315
      Left            =   2880
      TabIndex        =   1
      Top             =   5700
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.TextBox txtFrDate 
      Alignment       =   2  'Center
      BackColor       =   &H80000016&
      Height          =   315
      Left            =   1260
      TabIndex        =   0
      Top             =   5700
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "&Preview"
      Height          =   375
      Left            =   390
      TabIndex        =   2
      Top             =   4650
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00C0C000&
      Caption         =   "&Close"
      Height          =   375
      Left            =   4140
      TabIndex        =   3
      Top             =   4650
      Width           =   1185
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Lunch Bill"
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
      Left            =   240
      TabIndex        =   11
      Top             =   360
      Width           =   1530
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   10
      Top             =   4560
      Width           =   5655
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   5655
   End
End
Attribute VB_Name = "frmRptLunchBill"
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
'    If Len(cboDept) = 0 And chkSummary.Value = 0 Then
'        MsgBox "Select Department", vbInformation, cnstMsgInfo
'        cboDept.SetFocus
'        Exit Sub
'    End If

    If optWorker.Value = True Then
        strHeader = "W"
    ElseIf optStaff.Value = True Then
        strHeader = "F"
    ElseIf optJrMgt.Value = True Then
        strHeader = "J"
    ElseIf optSrMgt.Value = True Then
        strHeader = "S"
    End If
    
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
        
'    With CrystalReport1
'        report.FormulaFields(0).Text = ""
'    Report.FORMULAFIELD(0).Text = ""
        If chkSummary.Value = 1 Then
            '.ReportFileName = ReportPath + "Attendance\monthly process summary.rpt"
        Else
        Set Report = Appl.OpenReport(ReportPath & "rptLunch_Bill_Eid.rpt")
'            .ReportFileName = ReportPath + "rptLunch_Bill_Eid.rpt"
'            .PrintFileName = ReportPath + "rptLunch_Bill_Eid.rpt"
        End If
        
        Set r = New ADODB.Recordset
        
        If cboDept.Text <> "" And cboSubDept.Text <> "" Then
            Mysql = "Select * From PresentListInEid Where Comid = " & CompanyID & " And Department = '" & cboDept.Text & "' And Section = '" & cboSubDept.Text & "' and Wstatus = '" & strHeader & "' And EidYear = " & txtYear.Text & " and EidMonth = '" & cboMonth.Text & "' ;"
        ElseIf cboDept.Text <> "" And cboSubDept.Text = "" Then
            Mysql = "Select * From PresentListInEid Where Comid = " & CompanyID & " And Department = '" & cboDept.Text & "' and Wstatus = '" & strHeader & "' And EidYear = " & txtYear.Text & " and EidMonth = '" & cboMonth.Text & "' ;"
        ElseIf cboDept.Text = "" And cboSubDept.Text = "" Then
            Mysql = "Select * From PresentListInEid Where Comid = " & CompanyID & " and Wstatus = '" & strHeader & "' And EidYear = " & txtYear.Text & " and EidMonth = '" & cboMonth.Text & "' ;"
        End If
        
        Report.FormulaFields(2).Text = "'LUNCH BILL - [ ' + '" & txtReportCaption.Text & "' + ' ] - [ ' + '" & cboMonth.Text & "' + ' - ' + '" & txtYear.Text & "' + ' ]' "
'        report.FormulaFields(0).Text = "ReportCaption = 'LUNCH BILL - [ ' + '" & txtReportCaption.Text & "' + ' ] - [ ' + '" & cboMonth.Text & "' + ' - ' + '" & txtYear.Text & "' + ' ]' "
'        Report.FORMULAFIELD(0).Text = "' '"
        
        
    r.Open Mysql, MainConn, adOpenStatic
    Report.Database.SetDataSource r
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
        
        
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'        .PrintReport
'        report.FormulaFields(0).Text = "''"
'    End With
    Screen.MousePointer = vbDefault
End Sub
Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Preview Lunch Bill"
    
    Call prcMonthName(cboMonth)
    cboMonth.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
    
    Call DeptName(cboDept)
    txtYear.Text = PeriodYear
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
    'Call prcReportCaption(cboReportCaption)
'    If boSRMgt = False And CompanyID = 1 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptLunchBill = Nothing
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

Private Sub txtFrDate_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtFrDate_KeyPress(KeyAscii As Integer)
    DateFunc KeyAscii
End Sub

Private Sub txtFrDate_LostFocus()
    txtFrDate.Text = FormatDate(txtFrDate)
End Sub

Private Sub txtToDate_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtToDate_KeyPress(KeyAscii As Integer)
    DateFunc KeyAscii
End Sub

Private Sub txtToDate_LostFocus()
    txtToDate.Text = FormatDate(txtToDate)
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
''    If CInt(txtYear.Text) < 2001 Or CInt(txtYear.Text) > 2015 Then
''        MsgBox "Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''        txtYear.SetFocus
''    End If
End Sub

