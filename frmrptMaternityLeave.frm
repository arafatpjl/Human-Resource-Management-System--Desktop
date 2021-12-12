VERSION 5.00
Begin VB.Form frmrptMaternityLeave 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5025
   ClientLeft      =   2295
   ClientTop       =   2085
   ClientWidth     =   4950
   ControlBox      =   0   'False
   Icon            =   "frmrptMaternityLeave.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5025
   ScaleWidth      =   4950
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkList 
      Caption         =   "Employee List"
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
      Left            =   180
      TabIndex        =   19
      Top             =   4410
      Width           =   1335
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
      Height          =   630
      Left            =   150
      TabIndex        =   11
      Top             =   1050
      Width           =   4665
      Begin VB.CheckBox chkAllCom 
         Caption         =   "ALL COM"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   3420
         TabIndex        =   20
         Top             =   240
         Width           =   1155
      End
      Begin VB.OptionButton optSummary 
         Caption         =   "Summary"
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
         Left            =   2190
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   225
         Width           =   1155
      End
      Begin VB.OptionButton optPaySlip 
         Caption         =   "Pay Slip"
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
         Left            =   1050
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   225
         Width           =   1005
      End
      Begin VB.OptionButton optSheet 
         Caption         =   "Sheet"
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
         Left            =   120
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   225
         Value           =   -1  'True
         Width           =   795
      End
   End
   Begin VB.Frame FrameDetails 
      Height          =   2175
      Left            =   150
      TabIndex        =   6
      Top             =   1650
      Width           =   4665
      Begin VB.CheckBox chkWages 
         Caption         =   "Wages"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   3600
         TabIndex        =   25
         Top             =   1920
         Width           =   2175
      End
      Begin VB.CheckBox chkMaternityLeave 
         Caption         =   "Maternity Leave"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   1800
         TabIndex        =   21
         Top             =   1890
         Width           =   1695
      End
      Begin VB.TextBox txtLastDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Left            =   1950
         TabIndex        =   3
         Top             =   1500
         Width           =   2385
      End
      Begin VB.TextBox txtFirstDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Left            =   1950
         TabIndex        =   2
         Top             =   1080
         Width           =   2385
      End
      Begin VB.ComboBox cboSubDept 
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
         Left            =   1950
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   660
         Width           =   2385
      End
      Begin VB.ComboBox cboDept 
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
         Left            =   1950
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   2385
      End
      Begin VB.Label Label2 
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
         Height          =   255
         Left            =   1710
         TabIndex        =   18
         Top             =   1500
         Width           =   255
      End
      Begin VB.Label Label3 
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
         Height          =   255
         Left            =   1710
         TabIndex        =   17
         Top             =   1080
         Width           =   255
      End
      Begin VB.Label Label4 
         Caption         =   "From Pay Date"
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
         Left            =   270
         TabIndex        =   16
         Top             =   1080
         Width           =   1305
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "To"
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
         Left            =   1410
         TabIndex        =   15
         Top             =   1500
         Width           =   375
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
         Left            =   1710
         TabIndex        =   10
         Top             =   660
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
         TabIndex        =   9
         Top             =   660
         Width           =   1425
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
         TabIndex        =   8
         Top             =   240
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
         Left            =   1710
         TabIndex        =   7
         Top             =   240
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
      Height          =   375
      Left            =   3060
      TabIndex        =   4
      Top             =   4380
      Width           =   1665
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
      Height          =   375
      Left            =   2130
      TabIndex        =   5
      Top             =   4380
      Width           =   885
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   24
      Top             =   4080
      Width           =   4935
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Mat Leave Benefit (New)"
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
      Left            =   210
      TabIndex        =   23
      Top             =   240
      Width           =   3675
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   4935
   End
End
Attribute VB_Name = "frmrptMaternityLeave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()


    

Dim strStatus As String, strFirstDate As String, strLastDate As String



    If chkMaternityLeave.Value = 1 Then
    Else
    If Len(txtFirstDate) = 0 Then
        MsgBox "Type From Date", vbInformation, cnstMsgInfo
        txtFirstDate.SetFocus
        Exit Sub
    End If
    If Len(txtLastDate) = 0 Then
        MsgBox "Type To Date", vbInformation, cnstMsgInfo
        txtLastDate.SetFocus
        Exit Sub
    End If
    End If
    strFirstDate = Format(txtFirstDate, cnstDtFrmtQ)
    strLastDate = Format(txtLastDate, cnstDtFrmtQ)
    strStatus = UCase("Payment Date  from  " & txtFirstDate.Text & " To " & txtLastDate.Text)
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    Set Rs_rpt = New ADODB.Recordset
    
''     MainComm.CommandText = "DELETE  FROM Temp_Employee_Information_2"
''     MainComm.Execute
''
''
''     MainComm.CommandText = "DELETE  FROM Temp_MaternityLeave_2"
''     MainComm.Execute --OFF
    
    
    
        If Len(cboDept) = 0 And Len(cboSubDept) = 0 Then
        If chkAllCom.Value = 1 And chkMaternityLeave.Value = 0 Then
        Mysql = "Select * from viewMaternityLeave Where Comid = " & CompanyID & " AND PaymentDate Between '" & strFirstDate & "' and '" & strLastDate & "' Order By PAYMENTTYPE"
        Rs_rpt.Open Mysql, MainConn, 3, 3
        
''        MainComm.CommandText = "INSERT INTO  Temp_MaternityLeave_2 " & Mysql & ""
''        MainComm.Execute --off
        
        
        
        ElseIf chkAllCom.Value = 0 And chkMaternityLeave.Value = 1 Then
        Mysql = "Select * From Employee_Information Where ComID = " & CompanyID & " And MLeave = 1 And Mleft = 0 Order By Department,Section,EmployeeCode"
        Rs_rpt.Open Mysql, MainConn, 3, 3
''         MainComm.CommandText = "INSERT INTO  Temp_Employee_Information_2 " & Mysql & ""
''         MainComm.Execute --off
        
        
        ElseIf chkAllCom.Value = 0 And chkMaternityLeave.Value = 0 Then
        Mysql = "Select distinct * from viewMaternityLeave Where Comid = " & CompanyID & " AND PaymentDate Between '" & strFirstDate & "' and '" & strLastDate & "' Order By Department, SubDepartment, EmployeeCode"
        Rs_rpt.Open Mysql, MainConn, 3, 3
''        MainComm.CommandText = "INSERT INTO  Temp_MaternityLeave_2 " & Mysql & ""
''        MainComm.Execute --off
        
        End If
    
    
    
    
    ElseIf Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
        If chkAllCom.Value = 1 And chkMaternityLeave.Value = 0 Then
            Mysql = "Select * from viewMaternityLeave Where Comid = " & CompanyID & " and Department = '" & cboDept.Text & "' AND PaymentDate Between '" & strFirstDate & "' and '" & strLastDate & "'   Order By PAYMENTTYPE"
            Rs_rpt.Open Mysql, MainConn, 3, 3
        
''        MainComm.CommandText = "INSERT INTO  Temp_MaternityLeave_2 " & Mysql & ""
''        MainComm.Execute --off
        ElseIf chkAllCom.Value = 0 And chkMaternityLeave.Value = 1 Then
            Mysql = "Select * From Employee_Information Where ComID = " & CompanyID & " and Department = '" & cboDept.Text & "' And MLeave = 1 And Mleft = 0 Order By Section,EmployeeCode"
            Rs_rpt.Open Mysql, MainConn, 3, 3
        
''         MainComm.CommandText = "INSERT INTO  Temp_Employee_Information_2 " & Mysql & ""
''         MainComm.Execute --off
        
        ElseIf chkAllCom.Value = 0 And chkMaternityLeave.Value = 0 Then
            Mysql = "Select * from viewMaternityLeave Where Comid = " & CompanyID & " AND PaymentDate Between '" & strFirstDate & "' and '" & strLastDate & "' and Department = '" & cboDept.Text & "'  Order By Department, SubDepartment, EmployeeCode"
            Rs_rpt.Open Mysql, MainConn, 3, 3
        
''        MainComm.CommandText = "INSERT INTO  Temp_MaternityLeave_2 " & Mysql & ""
''        MainComm.Execute --off
        
        End If
    
    
    
    
    Else 'If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 And chkMaternityLeave.Value = 0 Then
        If chkAllCom.Value = 1 And chkMaternityLeave.Value = 0 Then
            Mysql = "Select * from viewMaternityLeave Where Comid = " & CompanyID & " and Department = '" & cboDept.Text & "' and SubDepartment = '" & cboSubDept.Text & "' AND PaymentDate Between '" & strFirstDate & "' and '" & strLastDate & "' Order By PAYMENTTYPE"
            Rs_rpt.Open Mysql, MainConn, 3, 3
        
''        MainComm.CommandText = "INSERT INTO  Temp_MaternityLeave_2 " & Mysql & ""
''        MainComm.Execute -off
        
        ElseIf chkAllCom.Value = 0 And chkMaternityLeave.Value = 1 Then
            Mysql = "Select * From Employee_Information Where ComID = " & CompanyID & " and Department = '" & cboDept.Text & "' And Section = '" & cboSubDept.Text & "' And MLeave = 1 And Mleft = 0 Order By Section,EmployeeCode"
        Rs_rpt.Open Mysql, MainConn, 3, 3
        
''         MainComm.CommandText = "INSERT INTO  Temp_Employee_Information_2 " & Mysql & ""
''         MainComm.Execute --off
        
        ElseIf chkAllCom.Value = 0 And chkMaternityLeave.Value = 0 Then
            Mysql = "Select * from viewMaternityLeave Where Comid = " & CompanyID & " AND PaymentDate Between '" & strFirstDate & "' and '" & strLastDate & "' and Department = '" & cboDept.Text & "' and SubDepartment = '" & cboSubDept.Text & "' Order By Department, SubDepartment, EmployeeCode"
            Rs_rpt.Open Mysql, MainConn, 3, 3
''        MainComm.CommandText = "INSERT INTO  Temp_MaternityLeave_2 " & Mysql & ""
''        MainComm.Execute --off
        
        
        End If
    End If
    
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
'    With CrystalReport1
'        report.FormulaFields(0).Text = ""
'    Report.FormulaFields(0).Text = ""
        If chkList.Value = 1 And chkMaternityLeave.Value = 0 Then
        Set Report = Appl.OpenReport(ReportPath & "rptMLList.rpt")
'            .ReportFileName = ReportPath + "rptMLList.rpt"
        ElseIf chkList.Value = 0 And chkMaternityLeave.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "rptMLeaveList.rpt")
'            .ReportFileName = ReportPath + "rptMLeaveList.rpt"
        ElseIf chkList.Value = 0 And chkMaternityLeave.Value = 0 Then
            If optSheet.Value = True Then
            Set Report = Appl.OpenReport(ReportPath & "rptMLSheet.rpt")
'                .ReportFileName = ReportPath + "rptMLSheet.rpt"
            ElseIf optPaySlip.Value = True Then
             If chkWages.Value = 1 Then
             Set Report = Appl.OpenReport(ReportPath & "rptMLPaySlipWages.rpt")
            Else
            Set Report = Appl.OpenReport(ReportPath & "rptMLPaySlip.rpt")
            End If
'                .ReportFileName = ReportPath + "rptMLPaySlip.rpt"
            Else
                If chkAllCom.Value = 1 Then
                Set Report = Appl.OpenReport(ReportPath & "rptMLSummaryAllCom.rpt")
'                    .ReportFileName = ReportPath + "rptMLSummaryAllCom.rpt"
                Else
                Set Report = Appl.OpenReport(ReportPath & "rptMLSummary.rpt")
'                    .ReportFileName = ReportPath + "rptMLSummary.rpt"
                End If
            End If
        End If
        
'        Report.SQLQueryString = Mysql
        If chkMaternityLeave.Value = 1 Then
        
            Report.FormulaFields(1).Text = "'" & MDIfrmMain.lblCompanyName.Caption & "'"
        Else
'            Report.FormulaFields(1).Text = "'" & strStatus & "'"
        End If
        
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'        .PrintReport
'        report.FormulaFields(0).Text = "''"
'    End With
    Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Maternity Leave Benefit [New]"
    chkAllCom.Visible = False
    Call prcMakeCenter(Me)
    Call DeptName(cboDept)
    ' Call prcConReport(CrystalReport1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmrptMaternityLeave = Nothing
End Sub

Private Sub optPaySlip_Click()
    chkAllCom.Visible = False
End Sub

Private Sub optSheet_Click()
    chkAllCom.Visible = False
End Sub

Private Sub optSummary_Click()
    If optSummary.Value = True Then
        chkAllCom.Visible = True
    Else
        chkAllCom.Visible = False
    End If
End Sub

Private Sub txtFirstDate_GotFocus()
    Call fncGotFocus(txtFirstDate)
End Sub

Private Sub txtFirstDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtFirstDate_LostFocus()
    If Len(txtFirstDate) = 0 Then Exit Sub
    txtFirstDate.Text = FormatDate(txtFirstDate)
    txtLastDate.Text = txtFirstDate.Text
End Sub

Private Sub txtLastDate_GotFocus()
    Call fncGotFocus(txtLastDate)
End Sub

Private Sub txtLastDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtLastDate_LostFocus()
    txtLastDate.Text = FormatDate(txtLastDate)
End Sub
