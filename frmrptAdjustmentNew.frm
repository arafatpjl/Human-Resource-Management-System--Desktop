VERSION 5.00
Begin VB.Form frmrptAdjustmentNew 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6585
   ClientLeft      =   3555
   ClientTop       =   2565
   ClientWidth     =   5280
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6585
   ScaleWidth      =   5280
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   945
      Left            =   210
      TabIndex        =   8
      Tag             =   "General"
      Top             =   4320
      Width           =   4875
      Begin VB.CheckBox chkSummary 
         Caption         =   "Summary"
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
         Height          =   195
         Left            =   3000
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   210
         Width           =   1605
      End
      Begin VB.CheckBox chkProposed 
         Caption         =   "Proposed"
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
         Height          =   195
         Left            =   270
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   210
         Visible         =   0   'False
         Width           =   1395
      End
      Begin VB.CheckBox chkIndDetails 
         Caption         =   "Ind. Details"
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
         Height          =   195
         Left            =   3000
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   630
         Visible         =   0   'False
         Width           =   1605
      End
      Begin VB.CheckBox chkIncrDate 
         Caption         =   "Adjst. Date Wise"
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
         Height          =   195
         Left            =   270
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   630
         Width           =   2085
      End
   End
   Begin VB.Frame FrameCategory 
      Caption         =   "  Employee Category  "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   300
      TabIndex        =   23
      Tag             =   "W"
      Top             =   1140
      Width           =   4815
      Begin VB.OptionButton optJRMgt 
         Caption         =   "JR. Mgt"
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
         Height          =   285
         Left            =   3300
         TabIndex        =   2
         Top             =   270
         Visible         =   0   'False
         Width           =   1155
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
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
         Height          =   285
         Left            =   2010
         TabIndex        =   1
         Top             =   270
         Visible         =   0   'False
         Width           =   1005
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
         Height          =   285
         Left            =   480
         TabIndex        =   0
         Top             =   270
         Value           =   -1  'True
         Width           =   1155
      End
   End
   Begin VB.TextBox txtFromDate 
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
      Height          =   345
      Left            =   2130
      TabIndex        =   6
      Top             =   3510
      Width           =   2895
   End
   Begin VB.TextBox txtToDate 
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
      Height          =   345
      Left            =   2130
      TabIndex        =   7
      Top             =   3960
      Width           =   2895
   End
   Begin VB.TextBox txtIncrementDate 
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
      Height          =   345
      Left            =   2130
      TabIndex        =   3
      Top             =   2190
      Width           =   2895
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
      Left            =   2550
      TabIndex        =   15
      Top             =   5820
      Width           =   1245
   End
   Begin VB.ComboBox cmbSubDepartment 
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
      Left            =   2130
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   3090
      Width           =   2925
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
      Left            =   3870
      TabIndex        =   13
      Top             =   5820
      Width           =   1245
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
      Left            =   120
      TabIndex        =   14
      Top             =   5820
      Width           =   1275
   End
   Begin VB.ComboBox cmbDepartment 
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
      Left            =   2130
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2640
      Width           =   2925
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   26
      Top             =   5640
      Width           =   5295
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Adjustment Report "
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
      Left            =   735
      TabIndex        =   25
      Top             =   240
      Width           =   2895
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   24
      Top             =   0
      Width           =   5295
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Joining Date From  :"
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
      Left            =   300
      TabIndex        =   22
      Top             =   3510
      Width           =   1755
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Joining Date To  :"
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
      Left            =   300
      TabIndex        =   21
      Top             =   3960
      Width           =   1755
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Adjustment Date  :"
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
      Left            =   300
      TabIndex        =   20
      Top             =   2190
      Width           =   1755
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   0
      TabIndex        =   19
      Top             =   1950
      Width           =   5745
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   -30
      TabIndex        =   18
      Top             =   5460
      Width           =   5625
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Sub Department  :"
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
      Left            =   300
      TabIndex        =   17
      Top             =   3090
      Width           =   1755
   End
   Begin VB.Label lblDept 
      Alignment       =   1  'Right Justify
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
      Height          =   255
      Left            =   300
      TabIndex        =   16
      Top             =   2640
      Width           =   1755
   End
End
Attribute VB_Name = "frmrptAdjustmentNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub chkIncrDate_Click()
    Frame1.Tag = "GENERAL"
    
    If chkIncrDate.Value = 1 Then
        chkSummary.Value = 0
        chkProposed.Value = 0
        chkIndDetails.Value = 0
        
        Frame1.Tag = "INCRDATE"
    End If
End Sub

Private Sub chkIncrDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkIndDetails_Click()
    Frame1.Tag = "GENERAL"
    
    If chkIndDetails.Value = 1 Then
        chkIncrDate.Value = 0
        chkProposed.Value = 0
        chkSummary.Value = 0
        
        Frame1.Tag = "INDDETAIL"
    End If
End Sub

Private Sub chkIndDetails_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkProposed_Click()
    Frame1.Tag = "GENERAL"
    
    If chkProposed.Value = 1 Then
        chkSummary.Value = 0
        chkIncrDate.Value = 0
        chkIndDetails.Value = 0
        
        Frame1.Tag = "PROPOSED"
    End If
End Sub

Private Sub chkProposed_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkSummary_Click()
    Frame1.Tag = "GENERAL"
    
    If chkSummary.Value = 1 Then
        chkIncrDate.Value = 0
        chkProposed.Value = 0
        chkIndDetails.Value = 0
        
        Frame1.Tag = "SUMMARY"
    End If
End Sub

Private Sub chkSummary_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbDepartment_Click()
    If Len(cmbDepartment.Text) = 0 Then Exit Sub
    Call SubDeptName(cmbSubDepartment, cmbDepartment)
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    If Len(txtIncrementDate.Text) = 0 Then
        MsgBox "Enter increment date ", vbInformation, App.Title
        txtIncrementDate.SetFocus
    Exit Sub
    End If
    
    If Frame1.Tag = "INDDETAILS" Then
        If Len(cmbDepartment.Text) = 0 Then
            MsgBox "Enter Department. ", vbInformation, App.Title
            cmbDepartment.SetFocus
        Exit Sub
        End If
        If Len(cmbSubDepartment.Text) = 0 Then
            MsgBox "Enter Sub Department.", vbInformation, App.Title
            cmbDepartment.SetFocus
        Exit Sub
        End If
    ElseIf Frame1.Tag = "GENERAL" Or Frame1.Tag = "PROPOSED" Or Frame1.Tag = "SUMMARY" Then
        If Len(txtFromDate.Text) = 0 Then
            MsgBox "Enter From Joining Date. ", vbInformation, App.Title
            txtFromDate.SetFocus
        Exit Sub
        End If
        If Len(txtToDate.Text) = 0 Then
            MsgBox "Enter To Joining Date.", vbInformation, App.Title
            txtToDate.SetFocus
        Exit Sub
        End If
    End If

    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    If chkIndDetails.Value = 0 Then
        
        If chkIncrDate.Value = 1 Then
        
        Mysql = "Exec prcAlterViewIncrementNew_list " & CompanyID & ", '" & txtIncrementDate.Text & "', '" & cmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtFromDate.Text & "', '" & txtToDate.Text & "', " & chkProposed.Value & ", " & chkIncrDate & ", '" & FrameCategory.Tag & "'"
         
         Else
         Mysql = "Exec prcAlterViewIncrementNew " & CompanyID & ", '" & txtIncrementDate.Text & "', '" & cmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtFromDate.Text & "', '" & txtToDate.Text & "', " & chkProposed.Value & ", " & chkIncrDate & ", '" & FrameCategory.Tag & "'"
        
         End If
         
         
        
        
        
        
        
        
        MainComm.CommandText = Mysql
        MainComm.Execute
    End If
'    With CrystalReport1
'-----Dim Appl As New CRAXDRT.Application
'-----Dim Report As New CRAXDRT.Report
        If chkIndDetails.Value = 0 Then
            If chkSummary.Value = 0 Then
                If chkProposed.Value = 0 Then
                    If chkIncrDate.Value = 0 Then
                    Set Report = Appl.OpenReport(ReportPath & "\rptAdjustmentNew2.rpt")
'                        .ReportFileName = ReportPath + "rptAdjustmentNew2.rpt"
'                        .PrintFileName = ReportPath + "rptAdjustmentNew2.rpt"
                    Else
'                        .ReportFileName = ReportPath + "rptIncrementNew_IncrDT.rpt"
'                        .PrintFileName = ReportPath + "rptIncrementNew_IncrDT.rpt"
'
'
                 Set Report = Appl.OpenReport(ReportPath & "\rptAdjustmentNew_AdjstDT_List2.rpt")
'                        .ReportFileName = ReportPath + "rptAdjustmentNew_AdjstDT_List2.rpt"
'                        .PrintFileName = ReportPath + "rptAdjustmentNew_AdjstDT_List2.rpt"
                    

                    
                    End If
                Else
                Set Report = Appl.OpenReport(ReportPath & "\rptAdjustmentNew_Proposed3.rpt")
'                    .ReportFileName = ReportPath + "rptAdjustmentNew_Proposed3.rpt"
'                    .PrintFileName = ReportPath + "rptAdjustmentNew_Proposed3.rpt"
                End If
    
            Else
                If chkProposed.Value = 0 Then
                Set Report = Appl.OpenReport(ReportPath & "\rptAdjustmentNew_Summary2.rpt")
'                    .ReportFileName = ReportPath + "rptAdjustmentNew_Summary2.rpt"
'                    .PrintFileName = ReportPath + "rptAdjustmentNew_Summary2.rpt"
                Else
                Set Report = Appl.OpenReport(ReportPath & "\rptAdjustmentNew_Proposed_Summary2.rpt")
'                    .ReportFileName = ReportPath + "rptAdjustmentNew_Proposed_Summary2.rpt"
'                    .PrintFileName = ReportPath + "rptAdjustmentNew_Proposed_Summary2.rpt"
                End If
            End If
            Report.WindowTitle = "Adjustment Information"
        Else
        Set Report = Appl.OpenReport(ReportPath & "\rptAdjustmentInfoDetails2.rpt")
'            .ReportFileName = ReportPath + "rptAdjustmentInfoDetails2.rpt"
'            .PrintFileName = ReportPath + "rptAdjustmentInfoDetails2.rpt"
            
            Report.WindowTitle = "Particulars Adjustment Information"
        End If
        
        If chkIndDetails.Value = 0 Then
            If chkSummary.Value = 0 Then
                
                If chkIncrDate.Value = 1 Then
                Report.SQLQueryString = "Select * From ViewIncrementNew_LIST Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section, EmployeeCode"
                Else
                Report.SQLQueryString = "Select * From ViewIncrementNew Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section, EmployeeCode"
                End If
                       
            Else
                '.SQLQuery = "Select * From incrementsummary Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section"
                 Report.SQLQueryString = "Select * From ViewIncrementNew Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section"
               
              
            End If
        Else
            If Len(cmbDepartment.Text) <> 0 And Len(cmbSubDepartment.Text) <> 0 Then
                Report.SQLQueryString = "Select * From viewIncrementDetails Where (EmployeeCode In (Select EmployeeCode From ViewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (Department = '" & cmbDepartment.Text & "') and (Section = '" & cmbSubDepartment.Text & "') and (IncrDate = '" & txtIncrementDate.Text & "')))) ORDER BY EmployeeCode, IncrDate"
            ElseIf Len(cmbDepartment.Text) <> 0 And Len(cmbSubDepartment.Text) = 0 Then
                Report.SQLQueryString = "Select * From viewIncrementDetails Where (EmployeeCode In (Select EmployeeCode From ViewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (Department = '" & cmbDepartment.Text & "') and (IncrDate = '" & txtIncrementDate.Text & "')))) ORDER BY EmployeeCode, IncrDate"
                '.SQLQuery = "Select * From viewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (Department = '" & cmbDepartment.Text & "')) ORDER BY EmployeeCode, IncrDate"
            Else
                Report.SQLQueryString = "Select * From viewIncrementDetails Where (EmployeeCode In (Select EmployeeCode From ViewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (IncrDate = '" & txtIncrementDate.Text & "')))) ORDER BY EmployeeCode, IncrDate"
                '.SQLQuery = "Select * From viewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "')) ORDER BY EmployeeCode, IncrDate"
            End If
        End If
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'        .Destination = crptToWindow
'        .PrintReport
'    End With
End Sub

Private Sub cmdRefresh_Click()
    cmbDepartment.ListIndex = -1
    'cmbSubDepartment.ListIndex = -1
    cmbSubDepartment.Clear
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Increment Information [New]"
    
    optJRMgt.Enabled = boJRMgt
    Call DeptName(cmbDepartment)
'    Call prcConReport(CrystalReport1)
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
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmrptIncrementNew = Nothing
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub txtIncrementDate_GotFocus()
    Call fncGotFocus(txtIncrementDate)
End Sub

Private Sub txtIncrementDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtIncrementDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtIncrementDate_LostFocus()
    Call FormatDate(txtIncrementDate)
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


