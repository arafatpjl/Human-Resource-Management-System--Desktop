VERSION 5.00
Begin VB.Form frmrptEMPINFO 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4890
   ClientLeft      =   3555
   ClientTop       =   2565
   ClientWidth     =   4860
   ControlBox      =   0   'False
   Icon            =   "frmrptEMPINFO.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4890
   ScaleWidth      =   4860
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox ChktempLeft 
      Caption         =   "With Temporary Left"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3600
      TabIndex        =   23
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Height          =   495
      Left            =   120
      TabIndex        =   20
      Top             =   1720
      Width           =   3400
      Begin VB.OptionButton Optdept 
         Caption         =   "Department Wise"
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
         Left            =   1560
         TabIndex        =   22
         Top             =   150
         Width           =   1815
      End
      Begin VB.OptionButton Optsec 
         Caption         =   "Section Wise"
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
         TabIndex        =   21
         Top             =   150
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   120
      TabIndex        =   10
      Top             =   2280
      Width           =   4575
      Begin VB.TextBox txtDate 
         Alignment       =   2  'Center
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
         Left            =   1560
         TabIndex        =   19
         Top             =   240
         Width           =   2895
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
         Left            =   1560
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   730
         Width           =   2895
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
         Left            =   1560
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1160
         Width           =   2895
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
         Left            =   120
         TabIndex        =   18
         Top             =   770
         Width           =   1095
      End
      Begin VB.Label Label29 
         Caption         =   "DATE"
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
         Left            =   120
         TabIndex        =   17
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Sub Dept."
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
         TabIndex        =   16
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label13 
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
         Index           =   5
         Left            =   1320
         TabIndex        =   15
         Top             =   360
         Width           =   255
      End
      Begin VB.Label Label13 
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
         Left            =   1320
         TabIndex        =   14
         Top             =   770
         Width           =   255
      End
      Begin VB.Label Label13 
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
         Left            =   1320
         TabIndex        =   13
         Top             =   1200
         Width           =   255
      End
   End
   Begin VB.Frame FrameCategory 
      Caption         =   " Employee Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      TabIndex        =   6
      Tag             =   "W"
      Top             =   1080
      Width           =   4665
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
         Height          =   255
         Left            =   1320
         TabIndex        =   1
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Workers"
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
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1035
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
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
         Left            =   2340
         TabIndex        =   2
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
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
         Left            =   3540
         TabIndex        =   3
         Top             =   240
         Width           =   1035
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
      Height          =   415
      Left            =   2970
      TabIndex        =   4
      Top             =   4200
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
      Height          =   415
      Left            =   1770
      TabIndex        =   5
      Top             =   4170
      Width           =   1095
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   9
      Top             =   3960
      Width           =   4935
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Employee Report"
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
      Left            =   45
      TabIndex        =   8
      Top             =   240
      Width           =   2670
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   4935
   End
End
Attribute VB_Name = "frmrptEMPINFO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept.Text) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If
    
    If Len(cboDept.Text) = 0 Then
        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If
   If Optsec.Value = True Then
    If Len(cboSubDept.Text) = 0 Then
        MsgBox "Select Name of Sub-Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If
   End If
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    If Optsec.Value = True Then
     If ChktempLeft.Value = 1 Then
       MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_EmpList_Shift(ComID, EmpCode, Name, JoiningDate, ShiftID, Department, [Section], Status) SELECT ComID,EmployeeCode," _
                            & " Name, JoiningDate, ShiftID, Department, [Section], AttOff" _
                            & " FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Section='" & cboSubDept.Text & "') AND (Department='" & cboDept.Text & "') AND (MLeft=0) AND (WStatus = '" & FrameCategory.Tag & "'));"
       'MainComm.CommandText = "Exec prcExecute_ARA " & CompanyID & ", " & txtDate.ListIndex + 1 & ", " & PeriodYear & ", '" & cboDept.Text & "', '" & cboSubDept.Text & "'"
       MainComm.Execute
     Else
       MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_EmpList_Shift(ComID, EmpCode, Name, JoiningDate, ShiftID, Department, [Section], Status) SELECT ComID,EmployeeCode," _
                            & " Name, JoiningDate, ShiftID, Department, [Section], AttOff" _
                            & " FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Section='" & cboSubDept.Text & "') AND (Department='" & cboDept.Text & "') AND (MLeft=0) AND (ATTOFF='N') AND (WStatus = '" & FrameCategory.Tag & "'));"
       MainComm.Execute
     End If
       MainComm.CommandText = "update Temp_EmpList_Shift set ShiftID=Emp_Daily_Shift_N.shiftn FROM dbo.Temp_EmpList_Shift INNER JOIN" _
                      & " dbo.Emp_Daily_Shift_N ON dbo.Temp_EmpList_Shift.ComID = dbo.Emp_Daily_Shift_N.ComID AND" _
                      & " dbo.Temp_EmpList_Shift.EmpCode = dbo.Emp_Daily_Shift_N.EmpCode where dbo.Emp_Daily_Shift_N.DailyDate='" & txtDate.Text & "'"
       MainComm.Execute
    
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
'        With CrystalReport1
        
         If ChktempLeft.Value = 1 Then
         Set Report = Appl.OpenReport(ReportPath & "rptEmpListShiftS.rpt")
'          .ReportFileName = ReportPath + "rptEmpListShiftS.rpt"
'          .PrintFileName = ReportPath + "rptEmpListShiftS.rpt"
         Else
         Set Report = Appl.OpenReport(ReportPath & "rptEmpListShiftRS.rpt")
'          .ReportFileName = ReportPath + "rptEmpListShiftRS.rpt"
'          .PrintFileName = ReportPath + "rptEmpListShiftRS.rpt"
         End If
    
    
          Report.SQLQueryString = "Select * from VIEW_EmpList_Shift Order By ComId, Department, Section, EmpCode"
'          .PrintReport
'        End With

 
     Else
       If ChktempLeft.Value = 1 Then
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_EmpList_Shift(ComID, EmpCode, Name, JoiningDate, ShiftID, Department, [Section], Status) SELECT ComID,EmployeeCode," _
                            & " Name, JoiningDate, ShiftID, Department, [Section], AttOff" _
                            & " FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "') AND (MLeft=0) AND (WStatus = '" & FrameCategory.Tag & "'));"
        'MainComm.CommandText = "Exec prcExecute_ARA " & CompanyID & ", " & txtDate.ListIndex + 1 & ", " & PeriodYear & ", '" & cboDept.Text & "', '" & cboSubDept.Text & "'"
        MainComm.Execute
       Else
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_EmpList_Shift(ComID, EmpCode, Name, JoiningDate, ShiftID, Department, [Section], Status) SELECT ComID,EmployeeCode," _
                            & " Name, JoiningDate, ShiftID, Department, [Section], AttOff" _
                            & " FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "') AND (MLeft=0) AND (ATTOFF='N') AND (WStatus = '" & FrameCategory.Tag & "'));"
       MainComm.Execute
       End If
       MainComm.CommandText = "update Temp_EmpList_Shift set ShiftID=Emp_Daily_Shift_N.shiftn FROM dbo.Temp_EmpList_Shift INNER JOIN" _
                      & " dbo.Emp_Daily_Shift_N ON dbo.Temp_EmpList_Shift.ComID = dbo.Emp_Daily_Shift_N.ComID AND" _
                      & " dbo.Temp_EmpList_Shift.EmpCode = dbo.Emp_Daily_Shift_N.EmpCode where dbo.Emp_Daily_Shift_N.DailyDate='" & txtDate.Text & "'"
       MainComm.Execute
    
    
'        With CrystalReport1
         If ChktempLeft.Value = 1 Then
         
    Set Report = Appl.OpenReport(ReportPath & "\rptEmpListShift.rpt")
'          .ReportFileName = ReportPath + "rptEmpListShift.rpt"
'          .PrintFileName = ReportPath + "rptEmpListShift.rpt"
         Else
         
    Set Report = Appl.OpenReport(ReportPath & "rptEmpListShiftRD.rpt")
'          .ReportFileName = ReportPath + "rptEmpListShiftRD.rpt"
'          .PrintFileName = ReportPath + "rptEmpListShiftRD.rpt"
         End If
    
         Report.SQLQueryString = "Select * from VIEW_EmpList_Shift Order By ComId, Department, Section, EmpCode"
'          .PrintReport
'        End With
     End If
'     Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
       MainComm.CommandText = "SET NOCOUNT ON delete from Temp_EmpList_Shift"
       MainComm.Execute
      
      
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Unpaid Summary OT"
    
    'Call prcMonthName(txtDate)
    'txtDate.Text = UCase(Format(Date, "MMMM"))
    
    Call DeptName(cboDept)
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
    Set frmrptARA = Nothing
End Sub

Private Sub Optdept_Click()
   cboSubDept.Clear
   cboSubDept.Enabled = False
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub Optsec_Click()
   cboSubDept.Enabled = True
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
End Sub


Private Sub txtDate_LostFocus()
   txtDate.Text = FormatDate(txtDate)
End Sub
