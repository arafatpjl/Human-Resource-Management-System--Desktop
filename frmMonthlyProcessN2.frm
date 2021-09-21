VERSION 5.00
Begin VB.Form frmMonthlyProcessN2 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3653
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   4940
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3653
   ScaleWidth      =   4940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdShow 
      Caption         =   "&S"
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
      Left            =   2132
      TabIndex        =   12
      Top             =   4160
      Width           =   525
   End
   Begin VB.Frame framMP 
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
      Height          =   1014
      Left            =   468
      TabIndex        =   11
      Tag             =   "W"
      Top             =   1846
      Visible         =   0   'False
      Width           =   4004
      Begin VB.CheckBox ChkDel 
         Caption         =   "Delete"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   312
         TabIndex        =   17
         Top             =   130
         Width           =   767
      End
      Begin VB.CheckBox chkGrp 
         Caption         =   "Show Group Summary"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   260
         Left            =   1430
         TabIndex        =   16
         Top             =   442
         Width           =   1989
      End
      Begin VB.CheckBox chkFin 
         Caption         =   "Show Finishing Report"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1430
         TabIndex        =   15
         Top             =   702
         Width           =   1937
      End
      Begin VB.CheckBox chkMP 
         Caption         =   "Show Manpower Report"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1430
         TabIndex        =   14
         Top             =   156
         Width           =   2093
      End
      Begin VB.CommandButton cmdDailyMP 
         BackColor       =   &H00C0C000&
         Caption         =   "Insert Daily MP"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   481
         Left            =   182
         TabIndex        =   13
         Top             =   442
         Width           =   936
      End
   End
   Begin VB.CheckBox chkInOut 
      Caption         =   "Update Time In / Out."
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
      Left            =   1650
      TabIndex        =   10
      Top             =   2010
      Width           =   2295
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
      Left            =   2640
      TabIndex        =   1
      Top             =   1515
      Width           =   1815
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
      Left            =   480
      TabIndex        =   0
      Top             =   1515
      Width           =   1815
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Preview"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   377
      Left            =   1560
      TabIndex        =   3
      Top             =   3094
      Width           =   1425
   End
   Begin VB.CommandButton cmdGenerate 
      BackColor       =   &H00C0C000&
      Caption         =   "Generate Data"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   377
      Left            =   3165
      TabIndex        =   2
      Top             =   3094
      Width           =   1485
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   377
      Left            =   375
      TabIndex        =   4
      Top             =   3094
      Width           =   975
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Height          =   845
      Left            =   0
      TabIndex        =   9
      Top             =   2860
      Width           =   5057
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Monthly Attendance Process"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   135
      TabIndex        =   8
      Top             =   210
      Width           =   4635
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   855
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   5055
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "To Date   "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404000&
      Height          =   255
      Left            =   2652
      TabIndex        =   6
      Top             =   1215
      Width           =   793
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "From Date   "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404000&
      Height          =   255
      Left            =   480
      TabIndex        =   5
      Top             =   1215
      Width           =   1020
   End
End
Attribute VB_Name = "frmMonthlyProcessN2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDailyMP_Click()

Dim strSrvDate As String

If Len(txtToDate.Text) = 0 Then
  MsgBox "Enter To Date..", vbCritical, cnstMsgInfo
  txtToDate.SetFocus
  Exit Sub
End If

Set r = New ADODB.Recordset
StrRecord = "SELECT GETDATE() AS srvTime;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount > 0 Then strSrvDate = Format(r![srvTime], "DD-MMM-YYYY") ''Format(r![srvTime], "DD-MMM-YYYY HH:NN:SS")
r.Close

If CDate(txtToDate.Text) < CDate(strSrvDate) Then
  MsgBox "Insert Date not less than Server Date", vbCritical, cnstMsgInfo
  txtToDate.SetFocus
  Exit Sub
End If

If ChkDel.Value = 1 Then
  If MsgBox("Are you sure to Delete Daily Manpower", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
Else
  If MsgBox("Are you sure to Insert Daily Manpower", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

If ChkDel.Value = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Manpower_Daily_List WHERE DailyDate = '" & txtToDate.Text & "';"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Manpower_Daily WHERE DailyDate = '" & txtToDate.Text & "';"
  MainComm.Execute
Else
  MainComm.CommandText = "Exec prcInsert_Daily_Manpower '" & txtToDate.Text & "'"
  MainComm.Execute
End If

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

If ChkDel.Value = 1 Then
  MsgBox "Daily Manpower Deleted Successfully..", vbOKOnly, cnstMsgInfo
Else
  MsgBox "Daily Manpower Updated Successfully..", vbOKOnly, cnstMsgInfo
End If
Screen.MousePointer = vbDefault
Set r = Nothing
End Sub

Private Sub cmdGenerate_Click()

If Len(txtFromDate.Text) = 0 Then
  MsgBox "Enter From Date..", vbCritical
  txtFromDate.SetFocus
  Exit Sub
End If
If Len(txtToDate.Text) = 0 Then
  MsgBox "Enter To Date..", vbCritical
  txtToDate.SetFocus
   Exit Sub
End If
    
If chkInOut.Value = 1 Then
  If MsgBox("Are you sure to Update Time In / Out", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
Else
  If MsgBox("Are you sure to process data", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

If chkInOut.Value = 1 Then
  
  MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.ExtraOT = B.ExtraOT FROM Emp_Daily_Attendance_Manual A INNER JOIN Emp_Daily_Attendance B ON A.ComID = B.ComID AND A.EmpCode = B.EmpCode AND A.DailyDate = B.DailyDate;" _
        & " DELETE A FROM Emp_Daily_Attendance A INNER JOIN Emp_Daily_Attendance_Manual B ON A.ComID = B.ComID AND A.EmpCode = B.EmpCode AND A.DailyDate = B.DailyDate;" _
        & " INSERT INTO Emp_Daily_Attendance SELECT * FROM Emp_Daily_Attendance_Manual;" _
        & " DELETE B FROM Emp_Daily_Attendance A INNER JOIN Emp_Daily_Attendance_Manual B ON A.ComID = B.ComID AND A.EmpCode = B.EmpCode AND A.DailyDate = B.DailyDate;"
  MainComm.Execute

Else

  MainComm.CommandText = "Exec prcUpdate_Daily_AttendanceN " & CompanyID & ",'" & txtFromDate.Text & "','" & txtToDate.Text & "'"
  MainComm.Execute
End If

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

If chkInOut.Value = 1 Then
  MsgBox "Time In/Out Updated Successfully..", vbOKOnly, cnstMsgInfo
Else
  MsgBox "Data Successfully Processed..", vbOKOnly, cnstMsgInfo
End If

Screen.MousePointer = vbDefault
End Sub

Private Sub cmdPrint_Click()

If chkMP.Value = 0 And chkFin.Value = 0 And chkGrp.Value = 0 Then
  MsgBox "No Preview...", vbCritical, cnstMsgInfo
  Exit Sub
End If

If Len(txtToDate.Text) = 0 Then
  MsgBox "Enter Date..", vbCritical, cnstMsgInfo
  txtToDate.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

If chkMP.Value = 1 Then
  MainComm.CommandText = "Exec prcInsert_Daily_Man_Temp '" & txtToDate.Text & "'"
ElseIf chkGrp.Value = 1 Then
  MainComm.CommandText = "Exec prcInsert_Daily_Man_Temp_Grp '" & txtToDate.Text & "'"
Else
  MainComm.CommandText = "Exec prcInsert_Daily_Man_Temp_Fin '" & txtToDate.Text & "'"
End If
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

If chkMP.Value = 1 Then
  StrRecord = "SELECT * FROM Temp_Manpower_Daily"
ElseIf chkGrp.Value = 1 Then
  StrRecord = "SELECT * FROM Temp_Manpower_Daily_Grp"
Else
  StrRecord = "SELECT * FROM Temp_Manpower_Daily_Fin"
End If
r.Open StrRecord, MainConn, adOpenStatic
    
If chkMP.Value = 1 Then
  Set Report = Appl.OpenReport(ReportPath & "rptDailyManpowerNew.rpt")
ElseIf chkGrp.Value = 1 Then
  Set Report = Appl.OpenReport(ReportPath & "rptDailyManpowerGrp.rpt")
Else ''If chkFin.Value = 1 Then
  Set Report = Appl.OpenReport(ReportPath & "rptDailyManpowerFin.rpt")
End If

Report.DiscardSavedData
frmMainReport.CRVIEWER.ReportSource = Report
Report.Database.SetDataSource r
frmMainReport.CRVIEWER.ViewReport
frmMainReport.Show 1

Set r = Nothing

''    Set MainComm = New ADODB.Command
''    MainComm.ActiveConnection = MainConn
''    MainComm.CommandTimeout = 500
''    MainConn.BeginTrans
''    With CrystalReport1
''        If FrameDept.Tag = "FINISHING" Then
''            .ReportFileName = ReportPath & "EmpManpowerForFinishing.rpt"
''            .PrintFileName = ReportPath & "EmpManpowerForFinishing.rpt"
''            .SQLQuery = "Select * from TempEmpGroupManpower Where Comid = " & CompanyID & " And  DeptName='" & FrameDept.Tag & "' Order By SubDeptName"
''            .ReportTitle = "Manpower Information"
''            .Destination = crptToWindow
''        ElseIf FrameDept.Tag = "SEWING" Then
''            .ReportFileName = ReportPath & "EmpManpowerForSewing.rpt"
''            .PrintFileName = ReportPath & "EmpManpowerForSewing.rpt"
''            .SQLQuery = "Select * from TempEmpGroupManpower Where Comid = " & CompanyID & " And  DeptName='" & FrameDept.Tag & "'  Order By SubDeptName"
''            .ReportTitle = "Manpower Information"
''            .Destination = crptToWindow
''        End If
''            .PrintReport
''        End With
''
''        MainComm.CommandText = "SET NOCOUNT ON Delete From TempEmpManpower"
''        MainComm.Execute
''        MainComm.CommandText = "SET NOCOUNT ON Delete From TempEmpGroupManpower"
''        MainComm.Execute
''        MainConn.CommitTrans
End Sub

Private Sub cmdShow_Click()
    framMP.Visible = True
    framMP.Enabled = True
    chkMP.Value = 0
    chkGrp.Value = 0
    chkFin.Value = 0
    If CompanyID = 1 Then
      chkGrp.Enabled = True
      chkFin.Enabled = True
    Else
      chkGrp.Enabled = False
      chkFin.Enabled = False
    End If
End Sub

Private Sub Form_Load()
    'Height = 3165
    Call prcMakeCenter(Me)
    MDIfrmMain.lblCaption.Caption = "Report - Monthly Attendance Process"
    'If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
    ' Call prcConReport(CrystalReport1)
    txtFromDate.Text = "01-" + Format(Date, "MMM") + "-" + Format(Date, "YYYY")
    txtToDate.Text = Format(Date, cnstDtFrmtD)
End Sub

Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmMonthlyProcessN2 = Nothing
End Sub

Private Sub txtFromDate_GotFocus()
  Call fncGotFocus(txtFromDate)
End Sub

Private Sub txtFromDate_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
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

Private Sub txtToDate_LostFocus()
  Call FormatDate(txtToDate)
End Sub
