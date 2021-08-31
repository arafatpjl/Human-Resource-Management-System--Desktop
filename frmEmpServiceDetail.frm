VERSION 5.00
Begin VB.Form frmEmpServiceDetail 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6292
   ClientLeft      =   2821
   ClientTop       =   3003
   ClientWidth     =   5265
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6292
   ScaleWidth      =   5265
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton optLeaveInfo 
      Caption         =   "Leave Info"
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
      Left            =   1080
      TabIndex        =   21
      Top             =   4920
      Width           =   1215
   End
   Begin VB.OptionButton optSalaryDetail 
      Caption         =   "Salary Detail"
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
      Left            =   2760
      TabIndex        =   20
      Top             =   4560
      Width           =   1695
   End
   Begin VB.OptionButton optPFinfo 
      Caption         =   "PF Info"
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
      Left            =   2760
      TabIndex        =   19
      Top             =   4920
      Width           =   1695
   End
   Begin VB.OptionButton optEmpInfo 
      Caption         =   "Emp Info"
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
      Left            =   1080
      TabIndex        =   18
      Top             =   4560
      Value           =   -1  'True
      Width           =   1095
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
      Height          =   415
      Left            =   3406
      TabIndex        =   14
      Top             =   5640
      Width           =   1001
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Preview &Details"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   1612
      TabIndex        =   11
      Top             =   5640
      Width           =   1547
   End
   Begin VB.Frame Frame2 
      Height          =   2775
      Left            =   360
      TabIndex        =   4
      Top             =   1680
      Width           =   4575
      Begin VB.ComboBox cboEmpCode 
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
         ForeColor       =   &H00800080&
         Height          =   286
         Left            =   494
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   16
         ToolTipText     =   "Select Employee Code No."
         Top             =   2160
         Width           =   3135
      End
      Begin VB.CheckBox chkLeft 
         Caption         =   "Show Left  && ML Employee"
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
         Left            =   480
         TabIndex        =   15
         Top             =   1590
         Width           =   2235
      End
      Begin VB.ComboBox cboSubDept 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   480
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   6
         ToolTipText     =   "Select Sub Department"
         Top             =   1200
         Width           =   3135
      End
      Begin VB.ComboBox cboDept 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   480
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         ToolTipText     =   "Select Name of Department"
         Top             =   480
         Width           =   3135
      End
      Begin VB.Label Label1 
         Caption         =   "Emp Code"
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
         Left            =   480
         TabIndex        =   17
         Top             =   1920
         Width           =   975
      End
      Begin VB.Label Label59 
         Caption         =   "Sub Department"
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
         Left            =   480
         TabIndex        =   8
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label Label58 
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
         Left            =   480
         TabIndex        =   7
         Top             =   240
         Width           =   1095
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
      Height          =   555
      Left            =   360
      TabIndex        =   0
      Tag             =   "W"
      Top             =   1080
      Width           =   4575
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
         Left            =   299
         TabIndex        =   9
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         Enabled         =   0   'False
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
         Left            =   1443
         TabIndex        =   3
         Top             =   240
         Width           =   885
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
         Enabled         =   0   'False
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
         Left            =   3510
         TabIndex        =   2
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
         Enabled         =   0   'False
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
         Left            =   2379
         TabIndex        =   1
         Top             =   240
         Width           =   1035
      End
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "EMPLOYEE SERVICE DETAIL"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.23
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   480
      TabIndex        =   12
      Top             =   360
      Width           =   4455
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   1095
      Left            =   0
      TabIndex        =   10
      Top             =   5280
      Width           =   5895
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   120
      TabIndex        =   13
      Top             =   0
      Width           =   4935
   End
End
Attribute VB_Name = "frmEmpServiceDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub

Private Sub cboEmpCodeEnquiry1_LostFocus()

  
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  
 
    StrRecord = "SELECT Name FROM Employee_Information WHERE EmployeeCode='" & cboEmpCodeEnquiry1.Text & "';"

  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
       LabelEnquiry1.Caption = r![Name]
     
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing



End Sub

Private Sub cboEmpCodeEnquiry2_LostFocus()

  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  
 
    StrRecord = "SELECT Name FROM Employee_Information WHERE EmployeeCode='" & cboEmpCodeEnquiry2.Text & "';"

  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
       LabelEnquiry2.Caption = r![Name]
     
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing
End Sub

Private Sub cboSubDept_LostFocus()
  If Len(cboSubDept) = 0 Then Exit Sub
  cboEmpCode.Clear
  cboEmpCode.Refresh
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  
  If chkLeft.Value = 1 Then
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND ((MLeave = 1) or (MLeft = 1)) AND (WStatus = '" & FrameCategory.Tag & "'));"
  Else
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0)) AND (WStatus='" & FrameCategory.Tag & "');"
  End If
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
       cboEmpCode.AddItem r![EmployeeCode]
     
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing
End Sub

Private Sub cmdAdd_Click()
    Dim strStatus As String

    If Len(cboEmpCode) = 0 Or Len(cboToCode) = 0 Then
      MsgBox "Select Emp Code", vbInformation, cnstMsgInfo
      cboEmpCode.SetFocus
      Exit Sub
    End If

    If cboEmpCode.Text = cboToCode.Text Then
      lstEmpCode.AddItem cboEmpCode.Text
      txtTotal.Text = CStr(lstEmpCode.ListCount)
      Exit Sub
    End If

    Set r = New ADODB.Recordset
    If chkLeft.Value = 1 Then
      StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "') AND ((MLeave = 1) OR (MLeft = 1)) AND (WStatus = '" & FrameCategory.Tag & "'))" _
                & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
    Else
      StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0) AND (WStatus = '" & FrameCategory.Tag & "'))" _
                & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
    End If
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      Do Until r.EOF
        lstEmpCode.AddItem r![EmployeeCode]
        txtTotal.Text = CStr(lstEmpCode.ListCount)
        r.MoveNext
      Loop
    End If
    r.Close
    Set r = Nothing
End Sub

Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub

Private Sub cmdJoinLetter_Click()

Dim intOpenRate As Integer

If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
MainComm.Execute


If strStatus = "F" Or strStatus = "W" Then

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,PreAddress,PerAddress,JoiningDate,Department,Section," _
      & " Designation,OpenRate,OpenGrade,ComName,Address) SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName," _
      & " Employee_Information.MothersName,Employee_Information.HusbandName,Employee_Information.PreAddress,Employee_Information.PerAddress,Employee_Information.JoiningDate," _
      & " Employee_Information.Department,Employee_Information.Section,Employee_Information.Designation,Employee_Information.OpenRate,Employee_Information.WStatus," _
      & " Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID" _
      & " WHERE (((Employee_Information.EmployeeCode)='" & cboEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ")) AND ((Employee_Information.WSTATUS)IN ('W','F'));"
MainComm.Execute

ElseIf strStatus = "S" Or strStatus = "J" Then

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,PreAddress,PerAddress,JoiningDate,Department,Section," _
      & " Designation,OpenRate,OpenGrade,ComName,Address) SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName," _
      & " Employee_Information.MothersName,Employee_Information.HusbandName,Employee_Information.PreAddress,Employee_Information.PerAddress,Employee_Information.JoiningDate," _
      & " Employee_Information.Department,Employee_Information.Section,Employee_Information.Designation,Employee_Information.OpenRate,Employee_Information.WStatus," _
      & " Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID" _
      & " WHERE (((Employee_Information.EmployeeCode)='" & cboEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ")) AND ((Employee_Information.WSTATUS)IN ('S','J'));"
MainComm.Execute




End If








intOpenRate = 0
StrRecord = "SELECT OpenGrade,OpenRate FROM Temp_Emp_Detail_Info;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  If r![OpenGrade] = "W" Or boJRMgt = True Then intOpenRate = r![OpenRate]
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrBasic=[OpenRate]*" & V_rateBasic / 100 & ",Remarks='" & ConvertToWords(intOpenRate) & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrHRent=[CurrBasic]*" & V_rateHRent / 100 & ",CurrMedical=0,OpenSPAllow=0;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrMedical=150,OpenSPAllow=100 WHERE OpenRate>1499;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrSPAllow=[OpenRate]-([CurrBasic]+[CurrHRent]+[CurrMedical]+[OpenSPAllow]);"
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

'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
If CompanyID = 1 Then
Set Report = Appl.OpenReport(ReportPath & "join letter PJL.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "join letter PJL.rpt"
ElseIf CompanyID = 2 Or CompanyID = 2 = 5 Then
Set Report = Appl.OpenReport(ReportPath & "join letter J2L.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "join letter J2L.rpt"
ElseIf CompanyID = 3 Then
Set Report = Appl.OpenReport(ReportPath & "join letter PAL.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "join letter PAL.rpt"
End If
Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'CrystalReport1.PrintReport

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
MainComm.Execute

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdPrint_Click()


    If optWorker.Value = True Then
        strStatus = "W"
    ElseIf optStaff.Value = True Then
        strStatus = "F"
    ElseIf optJrMgt.Value = True Then
        strStatus = "J"
    ElseIf optSrMgt.Value = True Then
        strStatus = "S"
    End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
        Exit Sub
    End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass
    
Set r = New ADODB.Recordset
''Set MainComm = New ADODB.Command
''MainComm.ActiveConnection = MainConn
''MainComm.CommandTimeout = 500

''
''
''
''         MainComm.CommandText = " Delete from Temp_Employee_Information_Cause "
''          MainComm.Execute
''
''          MainComm.CommandText = " Insert into Temp_Employee_Information_Cause SELECT Name, FathersName,HusbandName, Designation,EmployeeCode, Section, PerAddress, PreAddress, ComID FROM   Employee_Information where EmployeeCode ='" & cboEmpCode.Text & "'"
''          MainComm.Execute
''
    
ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault
        Err.Number = 0
        Exit Sub
    End If
    
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    If optEmpInfo.Value = True Then
      StrRecord = "SELECT * FROM Employee_Information where EmployeeCode ='" & cboEmpCode.Text & "'"
      Set Report = Appl.OpenReport(ReportPath & "\rptServiceBook_2.rpt")
    
    ElseIf optSalaryDetail.Value = True Then
      StrRecord = "exec PrcViewIncrement_InformationDetail '" & cboEmpCode.Text & "','" & strStatus & "' "
      Set Report = Appl.OpenReport(ReportPath & "\rptServiceBook_3.rpt")
    
    ElseIf optLeaveInfo.Value = True Then
      StrRecord = "SELECT * FROM View_Emp_EL_Detail where EmpCode ='" & cboEmpCode.Text & "'"
      Set Report = Appl.OpenReport(ReportPath & "\rptServiceBook_4.rpt")
    
    ElseIf optPFinfo.Value = True Then
      StrRecord = "SELECT * FROM ViewEmpPFinfo where EmployeeCode ='" & cboEmpCode.Text & "'"
      Set Report = Appl.OpenReport(ReportPath & "\rptServiceBook_6.rpt")
    
    Else
      StrRecord = "SELECT * FROM ViewEmpPFinfo where EmployeeCode ='" & cboEmpCode.Text & "'"
      Set Report = Appl.OpenReport(ReportPath & "\rptServiceBook_6.rpt")
    End If
      
    r.Open StrRecord, MainConn, adOpenStatic
    
    Report.DiscardSavedData

    frmMainReport.CRVIEWER.ReportSource = Report
    Report.Database.SetDataSource r
    
    If optSalaryDetail.Value = True Then
       Report.ParameterFields.GetItemByName("@EmpCode").AddCurrentValue cboEmpCode.Text
       Report.ParameterFields.GetItemByName("@WSTATUS").AddCurrentValue strStatus
    End If
       
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub cmdRemove_Click()
    If lstEmpCode.ListIndex >= 0 Then
        lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
        txtTotal.Text = CStr(lstEmpCode.ListCount)
    End If
End Sub

Private Sub cmdRemoveAll_Click()
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub


Private Sub cmdShow_Click()
   ' If strUserlogvar <> cnstUserlogvar Then Exit Sub
        optJrMgt.Enabled = True
        optSrMgt.Enabled = True
   
End Sub

Private Sub cmdSave_Click()


  If Len(cboEmpCode) = 0 Then
    MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
    cboEmpCode.SetFocus
    Exit Sub
  End If
  
  
If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler


Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans


  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM tblEmpShowCase WHERE ((EmpCode = '" & cboEmpCode.Text & "') AND (ComId = " & CompanyID & "));"
  MainComm.Execute

  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO tblEmpShowCase(ComId,EmpCode,AbsentDate,ShowCause1Date,ShowCause2Date,EnquiryDate,ShowCause3Date,EnquiryBy1,EnquiryBy2) VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & txtAbsentDate.Text & "','" & txtShowCause1Date.Text & "','" & txtShowCause2Date.Text & "','" & txtEnquiryDate.Text & "','" & txtShowCause3Date.Text & "','" & cboEmpCodeEnquiry1.Text & "','" & cboEmpCodeEnquiry2.Text & "');"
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

MsgBox "Updated Successfully", vbInformation, "Confirmation"
End Sub

Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Employee Details"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
  DeptName cboDept
  ' prcConReport CrystalReport1
''  Set r = New ADODB.Recordset
''    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
''    r.Open StrRecord, MainConn, adOpenStatic
''    If r![Worker] = 1 Then
''    optWorker.Enabled = True
''    Else
''    optWorker.Enabled = False
''    End If
''    If r![JRmgt] = 1 Then
''    optJrMgt.Enabled = True
''    Else
''    optJrMgt.Enabled = False
''    End If
''    If r![SRmgt] = 1 Then
''    optSrMgt.Enabled = True
''    Else
''    optSrMgt.Enabled = False
''    End If
''    If r![Staff] = 1 Then
''    optStaff.Enabled = True
''    Else
''    optStaff.Enabled = False
''    End If
''   r.Close

'  If boSRMgt = False And CompanyID = 1 Then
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
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptEmpDetailInfo = Nothing
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
  
End Sub
Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
 
End Sub
Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"

End Sub
Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
 
End Sub

Private Sub txtAbsentDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtShowCause1Date_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


Private Sub txtShowCause2Date_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub



Private Sub txtEnquiryDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub



Private Sub txtShowCause3Date_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


'Private Sub txtAbsentDate_LostFocus()
'  If Len(txtAbsentDate) = 0 Then Exit Sub
'  txtAbsentDate.Text = FormatDate(txtAbsentDate)
'End Sub
'
'
'Private Sub txtShowCause1Date_LostFocus()
'  If Len(txtShowCause1Date) = 0 Then Exit Sub
'  txtShowCause1Date.Text = FormatDate(txtShowCause1Date)
'End Sub
'
'
'
'Private Sub txtShowCause2Date_LostFocus()
'  If Len(txtShowCause2Date) = 0 Then Exit Sub
'  txtShowCause2Date.Text = FormatDate(txtShowCause2Date)
'End Sub
'
'
'Private Sub txtEnquiryDate_LostFocus()
'  If Len(txtEnquiryDate) = 0 Then Exit Sub
'  txtEnquiryDate.Text = FormatDate(txtEnquiryDate)
'End Sub
'
'
'Private Sub txtShowCause3Date_LostFocus()
'  If Len(txtShowCause3Date) = 0 Then Exit Sub
'  txtShowCause3Date.Text = FormatDate(txtShowCause3Date)
'End Sub
