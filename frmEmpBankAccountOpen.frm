VERSION 5.00
Begin VB.Form frmEmpBankAccountOpen 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5187
   ClientLeft      =   2821
   ClientTop       =   3003
   ClientWidth     =   5226
   ControlBox      =   0   'False
   Icon            =   "frmEmpBankAccountOpen.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5187
   ScaleWidth      =   5226
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Left            =   3660
      TabIndex        =   14
      Top             =   4560
      Width           =   1215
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
      Left            =   1800
      TabIndex        =   11
      Top             =   4560
      Width           =   1725
   End
   Begin VB.Frame Frame2 
      Height          =   2295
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
         Height          =   315
         Left            =   480
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   16
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   3135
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
         TabIndex        =   15
         Top             =   1560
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
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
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
         Left            =   1440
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
         Left            =   3480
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
         Left            =   2400
         TabIndex        =   1
         Top             =   240
         Width           =   1035
      End
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "EMPLOYEE BANK ACCOUNT"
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
      Height          =   923
      Left            =   0
      TabIndex        =   10
      Top             =   4316
      Width           =   5889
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
Attribute VB_Name = "frmEmpBankAccountOpen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboSubDept_LostFocus()
  If Len(cboSubDept) = 0 Then Exit Sub
  cboEmpCode.Clear
  cboEmpCode.Refresh
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0)) AND (WStatus='" & FrameCategory.Tag & "');"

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

Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub

Private Sub cmdPrint_Click()

If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

''On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
''Set MainComm = New ADODB.Command
''MainComm.ActiveConnection = MainConn
''
''MainConn.BeginTrans
''
''MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Employee_Information_;" '' WHERE UserName = '" & strUser & "' AND ComputerName = '" & getComName & "';"
''MainComm.Execute
''
''MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information_ SELECT * FROM Employee_Information WHERE EmployeeCode = '" & cboEmpCode.Text & "';"
''MainComm.Execute
''
''MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Employee_Information_ SET UserName = '" & strUser & "',UserPass = '',ComputerName = '" & getComName & "' WHERE EmployeeCode = '" & cboEmpCode.Text & "';"
''MainComm.Execute
''
''MainConn.CommitTrans
''
''ErrorHandler:
''
''If Err.Number <> 0 Then
''  MsgBox Err.Description, vbCritical, cnstMsgErDB
''  MainConn.RollbackTrans
''  Screen.MousePointer = vbDefault
''  Err.Number = 0
''  Exit Sub
''End If

''StrRecord = "SELECT * FROM Temp_Employee_Information_ WHERE EmployeeCode = '" & cboEmpCode.Text & "';"
''StrRecord = "SELECT * FROM Temp_Employee_Information_ WHERE UserName = '" & strUser & "' AND ComputerName = '" & getComName & "';"
StrRecord = "SELECT A.Name,A.PreAddress,A.PerAddress,A.Phone,A.NID,A.FathersName,A.MothersName,A.HusbandName,A.EmployeeCode,A.District,A.BirthDate,A.Designation,A.Sex,B.Name AS ComName,B.Address,A.Department,A.Section," _
          & " C.Name AS NomineeName,C.BirthDate AS NomineeBirthDate,C.FatherName,C.MotherName,C.SpouseName,C.PermanentAddress,C.Phone AS NomineePhone,C.Relation,C.NID AS NomineeNID,C.Profession,C.PPNo,C.BRNo,A.Religion" _
          & " FROM Employee_Information A INNER JOIN Company_Information B ON A.ComID = B.ID LEFT JOIN tblEmpNominee C ON A.ComID = C.ComID AND A.EmployeeCode = C.EmpCode WHERE A.EmployeeCode = '" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic

Set Report = Appl.OpenReport(ReportPath & "\rptBankAccountNew.rpt")

Report.DiscardSavedData
frmMainReport.CRVIEWER.ReportSource = Report
Report.Database.SetDataSource r
frmMainReport.CRVIEWER.ViewReport
frmMainReport.Show 1

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub

Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Employee DBBL Account Form"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
  DeptName cboDept
  
  Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
      optWorker.Enabled = True
    Else
      optWorker.Enabled = False
    End If
    ''If r![JRmgt] = 1 Then
    ''optJrMgt.Enabled = True
    ''Else
    ''optJrMgt.Enabled = False
    ''End If
    ''If r![SRmgt] = 1 Then
    ''optSrMgt.Enabled = True
    ''Else
    ''optSrMgt.Enabled = False
    ''End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close

  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  
 
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='HR & ADMIN')" _
              & " AND ([Section]='HR') AND (MLeave=0) AND (MLeft=0)) AND (WStatus IN ('S','J'));"

  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpBankAccountOpen = Nothing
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
