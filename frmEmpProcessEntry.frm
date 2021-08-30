VERSION 5.00
Begin VB.Form frmEmpProcessEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6345
   ClientLeft      =   6975
   ClientTop       =   2115
   ClientWidth     =   5985
   ControlBox      =   0   'False
   Icon            =   "frmEmpProcessEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   5985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtprocess 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   32
      Top             =   3600
      Width           =   3975
   End
   Begin VB.ComboBox cboProcessName 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmEmpProcessEntry.frx":000C
      Left            =   1800
      List            =   "frmEmpProcessEntry.frx":000E
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   3600
      Width           =   3915
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "Edit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   0
      TabIndex        =   10
      Top             =   5760
      Width           =   615
   End
   Begin VB.CommandButton cmdPreview 
      Caption         =   "Preview"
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
      Left            =   720
      TabIndex        =   9
      Top             =   5760
      Width           =   1215
   End
   Begin VB.CommandButton cmddelete 
      Caption         =   "Delete"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2040
      TabIndex        =   7
      Top             =   5760
      Width           =   1095
   End
   Begin VB.TextBox txtaddincr 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1830
      TabIndex        =   5
      Top             =   4560
      Width           =   2415
   End
   Begin VB.TextBox txtEfficiency 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1830
      TabIndex        =   4
      Top             =   4080
      Width           =   2415
   End
   Begin VB.Frame FrameCategory 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   270
      TabIndex        =   17
      Tag             =   "W"
      Top             =   1080
      Width           =   5325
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
         Height          =   225
         Left            =   1740
         TabIndex        =   21
         Top             =   240
         Width           =   795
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
         Left            =   360
         TabIndex        =   20
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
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
         Left            =   2700
         TabIndex        =   19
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
         Left            =   3990
         TabIndex        =   18
         Top             =   240
         Width           =   1035
      End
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2700
      Width           =   3915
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   2280
      Width           =   3915
   End
   Begin VB.ComboBox cboEmpCode 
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   3120
      Width           =   2385
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Save"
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
      Left            =   3240
      TabIndex        =   6
      Top             =   5760
      Width           =   1215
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
      Left            =   4560
      TabIndex        =   8
      Top             =   5760
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "%"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4320
      TabIndex        =   31
      Top             =   4080
      Visible         =   0   'False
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
      Index           =   6
      Left            =   1560
      TabIndex        =   30
      Top             =   4560
      Width           =   255
   End
   Begin VB.Label Label7 
      Caption         =   "Average Achievement"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   29
      Top             =   4560
      Width           =   1455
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
      Index           =   5
      Left            =   1560
      TabIndex        =   28
      Top             =   4080
      Width           =   255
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
      Index           =   2
      Left            =   1620
      TabIndex        =   27
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label Label5 
      Caption         =   "Process Name"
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
      Left            =   240
      TabIndex        =   26
      Top             =   3600
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "Target"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   25
      Top             =   4080
      Width           =   1215
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Employee Working Process Entry"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   120
      TabIndex        =   24
      Top             =   240
      Width           =   4845
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   -120
      TabIndex        =   23
      Top             =   5400
      Width           =   7335
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   7335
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
      Left            =   1590
      TabIndex        =   16
      Top             =   2700
      Width           =   255
   End
   Begin VB.Label lblSubDept 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   210
      TabIndex        =   15
      Top             =   2700
      Width           =   975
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   210
      TabIndex        =   14
      Top             =   2280
      Width           =   1095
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
      Left            =   1590
      TabIndex        =   13
      Top             =   2280
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Emp Code"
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
      Left            =   210
      TabIndex        =   12
      Top             =   3120
      Width           =   975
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
      Index           =   3
      Left            =   1590
      TabIndex        =   11
      Top             =   3120
      Width           =   255
   End
End
Attribute VB_Name = "frmEmpProcessEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_Click()
  If Len(cboEmpCode) = 0 Then Exit Sub
  
  If cmdEdit.Caption = "New" Then
cboProcessName.Clear
txtEfficiency = ""
txtaddincr.Text = ""
Dim VARLIST As Double
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Process,Target,Achv FROM Employee_Process WHERE (ComID=" & CompanyID & ")and EmpCode='" & cboEmpCode & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
    
        'If Not IsNull(r![Process]) Then Else cboProcessName.ListIndex = -1
        txtprocess.Text = r![Process]
        txtEfficiency.Text = r![Target]
        txtaddincr.Text = r![Achv]

         End If
    r.Close
    Screen.MousePointer = vbDefault
    Set r = Nothing
  End If
  
'  cboToCode.Text = cboEmpCode.Text
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboProcessName_GotFocus()
Set r = New ADODB.Recordset
    StrRecord = "SELECT DISTINCT ProcessName FROM New_Process ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboProcessName.AddItem r![ProcessName]
           r.MoveNext
        Loop
    End If
    r.Close
    Screen.MousePointer = vbDefault
    Set r = Nothing

  
  
End Sub

Private Sub cboProcessName_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub



Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_LostFocus()
    If Len(cboSubDept) = 0 Then Exit Sub
    cboEmpCode.Clear
'    cboToCode.Clear
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboEmpCode.AddItem r![EmployeeCode]
'            cboToCode.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
    End If
    r.Close
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub cboToCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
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
StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
          & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='" & FrameCategory.Tag & "') AND (MLeave=0) AND (MLeft=0))" _
          & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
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

Private Sub cmdDelete_Click()
   If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
       MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
       Exit Sub
    End If

If Len(cboEmpCode) = 0 Then
MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
cboEmpCode.SetFocus
Exit Sub
End If

If Len(cboProcessName) = 0 Then
MsgBox "Select Process Name", vbInformation, cnstMsgInfo
cboProcessName.SetFocus
Exit Sub
End If

If Len(txtEfficiency) = 0 Then
MsgBox "Insert Efficiency", vbInformation, cnstMsgInfo
txtEfficiency.SetFocus
Exit Sub
End If
If Len(txtaddincr) = 0 Then
MsgBox "Insert Additional Increment", vbInformation, cnstMsgInfo
txtaddincr.SetFocus
Exit Sub
End If


    If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

            MainConn.BeginTrans
                    MainComm.CommandText = "Delete from Employee_Process where EmpCode='" & cboEmpCode.Text & "';"
                    MainComm.Execute

            MainConn.CommitTrans
ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If
MsgBox "Deleted Successfully", vbInformation, "Added"
cboProcessName.ListIndex = -1
txtEfficiency.Text = ""
txtaddincr.Text = ""
cboEmpCode.ListIndex = -1
Screen.MousePointer = vbDefault
End Sub

Private Sub cmdEdit_Click()
If cmdEdit.Caption = "Edit" Then
cmdSave.Caption = "&Update"
cmdEdit.Caption = "New"
cboProcessName.Visible = False
txtprocess.Text = ""
txtprocess.Visible = True

ElseIf cmdEdit.Caption = "New" Then
cboProcessName.Visible = True
txtprocess.Visible = False
cmdSave.Caption = "&Save"
cmdEdit.Caption = "Edit"

End If




End Sub

Private Sub cmdPreview_Click()
'    If Len(cboDept.Text) = 0 Then
'         MsgBox "Select Department...", vbCritical, "Message"
'         cboDept.SetFocus
'         Exit Sub
'    End If
'    On Error GoTo ErrorHandler
'    Screen.MousePointer = vbHourglass
'    Set MainComm = New ADODB.Command
'        MainComm.ActiveConnection = MainConn
'        MainComm.CommandTimeout = 500
'
'    MainConn.BeginTrans
'            Mysql = "Delete From Insurance_Data Where Comid = " & CompanyID & " "
'            MainComm.CommandText = Mysql
'            MainComm.Execute
'    If Len(cboDept.Text) <> 0 And Len(cboSubDept.Text) <> 0 Then
'                 Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate,LeftDate, Designation, Religion, " & _
'                    " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
'                    " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, " & _
'                    " A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup, " & _
'                    " A.Sex, A.Wstatus From Employee_Information AS A Inner Join Emp_Daily_Off_On As C On A.ComID=C.ComID And A.EmployeeCode=C.Empcode " & _
'                    " Inner Join Company_Information AS B On A.Comid = B.Id Where (A.Comid = " & CompanyID & " And  A.Department='" & cboDept.Text & "' And A.Section='" & cboSubDept.Text & "' And A.WStatus='" & FrameCategory.Tag & "' And A.Mleft=0 And A.AttOff='Y') " & _
'                    " Group By A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName,A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup,A.Sex, A.Wstatus ;"
'                    MainComm.CommandText = Mysql
'                    MainComm.Execute
'    ElseIf Len(cboDept.Text) <> 0 And Len(cboSubDept.Text) = 0 Then
'            Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate,LeftDate, Designation, Religion, " & _
'                    " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
'                    " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, " & _
'                    " A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup, " & _
'                    " A.Sex, A.Wstatus From Employee_Information AS A Inner Join Emp_Daily_Off_On As C On A.ComID=C.ComID And A.EmployeeCode=C.Empcode " & _
'                    " Inner Join Company_Information AS B On A.Comid = B.Id Where (A.Comid = " & CompanyID & " And  A.Department='" & cboDept.Text & "'  And A.WStatus='" & FrameCategory.Tag & "' And A.Mleft=0 And A.AttOff='Y') " & _
'                    " Group By A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName,A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup,A.Sex, A.Wstatus ;"
'                    MainComm.CommandText = Mysql
'                    MainComm.Execute
'
'    End If
'
'  MainConn.CommitTrans
'
'          With CrystalReport1
'            .ReportFileName = ReportPath & "rptEmpAttendOff.rpt"
'            .PrintFileName = ReportPath & "rptEmpAttendOff.rpt"
''            .ReportTitle = "Insurance Information"
'            .Destination = crptToWindow
'            .PrintReport
'        End With
'
'MainConn.BeginTrans
'    Mysql = "Delete From Insurance_Data;"
'    MainComm.CommandText = Mysql
'    MainComm.Execute
'    MainConn.CommitTrans
'Screen.MousePointer = vbDefault
'ErrorHandler:
'If Err.Number <> 0 Then
'  MsgBox Err.Description, vbCritical, cnstMsgErDB
'  Screen.MousePointer = vbDefault
'  MainConn.RollbackTrans
'  Err.Number = 0
'  Exit Sub
'End If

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
Private Sub cmdSave_Click()
    
     If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
       MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
       Exit Sub
    End If

If Len(cboEmpCode) = 0 Then
MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
cboEmpCode.SetFocus
Exit Sub
End If


If cmdEdit.Caption = "EDIT" Then
If Len(cboProcessName) = 0 Then
MsgBox "Select Process Name", vbInformation, cnstMsgInfo
cboProcessName.SetFocus
Exit Sub
End If
End If



If Len(txtEfficiency) = 0 Then
MsgBox "Insert Efficiency", vbInformation, cnstMsgInfo
txtEfficiency.SetFocus
Exit Sub
End If
If Len(txtaddincr) = 0 Then
MsgBox "Insert Additional Increment", vbInformation, cnstMsgInfo
txtaddincr.SetFocus
Exit Sub
End If
'    If cmdEdit.Caption = "New" Then
'    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
'    Else
'    If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
'    End If
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
        
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500
       
            MainConn.BeginTrans
            If cmdEdit.Caption = "New" Then
                    
                    MainComm.CommandText = "Delete from Employee_Process where EmpCode='" & cboEmpCode.Text & "';"
                    MainComm.Execute

                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Employee_Process(ComID,EmpCode,Department,Section,Process,Target,Achv)" _
                        & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboDept & "','" & cboSubDept & "','" & txtprocess & "'," & txtEfficiency & "," & txtaddincr & ");"
                    MainComm.Execute
            ElseIf cmdEdit.Caption = "Edit" Then
                    MainComm.CommandText = "Delete from Employee_Process where EmpCode='" & cboEmpCode.Text & "';"
                    MainComm.Execute

                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Employee_Process(ComID,EmpCode,Department,Section,Process,Target,Achv)" _
                        & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboDept & "','" & cboSubDept & "','" & cboProcessName & "'," & txtEfficiency & "," & txtaddincr & ");"
                    MainComm.Execute
            
            End If
            
      txtprocess.Text = ""

        MainConn.CommitTrans
ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If
'MsgBox "Updated Successfully", vbInformation, "Added"
cboEmpCode.SetFocus
cboProcessName.ListIndex = -1
txtEfficiency.Text = ""
txtaddincr.Text = ""
'cboEmpCode.ListIndex = -1

Screen.MousePointer = vbDefault
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub Form_Load()
txtprocess.Visible = False
txtprocess.Text = ""
  MDIfrmMain.lblCaption.Caption = "Employee Process Entry"
Set r = New ADODB.Recordset
StrRecord = "SELECT Editstatus FROM Sys_User_Name WHERE Userid='" & bytUserID & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r![Editstatus] = 1 Then
  cmdSave.Enabled = True
  Else
   cmdSave.Enabled = False
End If
  DeptName cboDept
  Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE Userid='" & bytUserID & "' ;"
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

  ' Call prcConReport(CrystalReport1)
  
  
  
  
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpAttendOff = Nothing
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
End Sub

Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub txtDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
'Private Sub txtdate_LostFocus()
'  If Len(txtDate) = 0 Then Exit Sub
'  txtDate.Text = FormatDate(txtDate)
'End Sub

Private Sub txtaddincr_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub txtEfficiency_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub
