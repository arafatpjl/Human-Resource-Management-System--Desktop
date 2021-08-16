VERSION 5.00
Begin VB.Form frmEmpAttendOff 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7930
   ClientLeft      =   6981
   ClientTop       =   2119
   ClientWidth     =   5811
   ControlBox      =   0   'False
   Icon            =   "frmEmpAttendOff.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7930
   ScaleWidth      =   5811
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdPreview 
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
      Height          =   375
      Left            =   4440
      TabIndex        =   28
      Top             =   7320
      Width           =   1215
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
      Height          =   585
      Left            =   270
      TabIndex        =   23
      Tag             =   "W"
      Top             =   1080
      Width           =   5325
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
         Height          =   225
         Left            =   1740
         TabIndex        =   27
         Top             =   240
         Width           =   795
      End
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
         Left            =   480
         TabIndex        =   26
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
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
         Left            =   2700
         TabIndex        =   25
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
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
         Left            =   3990
         TabIndex        =   24
         Top             =   240
         Width           =   1035
      End
   End
   Begin VB.TextBox txtTotal 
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
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   3090
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   21
      Top             =   6420
      Width           =   1035
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add to List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2940
      TabIndex        =   5
      Top             =   3840
      Width           =   1185
   End
   Begin VB.CommandButton cmdRemove 
      BackColor       =   &H00C0C000&
      Caption         =   "&Remove"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1500
      TabIndex        =   8
      Top             =   3840
      Width           =   1035
   End
   Begin VB.CommandButton cmdRemoveAll 
      BackColor       =   &H00C0C000&
      Caption         =   "Re&move All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   330
      TabIndex        =   9
      Top             =   3840
      Width           =   1095
   End
   Begin VB.ListBox lstEmpCode 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      Columns         =   3
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   2028
      ItemData        =   "frmEmpAttendOff.frx":000C
      Left            =   330
      List            =   "frmEmpAttendOff.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   20
      Top             =   4260
      Width           =   3795
   End
   Begin VB.ComboBox cboToCode 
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
      Left            =   1590
      Sorted          =   -1  'True
      TabIndex        =   4
      Top             =   3420
      Width           =   2385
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
      Height          =   315
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2580
      Width           =   4035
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
      Height          =   315
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2160
      Width           =   4035
   End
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
      Height          =   315
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   3000
      Width           =   2385
   End
   Begin VB.TextBox txtDate 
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
      Left            =   1590
      TabIndex        =   0
      Top             =   1740
      Width           =   2385
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Update"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1560
      TabIndex        =   6
      Top             =   7320
      Width           =   1215
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00C0C000&
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3000
      TabIndex        =   7
      Top             =   7320
      Width           =   1215
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Set Attendance Off"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   120
      TabIndex        =   31
      Top             =   240
      Width           =   2790
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   -120
      TabIndex        =   30
      Top             =   6960
      Width           =   7335
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   29
      Top             =   0
      Width           =   7335
   End
   Begin VB.Label lblTotal 
      Caption         =   "Total : "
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
      Left            =   2460
      TabIndex        =   22
      Top             =   6450
      Width           =   615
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
      Left            =   1350
      TabIndex        =   19
      Top             =   2580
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
      Left            =   210
      TabIndex        =   18
      Top             =   2580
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
      Left            =   210
      TabIndex        =   17
      Top             =   2160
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
      Left            =   1350
      TabIndex        =   16
      Top             =   2160
      Width           =   255
   End
   Begin VB.Label lblTo 
      Alignment       =   2  'Center
      Caption         =   "To"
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
      Left            =   720
      TabIndex        =   15
      Top             =   3420
      Width           =   435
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
      Left            =   1350
      TabIndex        =   14
      Top             =   3420
      Width           =   255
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
      Left            =   210
      TabIndex        =   13
      Top             =   3000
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
      Index           =   3
      Left            =   1350
      TabIndex        =   12
      Top             =   3000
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
      Index           =   4
      Left            =   1350
      TabIndex        =   11
      Top             =   1740
      Width           =   255
   End
   Begin VB.Label Label2 
      Caption         =   "Date"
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
      Left            =   210
      TabIndex        =   10
      Top             =   1740
      Width           =   765
   End
End
Attribute VB_Name = "frmEmpAttendOff"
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
  cboToCode.Text = cboEmpCode.Text
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_LostFocus()
    If Len(cboSubDept) = 0 Then Exit Sub
    cboEmpCode.Clear
    cboToCode.Clear
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboEmpCode.AddItem r![EmployeeCode]
            cboToCode.AddItem r![EmployeeCode]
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

Private Sub cmdPreview_Click()

Dim strDiscDate As String

'    If Len(cboDept.Text) = 0 Then
'         MsgBox "Select Department...", vbCritical, "Message"
'         cboDept.SetFocus
'         Exit Sub
'    End If
    
strDiscDate = ""
If Len(txtDate) > 0 Then strDiscDate = " AND A.DiscDate = '" & Format(txtDate, cnstDtFrmtI) & "'"

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
    
    MainConn.BeginTrans
            Mysql = "Delete From Insurance_Data Where Comid = " & CompanyID & " "
            MainComm.CommandText = Mysql
            MainComm.Execute
    If Len(cboDept.Text) <> 0 And Len(cboSubDept.Text) <> 0 Then
            Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate,LeftDate, Designation, Religion, " & _
                    " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
                    " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, " & _
                    " A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup, " & _
                    " A.Sex, A.Wstatus From Employee_Information AS A Inner Join Emp_Daily_Off_On As C On A.ComID=C.ComID And A.EmployeeCode=C.Empcode " & _
                    " Inner Join Company_Information AS B On A.Comid = B.Id Where (A.Comid = " & CompanyID & " And  A.Department='" & cboDept.Text & "' And A.Section='" & cboSubDept.Text & "'" _
                    & " And A.WStatus='" & FrameCategory.Tag & "' And A.Mleft=0 And A.AttOff='Y'" & strDiscDate & ") Group By A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode," _
                    & " A.Name, A.FathersName,A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup,A.Sex, A.Wstatus ;"
          MainComm.CommandText = Mysql
          MainComm.Execute
                    
    ElseIf Len(cboDept.Text) <> 0 And Len(cboSubDept.Text) = 0 Then
            Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate,LeftDate, Designation, Religion, " & _
                    " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
                    " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, " & _
                    " A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup, " & _
                    " A.Sex, A.Wstatus From Employee_Information AS A Inner Join Emp_Daily_Off_On As C On A.ComID=C.ComID And A.EmployeeCode=C.Empcode " & _
                    " Inner Join Company_Information AS B On A.Comid = B.Id Where (A.Comid = " & CompanyID & " And  A.Department='" & cboDept.Text & "'  And A.WStatus='" & FrameCategory.Tag & "'" _
                    & " And A.Mleft = 0 And A.AttOff = 'Y'" & strDiscDate & ") Group By A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName,A.HusbandName," _
                    & " A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup,A.Sex, A.Wstatus;"
            MainComm.CommandText = Mysql
            MainComm.Execute
    
    Else
            Mysql = "Insert Into Insurance_Data (Comid, Name, Address, Department, Section, EmployeeCode, EmployeeName, FathersName, HusbandName, JoiningDate, BirthDate,LeftDate, Designation, Religion, " & _
                    " Mleave, Mleft, BloodGroup, Sex, Wstatus) " & _
                    " Select A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName, " & _
                    " A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup, " & _
                    " A.Sex, A.Wstatus From Employee_Information AS A Inner Join Emp_Daily_Off_On As C On A.ComID=C.ComID And A.EmployeeCode=C.Empcode " & _
                    " Inner Join Company_Information AS B On A.Comid = B.Id Where (A.Comid = " & CompanyID & " And A.WStatus='" & FrameCategory.Tag & "' And A.Mleft=0 And A.AttOff='Y'" & strDiscDate & ") " & _
                    " Group By A.Comid, B.Name, B.Address, A.Department, A.Section, A.EmployeeCode, A.Name, A.FathersName,A.HusbandName, A.JoiningDate, A.BirthDate,C.DailyDate, A.Designation, A.Religion,A.Mleave, A.Mleft, A.BloodGroup,A.Sex, A.Wstatus ;"
            MainComm.CommandText = Mysql
            MainComm.Execute
    
    End If
       
  MainConn.CommitTrans
        
'          With CrystalReport1
'-----Dim Appl As New CRAXDRT.Application
'-----Dim Report As New CRAXDRT.Report
    
    Set Report = Appl.OpenReport(ReportPath & "\rptEmpAttendOff.rpt")
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'            .ReportFileName = ReportPath & "rptEmpAttendOff.rpt"
'            .PrintFileName = ReportPath & "rptEmpAttendOff.rpt"
'            .ReportTitle = "Insurance Information"
'            .Destination = crptToWindow
'            .PrintReport
'        End With

Mysql = "Delete From Insurance_Data;"
MainComm.CommandText = Mysql
MainComm.Execute

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

Screen.MousePointer = vbDefault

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
    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If

    If lstEmpCode.ListCount = 0 Then
        MsgBox "Empty Employee List", vbInformation, cnstMsgInfo
    Exit Sub
    End If
    Call Validity(txtDate, True)
    If VAREXIT = 1 Then Exit Sub
    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500
          DeleteRow = 2
            MainConn.BeginTrans
            lstEmpCode.ListIndex = -1
            For intI = 0 To lstEmpCode.ListCount - 1
                lstEmpCode.ListIndex = intI
                
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Daily_Off_On_DelEdit Select ComID,EmpCode,DailyDate,EmpOff," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() from Emp_Daily_Off_On WHERE((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_Off_On WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
  
'                    If optAttOff.Value = True Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Daily_Off_On(ComID,EmpCode,DailyDate,EmpOff,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime)" _
                        & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtQ) & "', 1," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
                    MainComm.Execute
                    
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET AttOff = 'Y',EmpAttID = '0',DiscDate ='" & Format(txtDate.Text, cnstDtFrmtQ) & "' WHERE ((EmployeeCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "))"
                    MainComm.Execute
'                Else
'                    MainComm.CommandText = "SET NOCOUNT ON Update Employee_Information SET AttOFF = 'N' WHERE ((EmployeeCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "))"
'                    MainComm.Execute
'                End If
            Next intI
        MainConn.CommitTrans
ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

lstEmpCode.Clear
txtTotal.Text = ""
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Emp. Attendance Off Entry"
Set r = New ADODB.Recordset
StrRecord = "SELECT Editstatus FROM Sys_User_Name WHERE Userid='" & bytUserID & "';"
r.Open StrRecord, MainConn, adOpenStatic
'If r![Editstatus] = 1 Then
'  cmdSave.Enabled = True
'  Else
'   cmdSave.Enabled = False
'End If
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
'  If boSRMgt = False And CompanyID = 1 Then
'    optJrMgt.Enabled = False
'    optSrMgt.Enabled = False
'  ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'  End If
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
'  SendKeys "{Home}+{End}"
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtDate_LostFocus()
  If Len(txtDate) = 0 Then Exit Sub
  txtDate.Text = FormatDate(txtDate)
End Sub
