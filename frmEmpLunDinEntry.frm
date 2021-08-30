VERSION 5.00
Begin VB.Form frmEmpLunDinEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7215
   ClientLeft      =   6981
   ClientTop       =   2119
   ClientWidth     =   5824
   ControlBox      =   0   'False
   Icon            =   "frmEmpLunDinEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7215
   ScaleWidth      =   5824
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame5 
      Caption         =   "Lunch (TK)"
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
      Height          =   705
      Left            =   4080
      TabIndex        =   33
      Top             =   3750
      Width           =   1545
      Begin VB.TextBox txtLunch 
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
         Left            =   150
         TabIndex        =   11
         Top             =   270
         Width           =   1245
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Dinner (TK)"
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
      Height          =   705
      Left            =   4080
      TabIndex        =   32
      Top             =   2940
      Width           =   1545
      Begin VB.TextBox txtDinner 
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
         Left            =   150
         TabIndex        =   10
         Top             =   270
         Width           =   1245
      End
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00C0C000&
      Caption         =   "&Preview"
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
      TabIndex        =   15
      Top             =   6600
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
      Height          =   555
      Left            =   930
      TabIndex        =   31
      Tag             =   "W"
      Top             =   840
      Width           =   4725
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
         Left            =   180
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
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
         Left            =   3540
         TabIndex        =   3
         Top             =   240
         Width           =   1035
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
         Left            =   2340
         TabIndex        =   2
         Top             =   240
         Width           =   1035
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
         Left            =   1380
         TabIndex        =   1
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdAddEmp 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add Present Emp."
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
      Left            =   1350
      TabIndex        =   16
      Top             =   3480
      Width           =   1515
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
      Caption         =   "&Delete"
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
      Left            =   1680
      TabIndex        =   14
      Top             =   6600
      Width           =   1215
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
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   2970
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   29
      Top             =   6060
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
      TabIndex        =   9
      Top             =   3480
      Width           =   1065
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
      Left            =   210
      TabIndex        =   17
      Top             =   3480
      Width           =   1065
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
      ItemData        =   "frmEmpLunDinEntry.frx":000C
      Left            =   210
      List            =   "frmEmpLunDinEntry.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   28
      Top             =   3900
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
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   3030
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
      TabIndex        =   6
      Top             =   2250
      Width           =   4065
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
      TabIndex        =   5
      Top             =   1860
      Width           =   4065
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
      TabIndex        =   7
      Top             =   2640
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
      TabIndex        =   4
      Top             =   1470
      Width           =   1815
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
      Left            =   360
      TabIndex        =   12
      Top             =   6600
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
      Left            =   4320
      TabIndex        =   13
      Top             =   6600
      Width           =   1215
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Daily Lunch / Dinner Entry"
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
      Left            =   150
      TabIndex        =   36
      Top             =   120
      Width           =   4005
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   735
      Index           =   1
      Left            =   0
      TabIndex        =   35
      Top             =   6480
      Width           =   7455
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   735
      Index           =   0
      Left            =   0
      TabIndex        =   34
      Top             =   0
      Width           =   7455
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
      Left            =   2340
      TabIndex        =   30
      Top             =   6090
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
      TabIndex        =   27
      Top             =   2250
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
      TabIndex        =   26
      Top             =   2250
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
      TabIndex        =   25
      Top             =   1860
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
      TabIndex        =   24
      Top             =   1860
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
      TabIndex        =   23
      Top             =   3030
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
      TabIndex        =   22
      Top             =   3030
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
      TabIndex        =   21
      Top             =   2640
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
      TabIndex        =   20
      Top             =   2640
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
      TabIndex        =   19
      Top             =   1470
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
      TabIndex        =   18
      Top             =   1470
      Width           =   765
   End
End
Attribute VB_Name = "frmEmpLunDinEntry"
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
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
  cboToCode.Clear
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
    If Len(cboEmpCode) = 0 Or Len(cboToCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='" & FrameCategory.Tag & "') AND (MLeave=0) AND (MLeft=0)) GROUP BY EmployeeCode" _
        & " HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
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
Private Sub cmdAddEmp_Click()

If Len(txtDate) = 0 Then
  MsgBox "Enter Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If Len(cboSubDept) = 0 Then
  MsgBox "Select Sub Dept.", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

Screen.MousePointer = vbHourglass
Set r = New ADODB.Recordset
'If optWorker.Value = True Then
  StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
            & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
            & " AND (Employee_Information.MLeave = 0) AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
            & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
'ElseIf optStaff.Value = True Then
'  StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'            & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'            & " AND (Employee_Information.MLeave = 0) AND (Employee_Information.WStatus='W') AND (Left(Employee_Information.EmployeeCode,3)='STF') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'            & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
'ElseIf optJrMgt.Value = True Then
'  StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'            & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'            & " AND (Employee_Information.MLeave = 0) AND (Employee_Information.WStatus='J') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'            & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
'ElseIf optSrMgt.Value = True Then
'  StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'            & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'            & " AND (Employee_Information.MLeave = 0) AND (Employee_Information.WStatus='S') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'            & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
'End If
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    lstEmpCode.AddItem r![empcode]
    txtTotal.Text = CStr(lstEmpCode.ListCount)
    r.MoveNext
  Loop
End If
r.Close
Set r = Nothing
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdDelete_Click()

Dim strYear As String, strMonth As String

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
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

strYear = Format(CDate(txtDate.Text), "YYYY")
strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))

Call Validity(txtDate, True)
If VAREXIT = 1 Then Exit Sub
    
If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

Set r = New ADODB.Recordset
If optSrMgt.Value = False Then
  StrRecord = "SELECT DeptName,SubDeptName FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
    Exit Sub
  End If
  r.Close
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 1
MainConn.BeginTrans

lstEmpCode.ListIndex = -1
For intI = 1 To lstEmpCode.ListCount
  lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET DinnerAllow=0 WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
  
  MainComm.CommandText = "SET NOCOUNT ON Insert Into Emp_Daily_LunchDinner_DelEdit Select ComID,DailyDate,EmpCode,LunchAllow,DinnerAllow," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() FROM Emp_Daily_LunchDinner WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
  
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_LunchDinner WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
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
txtLunch.Text = "0.00"
txtDinner.Text = "0.00"
cboEmpCode.ListIndex = -1
cboToCode.ListIndex = -1
cboEmpCode.SetFocus
Screen.MousePointer = vbDefault
MsgBox "Successfully Deleted", vbInformation, cnstMsgQ
Set r = Nothing
End Sub
Private Sub cmdPreview_Click()

Dim strDate As String

If Len(txtDate) = 0 Then
  MsgBox "Enter Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If Len(cboSubDept) = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

strDate = Format(txtDate.Text, cnstDtFrmtQ)

On Error GoTo ErrorHandler
'Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register;"
MainComm.Execute

'If optWorker.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(FrDate,EmpCode,ELDays,CLDays,EmpName,JoinDate,DeptName,SubDept,EmpDesig)SELECT Emp_Daily_LunchDinner.DailyDate,Emp_Daily_LunchDinner.EmpCode,Emp_Daily_LunchDinner.LunchAllow," _
        & " Emp_Daily_LunchDinner.DinnerAllow,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.[Section],Employee_Information.Designation FROM Emp_Daily_LunchDinner INNER JOIN Employee_Information" _
        & " ON Emp_Daily_LunchDinner.ComID = Employee_Information.ComID AND Emp_Daily_LunchDinner.EmpCode = Employee_Information.EmployeeCode WHERE (Emp_Daily_LunchDinner.DailyDate = '" & strDate & "') AND (Emp_Daily_LunchDinner.ComID = " & CompanyID & ")" _
        & " AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.[Section] = '" & cboSubDept.Text & "') AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "') AND (Employee_Information.MLeft = 0) AND (Employee_Information.MLeave = 0);"
'ElseIf optStaff.Value = True Then
'  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(FrDate,EmpCode,ELDays,CLDays,EmpName,JoinDate,DeptName,SubDept,EmpDesig)SELECT Emp_Daily_LunchDinner.DailyDate,Emp_Daily_LunchDinner.EmpCode,Emp_Daily_LunchDinner.LunchAllow," _
'        & " Emp_Daily_LunchDinner.DinnerAllow,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.[Section],Employee_Information.Designation FROM Emp_Daily_LunchDinner INNER JOIN Employee_Information" _
'        & " ON Emp_Daily_LunchDinner.ComID = Employee_Information.ComID AND Emp_Daily_LunchDinner.EmpCode = Employee_Information.EmployeeCode WHERE (Emp_Daily_LunchDinner.DailyDate = '" & strDate & "') AND (Emp_Daily_LunchDinner.ComID = " & CompanyID & ")" _
'        & " AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.[Section] = '" & cboSubDept.Text & "') AND (Employee_Information.WStatus = 'W') AND (Employee_Information.MLeft = 0) AND (Employee_Information.MLeave = 0);"
'ElseIf optJrMgt.Value = True Then
'  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(FrDate,EmpCode,ELDays,CLDays,EmpName,JoinDate,DeptName,SubDept,EmpDesig)SELECT Emp_Daily_LunchDinner.DailyDate,Emp_Daily_LunchDinner.EmpCode,Emp_Daily_LunchDinner.LunchAllow," _
'        & " Emp_Daily_LunchDinner.DinnerAllow,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.[Section],Employee_Information.Designation FROM Emp_Daily_LunchDinner INNER JOIN Employee_Information" _
'        & " ON Emp_Daily_LunchDinner.ComID = Employee_Information.ComID AND Emp_Daily_LunchDinner.EmpCode = Employee_Information.EmployeeCode WHERE (Emp_Daily_LunchDinner.DailyDate = '" & strDate & "') AND (Emp_Daily_LunchDinner.ComID = " & CompanyID & ")" _
'        & " AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.[Section] = '" & cboSubDept.Text & "') AND (Employee_Information.WStatus = 'J') AND (Employee_Information.MLeft = 0) AND (Employee_Information.MLeave = 0);"
'ElseIf optSrMgt.Value = True Then
'  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(FrDate,EmpCode,ELDays,CLDays,EmpName,JoinDate,DeptName,SubDept,EmpDesig)SELECT Emp_Daily_LunchDinner.DailyDate,Emp_Daily_LunchDinner.EmpCode,Emp_Daily_LunchDinner.LunchAllow," _
'        & " Emp_Daily_LunchDinner.DinnerAllow,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.[Section],Employee_Information.Designation FROM Emp_Daily_LunchDinner INNER JOIN Employee_Information" _
'        & " ON Emp_Daily_LunchDinner.ComID = Employee_Information.ComID AND Emp_Daily_LunchDinner.EmpCode = Employee_Information.EmployeeCode WHERE (Emp_Daily_LunchDinner.DailyDate = '" & strDate & "') AND (Emp_Daily_LunchDinner.ComID = " & CompanyID & ")" _
'        & " AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.[Section] = '" & cboSubDept.Text & "') AND (Employee_Information.WStatus = 'S') AND (Employee_Information.MLeft = 0) AND (Employee_Information.MLeave = 0);"
'End If
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET SLDays=([ELDays]+[CLDays]),ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "',SubHeader = '" & UCase("Date : " & txtDate.Text) & "';"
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
    
     Set Report = Appl.OpenReport(ReportPath & "emp dinner allow.rpt")
    
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'CrystalReport1.ReportFileName = ReportPath + "emp dinner allow.rpt"
'CrystalReport1.PrintReport
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdRemoveAll_Click()
  lstEmpCode.Clear
  txtTotal.Text = ""
End Sub
Private Sub cmdSave_Click()

Dim strYear As String, strMonth As String, curTrAllow As Currency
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
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

strYear = Format(CDate(txtDate.Text), "YYYY")
strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
Call Validity(txtDate, True)
If VAREXIT = 1 Then Exit Sub
If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

Set r = New ADODB.Recordset
If optSrMgt.Value = False Then
  StrRecord = "SELECT DeptName,SubDeptName FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
    Exit Sub
  End If
  r.Close
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 2
MainConn.BeginTrans

lstEmpCode.ListIndex = -1
For intI = 1 To lstEmpCode.ListCount
  lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET DinnerAllow=" & CInt(txtDinner.Text) + CInt(txtLunch.Text) & " WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance_Manual SET DinnerAllow=" & CInt(txtDinner.Text) + CInt(txtLunch.Text) & " WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
  
  MainComm.CommandText = "SET NOCOUNT ON Insert Into Emp_Daily_LunchDinner_DelEdit Select ComID,DailyDate,EmpCode,LunchAllow,DinnerAllow," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() FROM Emp_Daily_LunchDinner WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
  
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_LunchDinner WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Daily_LunchDinner(ComID,DailyDate,EmpCode,LunchAllow,DinnerAllow,DeleteRow,UserId,IDNo,EntryDate,EntryTime)" _
        & " VALUES(" & CompanyID & ",'" & Format(txtDate.Text, cnstDtFrmtQ) & "','" & lstEmpCode.Text & "'," & CInt(txtLunch.Text) & "," & CInt(txtDinner.Text) & "," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
  MainComm.Execute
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
txtLunch.Text = "0.00"
txtDinner.Text = "0.00"
cboEmpCode.ListIndex = -1
cboToCode.ListIndex = -1
cboEmpCode.SetFocus
Screen.MousePointer = vbDefault
MsgBox "Successfully Updated", vbInformation, cnstMsgQ
Set r = Nothing
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Daily Dinner/Lunch Entry"
  
  ''''--------------------
  
'  Set r = New ADODB.Recordset
'StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
'r.Open StrRecord, MainConn, adOpenStatic
'If r![Editstatus] = 1 Then
'  cmdSave.Enabled = True
'  Else
'     cmdSave.Enabled = False
'  End If
'  If r![DelStatus] = 1 Then
'  cmdDelete.Enabled = True
'  Else
'     cmdDelete.Enabled = False
'  End If
'  r.Close

''''''-----------------


  DeptName cboDept
  ' prcConReport CrystalReport1
  
  Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SREditIO,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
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
    If r![SREditIO] = 1 Then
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
'        ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'  End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpLunDinEntry = Nothing
End Sub
Private Sub lstEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode <> vbKeyDelete Then Exit Sub
  If lstEmpCode.ListIndex >= 0 Then
    lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
    txtTotal.Text = CStr(lstEmpCode.ListCount)
  End If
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
Private Sub txtDinner_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtDinner_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then txtLunch.SetFocus
End Sub
Private Sub txtDinner_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtDinner_LostFocus()
  If Len(txtDinner) = 0 Then Exit Sub
  txtDinner.Text = Format(txtDinner.Text, "##,##0.00")
End Sub
Private Sub txtLunch_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtLunch_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then cmdSave.SetFocus
End Sub
Private Sub txtLunch_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtLunch_LostFocus()
  If Len(txtLunch) = 0 Then Exit Sub
  txtLunch.Text = Format(txtLunch.Text, "##,##0.00")
End Sub
