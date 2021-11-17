VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmRptEmpJobCardC 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6669
   ClientLeft      =   2964
   ClientTop       =   2509
   ClientWidth     =   5499
   ControlBox      =   0   'False
   Icon            =   "frmRptEmpJobCardC.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6669
   ScaleWidth      =   5499
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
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
      Left            =   -420
      TabIndex        =   34
      Top             =   2790
      Width           =   315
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
      Height          =   765
      Left            =   4140
      TabIndex        =   33
      Top             =   3030
      Width           =   1305
   End
   Begin VB.CheckBox chkPrev 
      Caption         =   "Previous Job Card"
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
      Height          =   375
      Left            =   4140
      TabIndex        =   32
      Top             =   3870
      Width           =   1065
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
      Left            =   120
      TabIndex        =   31
      Tag             =   "W"
      Top             =   1080
      Width           =   5055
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
         Left            =   1770
         TabIndex        =   1
         Top             =   240
         Width           =   885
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
         Left            =   3930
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
         Left            =   2790
         TabIndex        =   2
         Top             =   240
         Width           =   1035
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
         Left            =   540
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.CheckBox chk30Days 
      Caption         =   "Calculate  30 days Pay"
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
      Height          =   375
      Left            =   4140
      TabIndex        =   30
      Top             =   4410
      Visible         =   0   'False
      Width           =   1185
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
      Left            =   3600
      TabIndex        =   29
      Top             =   6000
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtFrDate 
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
      Left            =   210
      TabIndex        =   28
      Top             =   6060
      Visible         =   0   'False
      Width           =   1695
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
      TabIndex        =   8
      Top             =   3000
      Width           =   2415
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
      TabIndex        =   9
      Top             =   3420
      Width           =   2415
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
      Height          =   1664
      ItemData        =   "frmRptEmpJobCardC.frx":000C
      Left            =   210
      List            =   "frmRptEmpJobCardC.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   22
      Top             =   4260
      Width           =   3795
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
      TabIndex        =   14
      Top             =   3870
      Width           =   1095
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
      Left            =   1560
      TabIndex        =   13
      Top             =   3870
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
      Left            =   2820
      TabIndex        =   10
      Top             =   3870
      Width           =   1185
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Left            =   2970
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   21
      Top             =   6030
      Width           =   1035
   End
   Begin VB.ComboBox cboMonth 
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
      Left            =   2520
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1740
      Width           =   2655
   End
   Begin VB.TextBox txtYear 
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
      MaxLength       =   4
      TabIndex        =   4
      Top             =   1740
      Width           =   885
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Pre&view"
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
      Left            =   4140
      TabIndex        =   11
      Top             =   5040
      Width           =   1095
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
      Left            =   4140
      TabIndex        =   12
      Top             =   5490
      Width           =   1095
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
      TabIndex        =   6
      Top             =   2160
      Width           =   3615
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
      TabIndex        =   7
      Top             =   2580
      Width           =   3615
   End
   Begin MSComctlLib.ProgressBar ProgBar 
      Align           =   2  'Align Bottom
      Height          =   286
      Left            =   0
      TabIndex        =   38
      Top             =   6383
      Visible         =   0   'False
      Width           =   5499
      _ExtentX        =   9705
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Employee Job Card"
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
      Height          =   495
      Left            =   240
      TabIndex        =   37
      Top             =   240
      Width           =   4215
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   36
      Top             =   6480
      Width           =   6855
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   35
      Top             =   0
      Width           =   6375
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
      TabIndex        =   27
      Top             =   3000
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
      TabIndex        =   26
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
      Index           =   2
      Left            =   1350
      TabIndex        =   25
      Top             =   3420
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
      TabIndex        =   24
      Top             =   3420
      Width           =   435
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
      TabIndex        =   23
      Top             =   6060
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Month Name"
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
      TabIndex        =   20
      Top             =   1740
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
      Index           =   5
      Left            =   1350
      TabIndex        =   19
      Top             =   1740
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
      Index           =   1
      Left            =   1350
      TabIndex        =   18
      Top             =   2160
      Width           =   255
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
      TabIndex        =   16
      Top             =   2580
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
      Index           =   0
      Left            =   1350
      TabIndex        =   15
      Top             =   2580
      Width           =   255
   End
End
Attribute VB_Name = "frmRptEmpJobCardC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboEmpCode_Click()
    If Len(cboEmpCode) = 0 Then Exit Sub
    cboToCode.Text = cboEmpCode.Text
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboMonth_Click()
    cboMonth.Tag = ""
    If Len(cboMonth) = 0 Then Exit Sub
    cboMonth.Tag = cboMonth.ItemData(cboMonth.ListIndex)
    'cboMonth.Tag = FindMonthSLNo(cboMonth.Text)
    If Len(cboMonth.Tag) = 1 Then cboMonth.Tag = "0" + cboMonth.Tag
End Sub

Private Sub cboMonth_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_Click()
    cboEmpCode.Clear
    cboToCode.Clear

    If Len(cboSubDept) = 0 Then Exit Sub
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
        If chkLeft.Value = 1 Then
            StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "') AND ((MLeave = 1) or (MLeft = 1)) AND (WStatus = '" & FrameCategory.Tag & "'));"
        Else
            StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "')  AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
        End If
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboEmpCode.AddItem r![EmployeeCode]
            cboToCode.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
        End If
        r.Close
    Set r = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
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
    
    '=== Don't Delete (Find Emp Code by searching Emp Name) ==='
    'StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
          & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='W') AND (Left([Name]," & Len(txtYear.Text) & ")='" & txtYear.Text & "'));"
    'StrRecord = "SELECT EmpCode AS EmployeeCode FROM Emp_Monthly_AttendN WHERE AttBonus = 'A' AND AttDay < 25 AND dtMonth ='" & cboMonth.Text & "'" _
          & " AND dtYear ='" & txtYear.Text & "' AND ComID = " & CompanyID & ";"
    '=========================================================='
  
    If chkLeft.Value = 1 Then
        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeft=1) AND (WStatus = '" & FrameCategory.Tag & "'))" _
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
    Unload Me
End Sub

Private Sub cmdPrint_Click()
Dim bytMonth As Byte, strDate As String, strJoinDt As String
Dim strDept As String, strSubDept As String, sngAttDay As Single
Dim strEmpSt As String, strDaySt As String * 1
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
    If lstEmpCode.ListCount = 0 Then
        MsgBox "Employee list is empty.", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    bytMonth = 0
    Set r = New ADODB.Recordset
    StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & cboMonth.Text & "' GROUP BY SLNo;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then bytMonth = r![SLNO]
    r.Close

    StrRecord = "SELECT prMonth From Daily_Process_Status Where ((prYear=" & txtYear.Text & ")" _
        & " And (ComID=" & CompanyID & ") And (Status Is Null)) GROUP BY prMonth HAVING prMonth=" & bytMonth & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Daily Process Status is Empty", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    r.Close

    StrRecord = "SELECT Min(prDate) AS FirstDt From Daily_Process_Status GROUP BY prMonth,prYear" _
        & " HAVING ((prMonth=" & bytMonth & ") AND (prYear=" & txtYear.Text & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then txtFrDate.Text = Format(r![FirstDt], cnstDtFrmtI)
    r.Close

    StrRecord = "SELECT Max(prDate) AS LastDt From Daily_Process_Status GROUP BY prMonth,prYear" _
        & " HAVING ((prMonth=" & bytMonth & ") AND (prYear=" & txtYear.Text & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then txtToDate.Text = Format(r![LastDt], cnstDtFrmtI)
    r.Close

    ProgBar.Visible = True
    ProgBar.Min = 0
    ProgBar.Value = 0

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Final;"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub;"
            MainComm.Execute

            strDate = Format(txtFrDate.Text, cnstDtFrmtQ)
            strJoinDt = Format(txtToDate.Text, cnstDtFrmtQ)
            
            If chkPrev.Value = 1 Then strEmpSt = "Back_PacPay.DBO.Emp_Daily_Attend_" & cboMonth.Tag & Right(txtYear.Text, 2)

            lstEmpCode.ListIndex = -1
            If chkPrev.Value = 1 Then
                For intI = 1 To lstEmpCode.ListCount
                    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                    
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow)" _
                        & " SELECT ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow FROM " & strEmpSt & "" _
                        & " WHERE ((ComID=" & CompanyID & ") AND (DailyDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND (EmpCode='" & lstEmpCode.Text & "'));"
                    MainComm.Execute
        
                    '=== For Absent Days (if whole month absent) ==='
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,DayStatus)VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & strDate & "','D');"
                    MainComm.Execute
                Next intI
            Else
                For intI = 1 To lstEmpCode.ListCount
                    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                    
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow)" _
                        & " SELECT ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow FROM Emp_Daily_Attendance" _
                        & " WHERE ((ComID=" & CompanyID & ") AND (DailyDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND (EmpCode='" & lstEmpCode.Text & "'));"
                    MainComm.Execute
    
                    '=== For Absent Days (if whole month absent) ==='
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,DayStatus)VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & strDate & "','D');"
                    MainComm.Execute
                Next intI
            End If
            lstEmpCode.ListIndex = -1

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET TimeIn='00:00',EmpStatus='A' WHERE (ShiftN='Y') AND (TimeIn < '12:00') AND (TimeOut = '00:00');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub WHERE (TimeIn = '00:00') AND (TimeOut = '00:00');"
            MainComm.Execute

            '=== For Hide/NoHide OT (without Extra OT) ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.ValidOT = Temp_Job_Card_Sub.ValidOT+Temp_Job_Card_Sub.RestOT,Temp_Job_Card_Sub.RestOT = 0 FROM Temp_Job_Card_Sub" _
                & " INNER JOIN Daily_Process_Status ON Temp_Job_Card_Sub.DailyDate = Daily_Process_Status.prDate AND Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID WHERE Daily_Process_Status.DayHide = 'N';"
            MainComm.Execute

            '=== Update Absent Days ==='
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Absent_JobCard;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Absent_JobCard(ComID,EmpCode,DailyDate,EmpStatus) SELECT Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate,Daily_Process_Status.Status" _
                & " FROM Temp_Job_Card_Sub INNER JOIN Daily_Process_Status ON Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID GROUP BY Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate," _
                & " Daily_Process_Status.Status HAVING (Daily_Process_Status.prDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND ((Daily_Process_Status.Status='W') OR (Daily_Process_Status.Status='G'));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Absent_JobCard(ComID,EmpCode,DailyDate,EmpStatus) SELECT Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate,'A' AS EmpStatus" _
                & " FROM Temp_Job_Card_Sub INNER JOIN Daily_Process_Status ON Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID GROUP BY Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate," _
                & " Daily_Process_Status.Status HAVING (Daily_Process_Status.prDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND (Daily_Process_Status.Status<>'W') AND (Daily_Process_Status.Status<>'G');"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub WHERE DayStatus = 'D';"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Absent_JobCard FROM Temp_Absent_JobCard INNER JOIN Temp_Job_Card_Sub ON Temp_Absent_JobCard.DailyDate = Temp_Job_Card_Sub.DailyDate" _
                & " AND Temp_Absent_JobCard.EmpCode = Temp_Job_Card_Sub.EmpCode AND Temp_Absent_JobCard.ComID = Temp_Job_Card_Sub.ComID;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus) SELECT ComID,EmpCode,DailyDate," _
                & " '00:00' AS TimeIn,'00:00' AS TimeOut,'00:00' AS LateHrs,'00:00' AS DailyHrs,'00:00' AS ValidOT,'00:00' AS RestOT,'00:00' AS ExtraOT,'N' AS TiffAllow,'N' AS ShiftN,'N' as IfFullOT,'N' AS BusAvail,EmpStatus FROM Temp_Absent_JobCard;"
            MainComm.Execute

            '=== Update 'NP' (If JoinDate > ToDate / Between From and ToDate) ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = 'NA' FROM Temp_Job_Card_Sub INNER JOIN Employee_Information ON Temp_Job_Card_Sub.EmpCode = Employee_Information.EmployeeCode" _
                & " AND Temp_Job_Card_Sub.ComID = Employee_Information.ComID WHERE (Employee_Information.JoiningDate > '" & strJoinDt & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = 'NA' FROM Temp_Job_Card_Sub INNER JOIN Employee_Information ON Temp_Job_Card_Sub.EmpCode = Employee_Information.EmployeeCode" _
                & " AND Temp_Job_Card_Sub.ComID = Employee_Information.ComID WHERE (Employee_Information.JoiningDate Between '" & strDate & "' And '" & strJoinDt & "') AND (Temp_Job_Card_Sub.DailyDate < Employee_Information.JoiningDate);"
            MainComm.Execute
            
            '=== Update Default Day Off ==='

            MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.EmpStatus = (CASE WHEN A.TimeIn = '00:00' AND A.TimeOut = '00:00' THEN 'A' WHEN A.DailyHrs >= '06:00' THEN 'P' WHEN A.DailyHrs BETWEEN '04:00' AND '05:59' THEN 'H' ELSE '-' END)," _
                                 & " A.DayStatus = 'R' FROM Temp_Job_Card_Sub A INNER JOIN Emp_Default_Day_Off B ON A.EmpCode = B.EmpCode AND A.ComID = B.ComID WHERE ((A.EmpStatus = 'W') AND (A.DailyDate > '01-MAR-2015'));"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.EmpStatus = 'O',A.DayStatus = 'O' FROM Temp_Job_Card_Sub A INNER JOIN Emp_Default_Day_Off B ON A.EmpCode = B.EmpCode AND A.ComID = B.ComID WHERE (UPPER(CONVERT(VARCHAR(3),DATENAME(DW,A.DailyDate))) = UPPER(CONVERT(VARCHAR(3),B.DayOff)) AND (A.DailyDate > '01-MAR-2015'));"
            MainComm.Execute

            '=== Update Day Off ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = Emp_Day_Off_Entry.Status FROM Emp_Day_Off_Entry WHERE ((Temp_Job_Card_Sub.DailyDate = Emp_Day_Off_Entry.DateOff)" _
                  & " AND (Temp_Job_Card_Sub.EmpCode = Emp_Day_Off_Entry.EmpCode) AND (Temp_Job_Card_Sub.ComID = Emp_Day_Off_Entry.ComID));"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = (CASE WHEN Temp_Job_Card_Sub.TimeIn = '00:00' AND Temp_Job_Card_Sub.TimeOut = '00:00' THEN 'A' WHEN Temp_Job_Card_Sub.DailyHrs >= '06:00' THEN 'P' WHEN Temp_Job_Card_Sub.DailyHrs BETWEEN '04:00' AND '05:59' THEN 'H' ELSE '-' END)," _
                  & " Temp_Job_Card_Sub.DayStatus = 'R' FROM Emp_Day_Off_Entry WHERE ((Temp_Job_Card_Sub.DailyDate = Emp_Day_Off_Entry.DateWH) AND (Temp_Job_Card_Sub.EmpCode = Emp_Day_Off_Entry.EmpCode) AND (Temp_Job_Card_Sub.ComID = Emp_Day_Off_Entry.ComID));"
            MainComm.Execute

            '=== Update Leave Days ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = Emp_Leave_Entry.LType,Temp_Job_Card_Sub.TimeIn='00:00',Temp_Job_Card_Sub.TimeOut='00:00',Temp_Job_Card_Sub.LateHrs='00:00'," _
                & " Temp_Job_Card_Sub.DailyHrs='00:00',Temp_Job_Card_Sub.ValidOT='00:00',Temp_Job_Card_Sub.RestOT='00:00' FROM Emp_Leave_Entry WHERE ((Temp_Job_Card_Sub.DailyDate Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate)" _
                & " AND (Temp_Job_Card_Sub.EmpCode = Emp_Leave_Entry.EmpCode) AND (Temp_Job_Card_Sub.ComID = Emp_Leave_Entry.ComID) AND (Emp_Leave_Entry.LType<>'NW') AND (Emp_Leave_Entry.DayHalf=0) AND (Emp_Leave_Entry.LateAtt=0));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = Emp_Leave_Entry.LType,Temp_Job_Card_Sub.DailyHrs='00:00',Temp_Job_Card_Sub.ValidOT='00:00',Temp_Job_Card_Sub.RestOT='00:00' FROM Emp_Leave_Entry" _
                & " WHERE ((Temp_Job_Card_Sub.DailyDate Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate) AND (Temp_Job_Card_Sub.EmpCode = Emp_Leave_Entry.EmpCode) AND (Temp_Job_Card_Sub.ComID = Emp_Leave_Entry.ComID)" _
                & " AND ((Emp_Leave_Entry.LType='NW') OR (Emp_Leave_Entry.DayHalf=1)));"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.DayStatus = Daily_Process_Status.Status FROM Daily_Process_Status" _
                  & " WHERE Temp_Job_Card_Sub.DailyDate = Daily_Process_Status.prDate AND Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID AND Temp_Job_Card_Sub.DayStatus IS NULL;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET DayStatus = 'R' WHERE DayStatus IS NULL;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.DayHide = Daily_Process_Status.DayHide FROM Daily_Process_Status" _
                  & " INNER JOIN Temp_Job_Card_Sub ON Daily_Process_Status.prDate = Temp_Job_Card_Sub.DailyDate AND Daily_Process_Status.ComID = Temp_Job_Card_Sub.ComID;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET DayHide = 'N' WHERE DayHide IS NULL;"
            MainComm.Execute
            
            '''' Shift Status----------------
            MainComm.CommandText = "SET NOCOUNT ON Update A Set A.ShiftName=B.ShiftID From Temp_Job_Card_Sub A " _
                                & " Inner Join Employee_Information  B On A.EmpCode=B.EmployeeCode;"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON Update A Set A.ShiftName=B.ShiftID From Temp_Job_Card_Sub A " _
                                & " Inner Join Emp_Transfer_Shift B On A.Empcode=B.EmpCode And A.DailyDate=B.DailyDate;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON Update A Set A.ShiftName=B.ShiftName From Temp_Job_Card_Sub A " _
                                & "Inner Join Emp_General_Shift B On A.ShiftName=B.ShiftID;"
            MainComm.Execute
            ''''End ---------------------------

            If boRptBuyer = True Then
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET TimeOut=([TimeOut]-[RestOT]),DailyHrs=([DailyHrs]-[RestOT]) WHERE (RestOT > '00:00') AND (DailyHrs > '08:00');"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET TimeIn='00:00',TimeOut='00:00',LateHrs='00:00',DailyHrs='00:00',ValidOT='00:00',RestOT='00:00',ExtraOT='00:00',TiffAllow='N',ShiftN='N',BusAvail='N' WHERE DayHide = 'Y';" 'WHERE DayStatus = 'G' OR DayStatus = 'W';"
                MainComm.Execute
            End If

            MainComm.CommandText = "UPDATE Temp_Job_Card_Sub SET DailyHrs = DailyHrs - '00:30' WHERE DailyHrs = '12:00';"
            MainComm.Execute
            
            '''=== Save into Temp Final Table ==='
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Final(ComID,EmpCode) SELECT ComID,EmpCode FROM Temp_Job_Card_Sub GROUP BY ComID,EmpCode;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET Temp_Job_Card_Final.EmpName = Employee_Information.Name,Temp_Job_Card_Final.EmpDesig = Employee_Information.Designation," _
                & " Temp_Job_Card_Final.DeptName = Employee_Information.Department,Temp_Job_Card_Final.SubDept = Employee_Information.Section,Temp_Job_Card_Final.JoinDate = Employee_Information.JoiningDate" _
                & " FROM Temp_Job_Card_Final INNER JOIN Employee_Information ON (Temp_Job_Card_Final.EmpCode = Employee_Information.EmployeeCode) AND (Temp_Job_Card_Final.ComID = Employee_Information.ComID);"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.BusAvail = Employee_Information.BusAvail FROM Temp_Job_Card_Sub INNER JOIN Employee_Information ON (Temp_Job_Card_Sub.EmpCode = Employee_Information.EmployeeCode) AND (Temp_Job_Card_Sub.ComID = Employee_Information.ComID);"
            MainComm.Execute
            
            '''=== Update from Salary_And_WagesN ==='
            If Format(CDate(txtToDate.Text), cnstDtFrmtQ) < "01-SEP-2015" Then
              MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET Temp_Job_Card_Final.AttDay = Salary_And_WagesN.AttenDays,Temp_Job_Card_Final.OTHrs = Salary_And_WagesN.OTHours," _
                    & " Temp_Job_Card_Final.FoodDay = Salary_And_WagesN.FoodDays,Temp_Job_Card_Final.WorkDay = 1 FROM Temp_Job_Card_Final INNER JOIN Salary_And_WagesN ON (Temp_Job_Card_Final.EmpCode = Salary_And_WagesN.EmployeeCode)" _
                    & " AND (Temp_Job_Card_Final.ComID = Salary_And_WagesN.ComID) WHERE (((Salary_And_WagesN.Month)='" & cboMonth.Text & "') AND ((Salary_And_WagesN.Year)='" & txtYear.Text & "'));"
            Else
              MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET Temp_Job_Card_Final.AttDay = Salary_And_Wages.AttenDays,Temp_Job_Card_Final.OTHrs = Salary_And_Wages.OTHours," _
                    & " Temp_Job_Card_Final.FoodDay = Salary_And_Wages.FoodDays,Temp_Job_Card_Final.TransDay = Salary_And_Wages.TransDay,Temp_Job_Card_Final.WorkDay = 1 FROM Temp_Job_Card_Final INNER JOIN Salary_And_Wages" _
                    & " ON (Temp_Job_Card_Final.EmpCode = Salary_And_Wages.EmployeeCode) AND (Temp_Job_Card_Final.ComID = Salary_And_Wages.ComID) WHERE (((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & txtYear.Text & "'));"
            End If  '' Temp_Job_Card_Final.EmpEL = 1,
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET Temp_Job_Card_Final.LeaveDay = Emp_Monthly_AttendN.TransDay,Temp_Job_Card_Final.THoliDay = Emp_Monthly_AttendN.GHDay,Temp_Job_Card_Final.AbsDay = Emp_Monthly_AttendN.AbsDay," _
                & " Temp_Job_Card_Final.ExtFDay = Emp_Monthly_AttendN.ExtFDay,Temp_Job_Card_Final.ComAdd = Emp_Monthly_AttendN.AttBonus,Temp_Job_Card_Final.RestOt = Emp_Monthly_AttendN.RestOt,Temp_Job_Card_Final.OtFDay = Emp_Monthly_AttendN.OtFDay," _
                & " Temp_Job_Card_Final.OtExtF = Emp_Monthly_AttendN.OtExtF,Temp_Job_Card_Final.EmpEL = Emp_Monthly_AttendN.EmpEL,Temp_Job_Card_Final.EmpCL = Emp_Monthly_AttendN.EmpCL,Temp_Job_Card_Final.EmpSL = Emp_Monthly_AttendN.EmpSL," _
                & " Temp_Job_Card_Final.EmpML = Emp_Monthly_AttendN.EmpML,Temp_Job_Card_Final.EmpNP = Emp_Monthly_AttendN.EmpNP,Temp_Job_Card_Final.TransAllow = Emp_Monthly_AttendN.TransAllow,Temp_Job_Card_Final.DinnerAllow = Emp_Monthly_AttendN.DinnerAllow" _
                & " FROM Temp_Job_Card_Final INNER JOIN Emp_Monthly_AttendN ON (Temp_Job_Card_Final.EmpCode = Emp_Monthly_AttendN.EmpCode) AND (Temp_Job_Card_Final.ComID = Emp_Monthly_AttendN.ComID)" _
                & " WHERE (((Emp_Monthly_AttendN.dtMonth)='" & cboMonth.Text & "') AND ((Emp_Monthly_AttendN.dtYear)='" & txtYear.Text & "') AND ((Temp_Job_Card_Final.WorkDay)=1));"
            MainComm.Execute
            
            strDaySt = "W"
            'If chk30Days.Value = 1 Then strDaySt = "S"
            If optStaff.Value = True Then strDaySt = "F"
            If optJrMgt.Value = True Then strDaySt = "J"
            If optSrMgt.Value = True Then strDaySt = "A"

            strEmpSt = UCase("For the month of  " & cboMonth.Text & ", " & txtYear.Text)
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET ComName='" & FindCompName(CompanyID) & "',AttBonus='" & strDaySt & "',SubHeader='" & strEmpSt & "';"
            MainComm.Execute
            MainComm.CommandText = "Set Nocount On Update Temp_Job_Card_Final Set Temp_Job_Card_Final.AttOff = '" & "Y" & "',Temp_Job_Card_Final.AttOffDate = Emp_Daily_Off_On.DailyDate" _
                  & " From Temp_Job_Card_Final Inner Join Emp_Daily_Off_On On (Temp_Job_Card_Final.ComID = Emp_Daily_Off_On.ComID And Temp_Job_Card_Final.EmpCode = Emp_Daily_Off_On.EmpCode);"
            MainComm.Execute
            
            MainComm.CommandText = "Set Nocount On Update Temp_Job_Card_Final Set Temp_Job_Card_Final.OtExtF = 0;"
            MainComm.Execute
            ''MainComm.CommandText = "Set Nocount On Update Temp_Job_Card_Final Set Temp_Job_Card_Final.OtExtF = 1 FROM Temp_Job_Card_Final INNER JOIN New_Emp_PF_Member" _
            ''      & " On Temp_Job_Card_Final.ComID = New_Emp_PF_Member.ComID And Temp_Job_Card_Final.EmpCode = New_Emp_PF_Member.EmpCode WHERE New_Emp_PF_Member.ComID = " & CompanyID & " AND New_Emp_PF_Member.PFMember = 1;"
            MainComm.CommandText = "UPDATE A SET A.OtExtF = 1 FROM Temp_Job_Card_Final A INNER JOIN New_Emp_PF_Member B ON A.ComID = B.ComID AND A.EmpCode = B.EmpCode" _
                  & " INNER JOIN Employee_Information C ON A.EmpCode = C.EmployeeCode WHERE B.ComID = " & CompanyID & " AND B.PFMember = 1 AND C.WStatus IN ('W','F');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE dbo.Temp_Job_Card_Sub SET dbo.Temp_Job_Card_Sub.ExtraOT = dbo.Emp_Daily_Attendance.ExtraOT,dbo.Temp_Job_Card_Sub.RestOT = dbo.Emp_Daily_Attendance.RestOT" _
                  & " FROM dbo.Temp_Job_Card_Sub INNER JOIN dbo.Emp_Daily_Attendance ON dbo.Temp_Job_Card_Sub.ComID = dbo.Emp_Daily_Attendance.ComID AND" _
                  & " dbo.Temp_Job_Card_Sub.DailyDate = dbo.Emp_Daily_Attendance.DailyDate And dbo.Temp_Job_Card_Sub.empcode = dbo.Emp_Daily_Attendance.empcode" _
                  & " WHERE(dbo.Emp_Daily_Attendance.IfFullOT = 'Y') AND dbo.Emp_Daily_Attendance.COMID = 7 AND (dbo.Emp_Daily_Attendance.DailyDate = '29-JAN-2011')"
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

''  If chk30Days.Value = 1 Then
''      CrystalReport1.ReportFileName = ReportPath + "Attendance\emp job card staff.rpt"
''  Else
''      CrystalReport1.ReportFileName = ReportPath + "Attendance\emp job card.rpt"
''  End If

'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    
'    With CrystalReport1
''        report.FormulaFields(0).Text = ""
        If boRptBuyer = True Then
        
        Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\emp job card.rpt")
'            .ReportFileName = ReportPath + "Attendance\ORGIN\emp job card.rpt"
'            .PrintFileName = ReportPath + "Attendance\ORGIN\emp job card.rpt"
        Else
''            .ReportFileName = ReportPath + "Attendance\emp job card all.rpt"
''            .PrintFileName = ReportPath + "Attendance\emp job card all.rpt"
        
'========== NEWLY ADDED ON 26-FEB-2014
      If txtYear.Text < 2013 Or (txtYear.Text = 2013 And cboMonth.Text <> "DECEMBER") Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\rptJobCard30Days_Before.rpt")
      ElseIf (txtYear.Text = 2013 And cboMonth.Text = "DECEMBER") Or (txtYear.Text = 2014 And cboMonth.Text = "JANUARY") Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\rptJobCard30Days_DEC13_JAN14.rpt")
      Else
        Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\rptJobCard30Days.rpt")
      End If
        
        
'            .ReportFileName = ReportPath + "Attendance\ORGIN\rptJobCard30Days.rpt"
'            .PrintFileName = ReportPath + "Attendance\ORGIN\rptJobCard30Days.rpt"
        End If
''        report.FormulaFields(0).Text = "Param=" & chkPrev.Value & ""
'        .PrintReport
'''        report.FormulaFields(0).Text = ""
'    End With

'Report.DiscardSavedData
 '   frmMainReport.CRVIEWER.Refresh
 
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
   
    frmMainReport.Show 1
   
    Set r = Nothing

''  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Final;"
''  MainComm.Execute
''  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub;"
''  MainComm.Execute

    ProgBar.Visible = False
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

Private Sub cmdShow_Click()
    optJrMgt.Enabled = True
    optSrMgt.Enabled = True
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Employee Job Card"
    Call DeptName(cboDept)
    Call prcMonthName(cboMonth)
    
    txtYear.Text = PeriodYear
'     Call prcConReport(CrystalReport1)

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
    Set frmRptEmpJobCard = Nothing
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
    chk30Days.Value = 1
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
    chk30Days.Value = 1
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub

Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
    chk30Days.Value = 1
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
    chk30Days.Value = 0
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtYear_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub
