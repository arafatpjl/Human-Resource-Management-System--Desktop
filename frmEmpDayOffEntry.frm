VERSION 5.00
Begin VB.Form frmEmpDayOffEntry 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7306
   ClientLeft      =   6981
   ClientTop       =   2119
   ClientWidth     =   5720
   ControlBox      =   0   'False
   Icon            =   "frmEmpDayOffEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7306
   ScaleWidth      =   5720
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox lstEmpDate 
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
      ItemData        =   "frmEmpDayOffEntry.frx":000C
      Left            =   2964
      List            =   "frmEmpDayOffEntry.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   40
      Top             =   4108
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.Frame Frame1 
      Caption         =   "     Set Default"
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
      Height          =   675
      Left            =   3780
      TabIndex        =   37
      Tag             =   "W"
      Top             =   1380
      Width           =   1725
      Begin VB.ComboBox cboDay 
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
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   39
         Top             =   270
         Width           =   1485
      End
      Begin VB.CheckBox chkDay 
         Height          =   195
         Left            =   120
         TabIndex        =   38
         Top             =   30
         Width           =   195
      End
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
      Left            =   840
      TabIndex        =   11
      Top             =   6780
      Width           =   1215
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
      Left            =   1380
      TabIndex        =   7
      Top             =   3720
      Width           =   1515
   End
   Begin VB.Frame FrameCategory 
      Caption         =   " Employee Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   240
      TabIndex        =   30
      Tag             =   "W"
      Top             =   720
      Width           =   5265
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
         Left            =   1590
         TabIndex        =   13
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
         Left            =   3840
         TabIndex        =   15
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
         Left            =   2610
         TabIndex        =   14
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
         Left            =   240
         TabIndex        =   12
         Tag             =   "W"
         Top             =   240
         Value           =   -1  'True
         Width           =   1125
      End
   End
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
      Caption         =   "&Z"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   -870
      TabIndex        =   29
      Top             =   4800
      Width           =   345
   End
   Begin VB.TextBox txtDayOff 
      Alignment       =   2  'Center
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
      Left            =   1770
      TabIndex        =   1
      Top             =   1755
      Width           =   1845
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
      Left            =   870
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   27
      TabStop         =   0   'False
      Top             =   6270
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
      Left            =   2970
      TabIndex        =   6
      Top             =   3720
      Width           =   1125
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
      Left            =   240
      TabIndex        =   8
      Top             =   3720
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
      ItemData        =   "frmEmpDayOffEntry.frx":0010
      Left            =   240
      List            =   "frmEmpDayOffEntry.frx":0012
      Sorted          =   -1  'True
      TabIndex        =   26
      Top             =   4110
      Width           =   5265
   End
   Begin VB.ComboBox cboToCode 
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
      Left            =   1770
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   3300
      Width           =   2295
   End
   Begin VB.ComboBox cboSubDept 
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
      Left            =   1770
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2535
      Width           =   3735
   End
   Begin VB.ComboBox cboDept 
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
      Left            =   1770
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2145
      Width           =   3735
   End
   Begin VB.ComboBox cboEmpCode 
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
      Left            =   1770
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2910
      Width           =   2295
   End
   Begin VB.TextBox txtDate 
      Alignment       =   2  'Center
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
      Left            =   1770
      TabIndex        =   0
      Top             =   1380
      Width           =   1845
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
      Left            =   3870
      TabIndex        =   9
      Top             =   6780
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
      Left            =   2340
      TabIndex        =   10
      Top             =   6780
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Day Off Date"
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
      Left            =   240
      TabIndex        =   36
      Top             =   1755
      Width           =   1155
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
      Left            =   1500
      TabIndex        =   35
      Top             =   1755
      Width           =   255
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Employee Day Off Entry"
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
      Height          =   420
      Left            =   105
      TabIndex        =   34
      Top             =   90
      Width           =   5520
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   645
      Index           =   2
      Left            =   0
      TabIndex        =   33
      Top             =   0
      Width           =   5775
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   675
      Index           =   1
      Left            =   -90
      TabIndex        =   32
      Top             =   6630
      Width           =   5865
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Height          =   195
      Index           =   0
      Left            =   0
      TabIndex        =   31
      Top             =   0
      Width           =   45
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
      Left            =   240
      TabIndex        =   28
      Top             =   6300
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
      Left            =   1500
      TabIndex        =   25
      Top             =   2535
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
      Left            =   240
      TabIndex        =   24
      Top             =   2535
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
      Left            =   240
      TabIndex        =   23
      Top             =   2145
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
      Left            =   1500
      TabIndex        =   22
      Top             =   2145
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
      Left            =   750
      TabIndex        =   21
      Top             =   3300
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
      Left            =   1500
      TabIndex        =   20
      Top             =   3300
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
      Left            =   240
      TabIndex        =   19
      Top             =   2910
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
      Left            =   1500
      TabIndex        =   18
      Top             =   2910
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
      Left            =   1500
      TabIndex        =   17
      Top             =   1380
      Width           =   255
   End
   Begin VB.Label Label2 
      Caption         =   "Replace of WH"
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
      Left            =   240
      TabIndex        =   16
      Top             =   1380
      Width           =   1245
   End
End
Attribute VB_Name = "frmEmpDayOffEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
  cboEmpCode.Clear
  cboToCode.Clear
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
Private Sub cmdAddEmp_Click()
    If Len(txtDate) = 0 Then
      MsgBox "Enter Date of Weekly Holiday", vbInformation, cnstMsgInfo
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
    StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
              & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
              & " AND (Employee_Information.MLeave = 0) AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
              & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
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
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdDelete_Click()
  
Dim strDateWH As String, strMonth As String, strYear As String, strEmpDate() As String

If chkDay.Value = 1 Then
  If Len(cboDay) = 0 Then
    MsgBox "Select Default Day Off Name", vbInformation, cnstMsgInfo
    cboDay.SetFocus
    Exit Sub
  End If
Else
  If Len(txtDate) = 0 Then
    MsgBox "Enter Date of Weekly Holiday", vbInformation, cnstMsgInfo
    txtDate.SetFocus
    Exit Sub
  End If
End If

If lstEmpCode.ListCount = 0 Then
  MsgBox "Empty Employee List", vbInformation, cnstMsgInfo
  Exit Sub
End If

Call Validity(txtDate, True)
If VAREXIT = 1 Then Exit Sub

If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

Set r = New ADODB.Recordset
Screen.MousePointer = vbHourglass

If chkDay.Value = 0 Then
  strDateWH = Format(txtDate.Text, cnstDtFrmtQ)
  strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
  strYear = Format(CDate(txtDate.Text), "YYYY")
  
  lstEmpCode.ListIndex = -1
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "')" _
              & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & lstEmpCode.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      MsgBox "Employee Code No. '" & lstEmpCode.Text & "'" & vbCrLf & "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    r.Close
  Next intI
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

If chkDay.Value = 1 Then
  lstEmpCode.ListIndex = -1
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Default_Day_Off WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
  Next intI
Else
  lstEmpCode.ListIndex = -1
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    StrRecord = "SELECT DateOff FROM Emp_Day_Off_Entry WHERE ((EmpCode = '" & lstEmpCode.Text & "') AND (DateWH = '" & strDateWH & "') AND (ComID=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount > 0 Then
      lstEmpDate.AddItem lstEmpCode.Text & ":" & Format(r![DateOff], cnstDtFrmtI)
      MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Day_Off_Entry WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DateWH = '" & strDateWH & "') AND (ComID=" & CompanyID & "));"
      MainComm.Execute
    End If
    r.Close
  Next intI
End If

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

On Error Resume Next
lstEmpDate.ListIndex = -1
For intI = 1 To lstEmpDate.ListCount
  lstEmpDate.ListIndex = lstEmpDate.ListIndex + 1
  strEmpDate = Split(lstEmpDate.Text, ":")
  ''MsgBox strEmpDate(0) & "-" & strEmpDate(1), vbInformation, cnstMsgQ
  MainComm.CommandText = "SET NOCOUNT ON Exec prcAttend_Update_Day_Off " & CompanyID & ",'" & strEmpDate(0) & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE();"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON Exec prcAttend_Update_Day_Off " & CompanyID & ",'" & strEmpDate(0) & "','" & Format(strEmpDate(1), cnstDtFrmtI) & "','" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE();"
  MainComm.Execute
Next intI

Screen.MousePointer = vbDefault
Set r = Nothing

MsgBox "Successfully Deleted", vbInformation, cnstMsgQ

cboEmpCode.ListIndex = -1
cboToCode.ListIndex = -1
lstEmpCode.Clear
lstEmpDate.Clear
txtTotal.Text = ""
chkDay.Value = 0
cboDay.ListIndex = -1
End Sub
Private Sub cmdRemoveAll_Click()
  lstEmpCode.Clear
  txtTotal.Text = ""
End Sub
Private Sub cmdSave_Click()
  
Dim strDateWH As String, strDateOff As String, strMonth As String, strYear As String

If chkDay.Value = 1 Then
  If Len(cboDay) = 0 Then
    MsgBox "Select Default Day Off Name", vbInformation, cnstMsgInfo
    cboDay.SetFocus
    Exit Sub
  End If

Else
  If Len(txtDate) = 0 Then
    MsgBox "Enter Date of Weekly Holiday", vbInformation, cnstMsgInfo
    txtDate.SetFocus
    Exit Sub
  End If
  If Len(txtDayOff) = 0 Then
    MsgBox "Enter Day Off Date", vbInformation, cnstMsgInfo
    txtDayOff.SetFocus
    Exit Sub
  End If
  ''If Month(CDate(txtDate.Text)) <> Month(CDate(txtDayOff.Text)) Then
  If DateDiff("d", CDate(txtDate.Text), CDate(txtDayOff.Text)) > 30 Then
    MsgBox "Both Date must be Between 30 Days", vbInformation, cnstMsgInfo
    Exit Sub
  End If
End If

If lstEmpCode.ListCount = 0 Then
  MsgBox "Empty Employee List", vbInformation, cnstMsgInfo
  Exit Sub
End If

Call Validity(txtDate, True)
If VAREXIT = 1 Then Exit Sub

Set r = New ADODB.Recordset

If chkDay.Value = 0 Then
  strDateWH = Format(txtDate.Text, cnstDtFrmtQ)
  StrRecord = "SELECT prDate FROM Daily_Process_Status WHERE prDate = '" & strDateWH & "' AND ComID = " & CompanyID & " AND (Status = 'W' OR Status = 'G' OR Status = 'S');"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.RecordCount = 0 Then
    MsgBox "Invalid Weekly Holiday", vbCritical, cnstMsgInfo
    txtDate.SetFocus
    Exit Sub
  End If
  r.Close
End If
    
If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

Screen.MousePointer = vbHourglass

If chkDay.Value = 0 Then
  strDateOff = Format(txtDayOff.Text, cnstDtFrmtQ)
  strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
  strYear = Format(CDate(txtDate.Text), "YYYY")

  lstEmpCode.ListIndex = -1
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    
    StrRecord = "SELECT EmpCode FROM Emp_Daily_Attendance WHERE (EmpCode = '" & lstEmpCode.Text & "') AND (DailyDate = '" & strDateOff & "') AND (ComID = " & CompanyID & ");"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      MsgBox "Employee Code No. '" & lstEmpCode.Text & "'" & vbCrLf & "In/Out Time found in Daily Attendance (Date: " & strDateOff & ")", vbCritical, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    r.Close
    
    StrRecord = "SELECT FrDate,ToDate,LType FROM Emp_Leave_Entry WHERE EmpCode = '" & lstEmpCode.Text & "' AND ('" & strDateOff & "' BETWEEN FrDate AND ToDate OR '" & strDateWH & "' BETWEEN FrDate AND ToDate);"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      MsgBox "Employee Code No. '" & lstEmpCode.Text & "'" & vbCrLf & r![LType] & "Leave already adjusted (Date from " & Format(r![FrDate], cnstDtFrmtI) & " to " & Format(r![ToDate], cnstDtFrmtI) & ")", vbCritical, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    r.Close
    
    StrRecord = "SELECT DateWH FROM Emp_Day_Off_Entry WHERE ((EmpCode = '" & lstEmpCode.Text & "') AND (DateOff = '" & strDateOff & "') AND (ComID=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      MsgBox "Employee Code No. '" & lstEmpCode.Text & "'" & vbCrLf & "Day Off already found in Replacement (Date: " & Format(r![DateWH], cnstDtFrmtI) & ")", vbCritical, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    r.Close
    
    StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "')" _
              & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & lstEmpCode.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      MsgBox "Employee Code No. '" & lstEmpCode.Text & "'" & vbCrLf & "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    r.Close
  Next intI
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 0

MainConn.BeginTrans

lstEmpCode.ListIndex = -1

If chkDay.Value = 1 Then
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Default_Day_Off WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Default_Day_Off(ComID,EmpCode,DayOff,UserName,UserPass,ComputerName,EntryDate,EntryTime)VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & cboDay.Text & "','" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
    MainComm.Execute
  Next intI

Else
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Day_Off_Entry WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DateWH = '" & strDateWH & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Day_Off_Entry(ComID,EmpCode,DateWH,DateOff,Status,UserName,UserPass,ComputerName,EntryDate,EntryTime)VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & strDateWH & "','" & strDateOff & "','O','" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
    MainComm.Execute
  Next intI
End If
  
MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

On Error Resume Next
If chkDay.Value = 0 Then
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    MainComm.CommandText = "SET NOCOUNT ON Exec prcAttend_Update_Day_Off " & CompanyID & ",'" & lstEmpCode.Text & "','" & txtDate.Text & "','" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "','" & Date & "';"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON Exec prcAttend_Update_Day_Off " & CompanyID & ",'" & lstEmpCode.Text & "','" & txtDayOff.Text & "','" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "','" & Date & "';"
    MainComm.Execute
  Next intI
End If

Screen.MousePointer = vbDefault
Set r = Nothing
  
MsgBox "Successfully Updated", vbInformation, cnstMsgQ

cboEmpCode.ListIndex = -1
cboToCode.ListIndex = -1
lstEmpCode.Clear
txtTotal.Text = ""
chkDay.Value = 0
cboDay.ListIndex = -1
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Employee Day Off Entry"
  
  DeptName cboDept
  Set r = New ADODB.Recordset
  StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    If r![Worker] = 1 Then optWorker.Enabled = True Else optWorker.Enabled = False
    If r![JRmgt] = 1 Then optJrMgt.Enabled = True Else optJrMgt.Enabled = False
    If r![SRmgt] = 1 Then optSrMgt.Enabled = True Else optSrMgt.Enabled = False
    If r![Staff] = 1 Then optStaff.Enabled = True Else optStaff.Enabled = False
  End If
  r.Close

  r.Open "SELECT DATENAME(DW,prDate) AS OffDay FROM Daily_Process_Status WHERE prDate BETWEEN '07-MAR-2015' AND '12-MAR-2015'", MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      cboDay.AddItem r![OffDay]
      r.MoveNext
    Loop
  End If
  r.Close
  Set r = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpDayOffEntry = Nothing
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
  lstEmpCode.Clear
  txtTotal.Text = ""
End Sub
Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub optSrMgt_Click()
  FrameCategory.Tag = "S"
  lstEmpCode.Clear
  txtTotal.Text = ""
End Sub
Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub optStaff_Click()
  FrameCategory.Tag = "F"
  lstEmpCode.Clear
  txtTotal.Text = ""
End Sub
Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub optWorker_Click()
  FrameCategory.Tag = "W"
  lstEmpCode.Clear
  txtTotal.Text = ""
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
Private Sub txtDate_LostFocus()
  If Len(txtDate) = 0 Then Exit Sub
  txtDate.Text = FormatDate(txtDate)
End Sub
Private Sub txtDayOff_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtDayOff_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtDayOff_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtDayOff_LostFocus()
  If Len(txtDayOff) = 0 Then Exit Sub
  txtDayOff.Text = FormatDate(txtDayOff)
End Sub
