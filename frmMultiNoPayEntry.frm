VERSION 5.00
Begin VB.Form frmMultiNoPayEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8099
   ClientLeft      =   2964
   ClientTop       =   2509
   ClientWidth     =   5707
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   7.47
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMultiNoPayEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8099
   ScaleWidth      =   5707
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboPeriod 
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
      Left            =   1710
      Style           =   2  'Dropdown List
      TabIndex        =   38
      Top             =   2160
      Width           =   1815
   End
   Begin VB.TextBox txtremarks 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   240
      TabIndex        =   36
      Top             =   6600
      Width           =   3735
   End
   Begin VB.CheckBox chkhalfday 
      Caption         =   "Allow Half Day"
      ForeColor       =   &H000000FF&
      Height          =   315
      Left            =   4080
      TabIndex        =   35
      Top             =   4200
      Width           =   1575
   End
   Begin VB.TextBox txtdate 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1710
      TabIndex        =   32
      Top             =   1800
      Width           =   1695
   End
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
      TabIndex        =   27
      Top             =   2790
      Width           =   315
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
      TabIndex        =   26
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
         Left            =   1680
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
         Left            =   2640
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
         Left            =   360
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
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
      Left            =   480
      TabIndex        =   25
      Top             =   7080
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
      TabIndex        =   24
      Top             =   7020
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
      Left            =   1710
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   3360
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
      Left            =   1710
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   3780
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
      Height          =   1300
      ItemData        =   "frmMultiNoPayEntry.frx":000C
      Left            =   210
      List            =   "frmMultiNoPayEntry.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   18
      Top             =   4620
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
      TabIndex        =   12
      Top             =   4230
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
      TabIndex        =   11
      Top             =   4230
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
      TabIndex        =   8
      Top             =   4230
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
      TabIndex        =   17
      Top             =   6030
      Width           =   1035
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Update"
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
      Left            =   2392
      TabIndex        =   9
      Top             =   7320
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
      Left            =   3840
      TabIndex        =   10
      Top             =   7320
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
      Left            =   1710
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2520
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
      Left            =   1710
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2940
      Width           =   3615
   End
   Begin VB.PictureBox ProgBar 
      Align           =   2  'Align Bottom
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   0
      ScaleHeight     =   234
      ScaleWidth      =   5655
      TabIndex        =   31
      Top             =   7815
      Visible         =   0   'False
      Width           =   5707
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
      Left            =   1440
      TabIndex        =   40
      Top             =   2160
      Width           =   255
   End
   Begin VB.Label Label5 
      Caption         =   "Leave Period"
      Height          =   255
      Left            =   210
      TabIndex        =   39
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Label Label4 
      Caption         =   "Remarks"
      Height          =   255
      Left            =   240
      TabIndex        =   37
      Top             =   6240
      Width           =   1455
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
      Left            =   1440
      TabIndex        =   34
      Top             =   1800
      Width           =   255
   End
   Begin VB.Label Label3 
      Caption         =   "Date "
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
      Left            =   210
      TabIndex        =   33
      Top             =   1800
      Width           =   975
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Multiple No Pay Entry"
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
      Height          =   495
      Left            =   240
      TabIndex        =   30
      Top             =   240
      Width           =   4215
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   29
      Top             =   6960
      Width           =   6855
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   28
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
      Left            =   1470
      TabIndex        =   23
      Top             =   3360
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
      TabIndex        =   22
      Top             =   3360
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
      Left            =   1470
      TabIndex        =   21
      Top             =   3780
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
      TabIndex        =   20
      Top             =   3780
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
      TabIndex        =   19
      Top             =   6060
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
      Index           =   1
      Left            =   1470
      TabIndex        =   16
      Top             =   2520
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
      TabIndex        =   15
      Top             =   2520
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
      TabIndex        =   14
      Top             =   2940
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
      Left            =   1470
      TabIndex        =   13
      Top             =   2940
      Width           =   255
   End
End
Attribute VB_Name = "frmMultiNoPayEntry"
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


Private Sub cboSubDept_Click()
    cboEmpCode.Clear
    cboToCode.Clear

    If Len(cboSubDept) = 0 Then Exit Sub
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
  
''    If chkLeft.Value = 1 Then
'        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
'            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeft=1) AND (WStatus = '" & FrameCategory.Tag & "'))" _
'            & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
'    Else
        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0) AND (WStatus = '" & FrameCategory.Tag & "'))" _
            & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
'    End If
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
Dim bytHalfDay As Byte, intSalPerID As Byte
Dim a As String
Dim intI As Integer
a = "NP"
bytHalfDay = 0
    If Len(txtdate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtdate.SetFocus
        Exit Sub
    End If

    If lstEmpCode.ListCount = 0 Then
        MsgBox "Employee list is empty.", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    
    Call Validity(txtdate, True)
    If VAREXIT = 1 Then Exit Sub
    
    On Error GoTo ErrorHandler

    Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
        
        
        If chkhalfday.Value = 1 Then bytHalfDay = 1
        
        Set r = New ADODB.Recordset
        Set R1 = New ADODB.Recordset
        StrRecord = "SELECT SalPerID From new_Sal_Period WHERE SalPeriod=" & cboPeriod & ";"
        r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then intSalPerID = r![SalPerID]
        r.Close
        lstEmpCode.Refresh
        For intI = 1 To lstEmpCode.ListCount
                    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                    
             StrRecord = "SELECT EmpCode FROM Emp_Daily_Attendance WHERE (EmpCode='" & lstEmpCode.Text & "')" _
                            & " AND (ComID=" & CompanyID & ") AND (DailyDate = '" & txtdate & "');"

             R1.Open StrRecord, MainConn, adOpenStatic
                If R1.EOF = False And R1.BOF = False Then
                MsgBox "(Attendance already adjusted (Empcode: " & lstEmpCode & ") this date)", vbInformation, cnstMsgInfo
                Exit Sub
                End If
                R1.Close
                    
            StrRecord = "SELECT LType From Emp_Leave_Entry Where (FrDate='" & txtdate & "') And (ComID=" & CompanyID & ")And empcode='" & lstEmpCode & "';"
            r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                MsgBox "(Leave already adjusted (Empcode: " & lstEmpCode & ") this date)", vbInformation, cnstMsgInfo
                Exit Sub
                End If
                r.Close

                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Leave_Entry(ComID, EmpCode, LType, LDays, FrDate, ToDate, DayHalf, SalPerID, Remarks, Advance, LateAtt, DeleteRow, UserName, UserPass, ComputerName,EntryDate , EntryTime)VALUES(" & CompanyID & ",'" & lstEmpCode & "','" & a & "'," _
                & " 1,'" & Format(txtdate.Text, cnstDtFrmtQ) & "','" & Format(txtdate.Text, cnstDtFrmtQ) & "'," & bytHalfDay & "," & intSalPerID & ",'" & txtremarks & "',0,0,0,'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
                
            MainComm.Execute
        Next intI
     
                   
        MainConn.CommitTrans
        Set r = Nothing
        Set R1 = Nothing
        

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If
    
    MsgBox "Added Successfully", vbInformation, "Confirmation"
    lstEmpCode.Clear
    lstEmpCode.Refresh
    ProgBar.Visible = False

End Sub

Private Sub cmdRemove_Click()
    If lstEmpCode.ListIndex >= 0 Then
        lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
        txtTotal.Text = CStr(lstEmpCode.ListCount)
        lstEmpCode.Refresh
    End If
End Sub

Private Sub cmdRemoveAll_Click()
    lstEmpCode.Clear
    txtTotal.Text = ""
    lstEmpCode.Refresh
End Sub

Private Sub cmdShow_Click()
    optJrMgt.Enabled = True
    optSrMgt.Enabled = True
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Multiple No Pay Entry"
    Call DeptName(cboDept)
'    Call prcMonthName(cboMonth)
    
Set r = New ADODB.Recordset
StrRecord = "SELECT SalPeriod FROM new_Sal_Period ORDER BY SALPERIOD;"
    r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                cboPeriod.AddItem r![SalPeriod]
            r.MoveNext
            Loop
        End If
    r.Close
   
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





End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptEmpJobCard = Nothing
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
'    chk30Days.Value = 1
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
'    chk30Days.Value = 1
End Sub

Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
'    chk30Days.Value = 1
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
'    chk30Days.Value = 0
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

Private Sub txtDate_LostFocus()
If Len(txtdate) = 0 Then Exit Sub
  txtdate.Text = FormatDate(txtdate)
End Sub
