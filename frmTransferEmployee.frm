VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmTransferEmployee 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8268
   ClientLeft      =   2041
   ClientTop       =   2327
   ClientWidth     =   8034
   ControlBox      =   0   'False
   Icon            =   "frmTransferEmployee.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8268
   ScaleWidth      =   8034
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   2775
      Left            =   4080
      TabIndex        =   20
      Top             =   1560
      Width           =   3735
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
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
         Left            =   2820
         TabIndex        =   25
         ToolTipText     =   "Add to List"
         Top             =   2310
         Width           =   705
      End
      Begin VB.TextBox txtNewCode 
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
         Height          =   315
         Left            =   120
         MaxLength       =   15
         TabIndex        =   24
         ToolTipText     =   "New Emp Code No."
         Top             =   1740
         Width           =   3375
      End
      Begin VB.ComboBox cboDestSubDept 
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
         Height          =   315
         Left            =   120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   23
         ToolTipText     =   "Sub Department"
         Top             =   1140
         Width           =   3375
      End
      Begin VB.ComboBox cboDestDept 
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
         Height          =   315
         Left            =   120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   22
         ToolTipText     =   "Department"
         Top             =   510
         Width           =   3375
      End
      Begin VB.TextBox txtDesignation 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   21
         TabStop         =   0   'False
         ToolTipText     =   "Employee Name"
         Top             =   2340
         Width           =   2625
      End
      Begin VB.Label Label2 
         Caption         =   "New Emp Code No."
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
         Left            =   120
         TabIndex        =   29
         Top             =   1470
         Width           =   1545
      End
      Begin VB.Label Label4 
         Caption         =   "Destination Sub Dept."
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
         Left            =   120
         TabIndex        =   28
         Top             =   930
         Width           =   1875
      End
      Begin VB.Label Label6 
         Caption         =   "Destination Dept."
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
         Left            =   120
         TabIndex        =   27
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label7 
         Caption         =   "Designation"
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
         Left            =   120
         TabIndex        =   26
         Top             =   2100
         Width           =   1545
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2775
      Left            =   240
      TabIndex        =   11
      Top             =   1560
      Width           =   3855
      Begin VB.ComboBox cboDept 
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
         Height          =   315
         Left            =   120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   15
         ToolTipText     =   "Department"
         Top             =   510
         Width           =   3495
      End
      Begin VB.ComboBox cboSubDept 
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
         Height          =   315
         Left            =   120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   14
         ToolTipText     =   "Sub Department"
         Top             =   1140
         Width           =   3495
      End
      Begin VB.ComboBox cboEmpCode 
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
         Height          =   315
         Left            =   120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   13
         ToolTipText     =   "Employee Code No."
         Top             =   1740
         Width           =   3495
      End
      Begin VB.TextBox txtEmpName 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   12
         TabStop         =   0   'False
         ToolTipText     =   "Employee Name"
         Top             =   2340
         Width           =   3495
      End
      Begin VB.Label Label58 
         Caption         =   "Source Department"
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
         Left            =   120
         TabIndex        =   19
         Top             =   240
         Width           =   1845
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
         Left            =   120
         TabIndex        =   18
         Top             =   930
         Width           =   1545
      End
      Begin VB.Label lblFrom 
         Caption         =   "Old Code No."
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
         Left            =   120
         TabIndex        =   17
         Top             =   1470
         Width           =   1545
      End
      Begin VB.Label Label17 
         Caption         =   "Employee Name"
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
         Left            =   120
         TabIndex        =   16
         Top             =   2100
         Width           =   1545
      End
   End
   Begin VB.ComboBox cboCompany 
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
      Height          =   315
      Left            =   2370
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "New Company"
      Top             =   1140
      Width           =   5415
   End
   Begin VB.CommandButton cmdClose 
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
      Left            =   3330
      TabIndex        =   3
      Top             =   7710
      Width           =   1335
   End
   Begin VB.CommandButton cmdUpdate 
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
      Left            =   1950
      TabIndex        =   2
      Top             =   7710
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid flexDetails 
      Height          =   2550
      Left            =   180
      TabIndex        =   1
      Top             =   4380
      Width           =   7635
      _ExtentX        =   13467
      _ExtentY        =   4505
      _Version        =   393216
      Rows            =   1
      Cols            =   3
      FixedCols       =   0
      RowHeightMin    =   285
      BackColor       =   -2147483633
      ForeColor       =   12582912
      BackColorFixed  =   -2147483632
      ForeColorFixed  =   16776960
      BackColorSel    =   -2147483642
      ForeColorSel    =   -2147483628
      BackColorBkg    =   -2147483633
      GridColor       =   -2147483630
      GridColorFixed  =   -2147483630
      Redraw          =   -1  'True
      AllowBigSelection=   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.1509
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   10
      Top             =   7320
      Width           =   8415
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Caption         =   "Transfer Employee"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   240
      TabIndex        =   9
      Top             =   240
      Width           =   3495
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   8415
   End
   Begin VB.Label lblFrom1 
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
      Left            =   2130
      TabIndex        =   7
      Top             =   1140
      Width           =   255
   End
   Begin VB.Label lblTotal 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   285
      Left            =   1260
      TabIndex        =   6
      Top             =   6990
      Width           =   615
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Caption         =   " Total Emp : "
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
      Height          =   285
      Left            =   180
      TabIndex        =   5
      Top             =   6990
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Destination Company"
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
      Left            =   300
      TabIndex        =   4
      Top             =   1140
      Width           =   1875
   End
End
Attribute VB_Name = "frmTransferEmployee"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim bytNewCompID As Byte
Dim DBPrefix As String

Private Sub cboCompany_Click()
    flexDetails.Rows = 1
    If Len(cboCompany) = 0 Then Exit Sub
    Set r = New ADODB.Recordset
    StrRecord = "SELECT ID, DBPrefix FROM Company_Information WHERE Name='" & cboCompany.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        bytNewCompID = r![ID]
        cboCompany.Tag = r![ID]
        DBPrefix = r![DBPrefix]
    End If
    r.Close
  
    cboDestDept.Clear
    StrRecord = "SELECT DeptName FROM " & DBPrefix & "  Dept_Name WHERE ComID=" & bytNewCompID & " And Status = 0;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboDestDept.AddItem r![DeptName]
        r.MoveNext
        Loop
    End If
    r.Close
    Set r = Nothing
    Call DeptName(cboDept)
End Sub

Private Sub cboCompany_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboDestDept_Click()
    cboDestSubDept.Clear
    If Len(cboDestDept) = 0 Then Exit Sub
    Set r = New ADODB.Recordset
    StrRecord = "SELECT SubDeptName FROM " & DBPrefix & " Sub_Dept_Name WHERE ((ComID=" & bytNewCompID & ") AND (DeptName='" & cboDestDept.Text & "') And (Status = 0));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboDestSubDept.AddItem r![SubDeptName]
        r.MoveNext
        Loop
    End If
    r.Close
    Set r = Nothing
End Sub

Private Sub cboEmpCode_Click()
    If Len(cboEmpCode) = 0 Then Exit Sub
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Name, Designation FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        txtEmpName.Text = r![Name]
        txtDesignation.Text = r![Designation]
    End If
    r.Close
    Set r = Nothing
    txtNewCode.Text = cboEmpCode.Text
''    txtNewCode.Text = Right(cboDestSubDept.Text, 1) + "0" + Mid(cboEmpCode.Text, 4, Len(cboEmpCode.Text))
''    Call cmdAdd_Click
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_LostFocus()
    If Len(cboSubDept) = 0 Then Exit Sub
''    Set r = New ADODB.Recordset
''    StrRecord = "SELECT SubDeptName FROM Sub_Dept_Name WHERE ((ComID=" & bytNewCompID & ") AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
''    r.Open StrRecord, MainConn, adOpenStatic
''    If r.RecordCount = 0 Then
''        MsgBox "Same Sub Dept. not found in Destination Company", vbInformation, cnstMsgInfo
''        cboSubDept.SetFocus
''    Exit Sub
''    End If
''    Set r = Nothing
  
''    If boJRMgt = True And boSRMgt = True Then
''         Call ActiveEmpCode(cboEmpCode, cboDept.Text, cboSubDept.Text, "S")
''    ElseIf boJRMgt = True Then
''        Call ActiveEmpCode(cboEmpCode, cboDept.Text, cboSubDept.Text, "J")
''    Else
''        If Mid(cboDept.Text, 1, 5) = "STAFF" Then
''            ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "F"
''            ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "F"
''        Else
            ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "W"
''            ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "W"
''        End If
''    End If
End Sub

Private Sub cmdAdd_Click()
    Dim strNewCode As String
    
    If Len(cboDept.Text) = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If
    If Len(cboSubDept.Text) = 0 Then
        MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If

    If Len(cboEmpCode.Text) = 0 Then
        MsgBox "Select Old Emp Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    
    If Len(cboDestDept) = 0 Then
        MsgBox "Select Destination Department", vbInformation, cnstMsgInfo
        cboDestDept.SetFocus
    Exit Sub
    End If
    If Len(cboDestSubDept) = 0 Then
        MsgBox "Select Destination Sub Department", vbInformation, cnstMsgInfo
        cboDestSubDept.SetFocus
    Exit Sub
    End If
    If Len(txtNewCode) = 0 Then
        MsgBox "Enter New Code", vbInformation, cnstMsgInfo
        txtNewCode.SetFocus
    Exit Sub
    End If

    With flexDetails
        If .Rows > 1 Then
            For intI = 1 To .Rows - 1
                .row = intI
                .col = 2:      strNewCode = .Text
                If strNewCode = txtNewCode.Text Then
                    MsgBox "Duplicate New Code", vbInformation, cnstMsgInfo
                    txtNewCode.SetFocus
                Exit Sub
                End If
            Next intI
        End If
    End With

    With flexDetails
        .Rows = .Rows + 1
        .row = .Rows - 1
        
        .col = 0:    .Text = cboEmpCode.Text
        .col = 1:    .Text = txtEmpName.Text
        .col = 2:    .Text = txtNewCode.Text
        .col = 3:    .Text = cboDept.Text
        .col = 4:    .Text = cboDestDept.Text
        .col = 5:    .Text = cboSubDept.Text
        .col = 6:    .Text = cboDestSubDept.Text
        .col = 7:    .Text = txtDesignation.Text
    End With
    txtNewCode.Text = ""
    txtEmpName.Text = ""
    txtDesignation.Text = ""
    
    cboEmpCode.SetFocus
    lblTotal.Caption = flexDetails.Rows - 1
End Sub

Private Sub cmdClose_Click()
    If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    Unload Me
End Sub

Private Sub cmdUpdate_Click()
Dim strOldCode As String, strNewCode As String, bytOldCompID As Byte
Dim strOldDept As String, strNewDept As String
Dim strOldSubDept As String, strNewSubDept As String
Dim strDesignation As String
        'If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
        '            MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
         '       Exit Sub
        'End If
    If Len(cboCompany) = 0 Then
        MsgBox "Select Destination Company", vbInformation, cnstMsgInfo
        cboCompany.SetFocus
    Exit Sub
    End If
     ''Off this code Before Transfer Any Employee ++ Pls check carefully this code below
''    Exit Sub
    If Len(cboDestDept) = 0 Then
        MsgBox "Select Destination Department", vbInformation, cnstMsgInfo
        cboDestDept.SetFocus
    Exit Sub
    End If
    If Len(cboDestSubDept) = 0 Then
        MsgBox "Select Destination Sub Department", vbInformation, cnstMsgInfo
        cboDestSubDept.SetFocus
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
    If flexDetails.Rows = 1 Then
        MsgBox "Empty Employee List", vbInformation, cnstMsgInfo
    Exit Sub
    End If

    If MsgBox("Are you sure to Transfer Employee to the destination Company", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    Call ConnectPFDataBase
    
    If boValidConn = False Then Exit Sub
    
    'bytNewCompID = CompanyID
    bytNewCompID = cboCompany.Tag
    bytOldCompID = CompanyID

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    'DeleteRow = 2
    MainConn.BeginTrans
        PFDBConn.BeginTrans
            With flexDetails
                For intI = 1 To .Rows - 1
                    .row = intI
                    .col = 0:    strOldCode = .Text
                    .col = 2:    strNewCode = .Text
                    .col = 3:    strOldDept = .Text
                    .col = 4:    strNewDept = .Text
                    .col = 5:    strOldSubDept = .Text
                    .col = 6:    strNewSubDept = .Text
                    .col = 7:    strDesignation = .Text

''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET ComID=" & bytNewCompID & ",EmployeeCode='" & strNewCode & "'," _
''                        & " Department='" & strNewDept & "', Section='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmployeeCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Edu_Qualification WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Edu_Qualification SET ComID=" & bytNewCompID & ",EmployeeCode='" & strNewCode & "'" _
''                        & " WHERE ((ComID=" & bytOldCompID & ") AND (EmployeeCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Salary_And_Wages WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET ComID=" & bytNewCompID & ",EmployeeCode='" & strNewCode & "'," _
''                        & " DeptName='" & strNewDept & "', SubDeptName='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmployeeCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM OverTime_Entry WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET ComID=" & bytNewCompID & ",EmployeeCode='" & strNewCode & "'," _
''                        & " DeptName='" & strNewDept & "', SubDeptName='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmployeeCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Bonus_Entry WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET ComID=" & bytNewCompID & ",EmployeeCode='" & strNewCode & "'," _
''                        & " DeptName='" & strNewDept & "',SubDeptName='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmployeeCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Increment_Information WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Increment_Information SET ComID=" & bytNewCompID & ",EmpCode='" & strNewCode & "'" _
''                        & " WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Pro_Fund WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Pro_Fund SET ComID=" & bytNewCompID & ",EmployeeCode='" & strNewCode & "'," _
''                        & " DeptName='" & strNewDept & "',SubDeptName='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmployeeCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM New_Emp_PF_Member WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE New_Emp_PF_Member SET ComID=" & bytNewCompID & ",EmpCode='" & strNewCode & "'" _
''                        & " WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Absent_Entry WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Absent_Entry SET ComID=" & bytNewCompID & ",EmployeeCode='" & strNewCode & "'," _
''                        & " DeptName='" & strNewDept & "', SubDeptName='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmployeeCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Left_Absent_Payment WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET ComID=" & bytNewCompID & ",EmpCode='" & strNewCode & "'," _
''                        & " DeptName='" & strNewDept & "', SubDeptName='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Mat_Leave_Benifit WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Mat_Leave_Benifit SET ComID=" & bytNewCompID & ",EmployeeCode='" & strNewCode & "'," _
''                        & " DeptName='" & strNewDept & "', SubDeptName='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmployeeCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Pay_Advice_Officer WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Pay_Advice_Officer SET ComID=" & bytNewCompID & ",EmpCode='" & strNewCode & "'," _
''                        & " Dept='" & strNewDept & "', SubDept='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_Attendance WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET ComID=" & bytNewCompID & ", EmpCode='" & strNewCode & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Back_Up_Emp_Daily_Attend WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Back_Up_Emp_Daily_Attend SET ComID=" & bytNewCompID & ", EmpCode='" & strNewCode & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_Extra_OT WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Extra_OT SET ComID=" & bytNewCompID & ", EmpCode='" & strNewCode & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_Off_On WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Off_On SET ComID=" & bytNewCompID & ", EmpCode='" & strNewCode & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_EL_Payment WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_EL_Payment SET ComID=" & bytNewCompID & ", EmpCode='" & strNewCode & "',Dept='" & cboDestDept.Text & "',SubDept='" & cboDestSubDept.Text & "'" _
''                        & " WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Leave_Entry WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Leave_Entry SET ComID=" & bytNewCompID & ", EmpCode='" & strNewCode & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Monthly_Attend WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Monthly_Attend SET ComID=" & bytNewCompID & ", EmpCode='" & strNewCode & "', " _
''                        & " DeptName='" & strNewDept & "', SubDept='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Monthly_Extra_Day WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Monthly_Extra_Day SET ComID=" & bytNewCompID & ", EmpCode='" & strNewCode & "', " _
''                        & " DeptName='" & strNewDept & "', SubDept='" & strNewSubDept & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Transfer_Shift WHERE ((ComID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
''                    MainComm.Execute
''
''                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Transfer_Shift SET ComID=" & bytNewCompID & ", EmpCode='" & strNewCode & "'WHERE ((ComID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
''                    MainComm.Execute
                    
'''                    Code On Only to transfer employee from J2L To UJL. Note That, Above Statements Should be off.
''                    MainComm.CommandText = "Exec prcTransferEmployee_J2L_TO_UJL " & bytNewCompID & ", " & bytOldCompID & ", '" & strNewCode & "', '" & strOldCode & "', '" & strNewDept & "',  '" & strOldDept & "', '" & strNewSubDept & "',  '" & strOldSubDept & "', '" & strDesignation & "', '" & strDesignation & "' "
''                    MainComm.Execute
                    
'''                    Code On Only to transfer employee from PJL To UJL. Note That, Above Statements Should be off.
                    MainComm.CommandText = "Exec prcTransferEmployee_PJL_TO_UJL " & bytNewCompID & ", " & bytOldCompID & ", '" & strNewCode & "', '" & strOldCode & "', '" & strNewDept & "',  '" & strOldDept & "', '" & strNewSubDept & "',  '" & strOldSubDept & "', '" & strDesignation & "', '" & strDesignation & "' "
                    MainComm.Execute
                    
                    
''                  This Code Is used For Emp. Attendance Update In Back_PacPay Database
                    MainComm.CommandText = "Exec PrcEmpBackPacPay_Transfer " & bytNewCompID & "," & bytOldCompID & ",'" & strNewCode & "','" & strOldCode & "' "
                    MainComm.Execute

'''                    Code On Only to transfer employee from UJL To PJL. Note That, Above Statements Should be off.
''                    MainComm.CommandText = "Exec prcTransferEmployee_UJL_TO_PJL " & bytNewCompID & ", " & bytOldCompID & ", '" & strNewCode & "', '" & strOldCode & "', '" & strNewDept & "',  '" & strOldDept & "', '" & strNewSubDept & "',  '" & strOldSubDept & "', '" & strDesignation & "', '" & strDesignation & "' "
''                    MainComm.Execute
                    
                    MainComm.CommandText = "Exec prcUpdateEmployeeCode " & bytNewCompID & ", " & bytOldCompID & ", '" & strNewCode & "', '" & strOldCode & "', '" & strNewDept & "',  '" & strOldDept & "', '" & strNewSubDept & "',  '" & strOldSubDept & "', '" & strDesignation & "', '" & strDesignation & "' "
                    MainComm.Execute
                        
                    '=== Update PF Database Table ==='
                    MainComm.ActiveConnection = PFDBConn
                        MainComm.CommandText = "DELETE * FROM Acc_New_Ledger WHERE ((comID=" & bytNewCompID & ") AND (EmpCode='" & strNewCode & "'));"
                        MainComm.Execute

                        MainComm.CommandText = "UPDATE Acc_New_Ledger SET comID=" & bytNewCompID & ",EmpCode='" & strNewCode & "',Department='" & cboDestDept.Text & "'," _
                            & " [Section]='" & cboDestSubDept.Text & "' WHERE ((comID=" & bytOldCompID & ") AND (EmpCode='" & strOldCode & "'));"
                        MainComm.Execute
                        'MainComm.CommandText = "Insert Into Employee_Information_DelEdit Select ComID,EmployeeCode,Name,FathersName,Age,BirthDate,Religion,PreAddress,PerAddress,Phone,District,JoiningDate,Department,[Section],Designation,OpenRate,CurrRate,MothersName,HusbandName,Sex,Remarks,MLeave,MLeft,Reason,BusStop,BusLine,WStatus,BloodGroup,EmpAttID,BepzaID,BusAvail,AttOff,ShiftID,BusAvailDate,AppDate,EmpLVID,FracPay,FracPayOT, ,LeftDate,LocalAddress," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() from Employee_Information WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & strNewCode & "'));"
                        'MainComm.Execute
                        
                        MainComm.CommandText = "DELETE * FROM Employee_Information WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & strNewCode & "'));"
                        MainComm.Execute

                                              
                        MainComm.CommandText = "UPDATE Employee_Information SET ComID=" & bytNewCompID & ",EmployeeCode='" & strNewCode & "'," _
                            & " Department='" & cboDestDept.Text & "',[Section]='" & cboDestSubDept.Text & "',1,DeleteRow=" & DeleteRow & ",UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((ComID=" & bytOldCompID & ") AND (EmployeeCode='" & strOldCode & "'));"
                        MainComm.Execute

                        MainComm.CommandText = "DELETE * FROM Salary_And_Wages WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & strNewCode & "'));"
                        MainComm.Execute

                        MainComm.CommandText = "UPDATE Salary_And_Wages SET ComID=" & bytNewCompID & ", EmployeeCode='" & strNewCode & "'," _
                            & " DeptName='" & cboDestDept.Text & "',SubDeptName='" & cboDestSubDept.Text & "' WHERE ((ComID=" & bytOldCompID & ") AND (EmployeeCode='" & strOldCode & "'));"
                        MainComm.Execute
                    MainComm.ActiveConnection = MainConn
                Next intI
            End With
        MainConn.CommitTrans
    PFDBConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault
        MainConn.RollbackTrans
        PFDBConn.RollbackTrans
        PFDBConn.Close
        Set PFDBConn = Nothing
        Err.Number = 0
    Exit Sub
    End If

    MsgBox "Successfully Transfered.", vbInformation, cnstMsgInfo

    flexDetails.Rows = 1
    cboDestSubDept.ListIndex = -1
    cboSubDept.ListIndex = -1
    cboEmpCode.ListIndex = -1
    txtEmpName.Text = ""
    cboEmpCode.Clear
    cboDept.SetFocus
    PFDBConn.Close
    Set PFDBConn = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub flexDetails_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Then
        With flexDetails
            If .RowSel = 0 Then
                Beep
            Else
                If MsgBox("Are you sure to Delete", vbYesNo + vbQuestion + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
                If (.RowSel = 1) And (.Rows = 2) Then .Rows = 1 Else .RemoveItem .RowSel
                lblTotal.Caption = flexDetails.Rows - 1
            End If
        End With
    End If
End Sub

Private Sub Form_Load()
    Me.Top = 1600
    Me.Left = 3000
  
    MDIfrmMain.lblCaption.Caption = "Employee Transfer Entry"
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Name FROM Company_Information WHERE NZN=0;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboCompany.AddItem r![Name]
            r.MoveNext
        Loop
    End If
    r.Close
    Set r = Nothing
  
    With flexDetails
        .Rows = 1
        .Cols = 8
        
        .ColAlignment(0) = flexAlignLeftCenter
        .ColAlignment(1) = flexAlignLeftCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(4) = flexAlignLeftCenter
        .ColAlignment(5) = flexAlignLeftCenter
        .ColAlignment(6) = flexAlignLeftCenter
        .ColAlignment(7) = flexAlignLeftCenter
        
        .ColWidth(0) = 1400
        .ColWidth(1) = 2500
        .ColWidth(2) = 1400
        .ColWidth(3) = 2000
        .ColWidth(4) = 2000
        .ColWidth(5) = 2000
        .ColWidth(6) = 2000
        .ColWidth(7) = 1500
    
    
        .row = 0
        .col = 0:    .Text = "Old Code"
        .col = 1:    .Text = "Emp Name"
        .col = 2:    .Text = "New Code"
        .col = 3:    .Text = "Old Dept"
        .col = 4:    .Text = "Dest Dept"
        .col = 5:    .Text = "Old Sub Dept"
        .col = 6:    .Text = "Dest Sub Dept"
        .col = 7:    .Text = "Designation"
    End With
    cboCompany.Text = FindCompName(CompanyID)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmTransferEmployee = Nothing
End Sub

Private Sub txtDesignation_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtEmpName_GotFocus()
    Call fncGotFocus(txtEmpName)
End Sub

Private Sub txtNewCode_GotFocus()
    Call fncGotFocus(txtNewCode)
End Sub

Private Sub txtNewCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtNewCode_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtNewCode_LostFocus()
    If Len(txtNewCode) = 0 Then Exit Sub
    txtNewCode.Text = Trim(UCase(txtNewCode.Text))
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & bytNewCompID & ") AND (EmployeeCode='" & txtNewCode.Text & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Duplicate Employee Code", vbInformation, cnstMsgInfo
        txtNewCode.SetFocus
    End If
    r.Close
    Set r = Nothing
End Sub

Sub ConnectPFDataBase()
    boValidConn = True

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set PFDBConn = New ADODB.Connection
    PFDBConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Persist Security Info=False;Data Source=S:\PF Accounting\Database File.mdb"
    'PFDBConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Persist Security Info=False;Data Source=\\PJLSVR\EXPORT$\PF Accounting\Database File.mdb"

ErrorHandler:
    If Err.Number <> 0 Then
        If Err.Number = -2147467259 Then
            MsgBox "PF DB File not found", vbCritical, cnstMsgErDB
        Else
            MsgBox Err.Description, vbCritical, cnstMsgErDB
        End If
        Err.Number = 0
        Set PFDBConn = Nothing
        boValidConn = False
    End If
    Screen.MousePointer = vbDefault
End Sub



