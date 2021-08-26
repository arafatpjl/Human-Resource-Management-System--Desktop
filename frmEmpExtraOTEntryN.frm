VERSION 5.00
Begin VB.Form frmEmpExtraOTEntryN 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8398
   ClientLeft      =   6981
   ClientTop       =   2119
   ClientWidth     =   5889
   ControlBox      =   0   'False
   Icon            =   "frmEmpExtraOTEntryN.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8398
   ScaleWidth      =   5889
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2175
      Left            =   4200
      TabIndex        =   36
      Top             =   3960
      Width           =   1455
      Begin VB.CommandButton cmdLeftNo 
         BackColor       =   &H00C0C000&
         Caption         =   "Left No"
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
         Left            =   120
         TabIndex        =   38
         Top             =   1440
         Width           =   1215
      End
      Begin VB.CommandButton cmdLeftYes 
         BackColor       =   &H00C0C000&
         Caption         =   "Left Yes"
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
         Left            =   120
         TabIndex        =   37
         Top             =   600
         Width           =   1215
      End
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
      Left            =   1560
      Sorted          =   -1  'True
      TabIndex        =   32
      Text            =   "cboToCode"
      Top             =   2880
      Width           =   2415
   End
   Begin VB.TextBox Empname 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Height          =   315
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   31
      Top             =   3240
      Width           =   4095
   End
   Begin VB.CommandButton cmdNW 
      BackColor       =   &H00C0C000&
      Caption         =   "&No Work with Pay"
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
      Left            =   210
      TabIndex        =   29
      Top             =   6840
      Width           =   1695
   End
   Begin VB.TextBox txtRemarks 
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
      ForeColor       =   &H00000000&
      Height          =   555
      Left            =   1980
      MaxLength       =   255
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   6570
      Width           =   3645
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
      Left            =   1290
      TabIndex        =   26
      Top             =   3660
      Width           =   1575
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
      Caption         =   "&Delete"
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
      Height          =   375
      Left            =   3840
      TabIndex        =   9
      Top             =   7680
      Width           =   1215
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000009&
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
      Height          =   285
      Left            =   2970
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   24
      Top             =   6210
      Width           =   1035
   End
   Begin VB.CheckBox chkMulti 
      Caption         =   "Update Multiple Employee"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   3510
      TabIndex        =   23
      Top             =   1200
      Width           =   2175
   End
   Begin VB.TextBox txtOT 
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
      Left            =   4200
      MaxLength       =   5
      TabIndex        =   5
      Top             =   2850
      Width           =   1425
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
      TabIndex        =   4
      Top             =   3660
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
      TabIndex        =   10
      Top             =   3660
      Width           =   1005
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
      ItemData        =   "frmEmpExtraOTEntryN.frx":000C
      Left            =   210
      List            =   "frmEmpExtraOTEntryN.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   21
      Top             =   4050
      Width           =   3795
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
      Top             =   2010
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
      Top             =   1590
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
      Top             =   2430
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
      Top             =   1170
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
      Left            =   960
      TabIndex        =   7
      Top             =   7680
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
      Left            =   2400
      TabIndex        =   8
      Top             =   7680
      Width           =   1215
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   1095
      Index           =   1
      Left            =   0
      TabIndex        =   35
      Top             =   7320
      Width           =   7455
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Extra OT Entry"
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
      Left            =   315
      TabIndex        =   34
      Top             =   360
      Width           =   2205
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   1095
      Index           =   0
      Left            =   0
      TabIndex        =   33
      Top             =   0
      Width           =   7455
   End
   Begin VB.Label Label7 
      Caption         =   "EmpName:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   30
      Top             =   3240
      Width           =   975
   End
   Begin VB.Label Label4 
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
      Height          =   255
      Left            =   1710
      TabIndex        =   28
      Top             =   6570
      Width           =   255
   End
   Begin VB.Label Label5 
      Caption         =   "Reason for Left"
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
      TabIndex        =   27
      Top             =   6570
      Width           =   1425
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
      TabIndex        =   25
      Top             =   6240
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Extra OT Hours : "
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
      Left            =   4200
      TabIndex        =   22
      Top             =   2580
      Width           =   1365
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
      TabIndex        =   20
      Top             =   2010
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
      TabIndex        =   19
      Top             =   2010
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
      TabIndex        =   18
      Top             =   1590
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
      TabIndex        =   17
      Top             =   1590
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
      TabIndex        =   16
      Top             =   2850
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
      TabIndex        =   15
      Top             =   2850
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
      TabIndex        =   14
      Top             =   2430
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
      TabIndex        =   13
      Top             =   2430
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
      TabIndex        =   12
      Top             =   1140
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
      TabIndex        =   11
      Top             =   1170
      Width           =   765
   End
End
Attribute VB_Name = "frmEmpExtraOTEntryN"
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

Private Sub cboEmpCode_Change()

    cboToCode.Text = cboEmpCode.Text
End Sub

Private Sub cboEmpCode_Click()
    If Len(cboEmpCode) = 0 Or Len(txtDate) = 0 Or chkMulti.Value = 1 Then Exit Sub
   
    txtOT.Text = ""
    cmdDelete.Enabled = False
    
     Set r = New ADODB.Recordset
    StrRecord = "SELECT Name FROM Employee_Information WHERE ((EmployeeCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Empname.Text = r![Name]

    End If
    r.Close
  
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT ExtraOT FROM Emp_Daily_Attendance WHERE ((EmpCode='" & cboEmpCode.Text & "')" _
        & " AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        txtOT.Text = Format(r![ExtraOT], "HH:mm")
        cmdDelete.Enabled = True
      
    End If
    r.Close
    Set r = Nothing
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
        & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0) AND (WStatus = 'W'));"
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

Private Sub chkMulti_Click()
    If chkMulti.Value = 1 Then
        lblTo.Enabled = True
        cboToCode.Enabled = True
        cmdAdd.Enabled = True
        cmdAddEmp.Enabled = True
        cmdRemoveAll.Enabled = True
        lstEmpCode.Enabled = True
        txtTotal.Enabled = True
        lblTotal.Enabled = True
        txtOT.Text = ""
        cmdDelete.Enabled = True
        Label7.Enabled = False
        Empname.Enabled = False
    Else
        lblTo.Enabled = False
        cboToCode.Text = ""
        cboToCode.Enabled = False
        cmdAdd.Enabled = False
        cmdAddEmp.Enabled = False
        cmdRemoveAll.Enabled = False
        lstEmpCode.Clear
        lstEmpCode.Enabled = False
        txtTotal.Text = ""
        txtTotal.Enabled = False
        lblTotal.Enabled = False
        Label7.Enabled = True
        Empname.Enabled = True
    End If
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
        & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0) AND (WStatus = 'W'))" _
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
    StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
        & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
        & " AND (Employee_Information.WStatus = 'W') AND (Employee_Information.MLeave = 0) AND (Employee_Information.Department = '" & cboDept.Text & "')" _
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

Private Sub cmdDelete_Click()
    Dim strMonth As String, strYear As String

    DeleteRow = 1
    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
            Exit Sub
    End If

    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If

    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If

    Call Validity(txtDate, True)
    If VAREXIT = 1 Then Exit Sub
    
    If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
    strYear = Format(CDate(txtDate.Text), "YYYY")

    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
        & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
        Screen.MousePointer = vbDefault
    Exit Sub
    End If
    r.Close

    Screen.MousePointer = vbDefault

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        strMonth = Format(txtDate.Text, cnstDtFrmtQ)
        strYear = Format("00:00", "HH:mm")
        
        StrRecord = "SELECT TimeIn,TimeOut FROM Emp_Daily_Attendance WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            If Format(r![TimeIn], "HH:mm") <> "00:00" Or Format(r![TimeOut], "HH:mm") <> "00:00" Then
            
                MainComm.CommandText = "Insert Into Emp_Daily_Attendance_Delete Select ComID, DailyDate, EmpCode, TimeIn, LateHrs, TimeOut, DailyHrs, ValidOT, RestOT, ExtraOT, TiffAllow, ShiftN, IfFullOT, EmpStatus, DayStatus, " _
                    & " BusAvail, MinTime, TransAllow, DinnerAllow, NextDayOut, AttnStatus, " & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() , " _
                    & " Shiftname From Emp_Daily_Attendance WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
            
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET ExtraOT = '" & strYear & "' WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
                
            Else
            
                MainComm.CommandText = "Insert Into Emp_Daily_Attendance_Delete Select ComID, DailyDate, EmpCode, TimeIn, LateHrs, TimeOut, DailyHrs, ValidOT, RestOT, ExtraOT, TiffAllow, ShiftN, IfFullOT, EmpStatus, DayStatus, " _
                & " BusAvail, MinTime, TransAllow, DinnerAllow, NextDayOut, AttnStatus, " & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() , " _
                & " Shiftname From Emp_Daily_Attendance WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_Attendance WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
            End If
            
        End If
        r.Close
    MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault
        MainConn.RollbackTrans
        Err.Number = 0
    Exit Sub
    End If

    txtOT.Text = ""
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub cmdLeftNo_Click()
    If lstEmpCode.ListCount = 0 Then
        MsgBox "Add Employee Code", vbInformation, cnstMsgInfo
    Exit Sub
    End If

    If MsgBox("Are you sure to Recall Employee from Left", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        For intI = 1 To lstEmpCode.ListCount
            lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeft=0, LeftDate = Null, Reason='" & txtRemarks.Text & "' WHERE ((EmployeeCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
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
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdLeftYes_Click()
    If lstEmpCode.ListCount = 0 Then
        MsgBox "Add Employee Code", vbInformation, cnstMsgInfo
    Exit Sub
    End If

    If MsgBox("Are you sure to set Emp Left Permanently", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        For intI = 1 To lstEmpCode.ListCount
            lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeft=1, LeftDate = '" & txtDate.Text & "', Reason='" & txtRemarks.Text & "' WHERE ((EmployeeCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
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
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdNW_Click()
    Dim intSalPerID As Integer

    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If

    If lstEmpCode.ListCount = 0 Then
        MsgBox "Add Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If

    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    Set r = New ADODB.Recordset
    StrRecord = "SELECT SalPerID From new_Sal_Period WHERE SalPeriod = '" & Format(CDate(txtDate.Text), "YYYY") & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then intSalPerID = r![SalPerID]
    r.Close

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        lstEmpCode.ListIndex = -1
        For intI = 1 To lstEmpCode.ListCount
            lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Leave_Entry(ComID,EmpCode,LType,LDays,FrDate,ToDate,DayHalf,SalPerID,Remarks,Advance)" _
                & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','NW',1,'" & Format(txtDate.Text, cnstDtFrmtQ) & "','" & Format(txtDate.Text, cnstDtFrmtQ) & "',0," & intSalPerID & ",'',0);"
            MainComm.Execute
        Next intI
    MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If
    
    lstEmpCode.Clear
    txtTotal.Text = ""
    cboToCode.Text = ""
    txtOT.Text = ""
    
    Screen.MousePointer = vbDefault
    MsgBox "Successfully Updated", vbInformation, cnstMsgQ
    Set r = Nothing
End Sub

Private Sub cmdRemoveAll_Click()
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub

Private Sub cmdSave_Click()
    Dim strMonth As String, strYear As String
        DeleteRow = 2
        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
        
    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If
    If Len(txtOT) = 0 Then
        MsgBox "Enter Extra OT Hours", vbInformation, cnstMsgInfo
        txtOT.SetFocus
    Exit Sub
    End If

    If (chkMulti.Value = 1 And lstEmpCode.ListCount = 0) Or (chkMulti.Value = 0 And Len(cboEmpCode) = 0) Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    
    Call Validity(txtDate, True)
    If VAREXIT = 1 Then Exit Sub

    If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
        strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
        strYear = Format(CDate(txtDate.Text), "YYYY")

        Screen.MousePointer = vbHourglass
        Set r = New ADODB.Recordset
        If lstEmpCode.ListCount = 0 Then
            StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
                & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
                Screen.MousePointer = vbDefault
            Exit Sub
            End If
            r.Close
        Else
            lstEmpCode.ListIndex = -1
            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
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
        Screen.MousePointer = vbDefault

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        strMonth = Format(txtDate.Text, cnstDtFrmtQ)
        strYear = Format(txtOT.Text, "HH:mm")

        If chkMulti.Value = 0 Then
            StrRecord = "SELECT EmpCode FROM Emp_Daily_Attendance WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
            
                MainComm.CommandText = "Insert Into Emp_Daily_Attendance_Delete Select ComID, DailyDate, EmpCode, TimeIn, LateHrs, TimeOut, DailyHrs, ValidOT, RestOT, ExtraOT, TiffAllow, ShiftN, IfFullOT, EmpStatus, DayStatus, " _
                      & " BusAvail, MinTime, TransAllow, DinnerAllow, NextDayOut, AttnStatus, " & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() , " _
                      & " Shiftname From Emp_Daily_Attendance WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET ExtraOT = '" & strYear & "',DeleteRow=" & DeleteRow & ",UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance_Manual SET ExtraOT = '" & strYear & "',DeleteRow=" & DeleteRow & ",UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
            Else
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Daily_Attendance(ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,EmpStatus,DayStatus,BusAvail,DeleteRow, UserName, UserPass, ComputerName, EntryDate, EntryTime)" _
                    & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & strMonth & "','00:00','00:00','00:00','00:00','00:00','00:00','" & strYear & "','N','N','-','-','-'," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() );"
                MainComm.Execute
            End If
            
            r.Close
        Else
            lstEmpCode.ListIndex = -1
            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                
                StrRecord = "SELECT EmpCode FROM Emp_Daily_Attendance WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                
                    MainComm.CommandText = "Insert Into Emp_Daily_Attendance_Delete Select ComID, DailyDate, EmpCode, TimeIn, LateHrs, TimeOut, DailyHrs, ValidOT, RestOT, ExtraOT, TiffAllow, ShiftN, IfFullOT, EmpStatus, DayStatus, " _
                    & " BusAvail, MinTime, TransAllow, DinnerAllow, NextDayOut, AttnStatus, " & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE(),  " _
                    & " Shiftname From Emp_Daily_Attendance WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                    MainComm.Execute
                
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET ExtraOT = '" & strYear & "',DeleteRow=" & DeleteRow & ",UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                    MainComm.Execute
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance_Manual SET ExtraOT = '" & strYear & "',DeleteRow=" & DeleteRow & ",UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strMonth & "') AND (ComID=" & CompanyID & "));"
                    MainComm.Execute
                Else
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Daily_Attendance(ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,EmpStatus,DayStatus,BusAvail,DeleteRow, UserName, UserPass, ComputerName, EntryDate, EntryTime)" _
                        & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & strMonth & "','00:00','00:00','00:00','00:00','00:00','00:00','" & strYear & "','N','N','-','-','-'," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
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

    If chkMulti.Value = 1 Then
        lstEmpCode.Clear
        txtTotal.Text = ""
        cboToCode.Text = ""
    End If
    txtOT.Text = ""
    cmdDelete.Enabled = True
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub Form_Load()
'   Top = (MDIfrmMain.Height - Height) / 2 + 400
'   Left = (MDIfrmMain.Width - Width) / 2
    Call prcMakeCenter(Me)
    MDIfrmMain.lblCaption.Caption = "Daily Extra OT Entry"
    
    '''-------------------
'    Set r = New ADODB.Recordset
'    StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE Userid='" & bytUserID & "';"
'    r.Open StrRecord, MainConn, adOpenStatic
'    If r![Editstatus] = 1 Then
'    cmdSave.Enabled = True
'    Else
'    cmdSave.Enabled = False
'    End If
'    If r![DelStatus] = 1 Then
'    cmdDelete.Enabled = True
'    Else
'    cmdDelete.Enabled = False
'    End If
'    r.Close
    ''''''''''----------------
    
    
    chkMulti.Value = 1
    chkMulti.Value = 0
    
    Call DeptName(cboDept)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmEmpExtraOTEntry = Nothing
End Sub

Private Sub lstEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode <> vbKeyDelete Then Exit Sub

    If lstEmpCode.ListIndex >= 0 Then
        lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
        txtTotal.Text = CStr(lstEmpCode.ListCount)
    End If
End Sub

Private Sub txtDate_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtDate_LostFocus()
    If Len(txtDate) = 0 Then Exit Sub
    txtDate.Text = FormatDate(txtDate)
End Sub

Private Sub txtOT_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtOT_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtOT_LostFocus()
    If Len(txtOT) = 0 Then Exit Sub
    txtOT.Text = frmtTime(txtOT)
End Sub

Private Sub txtRemarks_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtRemarks_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Or KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub txtRemarks_LostFocus()
    txtRemarks.Text = Trim(UCase(txtRemarks.Text))
End Sub
