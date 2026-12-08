VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSearching 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   9855
   ClientLeft      =   45
   ClientTop       =   -15
   ClientWidth     =   13305
   ControlBox      =   0   'False
   LinkTopic       =   "Form25"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9855
   ScaleWidth      =   13305
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtEmpCode 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004080&
      Height          =   345
      Left            =   1800
      TabIndex        =   11
      Top             =   1740
      Width           =   2820
   End
   Begin VB.ComboBox cmbSubDepartment 
      Height          =   315
      Left            =   3615
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1350
      Width           =   3390
   End
   Begin VB.ComboBox cmbDepartment 
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1350
      Width           =   3285
   End
   Begin VB.TextBox txtEmpName 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004080&
      Height          =   345
      Left            =   6600
      TabIndex        =   0
      Top             =   1740
      Width           =   4620
   End
   Begin VB.CommandButton cmdFind 
      Caption         =   "&Find"
      Height          =   345
      Left            =   12240
      TabIndex        =   1
      Top             =   1755
      Width           =   885
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "&Select"
      Default         =   -1  'True
      Height          =   360
      Left            =   225
      TabIndex        =   3
      Top             =   8310
      Width           =   915
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   360
      Left            =   12165
      TabIndex        =   4
      Top             =   8310
      Width           =   960
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   6105
      Left            =   225
      TabIndex        =   2
      Top             =   2145
      Width           =   12900
      _ExtentX        =   22754
      _ExtentY        =   10769
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   0
      NumItems        =   0
   End
   Begin VB.Label Label4 
      Caption         =   "Emp Name :"
      Height          =   255
      Left            =   5040
      TabIndex        =   13
      Top             =   1800
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Emp Code :"
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   1800
      Width           =   1455
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   10
      Top             =   8880
      Width           =   13335
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   13335
   End
   Begin VB.Label Label2 
      Caption         =   "Sub Department"
      Height          =   165
      Left            =   3615
      TabIndex        =   8
      Top             =   1125
      Width           =   1665
   End
   Begin VB.Label Label1 
      Caption         =   "Department"
      Height          =   195
      Left            =   255
      TabIndex        =   6
      Top             =   1110
      Width           =   1440
   End
   Begin VB.Shape Shape1 
      BorderWidth     =   2
      Height          =   7665
      Left            =   120
      Top             =   1080
      Width           =   13125
   End
End
Attribute VB_Name = "frmSearching"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ab As ListItem
Dim strEmpStatus As String
Dim strEmpLeft As String

Private Sub cmbDepartment_Click()
    cmbSubDepartment.Clear
End Sub

Private Sub cmbDepartment_LostFocus()
    Call SubDeptName(cmbSubDepartment, cmbDepartment)
End Sub

Private Sub cmdClose_Click()
    Me.Refresh
    Unload Me
End Sub

Private Sub cmdSelect_Click()
    frmEditEmpInformation.cboEmpCode.Text = ListView1.SelectedItem
    Unload Me
    frmEditEmpInformation.cboEmpCode.SetFocus
End Sub

Private Sub cmdFind_Click()
    ListView1.ListItems.Clear
    Set r = New Recordset
        Set MainComm = New Command
        MainComm.ActiveConnection = MainConn
        
        If cmbDepartment.Text = "" And cmbSubDepartment.Text = "" Then
            Mysql = "Select EmployeeCode, Name,Department,Section,Designation,PreAddress,PerAddress,CurrRate,EmpAttID,JoiningDate,BusAvail,BusStop,AttOff,WStatus,MLeft,LeftDate From Employee_Information Where ComID = " & CompanyID & " Order by EmployeeCode"
        ElseIf cmbDepartment.Text <> "" And cmbSubDepartment.Text = "" Then
            Mysql = "Select EmployeeCode, Name,Department,Section,Designation,PreAddress,PerAddress,CurrRate,EmpAttID,JoiningDate,BusAvail,BusStop,AttOff,WStatus,MLeft,LeftDate From Employee_Information Where ComID = " & CompanyID & " And Department = '" & cmbDepartment.Text & "' And Department = '" & cmbDepartment.Text & "' Order by EmployeeCode"
        ElseIf cmbDepartment.Text <> "" And cmbSubDepartment.Text <> "" Then
            Mysql = "Select EmployeeCode, Name,Department,Section,Designation,PreAddress,PerAddress,CurrRate,EmpAttID,JoiningDate,BusAvail,BusStop,AttOff,WStatus,MLeft,LeftDate From Employee_Information Where ComID = " & CompanyID & " And Department = '" & cmbDepartment.Text & "' And Section = '" & cmbSubDepartment.Text & "' And Department = '" & cmbDepartment.Text & "' Order by EmployeeCode"
        End If
        r.Open Mysql, MainConn, adOpenDynamic, adLockOptimistic, adCmdText
        While Not r.EOF
            Call prcLoadData
            r.MoveNext
        Wend
    Set r = Nothing
End Sub
Private Sub prcLoadData()
    Set ab = ListView1.ListItems. _
        Add(, , CStr(r.Fields(0)))
    If Not IsNull(r) Then
        ab.SubItems(1) = CStr(r.Fields(1))
    End If
    If Not IsNull(r) Then
        ab.SubItems(2) = CStr(r.Fields(2))
    End If
    If Not IsNull(r) Then
        ab.SubItems(3) = CStr(r.Fields(3))
    End If
    If Not IsNull(r) Then
        ab.SubItems(4) = CStr(r.Fields(4))
    End If
    If Not IsNull(r) Then
        ab.SubItems(5) = CStr(r.Fields(5))
    End If
    If Not IsNull(r) Then
        ab.SubItems(6) = CStr(r.Fields(6))
    End If
    If Not IsNull(r) Then
        ab.SubItems(7) = CStr(r.Fields(7))
    End If
    If Not IsNull(r) Then
        ab.SubItems(8) = CStr(r.Fields(8))
    End If
    If Not IsNull(r) Then
        ab.SubItems(9) = CStr(r.Fields(9))
    End If
        If Not IsNull(r) Then
        ab.SubItems(10) = CStr(r.Fields(10))
    End If
    If Not IsNull(r) Then
        ab.SubItems(11) = CStr(r.Fields(11))
    End If
    If Not IsNull(r) Then
        ab.SubItems(12) = CStr(r.Fields(12))
    End If
    Call prcEmpStatus
    If Not IsNull(r) Then
        ab.SubItems(13) = strEmpStatus
    End If
    If Not IsNull(r) Then
        ab.SubItems(14) = strEmpLeft
    End If
End Sub
Private Sub prcEmpStatus()
    If r.Fields(13) = "S" Then
        strEmpStatus = "Senior MGT"
    ElseIf r.Fields(13) = "J" Then
        strEmpStatus = "Junior MGT"
    ElseIf r.Fields(13) = "F" Then
        strEmpStatus = "Staff"
    ElseIf r.Fields(13) = "W" Then
        strEmpStatus = "Worker"
    End If
    If r.Fields(14) = False Then
        strEmpLeft = "Regular"
    ElseIf r.Fields(14) = True Then
        strEmpLeft = "Left : " & r.Fields(15)
    End If
End Sub
Private Sub Form_Load()
    ListView1.ColumnHeaders. _
       Add , , "ID", ListView1.width / 12
    ListView1.ColumnHeaders. _
       Add , , "Employee Name", ListView1.width / 5
    ListView1.ColumnHeaders. _
       Add , , "Department", ListView1.width / 9
    ListView1.ColumnHeaders. _
       Add , , "Sub Department", ListView1.width / 9
    ListView1.ColumnHeaders. _
       Add , , "Designation", ListView1.width / 10
    
    ListView1.ColumnHeaders. _
       Add , , "Present Address", ListView1.width / 10
    ListView1.ColumnHeaders. _
       Add , , "Permanent Address", ListView1.width / 10
    ListView1.ColumnHeaders. _
       Add , , "Current Gross", ListView1.width / 10
    
    ListView1.ColumnHeaders. _
       Add , , "AttID", ListView1.width / 10
    ListView1.ColumnHeaders. _
       Add , , "DOJ", ListView1.width / 10
    ListView1.ColumnHeaders. _
       Add , , "BussAvail", ListView1.width / 12
    ListView1.ColumnHeaders. _
       Add , , "Buss Stopage", ListView1.width / 10
    ListView1.ColumnHeaders. _
       Add , , "AttOF", ListView1.width / 15
    ListView1.ColumnHeaders. _
       Add , , "Status", ListView1.width / 10
    ListView1.ColumnHeaders. _
       Add , , "Final Left", ListView1.width / 7
    ListView1.View = lvwReport
    Call DeptName(cmbDepartment)
    
End Sub

Private Sub ListView1_DblClick()
    Call cmdSelect_Click
End Sub

Private Sub txtEmpCode_Change()
ListView1.ListItems.Clear

    Set r = New Recordset
        Set MainComm = New Command
        MainComm.ActiveConnection = MainConn
        If cmbDepartment.Text = "" And cmbSubDepartment.Text = "" Then
            Mysql = "Select EmployeeCode, Name,Department,Section,Designation,PreAddress,PerAddress,CurrRate,EmpAttID,JoiningDate,BusAvail,BusStop,AttOff,WStatus,MLeft,LeftDate From Employee_Information Where ComID = " & CompanyID & " And EmployeeCode Like LTRIM(('" + txtEmpcode.Text + "%')) Order by EmployeeCode"
        ElseIf cmbDepartment.Text <> "" And cmbSubDepartment.Text = "" Then
            Mysql = "Select EmployeeCode, Name,Department,Section,Designation,PreAddress,PerAddress,CurrRate,EmpAttID,JoiningDate,BusAvail,BusStop,AttOff,WStatus,MLeft,LeftDate From Employee_Information Where ComID = " & CompanyID & " And Department = '" & cmbDepartment.Text & "' And Department = '" & cmbDepartment.Text & "' And EmployeeCode Like LTRIM(('" + txtEmpcode.Text + "%')) Order by EmployeeCode"
        ElseIf cmbDepartment.Text <> "" And cmbSubDepartment.Text <> "" Then
            Mysql = "Select EmployeeCode, Name,Department,Section,Designation,PreAddress,PerAddress,CurrRate,EmpAttID,JoiningDate,BusAvail,BusStop,AttOff,WStatus,MLeft,LeftDate From Employee_Information Where ComID = " & CompanyID & " And Department = '" & cmbDepartment.Text & "' And Section = '" & cmbSubDepartment.Text & "' And Department = '" & cmbDepartment.Text & "' And EmployeeCode Like LTRIM(('" + txtEmpcode.Text + "%')) Order by EmployeeCode"
        End If
        r.Open Mysql, MainConn, adOpenDynamic, adLockOptimistic, adCmdText
        While Not r.EOF
'            Set ab = ListView1.ListItems. _
'                 Add(, , CStr(r.Fields(0)))
'            If Not IsNull(r) Then
'               ab.SubItems(1) = CStr(r.Fields(1))
'            End If
            Call prcLoadData
            r.MoveNext
        Wend
    Set r = Nothing
End Sub

Private Sub txtEmpName_Change()
    ListView1.ListItems.Clear

    Set r = New Recordset
        Set MainComm = New Command
        MainComm.ActiveConnection = MainConn
        If cmbDepartment.Text = "" And cmbSubDepartment.Text = "" Then
            Mysql = "Select EmployeeCode, Name,Department,Section,Designation,PreAddress,PerAddress,CurrRate,EmpAttID,JoiningDate,BusAvail,BusStop,AttOff,WStatus,MLeft,LeftDate From Employee_Information Where ComID = " & CompanyID & " And Name Like LTRIM(('" + txtEmpName.Text + "%')) Order by EmployeeCode"
        ElseIf cmbDepartment.Text <> "" And cmbSubDepartment.Text = "" Then
            Mysql = "Select EmployeeCode, Name,Department,Section,Designation,PreAddress,PerAddress,CurrRate,EmpAttID,JoiningDate,BusAvail,BusStop,AttOff,WStatus,MLeft,LeftDate From Employee_Information Where ComID = " & CompanyID & " And Department = '" & cmbDepartment.Text & "' And Department = '" & cmbDepartment.Text & "' And Name Like LTRIM(('" + txtEmpName.Text + "%')) Order by EmployeeCode"
        ElseIf cmbDepartment.Text <> "" And cmbSubDepartment.Text <> "" Then
            Mysql = "Select EmployeeCode, Name,Department,Section,Designation,PreAddress,PerAddress,CurrRate,EmpAttID,JoiningDate,BusAvail,BusStop,AttOff,WStatus,MLeft,LeftDate From Employee_Information Where ComID = " & CompanyID & " And Department = '" & cmbDepartment.Text & "' And Section = '" & cmbSubDepartment.Text & "' And Department = '" & cmbDepartment.Text & "' And Name Like LTRIM(('" + txtEmpName.Text + "%')) Order by EmployeeCode"
        End If
        r.Open Mysql, MainConn, adOpenDynamic, adLockOptimistic, adCmdText
        While Not r.EOF
'            Set ab = ListView1.ListItems. _
'                 Add(, , CStr(r.Fields(0)))
'            If Not IsNull(r) Then
'               ab.SubItems(1) = CStr(r.Fields(1))
'            End If
            Call prcLoadData
            r.MoveNext
        Wend
    Set r = Nothing
End Sub
