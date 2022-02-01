VERSION 5.00
Begin VB.Form frmTemporaryDesignation 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8025
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   7905
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8025
   ScaleWidth      =   7905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Delete"
      Height          =   345
      Left            =   4500
      TabIndex        =   9
      Top             =   7380
      Width           =   1035
   End
   Begin VB.CommandButton cmdList2 
      Caption         =   "Clear List"
      Height          =   345
      Left            =   4200
      TabIndex        =   11
      Top             =   6600
      Width           =   1005
   End
   Begin VB.CommandButton cmdList1 
      Caption         =   "Clear List"
      Height          =   345
      Left            =   120
      TabIndex        =   12
      Top             =   6600
      Width           =   1005
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   345
      Left            =   6720
      TabIndex        =   10
      Top             =   7380
      Width           =   1035
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "Update"
      Height          =   345
      Left            =   5640
      TabIndex        =   8
      Top             =   7380
      Width           =   1035
   End
   Begin VB.ListBox List2 
      Height          =   3960
      Left            =   4170
      MultiSelect     =   2  'Extended
      TabIndex        =   7
      Top             =   2580
      Width           =   3645
   End
   Begin VB.CommandButton cmdRemoveOne 
      Caption         =   "<"
      Height          =   375
      Left            =   3660
      TabIndex        =   5
      Top             =   4380
      Width           =   465
   End
   Begin VB.CommandButton cmdAddOne 
      Caption         =   ">"
      Height          =   345
      Left            =   3660
      TabIndex        =   4
      Top             =   3870
      Width           =   465
   End
   Begin VB.ListBox List1 
      Height          =   3960
      Left            =   90
      MultiSelect     =   2  'Extended
      TabIndex        =   3
      Top             =   2580
      Width           =   3525
   End
   Begin VB.ComboBox cmbNewDesignation 
      Height          =   315
      Left            =   4560
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   1680
      Width           =   2895
   End
   Begin VB.ComboBox cmbDesignation 
      Height          =   315
      Left            =   1740
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2010
      Width           =   2265
   End
   Begin VB.ComboBox cmbSubdepartment 
      Height          =   315
      Left            =   1740
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1620
      Width           =   2265
   End
   Begin VB.ComboBox cmbDepartment 
      Height          =   315
      Left            =   1770
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1200
      Width           =   2265
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   20
      Top             =   7080
      Width           =   7935
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Update Designation"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   240
      TabIndex        =   19
      Top             =   240
      Width           =   2955
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   7935
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Index           =   1
      Left            =   -30
      TabIndex        =   17
      Top             =   2430
      Width           =   7935
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Sub-Department :"
      Height          =   225
      Left            =   90
      TabIndex        =   16
      Top             =   1620
      Width           =   1635
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "New Designation :"
      Height          =   225
      Left            =   4560
      TabIndex        =   15
      Top             =   1350
      Width           =   1575
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Designation :"
      Height          =   225
      Left            =   90
      TabIndex        =   14
      Top             =   2040
      Width           =   1635
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Department :"
      Height          =   225
      Index           =   0
      Left            =   90
      TabIndex        =   13
      Top             =   1230
      Width           =   1635
   End
End
Attribute VB_Name = "frmTemporaryDesignation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmbDepartment_Click()
    cmbDesignation.Clear
    List1.Clear:    List2.Clear
    Call SubDeptName(cmbSubDepartment, cmbDepartment)
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbDesignation_Click()
    List1.Clear
    List2.Clear
    
    Call PRCADDLIST
End Sub

Private Sub cmbDesignation_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbNewDesignation_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbSubDepartment_Click()
    cmbDesignation.Clear
    List1.Clear:        List2.Clear
    Call prcAddDesignation
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmdAddOne_Click()
'    List2.Clear
    For i = List1.ListCount - 1 To 0 Step -1
        If List1.Selected(i) Then
            List2.AddItem List1.List(i)
            List1.RemoveItem (i)
        End If
    Next
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub


Private Sub cmdRemoveAll_Click()

End Sub

Private Sub cmdDelete_Click()
    If MsgBox("Do you want to delete new designation. ", vbQuestion + vbYesNo, App.Title) = vbNo Then Exit Sub
    
    MainConn.BeginTrans
        For i = List2.ListCount - 1 To 0 Step -1
            Mysql = "Update Temp_Increment_2006 set NewDesignation = '' Where COMID = " & CompanyID & " AND EmpCode = '" & List2.List(i) & "'"
            MainComm.CommandText = Mysql
            MainComm.Execute
        Next
    MainConn.CommitTrans
    
    MsgBox "Successfully deleted.", vbInformation, App.Title
    cmbSubDepartment.SetFocus
    
    cmbNewDesignation.Clear
    cmbDesignation.Clear
    List2.Clear
End Sub

Private Sub cmdList1_Click()
    List1.Clear
End Sub

Private Sub cmdList2_Click()
    List2.Clear
End Sub

Private Sub cmdRemoveOne_Click()
    For i = List2.ListCount - 1 To 0 Step -1
        If List2.Selected(i) Then
            List1.AddItem List2.List(i)
            List2.RemoveItem (i)
        End If
    Next
End Sub



Private Sub cmdUpdate_Click()
    If Len(cmbNewDesignation.Text) = 0 Then
        MsgBox "Please select new designation.", vbCritical, App.Title
        cmbNewDesignation.SetFocus
        Exit Sub
    End If
    
    If MsgBox("Do you want to update Designation [ " & cmbDesignation.Text & " ] to [ " & cmbNewDesignation.Text & "]", vbQuestion + vbYesNo, App.Title) = vbNo Then Exit Sub
    
    MainConn.BeginTrans
        For i = List2.ListCount - 1 To 0 Step -1
            Mysql = "Update Temp_Increment_2006 set NewDesignation = '" & cmbNewDesignation.Text & "' Where COMID = " & CompanyID & " AND EmpCode = '" & List2.List(i) & "'"
            MainComm.CommandText = Mysql
            MainComm.Execute
        Next
    MainConn.CommitTrans
    
    MsgBox "Successfully Updated.", vbInformation, App.Title
    cmbSubDepartment.SetFocus
    
    cmbNewDesignation.Clear
    cmbDesignation.Clear
    List2.Clear
End Sub

Private Sub Form_Load()
    Move (Screen.width - width) / 2, (Screen.Height - Height) / 2
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn

    Call deptname(cmbDepartment)
    Call designation(cmbNewDesignation)
End Sub

Private Sub prcAddDesignation()
    Set r = New ADODB.Recordset
    Mysql = "Select distinct Designation From Temp_Increment_2006 Where Comid = " & CompanyID & " and DeptName='" & Trim(cmbDepartment.Text) & "' and SubDeptName = '" & Trim(cmbSubDepartment.Text) & "';"
    MainComm.CommandText = Mysql
    Set r = MainComm.Execute
    
    If r.EOF = False And r.BOF = False Then
        Do While Not r.EOF
            cmbDesignation.AddItem r("Designation")
            cmbNewDesignation.AddItem r("Designation")
        r.MoveNext
        Loop
    End If
    
    Set r = Nothing
End Sub

Private Sub PRCADDLIST()
    Set r = New ADODB.Recordset
''    Mysql = "Select EmpCode, NewDesignation From Temp_Increment_2006 Where Comid = " & CompanyID & " and DeptName='" & Trim(cmbDepartment.Text) & "' and SubDeptName = '" & Trim(cmbSubdepartment.Text) & "' and Designation = '" & Trim(cmbDesignation.Text) & "';"
    Mysql = "Select EmpCode, NewDesignation From Temp_Increment_2006 Where Comid = " & CompanyID & " and DeptName='" & Trim(cmbDepartment.Text) & "' and SubDeptName = '" & Trim(cmbSubDepartment.Text) & "' and Designation = '" & Trim(cmbDesignation.Text) & "' Order bY EMPCODE;"
    MainComm.CommandText = Mysql
    Set r = MainComm.Execute
    
    If r.EOF = False And r.BOF = False Then
        Do While Not r.EOF
''            If Not IsNull(R("NewDesignation")) Then
                List1.AddItem r("EmpCode")
''            Else
''                List1.AddItem R("EmpCode")
''            End If
        r.MoveNext
        Loop
    End If
    
    Set r = Nothing
End Sub

Private Sub List1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub List2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
