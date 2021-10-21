VERSION 5.00
Begin VB.Form frmrptAdvance 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4069
   ClientLeft      =   39
   ClientTop       =   -65
   ClientWidth     =   5733
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.15
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmrptAdvance.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4069
   ScaleWidth      =   5733
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   120
      TabIndex        =   6
      Top             =   1080
      Width           =   5535
      Begin VB.ComboBox cmbSubDepartment 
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
         Left            =   2760
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   510
         Width           =   2325
      End
      Begin VB.ComboBox cmbEmployeeCode 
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
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1320
         Width           =   2325
      End
      Begin VB.ComboBox cmbDepartment 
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
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   510
         Width           =   2325
      End
      Begin VB.ComboBox cmbAdvanceDate 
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
         Left            =   2760
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   1320
         Width           =   2325
      End
      Begin VB.Label Label4 
         Caption         =   "Employee Code :"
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
         Left            =   240
         TabIndex        =   14
         Top             =   1050
         Width           =   2325
      End
      Begin VB.Label Label5 
         Caption         =   "Sub Department :"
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
         Left            =   2760
         TabIndex        =   13
         Top             =   240
         Width           =   2325
      End
      Begin VB.Label Label1 
         Caption         =   "Department :"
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
         Left            =   270
         TabIndex        =   12
         Top             =   240
         Width           =   2325
      End
      Begin VB.Label Label2 
         Caption         =   "Advance Date :"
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
         Left            =   2760
         TabIndex        =   11
         Top             =   1050
         Width           =   2325
      End
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00D8E9EC&
      Cancel          =   -1  'True
      Caption         =   "E&xit"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   3960
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3510
      Width           =   1365
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00D8E9EC&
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
      Height          =   405
      Left            =   2490
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3510
      Width           =   1365
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   5
      Top             =   3120
      Width           =   5775
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Advance Information"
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
      Left            =   180
      TabIndex        =   4
      Top             =   240
      Width           =   3135
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   5775
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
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
      Height          =   45
      Left            =   -30
      TabIndex        =   2
      Top             =   3060
      Width           =   5865
   End
End
Attribute VB_Name = "frmrptAdvance"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmbAdvanceDate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbDepartment_Click()
    Call prcAddSubDepartment
    cmbEmployeeCode.Clear
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbEmployeeCode_Click()
    If cmbEmployeeCode.ListIndex >= 0 Then Call prcAddAdvanceDate
End Sub

Private Sub cmbEmployeeCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbSubDepartment_Click()
    Call prcAddEmployeCode
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdPreview_Click()
    If fncBlank = True Then Exit Sub
    
'    With CrystalReport1
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    Set Report = Appl.OpenReport(ReportPath & "\rptAdvance.rpt")
'        .ReportFileName = ReportPath & "rptAdvance.rpt"
'        .PrintFileName = ReportPath & "rptAdvance.rpt"
        
        If Len(cmbAdvanceDate.Text) <> 0 Then
            Report.SQLQueryString = " Select * from viewAdvance where comid = " & CompanyID & " and EmpCode = '" & cmbEmployeeCode.Text & "' and DeptName = '" & Trim(cmbDepartment.Text) & "' and SubDeptName = '" & Trim(cmbSubDepartment.Text) & "' and Date = '" & Format(cmbAdvanceDate.Text, cnstDtFrmtQ) & "'"
        Else
            Report.SQLQueryString = " Select * from viewAdvance where comid = " & CompanyID & " and EmpCode = '" & cmbEmployeeCode.Text & "' and DeptName = '" & Trim(cmbDepartment.Text) & "' and SubDeptName = '" & Trim(cmbSubDepartment.Text) & "'"
        End If
'        .SQLQuery = Mysql
'            Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'        .Destination = crptToWindow
'        .PrintReport
'    End With
End Sub

Private Sub Form_Load()
On Error GoTo x
    Move (Screen.width - width) / 2, (Screen.Height - Height) / 2

    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
   MainComm.CommandTimeout = 500

    '' LOAD DEPARTMENT
    Call prcAddDepartment
    
    ''CONNECTION WITH CRYSTAL REPORT
'    Call prcConReport(CrystalReport1)
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Public Sub prcAddDepartment()
    Dim tmprst As New Recordset
    Mysql = "Select DeptName from Dept_Name Where ComID = " & CompanyID & " Order By DeptName"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmbDepartment.Clear
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmbDepartment.AddItem tmprst.Fields(0).Value
        tmprst.MoveNext
        Loop
    End If
    Set tmprst = Nothing
End Sub

Public Sub prcAddSubDepartment()
    Dim tmprst As New Recordset
    Mysql = "Select SubDeptName from Sub_Dept_Name Where DeptName = '" & cmbDepartment.Text & "' and ComID=" & CompanyID & " Order By SubDeptName"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmbSubDepartment.Clear
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmbSubDepartment.AddItem tmprst.Fields(0).Value
        tmprst.MoveNext
        Loop
    End If
    Set tmprst = Nothing
End Sub

Public Sub prcAddEmployeCode()
    Dim tmprst As New Recordset
    Mysql = "Select EmployeeCode from Employee_Information Where ComID = " & CompanyID & " and  Department = '" & cmbDepartment.Text & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' and MLeave=0 and MLeft=0 Order By EmployeeCode"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmbEmployeeCode.Clear
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmbEmployeeCode.AddItem tmprst.Fields(0).Value
        tmprst.MoveNext
        Loop
    End If
    Set tmprst = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmrptAdvance = Nothing
End Sub

Public Function fncBlank() As Boolean
fncBlank = True
    If Len(cmbDepartment.Text) = 0 Then
        MsgBox "You should provide department name", vbCritical, App.Title
        cmbDepartment.SetFocus
        Exit Function
    End If
    
    If Len(cmbSubDepartment.Text) = 0 Then
        MsgBox "You should provide sub department name", vbCritical, App.Title
        cmbSubDepartment.SetFocus
        Exit Function
    End If

    If Len(cmbEmployeeCode.Text) = 0 Then
        MsgBox "You should provide employee code", vbCritical, App.Title
        cmbEmployeeCode.SetFocus
        Exit Function
    End If
    
fncBlank = False
End Function

Public Sub prcAddAdvanceDate()
    Dim tmprst As New Recordset
    Mysql = " Select distinct Date from viewAdvance where comid = " & CompanyID & " and EmpCode = '" & cmbEmployeeCode.Text & "' and DeptName = '" & Trim(cmbDepartment.Text) & "' and SubDeptName = '" & Trim(cmbSubDepartment.Text) & "'"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmbAdvanceDate.Clear
    If tmprst.EOF = False And tmprst.BOF = False Then
        Do While Not tmprst.EOF
            cmbAdvanceDate.AddItem Format(tmprst.Fields(0).Value, cnstDtFrmtI)
        tmprst.MoveNext
        Loop
    End If
    Set tmprst = Nothing
End Sub
