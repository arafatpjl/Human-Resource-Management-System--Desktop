VERSION 5.00
Begin VB.Form frmEmpELPayEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6240
   ClientLeft      =   45
   ClientTop       =   -60
   ClientWidth     =   8355
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmEmpELPayEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6240
   ScaleWidth      =   8355
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   4095
      Left            =   120
      TabIndex        =   6
      Top             =   1080
      Width           =   8055
      Begin VB.ComboBox cmbYear 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   315
         Left            =   1890
         TabIndex        =   16
         Top             =   420
         Width           =   2265
      End
      Begin VB.ComboBox cmbBaseMonth 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   315
         Left            =   1890
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   780
         Width           =   2265
      End
      Begin VB.ComboBox cmbDepartment 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   315
         Left            =   1890
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   1170
         Width           =   2265
      End
      Begin VB.ComboBox cmbSubDepartment 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   315
         Left            =   1890
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1500
         Width           =   2265
      End
      Begin VB.ComboBox cmbEmployeeCode 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   315
         Left            =   1890
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1830
         Width           =   2265
      End
      Begin VB.TextBox txtELDays 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   315
         Left            =   1890
         TabIndex        =   11
         Top             =   2190
         Width           =   2265
      End
      Begin VB.TextBox txtAdd 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   315
         Left            =   1890
         TabIndex        =   10
         Top             =   2910
         Width           =   2265
      End
      Begin VB.TextBox txtDeduct 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   315
         Left            =   1890
         TabIndex        =   9
         Top             =   3270
         Width           =   2265
      End
      Begin VB.CheckBox Check1 
         Caption         =   "30 Days Calculation"
         Height          =   405
         Left            =   4530
         TabIndex        =   8
         Top             =   360
         Value           =   1  'Checked
         Visible         =   0   'False
         Width           =   2505
      End
      Begin VB.TextBox lblRateOfPay 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   315
         Left            =   4500
         TabIndex        =   7
         Top             =   2940
         Width           =   1365
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "EL For The Year  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   35
         Top             =   420
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Base Month  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   0
         TabIndex        =   34
         Top             =   780
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Department  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   0
         TabIndex        =   33
         Top             =   1170
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Department  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   0
         TabIndex        =   32
         Top             =   1500
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Employee Code  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   0
         TabIndex        =   31
         Top             =   1830
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Employee Name :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   5
         Left            =   4500
         TabIndex        =   30
         Top             =   840
         Width           =   1515
      End
      Begin VB.Label Label1 
         Caption         =   "Designation  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   6
         Left            =   4500
         TabIndex        =   29
         Top             =   1470
         Width           =   1515
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "EL Days  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   7
         Left            =   0
         TabIndex        =   28
         Top             =   2190
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "EL Amount  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   8
         Left            =   0
         TabIndex        =   27
         Top             =   2550
         Width           =   1815
      End
      Begin VB.Label lblRateCaption 
         Caption         =   "Basic Pay  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4500
         TabIndex        =   26
         Top             =   2730
         Width           =   1515
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Others (Deduction)  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   10
         Left            =   0
         TabIndex        =   25
         Top             =   3270
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Others (Addition)  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   13
         Left            =   0
         TabIndex        =   24
         Top             =   2910
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Net Amount  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   11
         Left            =   0
         TabIndex        =   23
         Top             =   3630
         Width           =   1815
      End
      Begin VB.Label lblNetAmount 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   1890
         TabIndex        =   22
         Top             =   3630
         Width           =   2265
      End
      Begin VB.Label lblDesignation 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   4500
         TabIndex        =   21
         Top             =   1680
         Width           =   3345
      End
      Begin VB.Label lblEmpName 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   4500
         TabIndex        =   20
         Top             =   1080
         Width           =   3345
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblELAmount 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   1890
         TabIndex        =   19
         Top             =   2550
         Width           =   2265
      End
      Begin VB.Label lblDateOfJoining 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   4500
         TabIndex        =   18
         Top             =   2310
         Width           =   1365
      End
      Begin VB.Label Label1 
         Caption         =   "Date Of Joining  :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   14
         Left            =   4500
         TabIndex        =   17
         Top             =   2070
         Width           =   1515
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   4200
      TabIndex        =   0
      Top             =   5670
      Width           =   1305
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "&Refresh"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2880
      TabIndex        =   1
      Top             =   5670
      Width           =   1065
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1320
      TabIndex        =   2
      Top             =   5670
      Width           =   1305
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Earned Leave Pay"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   240
      TabIndex        =   5
      Top             =   240
      Width           =   6615
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   4
      Top             =   5280
      Width           =   8895
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   8895
   End
End
Attribute VB_Name = "frmEmpELPayEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

''Private Sub Check1_Click()
''On Error Resume Next
''    Call fncNetAmount
''End Sub

Private Sub cmbBaseMonth_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbDepartment_Click()
On Error GoTo x
    Call SubDeptName(cmbSubDepartment, cmbDepartment)
    cmbEmployeeCode.Tag = ""
    cmbEmployeeCode.Clear
    Call prcBlank(2)
    
''    lblEmpName.Caption = ""
''    lblDesignation.Caption = ""
''    lblDateOfJoining.Caption = ""
''    lblRateOfPay.Caption = ""
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbEmployeeCode_Click()
On Error GoTo x
    cmbEmployeeCode.Tag = ""
    Call prcBlank(2)
    
    Dim tmprst As New Recordset
    'Mysql = "Select E.Name, E.Designation, E.JoiningDate as DateOfJoining, S.Basic, S.RatePay, E.WStatus from Employee_Information E inner join Salary_And_Wages S on S.EmployeeCode = E.EmployeeCode and S.ComID = E.ComID where S.ComID = " & CompanyID & " and S.EmployeeCode = '" & Trim(cmbEmployeeCode.Text) & "' and S.Month = '" & Trim(cmbBaseMonth.Text) & "' and S.Year = " & Val(cmbYear.Text) & ""
    Mysql = "Select E.Name, E.Designation, E.JoiningDate as DateOfJoining, E.WStatus from Employee_Information E where E.ComID = " & CompanyID & " and E.EmployeeCode = '" & Trim(cmbEmployeeCode.Text) & "' and E.Department = '" & cmbDepartment.Text & "' and E.Section = '" & Trim(cmbSubDepartment.Text) & "'"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    If tmprst.EOF = False And tmprst.BOF = False Then
        cmbEmployeeCode.Tag = tmprst("WStatus")
        lblEmpName.Caption = tmprst("Name")
        lblDesignation.Caption = tmprst("Designation")
        lblDateOfJoining.Caption = Format(tmprst("DateOfJoining"), cnstDtFrmtI)
    End If
    lblRateOfPay.Text = ""
    
    'Mysql = "Select E.Name, E.Designation, E.JoiningDate as DateOfJoining, S.Basic, S.RatePay, E.WStatus from Employee_Information E inner join Salary_And_Wages S on S.EmployeeCode = E.EmployeeCode and S.ComID = E.ComID where S.ComID = " & CompanyID & " and S.EmployeeCode = '" & Trim(cmbEmployeeCode.Text) & "' and S.Month = '" & Trim(cmbBaseMonth.Text) & "' and S.Year = " & Val(cmbYear.Text) & ""
    ''Mysql = "Select S.Basic, S.RatePay from Salary_And_Wages S where S.ComID = " & CompanyID & " and S.EmployeeCode = '" & Trim(cmbEmployeeCode.Text) & "' and S.DeptName = '" & Trim(cmbDepartment.Text) & "' and S.SubDeptName = '" & Trim(cmbSubDepartment.Text) & "'  and S.Month = '" & Trim(cmbBaseMonth.Text) & "' and S.Year = " & Val(cmbYear.Text) & ""
    Mysql = "Select S.Basic, S.RatePay from Salary_And_Wages S where S.ComID = " & CompanyID & " and S.EmployeeCode = '" & Trim(cmbEmployeeCode.Text) & "' and S.Month = '" & Trim(cmbBaseMonth.Text) & "' and S.Year = " & Val(cmbYear.Text) + 1 & ""
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    If tmprst.EOF = False And tmprst.BOF = False Then
        If Trim(cmbEmployeeCode.Tag) = "W" Or Trim(cmbEmployeeCode.Tag) = "F" Then
            lblRateOfPay.Text = FormatNumber(tmprst("Basic"), 2)
            lblRateCaption.Caption = "Basic Pay  :"
        Else
            lblRateOfPay.Text = FormatNumber(tmprst("RatePay"), 2)
            lblRateCaption.Caption = "Gross Pay  :"
        End If
    Else
        lblRateOfPay.Text = "0.00"
    End If
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmbEmployeeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbSubDepartment_Click()
On Error GoTo x
    Call prcAddEmpCode(cmbEmployeeCode, cmbDepartment.Text, cmbSubDepartment.Text)
    Call prcBlank(2)
    cmbEmployeeCode.Tag = ""
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbYear_GotFocus()
On Error Resume Next
    cmbYear.SelStart = 0
    cmbYear.SelLength = Len(cmbYear.Text)
End Sub

Private Sub cmbYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbYear_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub cmdClose_Click()
    On Error Resume Next
    If MsgBox("Do you want to close.", vbInformation + vbYesNo, App.Title) = vbYes Then
        Unload Me
    End If
End Sub

Private Sub cmdRefresh_Click()
On Error Resume Next
    Call prcBlank(1)
End Sub

Public Sub prcBlank(intval As Integer)
    If intval = 1 Then
        cmbEmployeeCode.ListIndex = -1
    End If
    txtELDays.Text = ""
    txtAdd.Text = ""
    txtDeduct.Text = ""
    lblELAmount.Caption = ""
    lblNetAmount.Caption = ""
    
    lblEmpName.Caption = ""
    lblDesignation.Caption = ""
    lblDateOfJoining.Caption = ""
    lblRateOfPay.Text = ""
    
    lblRateCaption.Caption = "Basic Pay  :"
End Sub

Private Sub cmdSave_Click()
On Error GoTo x
    If fncBlank = True Then Exit Sub
    If fncDuplicate = True Then Exit Sub
    
    cmdSave.Tag = cmbEmployeeCode.Text
    
    Dim intFiveH As Integer, intOneH As Integer, intFifty As Integer, intTwenty As Integer, intTen As Integer, intFive As Integer, intTwo As Integer, intOne As Integer
    Dim intMod As Double
    
    intFiveH = CDbl(lblNetAmount.Caption) \ 500:    intMod = CDbl(lblNetAmount.Caption) Mod 500
    intOneH = intMod \ 100:    intMod = intMod Mod 100
    intFifty = intMod \ 50:    intMod = intMod Mod 50
    intTwenty = intMod \ 20:    intMod = intMod Mod 20
    intTen = intMod \ 10:    intMod = intMod Mod 10
'    intFive = intMod \ 5:    intMod = intMod Mod 5
'    intTwo = intMod \ 2:    intMod = intMod Mod 2
'    intOne = intMod
    
    Mysql = " Insert into Emp_EL_Payment (ComID, Year, Month, EmpCode, Dept, SubDept, EmpName, Designation, DateOfJoining, GrossSalary, ELDay, ELAmount, OtherAdd, OtherDeduct, NetAmount , FiveH, OneH, Fifty, Twenty, Ten, Five, Two, One, Status, EmpType, FracPayEL, WSTATUS)"
    Mysql = Mysql + " Values (" & Val(CompanyID) & ", " & Val(cmbYear.Text) & ", '" & Trim(cmbBaseMonth.Text) & "', '" & Trim(cmbEmployeeCode.Text) & "', '" & Trim(cmbDepartment.Text) & "', '" & Trim(cmbSubDepartment.Text) & "', '" & Trim(lblEmpName.Caption) & "', '" & Trim(lblDesignation.Caption) & "', '" & Format(lblDateOfJoining.Caption, "DD-MMM-YYYY") & "', " & Val(Replace(lblRateOfPay.Text, ",", "")) & ", " & Val(Replace(txtELDays.Text, ",", "")) & ", " & Val(Replace(lblELAmount.Caption, ",", "")) & ", " & Val(Replace(txtAdd.Text, ",", "")) & ", " & Val(Replace(txtDeduct.Text, ",", "")) & ", " & Val(Replace(lblNetAmount.Caption, ",", "")) - intMod & "," & Val(intFiveH) & ", " & Val(intOneH) & ", " & Val(intFifty) & ", " & Val(intTwenty) & ", " & Val(intTen) & ", " & Val(intFive) & ", " & Val(intTwo) & ", " & Val(intOne) & ", " & Check1.Value & ", '" & Trim(cmbEmployeeCode.Tag) & "', " & intMod & ", '" & Trim(cmbEmployeeCode.Tag) & "')"
    MainComm.CommandText = Mysql
    MainComm.Execute
    
    Call prcBlank(1)
    
    txtELDays.Text = "0"
    txtAdd.Text = "0"
    txtDeduct.Text = "0"
    
    cmbEmployeeCode.Text = cmdSave.Tag
    cmbEmployeeCode.SetFocus
    
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
On Error GoTo x
    Move (Screen.width - width) / 2, (Screen.Height - Height) / 2
    
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    Call prcAddYear
    Call prcMonthName(cmbBaseMonth)
    Call DeptName(cmbDepartment)
    
    txtELDays.Text = "0"
    txtAdd.Text = "0"
    txtDeduct.Text = "0"
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

'Public Sub prcAddMonth()
'    For i = 1 To 12
'        cmbBaseMonth.AddItem MonthName(i)
'    Next
'End Sub

Public Sub prcAddYear()
    Dim tmprst As New Recordset
    Mysql = "Select distinct Year from Emp_EL_Payment where ComID = " & CompanyID
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    If tmprst.EOF = False And tmprst.BOF = False Then
        cmbYear.Clear
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmbYear.AddItem tmprst("Year")
        tmprst.MoveNext
        Loop
    Else
        cmbYear.Clear
    End If
End Sub


Private Sub lblRateOfPay_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{tab}"
End Sub

Private Sub lblRateOfPay_LostFocus()
    lblRateOfPay.Text = FormatNumber(lblRateOfPay.Text, 2)
    Call fncNetAmount
End Sub

Private Sub txtAdd_GotFocus()
On Error Resume Next
    txtAdd.SelStart = 0
    txtAdd.SelLength = Len(txtAdd.Text)
End Sub

Private Sub txtAdd_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtAdd_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtAdd_LostFocus()
On Error Resume Next
    If txtAdd.Text = "" Then txtAdd.Text = "0.00"
    txtAdd.Text = FormatNumber(txtAdd.Text, 2)
    Call fncNetAmount
End Sub

Private Sub txtDeduct_GotFocus()
On Error Resume Next
    txtDeduct.SelStart = 0
    txtDeduct.SelLength = Len(txtDeduct.Text)
End Sub

Private Sub txtDeduct_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtDeduct_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Private Sub txtDeduct_LostFocus()
On Error Resume Next
    If txtDeduct.Text = "" Then txtDeduct.Text = "0.00"
    txtDeduct.Text = FormatNumber(txtDeduct.Text, 2)
    Call fncNetAmount
End Sub

Private Sub txtELDays_GotFocus()
On Error Resume Next
    txtELDays.SelStart = 0
    txtELDays.SelLength = Len(txtELDays.Text)
End Sub

Private Sub txtELDays_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtELDays_KeyPress(KeyAscii As Integer)
On Error Resume Next
    Call prcNumCheck(KeyAscii)
End Sub

Public Function fncNetAmount()
    Dim dblSalary As Double, dblELDays As Double, dblELAmount As Double
    Dim dblAdd As Double, dblDeduct As Double
    
    If Len(Trim(lblRateOfPay.Text)) = 0 Then
        dblSalary = 0
    Else
        dblSalary = CDbl(lblRateOfPay.Text)
    End If
    
    If Len(Trim(txtELDays.Text)) = 0 Then
        dblELDays = 0
    Else
        dblELDays = CDbl(txtELDays.Text)
    End If
    
    If Len(Trim(txtAdd.Text)) = 0 Then
        dblAdd = 0
    Else
        dblAdd = CDbl(txtAdd.Text)
    End If
    
    If Len(Trim(txtDeduct.Text)) = 0 Then
        dblDeduct = 0
    Else
        dblDeduct = CDbl(txtDeduct.Text)
    End If
    
    dblELAmount = Val((dblSalary / 30) * dblELDays)
''    If cmbEmployeeCode.Tag = "W" And Check1.Value = 0 Then
''        dblELAmount = Val((dblSalary / 26) * dblELDays)
''    End If
    
    lblELAmount.Caption = FormatNumber(Round(dblELAmount, 0), 2)
    lblNetAmount.Caption = FormatNumber(Round(((dblELAmount + dblAdd) - dblDeduct), 0), 2)
End Function

Public Function fncBlank() As Boolean
fncBlank = True
    If Trim(cmbYear.Text) = "" Then
        MsgBox "You should provide year of EL.", vbCritical, App.Title
        cmbYear.SetFocus
        Exit Function
    End If
    If Trim(cmbBaseMonth.Text) = "" Then
        MsgBox "You should provide base month of EL.", vbCritical, App.Title
        cmbBaseMonth.SetFocus
        Exit Function
    End If
    If Trim(cmbDepartment.Text) = "" Then
        MsgBox "You should provide department name.", vbCritical, App.Title
        cmbDepartment.SetFocus
        Exit Function
    End If
    If Trim(cmbSubDepartment.Text) = "" Then
        MsgBox "You should provide sub department name.", vbCritical, App.Title
        cmbSubDepartment.SetFocus
        Exit Function
    End If
    If Trim(cmbEmployeeCode.Text) = "" Then
        MsgBox "You should provide Employee Code.", vbCritical, App.Title
        cmbEmployeeCode.SetFocus
        Exit Function
    End If
    If Trim(txtELDays.Text) = "" Then
        MsgBox "You should provide EL days.", vbCritical, App.Title
        txtELDays.SetFocus
        Exit Function
    End If
fncBlank = False
End Function

Private Sub txtELDays_LostFocus()
On Error Resume Next
    If txtELDays.Text = "" Then txtELDays.Text = "0.00"
    txtELDays.Text = FormatNumber(txtELDays.Text, 2)
    Call fncNetAmount
End Sub

Public Function fncDuplicate() As Boolean
fncDuplicate = True
    Dim tmprst As New Recordset
    Mysql = "Select * from emp_el_payment where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " and Empcode='" & Trim(cmbEmployeeCode.Text) & "'"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    If tmprst.BOF = False And tmprst.EOF = False Then
        MsgBox "EL Information already exist of the employee code [" & cmbEmployeeCode & "] for the year [" & Val(cmbYear.Text) & "]", vbCritical, App.Title
        cmbEmployeeCode.SetFocus
        Exit Function
    End If
    Set tmprst = Nothing
fncDuplicate = False
End Function

Sub prcAddEmpCode(cEmpCode As ComboBox, cDept As String, cSubDept As String)
    cEmpCode.Clear
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cDept & "')" _
        & " AND ([Section]='" & cSubDept & "') AND (MLeave=0 OR MLeft=0));"
    
    MainComm.CommandText = StrRecord
    Set r = MainComm.Execute
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cEmpCode.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
    End If
    
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

