VERSION 5.00
Begin VB.Form frmEditEmpELPay 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6123
   ClientLeft      =   39
   ClientTop       =   -65
   ClientWidth     =   8424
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
   Icon            =   "frmEditEmpELPay.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6123
   ScaleWidth      =   8424
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox lblRateOfPay 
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
      ForeColor       =   &H00404080&
      Height          =   315
      Left            =   4590
      TabIndex        =   32
      Top             =   4020
      Width           =   1665
   End
   Begin VB.CheckBox Check1 
      Caption         =   "30 Days Calculation"
      Height          =   255
      Left            =   4590
      TabIndex        =   31
      Top             =   1440
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   2265
   End
   Begin VB.ComboBox cmbBaseMonth 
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
      ForeColor       =   &H00404080&
      Height          =   315
      Left            =   2100
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1770
      Width           =   2115
   End
   Begin VB.ComboBox cmbDepartment 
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
      ForeColor       =   &H00404080&
      Height          =   315
      Left            =   2100
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2160
      Width           =   2115
   End
   Begin VB.ComboBox cmbSubDepartment 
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
      ForeColor       =   &H00404080&
      Height          =   315
      Left            =   2100
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2490
      Width           =   2115
   End
   Begin VB.ComboBox cmbEmployeeCode 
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
      ForeColor       =   &H00404080&
      Height          =   315
      Left            =   2100
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2820
      Width           =   2115
   End
   Begin VB.TextBox txtELDays 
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
      ForeColor       =   &H00404080&
      Height          =   315
      Left            =   2100
      TabIndex        =   5
      Top             =   3180
      Width           =   2115
   End
   Begin VB.TextBox txtAdd 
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
      ForeColor       =   &H00404080&
      Height          =   315
      Left            =   2100
      TabIndex        =   7
      Top             =   3900
      Width           =   2115
   End
   Begin VB.TextBox txtDeduct 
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
      ForeColor       =   &H00404080&
      Height          =   315
      Left            =   2100
      TabIndex        =   8
      Top             =   4260
      Width           =   2115
   End
   Begin VB.CommandButton cmdDelete 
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
      Height          =   345
      Left            =   1800
      TabIndex        =   13
      Top             =   5520
      Width           =   1245
   End
   Begin VB.CommandButton cmdSave 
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
      Height          =   345
      Left            =   5760
      TabIndex        =   10
      Top             =   5520
      Width           =   1035
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "&Refresh"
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
      Left            =   4560
      TabIndex        =   11
      Top             =   5520
      Width           =   1035
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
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
      Height          =   345
      Left            =   3240
      TabIndex        =   12
      Top             =   5520
      Width           =   1155
   End
   Begin VB.ComboBox cmbYear 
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
      ForeColor       =   &H00404080&
      Height          =   315
      Left            =   2100
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1410
      Width           =   1605
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   35
      Top             =   5160
      Width           =   8415
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "EL Payment Edit"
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
      Height          =   390
      Left            =   210
      TabIndex        =   34
      Top             =   240
      Width           =   2445
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   -120
      TabIndex        =   33
      Top             =   0
      Width           =   8535
   End
   Begin VB.Label Label1 
      Caption         =   "Date Of Joining  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   14
      Left            =   4590
      TabIndex        =   30
      Top             =   3150
      Width           =   1425
   End
   Begin VB.Label lblDateOfJoining 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Height          =   315
      Left            =   4590
      TabIndex        =   29
      Top             =   3390
      Width           =   1665
   End
   Begin VB.Label lblNetAmount 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Height          =   315
      Left            =   2100
      TabIndex        =   9
      Top             =   4620
      Width           =   2115
   End
   Begin VB.Label lblELAmount 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Height          =   315
      Left            =   2100
      TabIndex        =   6
      Top             =   3540
      Width           =   2115
   End
   Begin VB.Label lblEmpName 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Height          =   315
      Left            =   4590
      TabIndex        =   14
      Top             =   2160
      Width           =   3645
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblDesignation 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Height          =   315
      Left            =   4590
      TabIndex        =   15
      Top             =   2760
      Width           =   3645
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Net Amount  :"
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
      Index           =   11
      Left            =   180
      TabIndex        =   28
      Top             =   4620
      Width           =   1815
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Others (Addition)  :"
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
      Index           =   13
      Left            =   180
      TabIndex        =   27
      Top             =   3900
      Width           =   1815
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Others (Deduction)  :"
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
      Index           =   10
      Left            =   180
      TabIndex        =   26
      Top             =   4260
      Width           =   1815
   End
   Begin VB.Label lblRatePayCaption 
      Caption         =   "Basic Pay  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   4590
      TabIndex        =   25
      Top             =   3750
      Width           =   1425
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "EL Amount  :"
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
      Index           =   8
      Left            =   180
      TabIndex        =   24
      Top             =   3540
      Width           =   1815
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "EL Days  :"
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
      Index           =   7
      Left            =   180
      TabIndex        =   23
      Top             =   3180
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Designation  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   6
      Left            =   4590
      TabIndex        =   22
      Top             =   2550
      Width           =   1515
   End
   Begin VB.Label Label1 
      Caption         =   "Employee Name :"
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
      Index           =   5
      Left            =   4590
      TabIndex        =   21
      Top             =   1920
      Width           =   1815
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Employee Code  :"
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
      Index           =   4
      Left            =   180
      TabIndex        =   20
      Top             =   2820
      Width           =   1815
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Sub Department  :"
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
      Index           =   3
      Left            =   180
      TabIndex        =   19
      Top             =   2490
      Width           =   1815
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Department  :"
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
      Index           =   2
      Left            =   180
      TabIndex        =   18
      Top             =   2160
      Width           =   1815
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Base Month  :"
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
      Index           =   1
      Left            =   180
      TabIndex        =   17
      Top             =   1770
      Width           =   1815
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "EL For The Year  :"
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
      Index           =   0
      Left            =   180
      TabIndex        =   16
      Top             =   1410
      Width           =   1815
   End
End
Attribute VB_Name = "frmEditEmpELPay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Check1_Click()
    Call fncNetAmount
End Sub

Private Sub cmbBaseMonth_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbDepartment_Click()
On Error GoTo x
    Call SubDeptName(cmbSubDepartment, CmbDepartment)
    cmbEmployeeCode.Clear
    
    cmbEmployeeCode.Tag = ""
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
    Dim tmprst As New Recordset
    Mysql = "Select EmpName, Designation, DateOfJoining, GrossSalary, ELDay, ELAmount, OtherAdd, OtherDeduct, NetAmount, Status, EmpType from emp_EL_payment where ComID = " & CompanyID & " and EmpCode = '" & Trim(cmbEmployeeCode.Text) & "' and Month = '" & Trim(cmbBaseMonth.Text) & "' and Year = " & Val(cmbYear.Text) & ""
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    If tmprst.EOF = False And tmprst.BOF = False Then
        lblEmpName.Caption = tmprst("EmpName")
        lblDesignation.Caption = tmprst("Designation")
        lblDateOfJoining.Caption = Format(tmprst("DateOfJoining"), cnstDtFrmtI)
        lblRateOfPay.Text = FormatNumber(tmprst("GrossSalary"), 2)
        txtELDays.Text = FormatNumber(tmprst("ELDay"), 2)
        lblELAmount.Caption = FormatNumber(tmprst("ELAmount"), 2)
        txtAdd.Text = FormatNumber(tmprst("OtherAdd"), 2)
        txtDeduct.Text = FormatNumber(tmprst("OtherDeduct"), 2)
        lblNetAmount.Caption = FormatNumber(tmprst("NetAmount"), 2)
        Check1.Value = tmprst("Status")
        cmbEmployeeCode.Tag = tmprst("EmpType")
    Else
        Call prcBlank(2)
    End If
    
    If Trim(cmbEmployeeCode.Tag) = "W" Then
        lblRatePayCaption.Caption = "Basic Pay  :"
    Else
        lblRatePayCaption.Caption = "Gross Pay  :"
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
    Call prcAddEmployeeCode
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmdClose_Click()
    On Error Resume Next
    If MsgBox("Do you want to close.", vbInformation + vbYesNo, App.Title) = vbYes Then
        Unload Me
    End If
End Sub

Private Sub cmdDelete_Click()
    DeleteRow = 1
        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
        MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
        Exit Sub
        End If

On Error GoTo x
    If MsgBox("Do you want to delete.", vbCritical + vbYesNo, App.Title) = vbNo Then Exit Sub
    If Trim(cmbYear.Text) = "" Then
        MsgBox "You should provide year.", vbCritical, App.Title
        cmbYear.SetFocus
        Exit Sub
    End If
    If Trim(cmbBaseMonth.Text) = "" Then
        MsgBox "You should provide month.", vbCritical, App.Title
        cmbBaseMonth.SetFocus
        Exit Sub
    End If
    If Trim(cmbEmployeeCode.Text) = "" Then
        MsgBox "You should provide Employee Code.", vbCritical, App.Title
        cmbEmployeeCode.SetFocus
        Exit Sub
    End If
'    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO  Emp_EL_Payment_DelEdit " _
'                            & " Select ComID,[Year],[Month],EmpCode,Dept,SubDept,EmpName,Designation,DateOfJoining,GrossSalary,ELDay,ELAmount,OtherAdd,OtherDeduct,NetAmount,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,Paid,HeldUp,Status,EmpType,FracPayEL,Wstatus,Stamp," & DeleteRow & " ," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() From Emp_EL_Payment " _
'                            & " where Year = " & Val(cmbYear.Text) & " and month = '" & Trim(cmbBaseMonth.Text) & "' and EmpCode='" & Trim(cmbEmployeeCode.Text) & "'"
'          MainComm.Execute
    
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO  Emp_EL_Payment_DelEdit " _
                            & " Select ComID,[Year],[Month],EmpCode,Dept,SubDept,EmpName,Designation,DateOfJoining,GrossSalary,ELDay,ELAmount,OtherAdd,OtherDeduct,NetAmount,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,Paid,HeldUp,Status,EmpType,FracPayEL,Wstatus,Stamp," & DeleteRow & " ," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() From Emp_EL_Payment " _
                            & " where Year = " & Val(cmbYear.Text) & " and month = '" & Trim(cmbBaseMonth.Text) & "' and EmpCode='" & Trim(cmbEmployeeCode.Text) & "'"
          MainComm.Execute
    
    Mysql = "Delete emp_el_payment where Year = " & Val(cmbYear.Text) & " and month = '" & Trim(cmbBaseMonth.Text) & "' and EmpCode='" & Trim(cmbEmployeeCode.Text) & "'"
    MainComm.CommandText = Mysql
    MainComm.Execute
    
    MsgBox "Deletion complete successfully.", vbInformation, App.Title
    
    Call prcAddYear
    cmbBaseMonth.ListIndex = -1
    CmbDepartment.ListIndex = -1
    cmbSubDepartment.ListIndex = -1
    Call prcBlank(1)
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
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
    lblRatePayCaption.Caption = "Basic Pay  :"
End Sub

Private Sub cmdSave_Click()
     DeleteRow = 2
If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
    Exit Sub
    End If
On Error GoTo x
    

    If fncBlank = True Then Exit Sub
    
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
    
''    Mysql = " Insert into Emp_EL_Payment (ELDay, ELAmount, OtherAdd, OtherDeduct, NetPay , FiveH, OneH, Fifty, Twenty, Ten, Five, Two, One)"
''    Mysql = Mysql + " " & Val(Replace(txtELDays.Text, ",", "")) & ", " & Val(Replace(lblELAmount.Caption, ",", "")) & ", " & Val(Replace(txtAdd.Text, ",", "")) & ", " & Val(Replace(txtDeduct.Text, ",", "")) & ", " & Val(Replace(lblNetAmount.Caption, ",", "")) & "," & Val(intFiveH) & ", " & Val(intOneH) & ", " & Val(intFifty) & ", " & Val(intTwenty) & ", " & Val(intTen) & ", " & Val(intFive) & ", " & Val(intTwo) & ", " & Val(intOne) & ")"
    MainConn.BeginTrans
    
           MainComm.CommandText = "SET NOCOUNT ON INSERT INTO  Emp_EL_Payment_DelEdit " _
                            & " Select ComID,[Year],[Month],EmpCode,Dept,SubDept,EmpName,Designation,DateOfJoining,GrossSalary,ELDay,ELAmount,OtherAdd,OtherDeduct,NetAmount,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,Paid,HeldUp,Status,EmpType,FracPayEL,Wstatus,Stamp," & DeleteRow & " ," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() From Emp_EL_Payment " _
                            & " Where ComID = " & CompanyID & " and Year = " & cmbYear.Text & " and Month = '" & Trim(cmbBaseMonth.Text) & "' and EmpCode='" & Trim(cmbEmployeeCode.Text) & "'"
          MainComm.Execute
    
        Mysql = " Update Emp_EL_Payment "
        Mysql = Mysql + " Set ELDay = " & Val(Replace(txtELDays.Text, ",", "")) & ", ELAmount = " & Val(Replace(lblELAmount.Caption, ",", "")) & ", OtherAdd = " & Val(Replace(txtAdd.Text, ",", "")) & " ,DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE(), OtherDeduct = " & Val(Replace(txtDeduct.Text, ",", "")) & ", NetAmount=" & Val(Replace(lblNetAmount.Caption, ",", "")) - intMod & ", "
        Mysql = Mysql + " FiveH = " & Val(intFiveH) & ", OneH = " & Val(intOneH) & ", Fifty = " & Val(intFifty) & ", Twenty = " & Val(intTwenty) & ", Ten = " & Val(intTen) & ", Five = " & Val(intFive) & ", Two = " & Val(intTwo) & ", One = " & Val(intOne) & ", Status=" & Check1.Value & ", FracPayEL = " & intMod & ""
        Mysql = Mysql + " Where ComID = " & CompanyID & " and Year = " & cmbYear.Text & " and Month = '" & Trim(cmbBaseMonth.Text) & "' and EmpCode='" & Trim(cmbEmployeeCode.Text) & "'"
        MainComm.CommandText = Mysql
        MainComm.Execute
    MainConn.CommitTrans
    
    
    Call prcBlank(1)
    
    txtELDays.Text = "0.00"
    txtAdd.Text = "0.00"
    txtDeduct.Text = "0.00"
    
    cmbEmployeeCode.Text = cmdSave.Tag
Exit Sub
x:
MainConn.RollbackTrans
MsgBox Err.Description, vbCritical, App.Title
End Sub


Private Sub Form_Load()
On Error GoTo x
    Move (Screen.width - width) / 2, (Screen.Height - Height) / 2
    
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    Set r = New ADODB.Recordset
StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r![Editstatus] = 1 Then
  cmdSave.Enabled = True
  Else
   cmdSave.Enabled = False
End If
If r![DelStatus] = 1 Then
  cmdDelete.Enabled = True
  Else
   cmdDelete.Enabled = False
End If
   r.Close
   
    Call prcAddYear
    Call prcMonthName(cmbBaseMonth)
    Call DeptName(CmbDepartment)
    
    txtELDays.Text = "0"
    txtAdd.Text = "0"
    txtDeduct.Text = "0"
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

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

Public Sub prcAddEmployeeCode()
    Dim tmprst As New Recordset
    Mysql = "Select distinct EmpCode from Emp_EL_Payment where ComID = " & CompanyID & " and  year = " & Val(cmbYear.Text) & " and Dept = '" & Trim(CmbDepartment.Text) & "' and SubDept = '" & Trim(cmbSubDepartment.Text) & "'"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    If tmprst.EOF = False And tmprst.BOF = False Then
        cmbEmployeeCode.Clear
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmbEmployeeCode.AddItem tmprst("EmpCode")
        tmprst.MoveNext
        Loop
    Else
        cmbEmployeeCode.Clear
    End If
End Sub

Private Sub lblRateOfPay_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{tab}"
End Sub

Private Sub lblRateOfPay_KeyPress(KeyAscii As Integer)
    Call prcNumCheck(KeyAscii)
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
    If Trim(CmbDepartment.Text) = "" Then
        MsgBox "You should provide department name.", vbCritical, App.Title
        CmbDepartment.SetFocus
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


