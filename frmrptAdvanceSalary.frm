VERSION 5.00
Begin VB.Form frmrptAdvanceSalary 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6955
   ClientLeft      =   39
   ClientTop       =   -65
   ClientWidth     =   6994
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
   Icon            =   "frmrptAdvanceSalary.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6955
   ScaleWidth      =   6994
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame framName 
      Height          =   4329
      Left            =   6942
      TabIndex        =   35
      Top             =   1690
      Visible         =   0   'False
      Width           =   2756
      Begin VB.TextBox txtName4 
         Appearance      =   0  'Flat
         Height          =   780
         Left            =   104
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   39
         Top             =   3406
         Width           =   2535
      End
      Begin VB.TextBox txtName3 
         Appearance      =   0  'Flat
         Height          =   780
         Left            =   104
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   38
         Top             =   2418
         Width           =   2535
      End
      Begin VB.TextBox txtName2 
         Appearance      =   0  'Flat
         Height          =   780
         Left            =   104
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   37
         Top             =   1430
         Width           =   2535
      End
      Begin VB.TextBox txtName1 
         Appearance      =   0  'Flat
         Height          =   780
         Left            =   104
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   36
         Top             =   442
         Width           =   2535
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Name 4 : "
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
         Height          =   260
         Left            =   104
         TabIndex        =   43
         Top             =   3172
         Width           =   2535
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Name 3 : "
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
         Height          =   260
         Left            =   104
         TabIndex        =   42
         Top             =   2184
         Width           =   2535
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Name 2 : "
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
         Height          =   260
         Left            =   104
         TabIndex        =   41
         Top             =   1196
         Width           =   2535
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Name 1 : "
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
         Height          =   260
         Left            =   104
         TabIndex        =   40
         Top             =   208
         Width           =   2535
      End
   End
   Begin VB.Frame Frame5 
      Height          =   2093
      Left            =   0
      TabIndex        =   21
      Top             =   2760
      Width           =   6975
      Begin VB.CheckBox chkPaySlipM 
         Caption         =   "Staff Multiple Pay Slip"
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   2639
         TabIndex        =   46
         Top             =   1560
         Width           =   1989
      End
      Begin VB.CheckBox chkPaySlipB 
         Caption         =   "Worker Pay Slip Bangla"
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   2639
         TabIndex        =   45
         Top             =   1248
         Width           =   1989
      End
      Begin VB.CheckBox chkSetName 
         Caption         =   "Set Name in Page Footer"
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   390
         TabIndex        =   44
         Top             =   1794
         Width           =   2171
      End
      Begin VB.ComboBox cboMonthName 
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
         Left            =   3000
         Style           =   2  'Dropdown List
         TabIndex        =   32
         ToolTipText     =   "Select Name of Month"
         Top             =   720
         Width           =   2175
      End
      Begin VB.CheckBox chkBenCopy 
         Caption         =   "Beneficiary Copy"
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   4797
         TabIndex        =   30
         Top             =   1248
         Visible         =   0   'False
         Width           =   1545
      End
      Begin VB.CheckBox ChkBankStatement 
         Caption         =   "Bank Statement"
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   117
         TabIndex        =   24
         Top             =   1534
         Width           =   1482
      End
      Begin VB.TextBox txtNetAmount 
         Height          =   285
         Left            =   120
         TabIndex        =   29
         Top             =   360
         Visible         =   0   'False
         Width           =   910
      End
      Begin VB.CheckBox chkAcknowledgement 
         Caption         =   "Acknowledgment Sheet"
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   4797
         TabIndex        =   26
         Top             =   1560
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.CheckBox ChkBankForwarding 
         Caption         =   "Bank Forwarding"
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   1222
         Width           =   1534
      End
      Begin VB.ComboBox cboBankName 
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
         Left            =   3000
         Sorted          =   -1  'True
         TabIndex        =   22
         Top             =   240
         Width           =   3705
      End
      Begin VB.Label Label13 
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
         Left            =   2760
         TabIndex        =   34
         Top             =   720
         Width           =   255
      End
      Begin VB.Label Label29 
         Caption         =   "Name of Month"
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
         Left            =   1080
         TabIndex        =   33
         Top             =   720
         Width           =   1335
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   6960
         Y1              =   1118
         Y2              =   1118
      End
      Begin VB.Label Label3 
         Caption         =   "Bank Name:"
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
         Left            =   1200
         TabIndex        =   23
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame3 
      Height          =   1455
      Left            =   0
      TabIndex        =   16
      Top             =   4560
      Width           =   6975
      Begin VB.ComboBox cmbDepartment 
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
         ForeColor       =   &H00000080&
         Height          =   286
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   468
         Width           =   4275
      End
      Begin VB.ComboBox cmbSubDepartment 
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
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   960
         Width           =   4275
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
         Height          =   260
         Left            =   481
         TabIndex        =   20
         Top             =   468
         Width           =   1482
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
         Left            =   480
         TabIndex        =   19
         Top             =   960
         Width           =   1485
      End
   End
   Begin VB.Frame Frame2 
      Height          =   615
      Left            =   0
      TabIndex        =   13
      Top             =   2040
      Width           =   6975
      Begin VB.CheckBox chkStaffPaySlip 
         Caption         =   "Staff "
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
         Height          =   285
         Left            =   221
         TabIndex        =   28
         Top             =   240
         Width           =   1155
      End
      Begin VB.CheckBox chkAttend 
         Caption         =   "Attendance"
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
         Left            =   2678
         TabIndex        =   27
         Top             =   240
         Width           =   1635
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Paid"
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
         Left            =   1440
         TabIndex        =   15
         Top             =   240
         Width           =   1125
      End
      Begin VB.CheckBox chkEmployeeCodeWise 
         Caption         =   "Employee Code Wise"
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
         Height          =   225
         Left            =   4560
         TabIndex        =   14
         Top             =   240
         Width           =   2205
      End
   End
   Begin VB.Frame frameCategory 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   615
      Left            =   0
      TabIndex        =   8
      Tag             =   "W"
      Top             =   840
      Width           =   6975
      Begin VB.CheckBox Chkall 
         Caption         =   "ALL"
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
         Left            =   4800
         TabIndex        =   31
         Top             =   240
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.OptionButton optWorkForce 
         Caption         =   "Work Force"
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
         Left            =   600
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1335
      End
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
         Left            =   2574
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   240
         Width           =   825
      End
   End
   Begin VB.CommandButton cmdRefresh 
      BackColor       =   &H00D8E9EC&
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
      Height          =   435
      Left            =   3835
      TabIndex        =   6
      Top             =   6240
      Width           =   1305
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00D8E9EC&
      Cancel          =   -1  'True
      Caption         =   "C&lose"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   390
      TabIndex        =   7
      Top             =   6240
      Width           =   1305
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
      Height          =   435
      Left            =   5400
      TabIndex        =   5
      Top             =   6240
      Width           =   1305
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   615
      Left            =   0
      TabIndex        =   9
      Tag             =   "W"
      Top             =   1440
      Width           =   6975
      Begin VB.OptionButton optSheet 
         Caption         =   "Sheet"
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
         Height          =   195
         Left            =   600
         TabIndex        =   2
         Top             =   240
         Value           =   -1  'True
         Width           =   1035
      End
      Begin VB.OptionButton optPaySlip 
         Caption         =   "Pay Slip"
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
         Height          =   195
         Left            =   2652
         TabIndex        =   3
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optSummary 
         Caption         =   "Summary"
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
         Height          =   195
         Left            =   4810
         TabIndex        =   4
         Top             =   240
         Width           =   1155
      End
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   12
      Top             =   6006
      Width           =   9880
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Advance Salary Information"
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
      Left            =   195
      TabIndex        =   11
      Top             =   240
      Width           =   4140
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   9880
   End
End
Attribute VB_Name = "frmrptAdvanceSalary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cboBankName_GotFocus()
cboBankName.Clear
Set r = New ADODB.Recordset
    StrRecord = "SELECT BankName FROM New_Bank_Name WHERE CompID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboBankName.AddItem r![BankName]
           r.MoveNext
        Loop
    End If
    r.Close
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub chkSetName_Click()
  If chkSetName.Value = 1 Then
    Me.width = 9906
    framName.Visible = True
  Else
    txtName1.Text = ""
    txtName2.Text = ""
    txtName3.Text = ""
    txtName4.Text = ""
    Me.width = 7072
    framName.Visible = False
  End If
End Sub

'Private Sub chkStaffPaySlip_Click()
'    If chkStaffPaySlip.Value = 1 Then chkBeneficiary.Enabled = True Else chkBeneficiary.Enabled = False
'End Sub

Private Sub chkStaffPaySlip_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkAttend_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkStatus_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbDepartment_Click()
    Call prcAddSubDepartment
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

'Private Sub cmbSubDepartment_Click()
'    If cmbDepartment.Text = "WET PROCESSING" And cmbSubDepartment.Text = "UNIT-3" Then
'        frameUnit3.Enabled = True
'    Else
'        frameUnit3.Enabled = False
'    End If
'End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdPreview_Click()

'If optStaff.Value = True Then
'   If Len(cboBankName) = 0 Then
'     MsgBox "Please, SELECT BANK ACCOUNT", vbOKOnly
'     cboBankName.SetFocus
'     Exit Sub
'   End If
'End If

' If fncBlank = True Then Exit Sub

On Error GoTo ErrorX:

Set r = New ADODB.Recordset
  
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM rptab;"
MainComm.Execute
        
MainComm.CommandText = "SET NOCOUNT ON INSERT INTO rptab(DEPT) VALUES ('" & cboBankName & "')"
MainComm.Execute
     
'      If cmbDepartment.Text <> "TRANSPORT" Then
      
'         txtNetAmount.Text = "0"
'           Set r = New ADODB.Recordset
'            StrRecord = "SELECT SUM(Advamount) AS SUMNETPAY FROM View_staff_advance where comid = " & CompanyID & " AND BankName = '" & cboBankName & "' AND Wstatus = '" & frameCategory.Tag & "';"
'            r.Open StrRecord, MainConn, adOpenStatic
'            If r.EOF = False And r.BOF = False Then
'                If r![SUMNETPAY] > 0 Then
'
'                txtNetAmount.Text = r![SUMNETPAY]
'                Else
'                txtNetAmount.Text = 0
'
'                End If
'            End If
'            r.Close
'
'        End If
'
     
    ''CONNECTION WITH CRYSTAL REPORT
'    Call prcConReport(CrystalReport1)
    
'    With CrystalReport1
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
'        Report.FormulaFields(0).Text = "''"
        'rptAdvanceSalaryEmpCodeWise.rpt
        
Dim QueryFilter As String

QueryFilter = ""

If Chkall.Value = 1 Then
  StrRecord = "SELECT dbo.Emp_Account.Accno, dbo.VIEW_Staff_Advance.ComID, dbo.VIEW_Staff_Advance.Name," _
            & " dbo.VIEW_Staff_Advance.Address, dbo.VIEW_Staff_Advance.EmpCode, dbo.VIEW_Staff_Advance.EmployeeName," _
            & " dbo.VIEW_Staff_Advance.Department, dbo.VIEW_Staff_Advance.Section, dbo.VIEW_Staff_Advance.Designation," _
            & " dbo.VIEW_Staff_Advance.MLeave, dbo.VIEW_Staff_Advance.MLeft, dbo.VIEW_Staff_Advance.Year," _
            & " dbo.VIEW_Staff_Advance.Month, dbo.VIEW_Staff_Advance.RatePay, dbo.VIEW_Staff_Advance.BasicSalary," _
            & " dbo.VIEW_Staff_Advance.AttDay, dbo.VIEW_Staff_Advance.Leave, dbo.VIEW_Staff_Advance.OTHrs," _
            & " dbo.VIEW_Staff_Advance.AttAmount, dbo.VIEW_Staff_Advance.OTAmount, dbo.VIEW_Staff_Advance.Fooddays," _
            & " dbo.VIEW_Staff_Advance.Foodpay, dbo.VIEW_Staff_Advance.Transallow, dbo.VIEW_Staff_Advance.AdvAmount," _
            & " dbo.VIEW_Staff_Advance.OneT, dbo.VIEW_Staff_Advance.FiveH, dbo.VIEW_Staff_Advance.OneH," _
            & " dbo.VIEW_Staff_Advance.STATUS, dbo.VIEW_Staff_Advance.WStatus, dbo.VIEW_Staff_Advance.BankName," _
            & " dbo.VIEW_Staff_Advance.BankAdd,   dbo.VIEW_Staff_Advance.HeldUp, dbo.New_Bank_Account.BankAccNo" _
            & " FROM dbo.Emp_Account INNER JOIN dbo.New_Bank_Account ON dbo.Emp_Account.BankID = dbo.New_Bank_Account.BankID" _
            & " RIGHT OUTER JOIN dbo.VIEW_Staff_Advance ON dbo.Emp_Account.Empcode = dbo.VIEW_Staff_Advance.EmpCode" _
            & " WHERE VIEW_Staff_Advance.ComID=" & CompanyID & " And VIEW_Staff_Advance.Wstatus='" & FrameCategory.Tag & "' AND VIEW_Staff_Advance.Year='" & PeriodYear & "' AND VIEW_Staff_Advance.Month='" & cboMonthName.Text & "'"
  
  If cboBankName.Text <> "" Then
    If cboBankName.Text = "=N/A=" Then
      QueryFilter = QueryFilter + " AND( VIEW_Staff_Advance.BankName IN (NULL,'','=N/A=') OR  VIEW_Staff_Advance.BankName IS NULL OR Emp_Account.HeldUp NOT IN ('YES','Y'))"
    Else
      QueryFilter = QueryFilter + " AND VIEW_Staff_Advance.BankName='" & cboBankName.Text & "'"
      QueryFilter = QueryFilter + " AND Emp_Account.AccNo IS NOT NULL AND Emp_Account.AccNo<>''"
      QueryFilter = QueryFilter + " AND Emp_Account.HeldUp IN ('NO','N')"
    End If
  End If
  
  If cmbDepartment.Text <> "" Then
    QueryFilter = QueryFilter + " AND VIEW_Staff_Advance.Department='" & cmbDepartment.Text & "'"
  End If
  
  If cmbSubDepartment.Text <> "" Then
    QueryFilter = QueryFilter + " AND VIEW_Staff_Advance.Section='" & cmbSubDepartment.Text & "'"
  End If

  Dim QuerySum As String
  
  QuerySum = "Select sum(dbo.VIEW_Staff_Advance.AdvAmount ) AS SUMNETPAY FROM dbo.Emp_Account INNER JOIN" _
           & " dbo.New_Bank_Account ON dbo.Emp_Account.BankID = dbo.New_Bank_Account.BankID RIGHT OUTER JOIN" _
           & " dbo.VIEW_Staff_Advance ON dbo.Emp_Account.Empcode = dbo.VIEW_Staff_Advance.EmpCode" _
           & " WHERE VIEW_Staff_Advance.ComID=" & CompanyID & " And VIEW_Staff_Advance.Wstatus='" & FrameCategory.Tag & "'"
  QuerySum = QuerySum + QueryFilter
  
  txtNetAmount.Text = "0"

  r.Open QuerySum, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    If r![SUMNETPAY] > 0 Then
      txtNetAmount.Text = Round(r![SUMNETPAY])
    Else
      txtNetAmount.Text = "0"
    End If
  End If
  r.Close
  
  If ChkBankForwarding.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "ADVANCE\rptBank_Forwarding.rpt")
    Mysql = StrRecord + QueryFilter
    Report.FormulaFields.GetItemByName("Param").Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
  ElseIf ChkBankStatement.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "ADVANCE\rptBank_Statement.rpt")
    Mysql = StrRecord + QueryFilter
    Report.FormulaFields.GetItemByName("Param").Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
  ElseIf optStaff.Value = True And chkBenCopy.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "ADVANCE\rptSalary_PaySlip_Ben.rpt")
  End If

Else
  
  If optSheet.Value = True Then
    If chkAttend.Value = 0 Then
      If chkEmployeeCodeWise.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "rptAdvanceSalaryEmpCodeWise.rpt")
      
      ElseIf chkEmployeeCodeWise.Value = 0 Then
        Set Report = Appl.OpenReport(ReportPath & "rptAdvanceSalary.rpt")
      End If
      
      If boJRMgt = True Then
        If Len(cmbSubDepartment.Text) = 0 Then
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = 'J' Order By EmpCode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
        Else
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = 'J' Order By EmpCode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
        End If
      
      Else
        If Len(cmbDepartment.Text) = 0 Then
          If chkEmployeeCodeWise.Value = 0 Then
            If (cboBankName.Text <> "") Then
              If cboBankName.Text = "=N/A=" Then
                Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND ( BANKNAME IS NULL OR  BANKNAME IN (NULL,'','=N/A=') OR LEFT(HeldUp,1)='Y') Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
              Else
                Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & "  AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND (BANKNAME  = '" & cboBankName & "' AND LEFT(HeldUp,1)='N') Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
              End If
            Else
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            End If
          Else
            Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
          End If
        
        ElseIf Len(cmbSubDepartment.Text) = 0 Then
          If chkEmployeeCodeWise.Value = 0 Then
            If (cboBankName.Text <> "") Then
              If cboBankName.Text = "=N/A=" Then
                Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND ( BANKNAME IS NULL OR  BANKNAME IN (NULL,'','=N/A=') OR LEFT(HeldUp,1)='Y') Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
              Else
                Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND (BANKNAME  = '" & cboBankName & "' AND LEFT(HeldUp,1)='N')Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
              End If
            Else
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            End If
          Else
            Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
          End If
        Else
          If (cboBankName.Text <> "") Then
            If cboBankName.Text = "=N/A=" Then
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND ( BANKNAME IS NULL OR  BANKNAME IN (NULL,'','=N/A=') OR LEFT(HeldUp,1)='Y') Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            Else
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND (BANKNAME  = '" & cboBankName & "' AND LEFT(HeldUp,1)='N')Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            End If
          Else
            Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By Section, empcode"  'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
          End If
        End If
      End If
    
    Else
      Set Report = Appl.OpenReport(ReportPath & "rptAdvanceSalary_Attendance.rpt")
      If boJRMgt = True Then
        If Len(cmbSubDepartment.Text) = 0 Then
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND Wstatus = '" & FrameCategory.Tag & "' Order By Section, EmpCode"
        Else
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND Wstatus = '" & FrameCategory.Tag & "' Order By EmpCode"
        End If
      Else
        If cmbDepartment <> "WET PROCESSING" Then
          If Len(cmbDepartment.Text) = 0 Then
            Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
          Else
            If Len(cmbSubDepartment.Text) = 0 Then
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND Wstatus = '" & FrameCategory.Tag & "' Order By Section, EmpCode " 'SUBSTRING(EMPCODE,3,1),Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            Else
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Wstatus = '" & FrameCategory.Tag & "' Order By EmpCode" ' SUBSTRING(EMPCODE,3,1),Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            End If
          End If
        Else
          If Trim(cmbDepartment.Text) = "WET PROCESSING" Then
            If Len(cmbSubDepartment.Text) = 0 Then
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = 0 AND Wstatus = '" & FrameCategory.Tag & "'   Order By Section, EmpCode" 'SUBSTRING(EMPCODE,3,1),Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            Else
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND STATUS = 0 AND Wstatus = '" & FrameCategory.Tag & "'  Order By EmpCode" 'SUBSTRING(EMPCODE,3,1),Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            End If
          Else
            If Len(cmbSubDepartment.Text) = 0 Then
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = 0 AND Wstatus = '" & FrameCategory.Tag & "' Order By Section, EmpCode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            Else
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND STATUS = 0 AND Wstatus = '" & FrameCategory.Tag & "' Order By EmpCode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            End If
          End If
        End If
      End If
    End If
  
  ElseIf optPaySlip.Value = True Then
    
    If chkStaffPaySlip.Value = 0 Then
      If Len(cmbDepartment.Text) = 0 Then
        If chkEmployeeCodeWise.Value = 0 Then
          If (cboBankName.Text <> "") Then
            If cboBankName.Text = "=N/A=" Then
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND ( BANKNAME IS NULL OR  BANKNAME IN (NULL,'','=N/A=') OR LEFT(HeldUp,1)='Y') Order By DEPARTMENT,Section, empcode"
              StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND ( BANKNAME IS NULL OR  BANKNAME IN (NULL,'','=N/A=') OR LEFT(HeldUp,1)='Y')"
            Else
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & "  AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND (BANKNAME  = '" & cboBankName & "' AND LEFT(HeldUp,1)='N') Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
              StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & "  AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND (BANKNAME  = '" & cboBankName & "' AND LEFT(HeldUp,1)='N')"
            End If
          Else
            Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "'"
          End If
        Else
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
          StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "'"
        End If
      
      ElseIf Len(cmbSubDepartment.Text) = 0 Then
        If chkEmployeeCodeWise.Value = 0 Then
          If (cboBankName.Text <> "") Then
            If cboBankName.Text = "=N/A=" Then
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND ( BANKNAME IS NULL OR  BANKNAME IN (NULL,'','=N/A=')) Order By DEPARTMENT,Section,empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
              StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND (BANKNAME IS NULL OR  BANKNAME IN (NULL,'','=N/A='))"
            Else
              Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND BANKNAME  = '" & cboBankName & "' Order By DEPARTMENT,Section,empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
              StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND BANKNAME  = '" & cboBankName & "'"
            End If
          Else
            Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "'"
          End If
        Else
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
          StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "'"
        End If
      Else
        If (cboBankName.Text <> "") Then
          If cboBankName.Text = "=N/A=" Then
            Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND ( BANKNAME IS NULL OR  BANKNAME IN (NULL,'','=N/A=') OR LEFT(HeldUp,1)='Y') Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND (BANKNAME IS NULL OR  BANKNAME IN (NULL,'','=N/A=') OR LEFT(HeldUp,1)='Y')"
          Else
            Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND (BANKNAME  = '" & cboBankName & "' AND LEFT(HeldUp,1)='N') Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
            StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND (BANKNAME  = '" & cboBankName & "' AND LEFT(HeldUp,1)='N')"
          End If
        Else
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By Section, empcode"  'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
          StrRecord = "Select SUM(AdvAmount) AS AdvAmount from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "'"
        End If
      End If
    
      txtNetAmount.Text = "0"
      r.Open StrRecord, MainConn, adOpenStatic
      If IsNull(r![AdvAmount]) = True Then
        txtNetAmount.Text = "0"
      Else
        txtNetAmount.Text = r![AdvAmount]
      End If
      r.Close
    
      If optWorkForce.Value = True And chkPaySlipB.Value = 1 Then
        If cboBankName.Text = "=N/A=" Then
          Set Report = Appl.OpenReport(ReportPath & "ADVANCE\rptPaySlip_Bangla_New.rpt")
        Else
          Set Report = Appl.OpenReport(ReportPath & "ADVANCE\rptPaySlip_Bangla_New_Bank.rpt")
        End If
      
      ElseIf optStaff.Value = True And chkPaySlipM.Value = 1 Then
        ''If cboBankName.Text = "=N/A=" Then
        ''  Set Report = Appl.OpenReport(ReportPath & "pay slip for staff multiP_NA_New.rpt")
        ''Else
          Set Report = Appl.OpenReport(ReportPath & "ADVANCE\rptPaySlip_Staff_Multi_Bank.rpt")
        ''End If
        
      ElseIf ChkBankForwarding.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "ADVANCE\rptBank_Forwarding.rpt")
        ''Report.FormulaFields(6).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
        Report.FormulaFields.GetItemByName("Param").Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
      
      ElseIf ChkBankStatement.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "ADVANCE\rptBank_Statement_New.rpt")
        ''Report.FormulaFields(7).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
        Report.FormulaFields.GetItemByName("Param").Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
      ElseIf chkBenCopy.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "ADVANCE\rptSalary_PaySlip_Ben.rpt")
      ElseIf chkStaffPaySlip.Value = 0 Then
        Set Report = Appl.OpenReport(ReportPath & "rptAdvanceSalaryPaySlip.rpt")
      Else
        Set Report = Appl.OpenReport(ReportPath & "rptAdvanceSalaryPaySlipStaff.rpt")
      End If
    
    Else
      
      If Len(cmbDepartment.Text) = 0 Then
        Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND BankName = '" & cboBankName & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' and WStatus = '" & FrameCategory.Tag & "' ORDER BY DEPARTMENT,SECTION,EMPCODE "
      Else
        If Len(cmbSubDepartment.Text) = 0 Then
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND BankName = '" & cboBankName & "' and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' and WStatus = '" & FrameCategory.Tag & "' ORDER BY DEPARTMENT,SECTION,EMPCODE "
        Else
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND BankName = '" & cboBankName & "' and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' and WStatus = '" & FrameCategory.Tag & "' ORDER BY DEPARTMENT,SECTION,EMPCODE "
        End If
      End If
    End If
  
  ElseIf optSummary.Value = True Then
    Set Report = Appl.OpenReport(ReportPath & "rptAdvanceSalarySum.rpt")
    If boJRMgt = False Then
      If chkStatus.Value = 0 Then
        If (cboBankName.Text <> "") Then
          If cboBankName.Text = "=N/A=" Then
            Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND ( BANKNAME IS NULL OR  BANKNAME IN (NULL,'','=N/A=') OR LEFT(HeldUp,1)='Y') Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
          Else
            Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & "  AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' AND (BANKNAME  = '" & cboBankName & "' AND LEFT(HeldUp,1)='N') Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
          End If
        Else
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND STATUS = " & chkStatus.Value & " AND Wstatus = '" & FrameCategory.Tag & "' Order By DEPARTMENT,Section, empcode" 'Cast(Substring(EmpCode,4, len(EmpCode)) as Numeric)"
        End If
      Else
        If Len(cmbSubDepartment.Text) > 0 Then
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "' AND Month='" & cboMonthName.Text & "' AND Wstatus = '" & FrameCategory.Tag & "'and Status= 1 ORDER BY DEPARTMENT, SECTION"
        ElseIf Len(cmbDepartment.Text) > 0 Then
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND Wstatus = '" & FrameCategory.Tag & "' and Status=1 ORDER BY DEPARTMENT, SECTION"
        Else
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " ' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' AND Wstatus = '" & FrameCategory.Tag & "' Status = 1  ORDER BY DEPARTMENT, SECTION"
        End If
      End If
    Else
      If chkStatus.Value = 0 Then
        If Len(cmbSubDepartment.Text) > 0 Then
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "'  and Status = 0 and WStatus = 'J'  ORDER BY DEPARTMENT, SECTION"
        ElseIf Len(cmbDepartment.Text) > 0 Then
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "'  and Status = 0 and WStatus = 'J' ORDER BY DEPARTMENT, SECTION"
        Else
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & " and  Status= 0 and WStatus = 'J' ORDER BY DEPARTMENT, SECTION"
        End If
      Else
        If Len(cmbSubDepartment.Text) > 0 Then
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' and Section = '" & Trim(cmbSubDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' and Status= 1 and WStatus = 'J' ORDER BY DEPARTMENT, SECTION"
        ElseIf Len(cmbDepartment.Text) > 0 Then
          Mysql = " Select * from VIEW_Staff_Advance where comid = " & CompanyID & " and Department = '" & Trim(cmbDepartment.Text) & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & "' and Status= 1 and WStatus = 'J' ORDER BY DEPARTMENT, SECTION"
        Else
          Mysql = " Select * from VIEW_Staff_Advance  where Status = 1 " & "' AND Year='" & PeriodYear & "'AND Month='" & cboMonthName.Text & " and WStatus = 'J' ORDER BY DEPARTMENT, SECTION"
        End If
      End If
    End If
  End If
End If

Set Rs_rpt = New ADODB.Recordset

Rs_rpt.Open Mysql, MainConn, adOpenStatic
        
Report.Database.SetDataSource Rs_rpt
Report.DiscardSavedData

If optPaySlip.Value = True And ChkBankStatement.Value = 1 Then
  Report.ParameterFields.GetItemByName("SetName1").AddCurrentValue txtName1.Text
  Report.ParameterFields.GetItemByName("SetName2").AddCurrentValue txtName2.Text
  Report.ParameterFields.GetItemByName("SetName3").AddCurrentValue txtName3.Text
  Report.ParameterFields.GetItemByName("SetName4").AddCurrentValue txtName4.Text
End If

frmMainReport.CRVIEWER.Refresh
frmMainReport.CRVIEWER.ReportSource = Report
frmMainReport.CRVIEWER.ViewReport
frmMainReport.Show 1

ErrorX:
If Err.Number <> 0 Then MsgBox Err.Description, vbCritical, App.Title
Set r = Nothing
End Sub

Private Sub cmdRefresh_Click()
    optSheet.Value = True
    cmbDepartment.ListIndex = -1
    cmbSubDepartment.Clear
    cmbDepartment.SetFocus
End Sub

Private Sub Form_Load()
On Error GoTo x
    Move (Screen.width - width) / 2, (Screen.Height - Height) / 2
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn

    Call prcAddDepartment
    Call prcMonthName(cboMonthName)
    cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
     
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    
'    If r![JRmgt] = 1 Then
'    optJrMgt.Enabled = True
'    Else
'    optJrMgt.Enabled = False
'    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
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

Private Sub Form_Unload(Cancel As Integer)
    Set frmrptAdvance = Nothing
End Sub

Public Function fncBlank() As Boolean
fncBlank = True
    If optSummary.Value = False Then
        If Len(cmbDepartment.Text) = 0 Then
            MsgBox "You should provide department name", vbCritical, App.Title
            cmbDepartment.SetFocus
            Exit Function
        End If
        
''        If Len(cmbSubDepartment.Text) = 0 Then
''            MsgBox "You should provide sub department name", vbCritical, App.Title
''            cmbSubDepartment.SetFocus
''            Exit Function
''        End If
    End If
fncBlank = False
End Function

Private Sub optA_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optB_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optC_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optPaySlip_Click()
    chkStaffPaySlip.Enabled = True
    chkStatus.Enabled = False
    chkAttend.Enabled = False
End Sub

Private Sub optPaySlip_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSheet_Click()
    chkStaffPaySlip.Enabled = False
    chkStatus.Enabled = True
    chkAttend.Enabled = True
End Sub

Private Sub optSheet_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSummary_Click()
    chkStaffPaySlip.Enabled = False
    chkStatus.Enabled = True
    chkAttend.Enabled = False
End Sub

Private Sub optSummary_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorkForce_Click()
    FrameCategory.Tag = "W"
End Sub

Private Sub optWorkForce_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
