VERSION 5.00
Begin VB.Form frmPFMemberEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6266
   ClientLeft      =   1885
   ClientTop       =   1950
   ClientWidth     =   5655
   ControlBox      =   0   'False
   Icon            =   "frmPFMemberEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6266
   ScaleWidth      =   5655
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameCategory 
      Caption         =   "  Employee Category  "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   120
      TabIndex        =   31
      Tag             =   "W"
      Top             =   960
      Width           =   5415
      Begin VB.OptionButton optSRMgt 
         Caption         =   "SR. Mgt"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   4080
         TabIndex        =   35
         Top             =   240
         Visible         =   0   'False
         Width           =   1155
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Worker"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   240
         TabIndex        =   34
         Top             =   270
         Value           =   -1  'True
         Width           =   1155
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   1560
         TabIndex        =   33
         Top             =   270
         Width           =   1005
      End
      Begin VB.OptionButton optJRMgt 
         Caption         =   "JR. Mgt"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2760
         TabIndex        =   32
         Top             =   270
         Visible         =   0   'False
         Width           =   1155
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3495
      Left            =   120
      TabIndex        =   6
      Top             =   1680
      Width           =   5415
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
         Left            =   1800
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   16
         ToolTipText     =   "Employee Code No."
         Top             =   1140
         Width           =   3375
      End
      Begin VB.TextBox txtEmpName 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   15
         Top             =   1530
         Width           =   3375
      End
      Begin VB.TextBox txtJoiningDate 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   2310
         Width           =   2115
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
         Left            =   1800
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   13
         ToolTipText     =   "Sub Department"
         Top             =   750
         Width           =   3375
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
         Left            =   1800
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         ToolTipText     =   "Department"
         Top             =   360
         Width           =   3375
      End
      Begin VB.ComboBox cboMonth 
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
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   11
         ToolTipText     =   "Sub Department"
         Top             =   2700
         Width           =   2115
      End
      Begin VB.TextBox txtYear 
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
         ForeColor       =   &H00800080&
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   3990
         MaxLength       =   4
         TabIndex        =   10
         Top             =   2700
         Width           =   1155
      End
      Begin VB.TextBox txtDesignation 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   1920
         Width           =   2115
      End
      Begin VB.TextBox txtYes 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   3990
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   1920
         Visible         =   0   'False
         Width           =   1185
      End
      Begin VB.CheckBox chkCancel 
         Caption         =   "PF Membership Held Up"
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
         Left            =   1800
         TabIndex        =   7
         Top             =   3120
         Width           =   2355
      End
      Begin VB.Label Label17 
         Caption         =   "Name"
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
         TabIndex        =   30
         Top             =   1530
         Width           =   495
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
         Index           =   1
         Left            =   1560
         TabIndex        =   29
         Top             =   1530
         Width           =   255
      End
      Begin VB.Label Label11 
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
         Left            =   1560
         TabIndex        =   28
         Top             =   1140
         Width           =   255
      End
      Begin VB.Label Label9 
         Caption         =   "Employee Code"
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
         TabIndex        =   27
         Top             =   1140
         Width           =   1335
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
         Index           =   2
         Left            =   1560
         TabIndex        =   26
         Top             =   1920
         Width           =   255
      End
      Begin VB.Label Label2 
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
         TabIndex        =   25
         Top             =   1920
         Width           =   1095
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
         Index           =   4
         Left            =   1560
         TabIndex        =   24
         Top             =   2310
         Width           =   255
      End
      Begin VB.Label Label4 
         Caption         =   "Date of Joining"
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
         TabIndex        =   23
         Top             =   2310
         Width           =   1335
      End
      Begin VB.Label Label60 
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
         Left            =   1560
         TabIndex        =   22
         Top             =   750
         Width           =   255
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
         TabIndex        =   21
         Top             =   750
         Width           =   1425
      End
      Begin VB.Label Label58 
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
         Left            =   120
         TabIndex        =   20
         Top             =   360
         Width           =   1095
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
         Index           =   5
         Left            =   1560
         TabIndex        =   19
         Top             =   360
         Width           =   255
      End
      Begin VB.Label Label1 
         Caption         =   "Effect from"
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
         Top             =   2700
         Width           =   1335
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
         Left            =   1560
         TabIndex        =   17
         Top             =   2700
         Width           =   255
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
      Left            =   870
      TabIndex        =   2
      Top             =   5700
      Width           =   1125
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Save"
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
      Left            =   3270
      TabIndex        =   0
      Top             =   5700
      Width           =   1125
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
      Left            =   2070
      TabIndex        =   1
      Top             =   5700
      Width           =   1125
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      ForeColor       =   &H00000000&
      Height          =   975
      Left            =   0
      TabIndex        =   5
      Top             =   5280
      Width           =   5775
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "PF Member Entry"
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
      Height          =   390
      Left            =   -90
      TabIndex        =   4
      Top             =   240
      Width           =   3060
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      ForeColor       =   &H00000000&
      Height          =   975
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   5775
   End
End
Attribute VB_Name = "frmPFMemberEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboEmpCode_Click()
  If Len(cboEmpCode) = 0 Then Exit Sub
  Set r = New ADODB.Recordset
  StrRecord = "SELECT Name,JoiningDate,Designation FROM Employee_Information" _
            & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    txtEmpName.Text = r![Name]
    txtDesignation.Text = r![Designation]
    txtJoiningDate.Text = Format(r![JoiningDate], cnstDtFrmtI)
  End If
  r.Close
    
  cboMonth.ListIndex = -1
  TxtYear.Text = ""
  txtYes.Text = "NO"
  chkCancel.Value = 0
  
  StrRecord = "SELECT PFMember,PFMonth,PFYear FROM New_Emp_PF_Member WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    cboMonth.Text = r![PFMonth]
    TxtYear.Text = r![PFYear]
    txtYes.Text = "YES"
    If r![PFMember] = False Then
      chkCancel.Value = 1
      cboMonth.ListIndex = -1
      TxtYear.Text = ""
    End If
  End If
  r.Close
  Set r = Nothing
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_LostFocus()
  If Len(cboSubDept) = 0 Then Exit Sub
'  If boJRMgt = True And boSRMgt = True Then
'    ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, ""
'  ElseIf boJRMgt = True Then
'    ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "J"
'  Else
'    If Mid(cboDept.Text, 1, 5) = "STAFF" Then
'        ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "F"
'    ElseIf cboDept.Text = "TRANSPORT" Then
'        ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "F"
'    Else
        ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, FrameCategory.Tag
'    End If
'  End If
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdDelete_Click()
    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
If txtYes.Text = "NO" Then
  MsgBox "Employee not found to Delete", vbInformation, cnstMsgInfo
  Exit Sub
End If

If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "') AND (Subs<>0));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "This record cannot be Deleted", vbInformation, cnstMsgInfo
  Exit Sub
End If
r.Close

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 1
MainConn.BeginTrans
MainComm.CommandText = "SET NOCOUNT ON Insert Into New_Emp_PF_Member_DelEdit Select ComID,EmpCode,PFMember,PFMonth,PFYear," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() FROM New_Emp_PF_Member WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM New_Emp_PF_Member WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
MainComm.Execute

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

MsgBox "Successfully Deleted", vbInformation, cnstMsgInfo

txtEmpName.Text = ""
txtJoiningDate.Text = ""
txtDesignation.Text = ""
cboMonth.ListIndex = -1
TxtYear.Text = ""
txtYes.Text = ""
chkCancel.Value = 0
cboEmpCode.SetFocus
Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdSave_Click()
        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
If Len(cboEmpCode) = 0 Then
  MsgBox "Select Name of Employee", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If
If Len(cboMonth) = 0 Then
  MsgBox "Select from the Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If Len(TxtYear) = 0 Then
  MsgBox "Type from the Year", vbInformation, cnstMsgInfo
  TxtYear.SetFocus
  Exit Sub
End If

If chkCancel.Value = 1 Then
  If MsgBox("Are you sure to Held Up PF Membership", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
Else
  If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 0
MainConn.BeginTrans

If txtYes.Text = "YES" Then
  If chkCancel.Value = 1 Then
  
'    MainComm.CommandText = "SET NOCOUNT ON UPDATE New_Emp_PF_Member SET PFMember = 0 WHERE ((EmpCode = '" & cboEmpCode.Text & "') AND (ComID = " & CompanyID & "));"
'    MainComm.Execute

    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM New_Emp_PF_Member WHERE ((EmpCode = '" & cboEmpCode.Text & "') AND (ComID = " & CompanyID & "));"
    MainComm.Execute
    
  Else
    MainComm.CommandText = "SET NOCOUNT ON UPDATE New_Emp_PF_Member SET PFMember = 1,PFMonth='" & cboMonth.Text & "',PFYear='" & TxtYear.Text & "' WHERE ((EmpCode = '" & cboEmpCode.Text & "') AND (ComID = " & CompanyID & "));"
    MainComm.Execute
  End If
  
Else
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO New_Emp_PF_Member(ComID,EmpCode,PFMember,PFMonth,PFYear,DeleteRow,UserId,IDNo,EntryDate,EntryTime)" _
        & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "',1,'" & cboMonth.Text & "','" & TxtYear.Text & "'," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
  MainComm.Execute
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

txtEmpName.Text = ""
txtJoiningDate.Text = ""
txtDesignation.Text = ""
cboMonth.ListIndex = -1
TxtYear.Text = ""
txtYes.Text = ""
chkCancel.Value = 0
cboEmpCode.SetFocus
Screen.MousePointer = vbDefault
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Employee PF Member Entry"
  DeptName cboDept
  prcMonthName cboMonth
  Set r = New ADODB.Recordset
StrRecord = "SELECT DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r![DelStatus] = 1 Then
  cmdDelete.Enabled = True
  Else
   cmdDelete.Enabled = False
End If
r.Close
Set r = Nothing


Set R1 = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    R1.Open StrRecord, MainConn, adOpenStatic
    If R1![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If R1![JRmgt] = 1 Then
    optJrMgt.Enabled = True
    Else
    optJrMgt.Enabled = False
    End If
    If R1![SRmgt] = 1 Then
    optSrMgt.Enabled = True
    Else
    optSrMgt.Enabled = False
    End If
    If R1![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   R1.Close
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmPFMemberEntry = Nothing
End Sub

Private Sub optJrMgt_Click()
FrameCategory.Tag = "J"
End Sub

Private Sub optStaff_Click()
FrameCategory.Tag = "F"
End Sub

Private Sub optWorker_Click()
FrameCategory.Tag = "W"
End Sub

Private Sub txtDesignation_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtYear_LostFocus()
  If Len(TxtYear) = 0 Then Exit Sub
  TxtYear.Text = Trim(TxtYear.Text)
''  If CInt(txtYear.Text) < 2003 Or CInt(txtYear.Text) > 2015 Then
''    MsgBox "Year must be between '2003' and '2015'", vbInformation, cnstMsgInfo
''    txtYear.SetFocus
''  End If
End Sub
