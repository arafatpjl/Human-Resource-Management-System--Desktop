VERSION 5.00
Begin VB.Form frmEditSubDept 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4693
   ClientLeft      =   325
   ClientTop       =   1235
   ClientWidth     =   4966
   ControlBox      =   0   'False
   Icon            =   "frmEditSubDept.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4693
   ScaleWidth      =   4966
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Height          =   415
      Left            =   3840
      TabIndex        =   12
      Top             =   4080
      Width           =   975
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
      Height          =   415
      Left            =   1560
      TabIndex        =   4
      Top             =   4080
      Width           =   975
   End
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
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   360
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1560
      Width           =   4215
   End
   Begin VB.ComboBox cboSubDept 
      BackColor       =   &H00FFFFFF&
      DataSource      =   "Data1"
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
      Left            =   360
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2400
      Width           =   4215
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
      Height          =   415
      Left            =   2640
      TabIndex        =   3
      Top             =   4080
      Width           =   1095
   End
   Begin VB.CommandButton cmdEditGroup 
      BackColor       =   &H00C0C000&
      Caption         =   "Edit &Dept."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   240
      TabIndex        =   5
      Top             =   4080
      Width           =   1215
   End
   Begin VB.TextBox txtSubDept 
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
      Height          =   315
      Left            =   360
      MaxLength       =   50
      TabIndex        =   2
      Top             =   3240
      Width           =   4215
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   11
      Top             =   3720
      Width           =   5055
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Edit Sub Department"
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
      Left            =   120
      TabIndex        =   10
      Top             =   240
      Width           =   3135
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   5055
   End
   Begin VB.Label Label15 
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
      Left            =   360
      TabIndex        =   8
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label Label19 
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
      Left            =   360
      TabIndex        =   7
      Top             =   2040
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "New Name of Sub Dept."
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
      Left            =   360
      TabIndex        =   6
      Top             =   2880
      Width           =   2055
   End
End
Attribute VB_Name = "frmEditSubDept"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  SubDeptName cboSubDept, cboDept
End Sub

Private Sub cmdClose_Click()
Unload Me
Set frmEditSubDept = Nothing
End Sub

Private Sub cmdDelete_Click()

Dim boDelete As Boolean
boDelete = True
    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
If Len(cboDept) = 0 Then
  MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If Len(cboSubDept) = 0 Then
  MsgBox "Select Name of Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

If MsgBox("Are You sure to Delete Sub Department", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub

Set r = New ADODB.Recordset
StrRecord = "SELECT Section FROM Employee_Information WHERE ComID=" & CompanyID & " AND Section='" & cboSubDept.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  boDelete = False
End If
r.Close
  
StrRecord = "SELECT SubDeptName FROM Salary_And_Wages WHERE ComID=" & CompanyID & " AND SubDeptName='" & cboSubDept.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  boDelete = False
End If
r.Close

If boDelete = False Then
  MsgBox "This record cannot be Deleted", vbInformation, cnstMsgInfo
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 1
MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON Insert Into Sub_Dept_Name_DelEdit Select ComID,SubDeptName,DeptName,Status," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() FROM Sub_Dept_Name WHERE ComID=" & CompanyID & "AND SubDeptName='" & cboSubDept.Text & "';"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Sub_Dept_Name WHERE ComID=" & CompanyID & "AND SubDeptName='" & cboSubDept.Text & "';"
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

Screen.MousePointer = vbDefault
Set r = Nothing

MsgBox "Successfully Deleted", vbInformation, cnstMsgInfo

SubDeptName cboSubDept, cboDept
cboSubDept.SetFocus

End Sub

Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEditSubDept = Nothing
End Sub

Private Sub txtSubDept_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtSubDept_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtSubDept_LostFocus()
If Len(txtSubDept) = 0 Then Exit Sub
txtSubDept.Text = Trim(UCase(txtSubDept.Text))
Set r = New ADODB.Recordset
StrRecord = "SELECT SubDeptName FROM Sub_Dept_Name WHERE ComID=" & CompanyID & "" _
          & " AND DeptName='" & cboDept.Text & "' AND SubDeptName='" & txtSubDept.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Duplicate Name of Sub Department", vbInformation, cnstMsgInfo
  txtSubDept.SetFocus
End If
Set r = Nothing
End Sub
Private Sub cmdEditGroup_Click()
  Unload Me
  frmEditDept.Show 1
End Sub
Private Sub cmdSave_Click()
        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
If Len(cboDept) = 0 Then
  MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If Len(cboSubDept) = 0 Then
  MsgBox "Select Name of Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If
If Len(txtSubDept) = 0 Then
  MsgBox "Type Name of Sub Department", vbInformation, cnstMsgInfo
  txtSubDept.SetFocus
  Exit Sub
End If

If MsgBox("Are You sure to Modify the Name of Sub Department?", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 2
MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON Insert Into Sub_Dept_Name_DelEdit  Select ComID,SubDeptName,DeptName,Status," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() from Sub_Dept_Name" _
      & " WHERE ComID=" & CompanyID & " AND DeptName='" & cboDept.Text & "' AND SubDeptName='" & cboSubDept.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Sub_Dept_Name SET SubDeptName='" & txtSubDept & "',DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE()" _
      & " WHERE ComID=" & CompanyID & " AND DeptName='" & cboDept.Text & "' AND SubDeptName='" & cboSubDept.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET Section='" & txtSubDept & "'" _
      & " WHERE ComID=" & CompanyID & " AND Department='" & cboDept.Text & "' AND Section='" & cboSubDept.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET SubDeptName='" & txtSubDept & "'" _
      & " WHERE ComID=" & CompanyID & "AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET SubDeptName='" & txtSubDept & "'" _
      & " WHERE ComID=" & CompanyID & "AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET SubDeptName='" & txtSubDept & "'" _
      & " WHERE ComID=" & CompanyID & "AND DeptName='" & cboDept.Text & "'AND SubDeptName='" & cboSubDept.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Pay_Advice_Officer SET SubDept='" & txtSubDept & "'" _
      & " WHERE ComID=" & CompanyID & "AND Dept='" & cboDept.Text & "'AND SubDept='" & cboSubDept.Text & "';"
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

Screen.MousePointer = vbDefault

MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

txtSubDept = ""
SubDeptName cboSubDept, cboDept
cboSubDept.SetFocus

End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Edit Sub Department"
  DeptName cboDept
End Sub
