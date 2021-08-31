VERSION 5.00
Begin VB.Form frmEmpInOutEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5190
   ClientLeft      =   6975
   ClientTop       =   2505
   ClientWidth     =   5865
   Icon            =   "frmEmpShiftEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5190
   ScaleWidth      =   5865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkEmpOn 
      Caption         =   "Emp Attend. On"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   225
      Left            =   4260
      TabIndex        =   31
      Top             =   3060
      Width           =   1485
   End
   Begin VB.CheckBox chkEmpOff 
      Caption         =   "Emp Attend. Off"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   225
      Left            =   4260
      TabIndex        =   30
      Top             =   2790
      Width           =   1485
   End
   Begin VB.CheckBox chkOT 
      Caption         =   "Allow 100% OT"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   4260
      TabIndex        =   29
      Top             =   3390
      Width           =   1485
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
      Caption         =   "&Delete"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4350
      TabIndex        =   10
      Top             =   4620
      Width           =   1215
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   2970
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   27
      Top             =   4770
      Width           =   1035
   End
   Begin VB.CheckBox chkMulti 
      Caption         =   "Update Multiple Employee"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   285
      Left            =   3510
      TabIndex        =   26
      Top             =   120
      Width           =   2175
   End
   Begin VB.TextBox txtOut 
      Alignment       =   2  'Center
      BackColor       =   &H80000016&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4260
      MaxLength       =   5
      TabIndex        =   7
      Top             =   2370
      Width           =   1365
   End
   Begin VB.TextBox txtIn 
      Alignment       =   2  'Center
      BackColor       =   &H80000016&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4260
      MaxLength       =   5
      TabIndex        =   6
      Top             =   1680
      Width           =   1365
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add to List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2820
      TabIndex        =   5
      Top             =   2220
      Width           =   1185
   End
   Begin VB.CommandButton cmdRemove 
      BackColor       =   &H00C0C000&
      Caption         =   "&Remove"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1380
      TabIndex        =   11
      Top             =   2220
      Width           =   1035
   End
   Begin VB.CommandButton cmdRemoveAll 
      BackColor       =   &H00C0C000&
      Caption         =   "Re&move All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   210
      TabIndex        =   12
      Top             =   2220
      Width           =   1095
   End
   Begin VB.ListBox lstEmpCode 
      Appearance      =   0  'Flat
      BackColor       =   &H80000016&
      Columns         =   3
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   2175
      ItemData        =   "frmEmpShiftEntry.frx":000C
      Left            =   210
      List            =   "frmEmpShiftEntry.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   23
      Top             =   2610
      Width           =   3795
   End
   Begin VB.ComboBox cboToCode 
      BackColor       =   &H80000016&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1590
      Sorted          =   -1  'True
      TabIndex        =   4
      Top             =   1770
      Width           =   2385
   End
   Begin VB.ComboBox cboSubDept 
      BackColor       =   &H80000016&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      Top             =   930
      Width           =   4035
   End
   Begin VB.ComboBox cboDept 
      BackColor       =   &H80000016&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      Top             =   510
      Width           =   4035
   End
   Begin VB.ComboBox cboEmpCode 
      BackColor       =   &H80000016&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      Top             =   1350
      Width           =   2385
   End
   Begin VB.TextBox txtDate 
      Alignment       =   2  'Center
      BackColor       =   &H80000016&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1590
      TabIndex        =   0
      Top             =   90
      Width           =   1815
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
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
      Height          =   375
      Left            =   4350
      TabIndex        =   8
      Top             =   3780
      Width           =   1215
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00C0C000&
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
      Height          =   375
      Left            =   4350
      TabIndex        =   9
      Top             =   4200
      Width           =   1215
   End
   Begin VB.Label lblTotal 
      Caption         =   "Total : "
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
      Left            =   2340
      TabIndex        =   28
      Top             =   4800
      Width           =   615
   End
   Begin VB.Label Label5 
      Caption         =   "Time Out : "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   4260
      TabIndex        =   25
      Top             =   2100
      Width           =   945
   End
   Begin VB.Label Label3 
      Caption         =   "Time In : "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   4260
      TabIndex        =   24
      Top             =   1410
      Width           =   795
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      TabIndex        =   22
      Top             =   930
      Width           =   255
   End
   Begin VB.Label lblSubDept 
      Caption         =   "Sub Dept."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   210
      TabIndex        =   21
      Top             =   930
      Width           =   975
   End
   Begin VB.Label lblDept 
      Caption         =   "Department"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   210
      TabIndex        =   20
      Top             =   510
      Width           =   1095
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      TabIndex        =   19
      Top             =   510
      Width           =   255
   End
   Begin VB.Label lblTo 
      Alignment       =   2  'Center
      Caption         =   "To"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   720
      TabIndex        =   18
      Top             =   1770
      Width           =   435
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      TabIndex        =   17
      Top             =   1770
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Emp Code"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   210
      TabIndex        =   16
      Top             =   1350
      Width           =   975
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      TabIndex        =   15
      Top             =   1350
      Width           =   255
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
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
      TabIndex        =   14
      Top             =   60
      Width           =   255
   End
   Begin VB.Label Label2 
      Caption         =   "Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   210
      TabIndex        =   13
      Top             =   90
      Width           =   765
   End
End
Attribute VB_Name = "frmEmpInOutEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboEmpCode_Click()
  If Len(cboEmpCode) = 0 Or chkMulti.Value = 1 Then Exit Sub
  txtIn.Text = "00:00"
  txtOut.Text = "00:00"
  cmdDelete.Enabled = False
  Set R = New ADODB.Recordset
  StrRecord = "SELECT Min(DailyTime) AS InTime,Max(DailyTime) AS OutTime From Emp_Daily_Time WHERE ((EmpCode='" & cboEmpCode.Text & "')" _
            & " AND (DailyDate=" & "#" & Format(txtDate.Text, cnstDtFrmtI) & "#" & ") AND (ComID=" & CompanyID & ")) HAVING Min(DailyTime) Is Not Null;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    txtIn.Text = Format(R![InTime], "HH:mm")
    If R![InTime] <> R![OutTime] Then txtOut.Text = Format(R![OutTime], "HH:mm")
    cmdDelete.Enabled = True
  End If
  R.Close
  Set R = Nothing
End Sub
Private Sub cboSubDept_LostFocus()
  If Len(cboSubDept) = 0 Then Exit Sub
  ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text
  ActiveEmpCode cboToCode, cboDept.Text, cboSubDept.Text
End Sub
Private Sub chkEmpOff_Click()
  If chkEmpOff.Value = 1 Then
    chkOT.Value = 0
    chkEmpOn.Value = 0
  End If
End Sub
Private Sub chkEmpOn_Click()
  If chkEmpOn.Value = 1 Then
    chkEmpOff.Value = 0
    chkOT.Value = 0
  End If
End Sub
Private Sub chkMulti_Click()
  If chkMulti.Value = 1 Then
    lblTo.Enabled = True
    cboToCode.Enabled = True
    cmdAdd.Enabled = True
    cmdRemove.Enabled = True
    cmdRemoveAll.Enabled = True
    lstEmpCode.Enabled = True
    txtTotal.Enabled = True
    lblTotal.Enabled = True
    txtIn.Text = ""
    txtOut.Text = ""
    cmdDelete.Enabled = False
  Else
    lblTo.Enabled = False
    cboToCode.Text = ""
    cboToCode.Enabled = False
    cmdAdd.Enabled = False
    cmdRemove.Enabled = False
    cmdRemoveAll.Enabled = False
    lstEmpCode.Clear
    lstEmpCode.Enabled = False
    txtTotal.Text = ""
    txtTotal.Enabled = False
    lblTotal.Enabled = False
  End If
End Sub
Private Sub chkOT_Click()
  If chkOT.Value = 1 Then
    chkEmpOff.Value = 0
    chkEmpOn.Value = 0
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
  Set R = New ADODB.Recordset
  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='W') AND (MLeave=0) AND (MLeft=0)) GROUP BY EmployeeCode" _
            & " HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      lstEmpCode.AddItem R![EmployeeCode]
      txtTotal.Text = CStr(lstEmpCode.ListCount)
      R.MoveNext
    Loop
  End If
  R.Close
  Set R = Nothing
End Sub
Private Sub cmdDelete_Click()

Dim strDate As String, strMonth As String, strYear As String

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

If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

strDate = "#" & Format(txtDate.Text, cnstDtFrmtI) & "#"
strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
strYear = Format(CDate(txtDate.Text), "YYYY")

Screen.MousePointer = vbHourglass
Set R = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "')" _
          & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
  Screen.MousePointer = vbDefault
  'Exit Sub
End If
R.Close
Screen.MousePointer = vbDefault

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

MainComm.CommandText = "DELETE * FROM Emp_Daily_Time WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
MainComm.Execute
MainComm.CommandText = "DELETE * FROM Emp_Daily_Full_OT WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
MainComm.Execute
MainComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & ") AND (EmpOff=FALSE));"
MainComm.Execute

AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  AttenDBConn.RollbackTrans
  Exit Sub
End If

txtIn.Text = ""
txtOut.Text = ""
Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdRemove_Click()
If lstEmpCode.ListIndex >= 0 Then
  lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
  txtTotal.Text = CStr(lstEmpCode.ListCount)
End If
End Sub
Private Sub cmdRemoveAll_Click()
  lstEmpCode.Clear
  txtTotal.Text = ""
End Sub
Private Sub cmdSave_Click()

Dim strDate As String, strMonth As String, strYear As String

If Len(txtDate) = 0 Then
  MsgBox "Enter Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If chkOT.Value = 0 And chkEmpOff.Value = 0 And chkEmpOn.Value = 0 Then
  If Len(txtIn) = 0 Then
    MsgBox "Enter Time In", vbInformation, cnstMsgInfo
    txtIn.SetFocus
    Exit Sub
  End If
  If txtIn.Text = "00:00" Then
    MsgBox "Invalid In Time", vbInformation, cnstMsgInfo
    txtIn.SetFocus
    Exit Sub
  End If
  If Len(txtOut) = 0 Then
    MsgBox "Enter Time Out", vbInformation, cnstMsgInfo
    txtOut.SetFocus
    Exit Sub
  End If
End If
If (chkMulti.Value = 1 And lstEmpCode.ListCount = 0) Or (chkMulti.Value = 0 And Len(cboEmpCode) = 0) Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

strDate = "#" & Format(txtDate.Text, cnstDtFrmtI) & "#"
strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
strYear = Format(CDate(txtDate.Text), "YYYY")

Screen.MousePointer = vbHourglass
Set R = New ADODB.Recordset
StrRecord = "SELECT DeptName,SubDeptName FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "')" _
          & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
  Screen.MousePointer = vbDefault
  'Exit Sub
End If
R.Close
Screen.MousePointer = vbDefault

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

If chkMulti.Value = 0 Then
  
  If Len(txtIn) <> 0 And chkEmpOff.Value = 0 And chkEmpOn.Value = 0 Then
    MainComm.CommandText = "DELETE * FROM Emp_Daily_Time WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
          & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & txtIn.Text & "');"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
          & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & txtOut.Text & "');"
    MainComm.Execute
  End If
  
  If chkEmpOff.Value = 1 Then
    MainComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Emp_Daily_Off_On(ComID,EmpCode,DailyDate,EmpOff)" _
          & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "',TRUE);"
    MainComm.Execute
  End If
  
  If chkEmpOn.Value = 1 Then
    MainComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
  End If
  
  If chkOT.Value = 1 Then
    MainComm.CommandText = "DELETE * FROM Emp_Daily_Full_OT WHERE ((EmpCode='" & cboEmpCode.Text & "')" _
          & " AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Emp_Daily_Full_OT(ComID,EmpCode,DailyDate,FullOT)" _
          & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "',TRUE);"
    MainComm.Execute
  End If

Else
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1

    If Len(txtIn) <> 0 And chkEmpOff.Value = 0 And chkEmpOn.Value = 0 Then
      MainComm.CommandText = "DELETE * FROM Emp_Daily_Time WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
      MainComm.Execute
      MainComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
            & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & txtIn.Text & "');"
      MainComm.Execute
      MainComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
            & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & txtOut.Text & "');"
      MainComm.Execute
    End If
    
    If chkEmpOff.Value = 1 Then
      MainComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
      MainComm.Execute
      MainComm.CommandText = "INSERT INTO Emp_Daily_Off_On(ComID,EmpCode,DailyDate,EmpOff)" _
            & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "',TRUE);"
      MainComm.Execute
    End If
    
    If chkEmpOn.Value = 1 Then
      MainComm.CommandText = "DELETE * FROM Emp_Daily_Off_On WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
      MainComm.Execute
    End If
    
    If chkOT.Value = 1 Then
      MainComm.CommandText = "DELETE * FROM Emp_Daily_Full_OT WHERE ((EmpCode='" & lstEmpCode.Text & "')" _
            & " AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
      MainComm.Execute
      MainComm.CommandText = "INSERT INTO Emp_Daily_Full_OT(ComID,EmpCode,DailyDate,FullOT)" _
            & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "',TRUE);"
      MainComm.Execute
    End If
  Next intI
End If

AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  AttenDBConn.RollbackTrans
  Exit Sub
End If

If chkMulti.Value = 1 Then
  lstEmpCode.Clear
  txtTotal.Text = ""
  cboToCode.Text = ""
End If
txtIn.Text = ""
txtOut.Text = ""
chkOT.Value = 0
chkEmpOn.Value = 0
chkEmpOff.Value = 0
cmdDelete.Enabled = False
Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Daily In && Out Time Entry"
  chkMulti.Value = 1
  chkMulti.Value = 0
  DeptName cboDept

  ConnectAttendanceDB
  If boValidConn = False Then
    MsgBox "File/Path not found. Please check all the Connections", vbCritical, cnstMsgInfo
    Exit Sub
  End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  If boValidConn = True Then
    AttenDBConn.Close
    Set AttenDBConn = Nothing
  End If
  Set frmEmpInOutEntry = Nothing
End Sub
Private Sub txtDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtDate_LostFocus()
  If Len(txtDate) = 0 Then Exit Sub
  txtDate.Text = FormatDate(txtDate)
End Sub
Private Sub txtIn_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtIn_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtIn_LostFocus()
  If Len(txtIn) = 0 Then Exit Sub
  txtIn.Text = frmtTime(txtIn)
End Sub
Private Sub txtOut_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOut_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtOut_LostFocus()
  If Len(txtOut) = 0 Then Exit Sub
  txtOut.Text = frmtTime(txtOut)
End Sub

Function frmtTime(txtMain As TextBox) As String

If Len(txtMain) = 0 Then Exit Function

If Len(txtMain) = 5 And txtMain Like "*:*" = True Then
  frmtTime = txtMain
  Exit Function
End If

ValidDate = True
If Len(txtMain) <> 4 Then
  MsgBox "Enter 4 Digits", vbInformation, cnstMsgInfo
  txtMain.SetFocus
  ValidDate = False
  Exit Function
End If

Dim strTime As String
strTime = ""

On Error GoTo ErrorHandler

strTime = Left(txtMain, 2) + ":" + Right(txtMain, 2)
frmtTime = Format(CDate(strTime), "HH:MM")
txtMain.Text = frmtTime

ErrorHandler:
If Err.Number <> 0 Then
  If Err.Number = 13 Then
    MsgBox "Invalid 'Hour' or 'Minute'", vbInformation, cnstMsgInfo
  Else
    MsgBox Err.Description, vbCritical, cnstMsgErDB
  End If
  txtMain.Text = ""
  txtMain.SetFocus
  ValidDate = False
End If
End Function

