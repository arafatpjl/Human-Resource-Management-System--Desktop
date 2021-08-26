VERSION 5.00
Begin VB.Form frmEmpInOutEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5790
   ClientLeft      =   6975
   ClientTop       =   2505
   ClientWidth     =   5865
   Icon            =   "frmEmpInOutEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5790
   ScaleWidth      =   5865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkPresent 
      Caption         =   "Add Present Employee"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   225
      Left            =   1590
      TabIndex        =   32
      Top             =   2490
      Width           =   2025
   End
   Begin VB.TextBox txtEmpName 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00800080&
      Height          =   285
      Left            =   210
      Locked          =   -1  'True
      TabIndex        =   31
      TabStop         =   0   'False
      Top             =   1740
      Width           =   3765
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   4260
      TabIndex        =   29
      Top             =   2940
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
      Top             =   4470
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
      Top             =   5400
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
      Top             =   1620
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
      Top             =   2850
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
      Top             =   2850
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
      Top             =   2850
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
      ItemData        =   "frmEmpInOutEntry.frx":000C
      Left            =   210
      List            =   "frmEmpInOutEntry.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   23
      Top             =   3240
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
      Top             =   2100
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
      Top             =   3630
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
      Top             =   4050
      Width           =   1215
   End
   Begin VB.Label lblNight 
      Caption         =   "(Night)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   255
      Left            =   5160
      TabIndex        =   30
      Top             =   2100
      Visible         =   0   'False
      Width           =   525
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
      Top             =   5430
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
      Top             =   1350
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
      Top             =   2100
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
      Top             =   2100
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
Dim TempComm As ADODB.Command
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboEmpCode_Click()
  If Len(cboEmpCode) = 0 Or Len(txtDate) = 0 Or chkMulti.Value = 1 Then Exit Sub
  txtEmpName.Text = ""
  txtIn.Text = "00:00"
  txtOut.Text = "00:00"
  lblNight.Visible = False
  cmdDelete.Enabled = False
  
  Dim boShiftN As Boolean, strDate As String
  
  Set R = New ADODB.Recordset
  StrRecord = "SELECT Name FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then txtEmpName.Text = R![Name]
  R.Close
  
  StrRecord = "SELECT Min(DailyTime) AS InTime,Max(DailyTime) AS OutTime From Emp_Daily_Time WHERE ((EmpCode='" & cboEmpCode.Text & "')" _
            & " AND (DailyDate=" & "#" & Format(txtDate.Text, cnstDtFrmtI) & "#" & ") AND (ComID=" & CompanyID & ")) HAVING Min(DailyTime) Is Not Null;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    txtIn.Text = Format(R![InTime], "HH:mm")
    If R![InTime] <> R![OutTime] Then txtOut.Text = Format(R![OutTime], "HH:mm")
    cmdDelete.Enabled = True
  End If
  R.Close
  
  boShiftN = False
  strDate = "#" + Format(CDate(txtDate.Text), cnstDtFrmtI) + "#"
  StrRecord = "SELECT EmpCode From Emp_Daily_Shift_N Where ((DailyDate=" & strDate & ") And (ShiftN=True) And (ComID=" & CompanyID & "))" _
            & " GROUP BY EmpCode HAVING EmpCode='" & cboEmpCode.Text & "';"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then boShiftN = True
  R.Close

  If boShiftN = True Then
    strDate = "#" + Format(CDate(txtDate.Text) + 1, cnstDtFrmtI) + "#"
    StrRecord = "SELECT Max(DailyTime) AS TimeOut From Emp_Daily_Time WHERE ((EmpCode='" & cboEmpCode.Text & "')" _
              & " AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & ")) HAVING Min(DailyTime) Is Not Null;"
    R.Open StrRecord, AttenDBConn, adOpenStatic
    If R.RecordCount > 0 Then
      txtOut.Text = Format(R![TimeOut], "HH:mm")
      lblNight.Visible = True
    End If
    R.Close
  End If
  Set R = Nothing
End Sub
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
  cboToCode.Clear
End Sub
Private Sub cboSubDept_LostFocus()
  If Len(cboSubDept) = 0 Then Exit Sub
  'ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text
  'ActiveEmpCode cboToCode, cboDept.Text, cboSubDept.Text
End Sub
Private Sub chkMulti_Click()
  If chkMulti.Value = 1 Then
    txtEmpName.Text = ""
    txtEmpName.Enabled = False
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
    txtEmpName.Enabled = True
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
Private Sub cmdAdd_Click()

Dim strAttDate As String
  
Set R = New ADODB.Recordset
Screen.MousePointer = vbHourglass
  
If chkPresent.Value = 0 Then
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

Else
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
  
  Set MainComm = New ADODB.Command
  MainComm.ActiveConnection = AttenDBConn

  MainComm.CommandText = "DELETE * FROM Temp_Emp_Information;"
  MainComm.Execute

  StrRecord = "SELECT ComID,EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
          & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='W') AND (MLeave=0) AND (MLeft=0));"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      MainComm.CommandText = "INSERT INTO Temp_Emp_Information(ComID,EmpCode)VALUES(" & R![ComID] & ",'" & R![EmployeeCode] & "');"
      MainComm.Execute
      R.MoveNext
    Loop
  End If
  R.Close

  MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Time;"
  MainComm.Execute

  strAttDate = "#" + Format(txtDate.Text, cnstDtFrmtI) + "#"
  MainComm.CommandText = "INSERT INTO Temp_Emp_Daily_Time(ComID,EmpCode) SELECT ComID,EmpCode FROM Emp_Daily_Time WHERE DailyDate=" & strAttDate & ";"
  MainComm.Execute

  StrRecord = "SELECT Temp_Emp_Information.EmpCode FROM Temp_Emp_Daily_Time INNER JOIN Temp_Emp_Information ON (Temp_Emp_Daily_Time.EmpCode = Temp_Emp_Information.EmpCode)" _
            & " AND (Temp_Emp_Daily_Time.ComID = Temp_Emp_Information.ComID) GROUP BY Temp_Emp_Information.EmpCode;"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      lstEmpCode.AddItem R![EmpCode]
      txtTotal.Text = CStr(lstEmpCode.ListCount)
      R.MoveNext
    Loop
  End If
  R.Close
End If
Set R = Nothing
Screen.MousePointer = vbDefault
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

Set TempComm = New ADODB.Command
TempComm.ActiveConnection = TempConn

AttenDBConn.BeginTrans
TempConn.BeginTrans

MainComm.CommandText = "DELETE * FROM Emp_Daily_Time WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
MainComm.Execute

TempComm.CommandText = "DELETE * FROM Emp_Daily_Time WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
TempComm.Execute

MainComm.CommandText = "DELETE * FROM Emp_Daily_Full_OT WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
MainComm.Execute

TempConn.CommitTrans
AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  AttenDBConn.RollbackTrans
  TempConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

txtEmpName.Text = ""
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
If chkOT.Value = 0 Then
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
If chkMulti.Value = 1 And txtOut.Text = "00:00" Then
  MsgBox "Invalid Out Time", vbInformation, cnstMsgInfo
  txtOut.SetFocus
  Exit Sub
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

Set TempComm = New ADODB.Command
TempComm.ActiveConnection = TempConn

AttenDBConn.BeginTrans
TempConn.BeginTrans

If chkMulti.Value = 0 Then
  
  If Len(txtIn) <> 0 Then
    MainComm.CommandText = "DELETE * FROM Emp_Daily_Time WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
          & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & Format(txtIn.Text, "HH:mm") & "');"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
          & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & Format(txtOut.Text, "HH:mm") & "');"
    MainComm.Execute
    
    TempComm.CommandText = "DELETE * FROM Emp_Daily_Time WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
    TempComm.Execute
    TempComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
          & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & Format(txtIn.Text, "HH:mm") & "');"
    TempComm.Execute
    TempComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
          & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & Format(txtOut.Text, "HH:mm") & "');"
    TempComm.Execute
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

    If Len(txtIn) <> 0 Then
    
      MainComm.CommandText = "DELETE * FROM Emp_Daily_Time WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
      MainComm.Execute
      MainComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
            & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & Format(txtIn.Text, "HH:mm") & "');"
      MainComm.Execute
      MainComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
            & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & Format(txtOut.Text, "HH:mm") & "');"
      MainComm.Execute
      
      TempComm.CommandText = "DELETE * FROM Emp_Daily_Time WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
      TempComm.Execute
      TempComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
            & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & Format(txtIn.Text, "HH:mm") & "');"
      TempComm.Execute
      TempComm.CommandText = "INSERT INTO Emp_Daily_Time(ComID,EmpCode,DailyDate,DailyTime)" _
            & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & Format(txtOut.Text, "HH:mm") & "');"
      TempComm.Execute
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

TempConn.CommitTrans
AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  AttenDBConn.RollbackTrans
  TempConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

If chkMulti.Value = 1 Then
  lstEmpCode.Clear
  txtTotal.Text = ""
  cboToCode.Text = ""
End If
txtEmpName.Text = ""
txtIn.Text = ""
txtOut.Text = ""
chkOT.Value = 0
cmdDelete.Enabled = False
Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub Form_Load()
  
Dim strTConn As String

MDIfrmMain.lblCaption.Caption = "Daily In && Out Time Entry"
chkMulti.Value = 1
chkMulti.Value = 0
DeptName cboDept

ConnectAttendanceDB
If boValidConn = False Then
  MsgBox "File/Path not found. Please check all the Connections", vbCritical, cnstMsgInfo
  cboEmpCode.Enabled = False
  cmdSave.Enabled = False
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

boValidConn = True

strTConn = "\\SERVER2000\EXPORT$\Attendance\Temp Attend.mdb"
Set TempConn = New ADODB.Connection
TempConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Persist Security Info=False;Data Source='" & strTConn & "'"

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Err.Number = 0
  boValidConn = False
  cboEmpCode.Enabled = False
  cmdSave.Enabled = False
End If
Screen.MousePointer = vbDefault
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  If boValidConn = True Then
    AttenDBConn.Close
    Set AttenDBConn = Nothing
    TempConn.Close
    Set TempConn = Nothing
    boValidConn = False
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
