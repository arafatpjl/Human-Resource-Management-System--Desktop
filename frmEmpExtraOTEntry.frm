VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form frmEmpExtraOTEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5970
   ClientLeft      =   6975
   ClientTop       =   2505
   ClientWidth     =   5865
   Icon            =   "frmEmpExtraOTEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5970
   ScaleWidth      =   5865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtRemarks 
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
      ForeColor       =   &H00000000&
      Height          =   555
      Left            =   1980
      MaxLength       =   255
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   7
      Top             =   5250
      Width           =   3675
   End
   Begin VB.CommandButton cmdEmpSheet 
      BackColor       =   &H00C0C000&
      Caption         =   "Extra Sheet"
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
      Left            =   4320
      TabIndex        =   30
      Top             =   4740
      Width           =   1215
   End
   Begin VB.CommandButton cmdAddEmp 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add Present Emp."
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
      Left            =   1290
      TabIndex        =   29
      Top             =   2220
      Width           =   1575
   End
   Begin VB.CommandButton cmdLeftNo 
      BackColor       =   &H00C0C000&
      Caption         =   "Left No"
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
      Left            =   4320
      TabIndex        =   12
      Top             =   4320
      Width           =   1215
   End
   Begin VB.CommandButton cmdLeftYes 
      BackColor       =   &H00C0C000&
      Caption         =   "Left Yes"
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
      Left            =   4320
      TabIndex        =   11
      Top             =   3900
      Width           =   1215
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
      Left            =   4320
      TabIndex        =   10
      Top             =   3330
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
      Height          =   225
      Left            =   3510
      TabIndex        =   26
      Top             =   150
      Width           =   2175
   End
   Begin VB.TextBox txtOT 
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
      Left            =   4200
      MaxLength       =   5
      TabIndex        =   6
      Top             =   1770
      Width           =   1425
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
      Left            =   2940
      TabIndex        =   5
      Top             =   2220
      Width           =   1065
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
      TabIndex        =   13
      Top             =   2220
      Width           =   1005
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
      ItemData        =   "frmEmpExtraOTEntry.frx":000C
      Left            =   210
      List            =   "frmEmpExtraOTEntry.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   24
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
      Left            =   4320
      TabIndex        =   8
      Top             =   2490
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
      Left            =   4320
      TabIndex        =   9
      Top             =   2910
      Width           =   1215
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   210
      Top             =   1680
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.Label Label5 
      Caption         =   "Remarks for Left"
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
      Left            =   210
      TabIndex        =   32
      Top             =   5250
      Width           =   1425
   End
   Begin VB.Label Label4 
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
      Height          =   255
      Left            =   1710
      TabIndex        =   31
      Top             =   5250
      Width           =   255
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
   Begin VB.Label Label3 
      Caption         =   "Extra OT Hours : "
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
      Left            =   4200
      TabIndex        =   25
      Top             =   1500
      Width           =   1365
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
      TabIndex        =   23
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
      TabIndex        =   22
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
      TabIndex        =   21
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
      TabIndex        =   20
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
      TabIndex        =   19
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
      TabIndex        =   18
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
      TabIndex        =   17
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
      TabIndex        =   16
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
      TabIndex        =   15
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
      TabIndex        =   14
      Top             =   90
      Width           =   765
   End
End
Attribute VB_Name = "frmEmpExtraOTEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboEmpCode_Click()
  If Len(cboEmpCode) = 0 Or Len(txtDate) = 0 Or chkMulti.Value = 1 Then Exit Sub
  txtOT.Text = ""
  cmdDelete.Enabled = False
  
  Set R = New ADODB.Recordset
  StrRecord = "SELECT ExtOT From Emp_Daily_Extra_OT WHERE ((EmpCode='" & cboEmpCode.Text & "')" _
            & " AND (DailyDate=" & "#" & Format(txtDate.Text, cnstDtFrmtI) & "#" & ") AND (ComID=" & CompanyID & "));"
  R.Open StrRecord, AttenDBConn, adOpenStatic
  If R.RecordCount > 0 Then
    txtOT.Text = Format(R![ExtOT], "HH:mm")
    cmdDelete.Enabled = True
  End If
  R.Close
  Set R = Nothing
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
  cboToCode.Clear
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_LostFocus()
  'If Len(cboSubDept) = 0 Then Exit Sub
  'ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text
  'ActiveEmpCode cboToCode, cboDept.Text, cboSubDept.Text
  If Len(cboSubDept) = 0 Then Exit Sub
  cboEmpCode.Clear
  cboToCode.Clear
  Screen.MousePointer = vbHourglass
  Set R = New ADODB.Recordset
  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0));"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      cboEmpCode.AddItem R![EmployeeCode]
      cboToCode.AddItem R![EmployeeCode]
      R.MoveNext
    Loop
  End If
  R.Close
  Screen.MousePointer = vbDefault
  Set R = Nothing
End Sub
Private Sub cboToCode_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub chkMulti_Click()
  If chkMulti.Value = 1 Then
    lblTo.Enabled = True
    cboToCode.Enabled = True
    cmdAdd.Enabled = True
    cmdAddEmp.Enabled = True
    cmdRemoveAll.Enabled = True
    lstEmpCode.Enabled = True
    txtTotal.Enabled = True
    lblTotal.Enabled = True
    txtOT.Text = ""
    cmdDelete.Enabled = False
  Else
    lblTo.Enabled = False
    cboToCode.Text = ""
    cboToCode.Enabled = False
    cmdAdd.Enabled = False
    cmdAddEmp.Enabled = False
    cmdRemoveAll.Enabled = False
    lstEmpCode.Clear
    lstEmpCode.Enabled = False
    txtTotal.Text = ""
    txtTotal.Enabled = False
    lblTotal.Enabled = False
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
            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0)) GROUP BY EmployeeCode" _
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
Private Sub cmdAddEmp_Click()

Dim strAttDate As String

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

Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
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

AttenDBConn.BeginTrans

MainComm.CommandText = "DELETE * FROM Emp_Daily_Extra_OT WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
MainComm.Execute

AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  AttenDBConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

txtOT.Text = ""
Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdEmpSheet_Click()

If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

MainComm.CommandText = "DELETE * FROM Temp_Emp_Daily_Atten;"
MainComm.Execute
  
AttenDBConn.BeginTrans

If Len(cboSubDept) = 0 Then
  StrRecord = "SELECT EmployeeCode,[Name],Designation,Department,[Section],JoiningDate From Employee_Information WHERE ((ComID=" & CompanyID & ")" _
            & " AND (Department='" & cboDept.Text & "') AND (MLeave=0) AND (MLeft=0));"
Else
  StrRecord = "SELECT EmployeeCode,[Name],Designation,Department,[Section],JoiningDate From Employee_Information WHERE ((ComID=" & CompanyID & ")" _
            & " AND (Department='" & cboDept.Text & "') AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0));"
End If
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "INSERT INTO Temp_Emp_Daily_Atten(EmpCode,DailyDate,EmpName,EmpDesig,DeptName,SubDept)VALUES('" & R![EmployeeCode] & "'," _
          & " '" & R![JoiningDate] & "','" & R![Name] & "','" & R![Designation] & "','" & R![Department] & "','" & R![Section] & "');"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

MainComm.CommandText = "UPDATE Temp_Emp_Daily_Atten SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "';"
MainComm.Execute

AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  AttenDBConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

CrystalReport1.ReportFileName = App.Path + "\Report\Attendance\emp extra sheet.rpt"
CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdLeftNo_Click()
If lstEmpCode.ListCount = 0 Then
  MsgBox "Add Employee Code", vbInformation, cnstMsgInfo
  Exit Sub
End If

If MsgBox("Are you sure to Recall Employee from Left", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn

MainConn.BeginTrans

For intI = 1 To lstEmpCode.ListCount
  lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
  MainComm.CommandText = "UPDATE Employee_Information SET MLeft=0,Reason='" & txtRemarks.Text & "' WHERE ((EmployeeCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
Next intI

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

lstEmpCode.Clear
txtTotal.Text = ""
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdLeftYes_Click()

If lstEmpCode.ListCount = 0 Then
  MsgBox "Add Employee Code", vbInformation, cnstMsgInfo
  Exit Sub
End If

If MsgBox("Are you sure to set Emp Left Permanently", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn

MainConn.BeginTrans

For intI = 1 To lstEmpCode.ListCount
  lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
  MainComm.CommandText = "UPDATE Employee_Information SET MLeft=1,Reason='" & txtRemarks.Text & "' WHERE ((EmployeeCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
Next intI

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

lstEmpCode.Clear
txtTotal.Text = ""
Screen.MousePointer = vbDefault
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
If Len(txtOT) = 0 Then
  MsgBox "Enter Extra OT Hours", vbInformation, cnstMsgInfo
  txtOT.SetFocus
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
If lstEmpCode.ListCount = 0 Then
  StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
    Screen.MousePointer = vbDefault
    Exit Sub
  End If
  R.Close
Else
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & lstEmpCode.Text & "';"
    R.Open StrRecord, MainConn, adOpenStatic
    If R.RecordCount > 0 Then
      MsgBox "Employee Code No. '" & lstEmpCode.Text & "'" & vbCrLf & "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    R.Close
  Next intI
  lstEmpCode.ListIndex = -1
End If
Screen.MousePointer = vbDefault

'On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

If chkMulti.Value = 0 Then
  MainComm.CommandText = "DELETE * FROM Emp_Daily_Extra_OT WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
  MainComm.Execute
  MainComm.CommandText = "INSERT INTO Emp_Daily_Extra_OT(ComID,EmpCode,DailyDate,ExtOT)" _
        & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & Format(txtOT.Text, "HH:mm") & "');"
  MainComm.Execute

  'MainComm.CommandText = "UPDATE Emp_Daily_Attendance SET ExtraOT='" & Format(txtOT.Text, "HH:mm") & "' WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
  'MainComm.Execute

Else
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1

    MainComm.CommandText = "DELETE * FROM Emp_Daily_Extra_OT WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    MainComm.CommandText = "INSERT INTO Emp_Daily_Extra_OT(ComID,EmpCode,DailyDate,ExtOT)" _
          & " VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & Format(txtDate.Text, cnstDtFrmtI) & "','" & Format(txtOT.Text, "HH:mm") & "');"
    MainComm.Execute
    
    'MainComm.CommandText = "UPDATE Emp_Daily_Attendance SET ExtraOT='" & Format(txtOT.Text, "HH:mm") & "' WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate=" & strDate & ") AND (ComID=" & CompanyID & "));"
    'MainComm.Execute
  
  Next intI
End If

AttenDBConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  AttenDBConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

If chkMulti.Value = 1 Then
  lstEmpCode.Clear
  txtTotal.Text = ""
  cboToCode.Text = ""
End If
txtOT.Text = ""
cmdDelete.Enabled = False
Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Daily Extra OT Entry"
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
    boValidConn = False
  End If
  Set frmEmpExtraOTEntry = Nothing
End Sub
Private Sub lstEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode <> vbKeyDelete Then Exit Sub
  If lstEmpCode.ListIndex >= 0 Then
    lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
    txtTotal.Text = CStr(lstEmpCode.ListCount)
  End If
End Sub
Private Sub txtDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtDate_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtDate_LostFocus()
  If Len(txtDate) = 0 Then Exit Sub
  txtDate.Text = FormatDate(txtDate)
End Sub
Private Sub txtOT_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtOT_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtOT_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtOT_LostFocus()
  If Len(txtOT) = 0 Then Exit Sub
  txtOT.Text = frmtTime(txtOT)
End Sub
Private Sub txtRemarks_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtRemarks_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Or KeyAscii = 39 Then KeyAscii = 0
End Sub
Private Sub txtRemarks_LostFocus()
  txtRemarks.Text = Trim(UCase(txtRemarks.Text))
End Sub

