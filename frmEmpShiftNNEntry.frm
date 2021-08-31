VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form frmEmpShiftNNEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5160
   ClientLeft      =   6975
   ClientTop       =   2505
   ClientWidth     =   5595
   Icon            =   "frmEmpShiftNNEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5160
   ScaleWidth      =   5595
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtDays 
      Alignment       =   2  'Center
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
      Height          =   315
      Left            =   4260
      Locked          =   -1  'True
      TabIndex        =   28
      Top             =   2610
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txtToDate 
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
      Left            =   3750
      TabIndex        =   1
      Top             =   90
      Width           =   1665
   End
   Begin VB.Frame Frame1 
      Height          =   1125
      Left            =   3990
      TabIndex        =   26
      Top             =   1440
      Width           =   1425
      Begin VB.OptionButton optShiftD 
         Caption         =   "Remove from Night Shift"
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
         Height          =   375
         Left            =   90
         TabIndex        =   8
         Top             =   630
         Width           =   1275
      End
      Begin VB.OptionButton optShiftN 
         Caption         =   "Transfer to Night Shift"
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
         Height          =   375
         Left            =   90
         TabIndex        =   7
         Top             =   180
         Value           =   -1  'True
         Width           =   1125
      End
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
      Left            =   2910
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   24
      Top             =   4770
      Width           =   1035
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
      Left            =   2760
      TabIndex        =   6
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
      Left            =   1320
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
      Left            =   150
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
      ItemData        =   "frmEmpShiftNNEntry.frx":000C
      Left            =   150
      List            =   "frmEmpShiftNNEntry.frx":000E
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
      Left            =   1530
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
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
      Left            =   1530
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   930
      Width           =   3885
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
      Left            =   1530
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   510
      Width           =   3885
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
      Left            =   1530
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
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
      Left            =   1530
      TabIndex        =   0
      Top             =   90
      Width           =   1665
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Update"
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
      Left            =   4110
      TabIndex        =   9
      Top             =   3000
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
      Left            =   4110
      TabIndex        =   10
      Top             =   3450
      Width           =   1215
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   150
      Top             =   1680
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.Label lblToDate 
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
      Left            =   3300
      TabIndex        =   27
      Top             =   90
      Width           =   375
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
      Left            =   2280
      TabIndex        =   25
      Top             =   4800
      Width           =   615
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
      Left            =   1290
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
      Left            =   150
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
      Left            =   150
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
      Left            =   1290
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
      Left            =   660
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
      Left            =   1290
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
      Left            =   150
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
      Left            =   1290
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
      Left            =   1290
      TabIndex        =   14
      Top             =   90
      Width           =   255
   End
   Begin VB.Label Label2 
      Caption         =   "Date From"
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
      Left            =   150
      TabIndex        =   13
      Top             =   90
      Width           =   945
   End
End
Attribute VB_Name = "frmEmpShiftNNEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboEmpCode_Click()
  If Len(cboEmpCode) = 0 Then Exit Sub
  cboToCode.Text = cboEmpCode.Text
End Sub
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
  cboToCode.Clear
End Sub
Private Sub cboSubDept_LostFocus()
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

Dim strDate As String, strToDate As String, strMonth As String, strYear As String, intZ As Integer

Dim dtSIn As Date, dtSLate As Date, dtSBreak As Date, dtAllowOT As Date, dtSRegHrs As Date
Dim dtIn As Date, dtOut As Date, dtLateHrs As Date, dtMints As Date
Dim dtTotalHrs As Date, dtOTHrs As Date, dtRestOT As Date
Dim strTiffin As String, strEmpSt As String, strDaySt As String * 1

If Len(txtDate) = 0 Then
  MsgBox "Enter Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If Len(txtToDate) = 0 Then
  txtToDate.Text = txtDate.Text
  txtToDate_LostFocus
End If
If lstEmpCode.ListCount = 0 Then
  MsgBox "Empty Employee List", vbInformation, cnstMsgInfo
  Exit Sub
End If
If CInt(txtDays) > 180 Or CInt(txtDays) < 1 Then
  MsgBox "Invalid Date difference", vbInformation, cnstMsgInfo
  txtToDate.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

strDate = Format(txtDate.Text, cnstDtFrmtQ)
strToDate = Format(txtToDate.Text, cnstDtFrmtQ)
strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
strYear = Format(CDate(txtDate.Text), "YYYY")

Set R = New ADODB.Recordset
Screen.MousePointer = vbHourglass

strEmpSt = "T" 'True
strTiffin = strDate
For intI = 1 To CByte(txtDays.Text)
  StrRecord = "SELECT prDate FROM Daily_Process_Status WHERE ((ComID=" & CompanyID & ") AND (prDate='" & strTiffin & "'));"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount = 0 Then
    strEmpSt = "F" 'False
    Exit For
  End If
  R.Close
  strTiffin = Format(DateAdd("d", intI, CDate(txtDate.Text)), cnstDtFrmtQ)
Next intI
If strEmpSt = "F" Then
  MsgBox "Date not found in 'Daily Process Status'", vbInformation, cnstMsgInfo
  Screen.MousePointer = vbDefault
  Exit Sub
End If

lstEmpCode.ListIndex = -1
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
Screen.MousePointer = vbDefault

StrRecord = "SELECT EmpCode FROM Download_Daily_Data GROUP BY EmpCode;"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Another User busy with same Process", vbCritical, "Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If
R.Close

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "DELETE FROM Download_Daily_Data;"
MainComm.Execute

If optShiftN.Value = True Then strMonth = "Y" Else strMonth = "N"

lstEmpCode.ListIndex = -1
If CByte(txtDays.Text) = 1 Then
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    
    MainComm.CommandText = "DELETE FROM Emp_Daily_Shift_N WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strDate & "') AND (ComID=" & CompanyID & "));"
    MainComm.Execute
    
    If strMonth = "Y" Then
      MainComm.CommandText = "INSERT INTO Emp_Daily_Shift_N(ComID,EmpCode,DailyDate,ShiftN)VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & strDate & "',1);"
      MainComm.Execute
    End If
    
    MainComm.CommandText = "INSERT INTO Download_Daily_Data(ComID,DailyDate,EmpAttID,EmpCode,ShiftN)VALUES(" & CompanyID & ",'" & strDate & "','D','" & lstEmpCode.Text & "','" & strMonth & "');"
    MainComm.Execute
  Next intI

Else
  For intI = 1 To lstEmpCode.ListCount
    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
    
    strTiffin = strDate
    For intZ = 1 To CByte(txtDays.Text)
      MainComm.CommandText = "DELETE FROM Emp_Daily_Shift_N WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strTiffin & "') AND (ComID=" & CompanyID & "));"
      MainComm.Execute
      
      If strMonth = "Y" Then
        MainComm.CommandText = "INSERT INTO Emp_Daily_Shift_N(ComID,EmpCode,DailyDate,ShiftN)VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & strTiffin & "',1);"
        MainComm.Execute
      End If
      
      MainComm.CommandText = "INSERT INTO Download_Daily_Data(ComID,DailyDate,EmpAttID,EmpCode,ShiftN)VALUES(" & CompanyID & ",'" & strTiffin & "','D','" & lstEmpCode.Text & "','" & strMonth & "');"
      MainComm.Execute
      strTiffin = Format(DateAdd("d", intZ, CDate(txtDate.Text)), cnstDtFrmtQ)
    Next intZ
  Next intI
End If

'=== Delete Unmatch Data ==="

MainComm.CommandText = "UPDATE Download_Daily_Data SET Download_Daily_Data.DayStatus = 'D' FROM Download_Daily_Data INNER JOIN Emp_Daily_Attendance" _
      & " ON Download_Daily_Data.DailyDate = Emp_Daily_Attendance.DailyDate AND Download_Daily_Data.EmpCode = Emp_Daily_Attendance.EmpCode AND Download_Daily_Data.ComID = Emp_Daily_Attendance.ComID;"
MainComm.Execute
MainComm.CommandText = "DELETE FROM Download_Daily_Data WHERE DayStatus IS NULL;"
MainComm.Execute

'=== Updating TimeIn, TimeOut ==='

'"Adding Time from Daily Attendance ..."

MainComm.CommandText = "INSERT INTO Download_Daily_Data(ComID,EmpAttID,EmpCode,DailyDate,TimeIn,ShiftN,BusAvail) SELECT Emp_Daily_Attendance.ComID," _
      & " Download_Daily_Data.EmpAttID,Emp_Daily_Attendance.EmpCode,Emp_Daily_Attendance.DailyDate,Emp_Daily_Attendance.TimeIn,Emp_Daily_Attendance.ShiftN," _
      & " Emp_Daily_Attendance.BusAvail FROM Download_Daily_Data INNER JOIN Emp_Daily_Attendance ON Download_Daily_Data.ComID = Emp_Daily_Attendance.ComID" _
      & " AND Download_Daily_Data.EmpCode = Emp_Daily_Attendance.EmpCode AND Download_Daily_Data.DailyDate = Emp_Daily_Attendance.DailyDate;"
MainComm.Execute
MainComm.CommandText = "INSERT INTO Download_Daily_Data(ComID,EmpAttID,EmpCode,DailyDate,TimeIn,ShiftN,BusAvail) SELECT Emp_Daily_Attendance.ComID," _
      & " Download_Daily_Data.EmpAttID,Emp_Daily_Attendance.EmpCode,Emp_Daily_Attendance.DailyDate,Emp_Daily_Attendance.TimeOut,Emp_Daily_Attendance.ShiftN," _
      & " Emp_Daily_Attendance.BusAvail FROM Download_Daily_Data INNER JOIN Emp_Daily_Attendance ON Download_Daily_Data.ComID = Emp_Daily_Attendance.ComID" _
      & " AND Download_Daily_Data.EmpCode = Emp_Daily_Attendance.EmpCode AND Download_Daily_Data.DailyDate = Emp_Daily_Attendance.DailyDate;"
MainComm.Execute
MainComm.CommandText = "INSERT INTO Download_Daily_Data(ComID,EmpAttID,EmpCode,DailyDate,TimeIn,ShiftN,BusAvail) SELECT Emp_Daily_Attendance.ComID," _
      & " Download_Daily_Data.EmpAttID,Emp_Daily_Attendance.EmpCode,Emp_Daily_Attendance.DailyDate,Emp_Daily_Attendance.MinTime,Emp_Daily_Attendance.ShiftN," _
      & " Emp_Daily_Attendance.BusAvail FROM Download_Daily_Data INNER JOIN Emp_Daily_Attendance ON Download_Daily_Data.ComID = Emp_Daily_Attendance.ComID" _
      & " AND Download_Daily_Data.EmpCode = Emp_Daily_Attendance.EmpCode AND Download_Daily_Data.DailyDate = Emp_Daily_Attendance.DailyDate;"
MainComm.Execute

'"Adding In && Out Time ..."

MainComm.CommandText = "DELETE FROM Download_Daily_Data WHERE TimeIn = '01-Jan-1900';"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Download_Daily_Data(ComID,DailyDate,EmpCode,TimeIn,TimeOut) SELECT ComID,DailyDate,EmpCode," _
      & " Min(TimeIn) AS TimeIn,Max(TimeIn) AS TimeOut FROM Download_Daily_Data GROUP BY ComID,DailyDate,EmpCode;"
MainComm.Execute

MainComm.CommandText = "DELETE FROM Download_Daily_Data WHERE EmpAttID Is not null;"
MainComm.Execute

MainComm.CommandText = "UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftN='N',Download_Daily_Data.BusAvail = Employee_Information.BusAvail" _
      & " FROM Employee_Information WHERE Download_Daily_Data.ComID = Employee_Information.ComID AND Download_Daily_Data.EmpCode = Employee_Information.EmployeeCode;"
MainComm.Execute

MainComm.CommandText = "UPDATE Download_Daily_Data SET MinTime = [TimeIn];"
MainComm.Execute

'"Updating In && Out Time (Night Shift) ..."

MainComm.CommandText = "UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftN = 'Y'" _
      & " FROM Emp_Daily_Shift_N WHERE Download_Daily_Data.DailyDate = Emp_Daily_Shift_N.DailyDate" _
      & " AND Download_Daily_Data.EmpCode = Emp_Daily_Shift_N.EmpCode AND Download_Daily_Data.ComID = Emp_Daily_Shift_N.ComID;"
MainComm.Execute

MainComm.CommandText = "UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftN = 'Y' FROM Emp_Transfer_Shift" _
      & " WHERE Download_Daily_Data.DailyDate = Emp_Transfer_Shift.DailyDate AND Download_Daily_Data.EmpCode = Emp_Transfer_Shift.EmpCode" _
      & " AND Download_Daily_Data.ComID = Emp_Transfer_Shift.ComID AND (Emp_Transfer_Shift.ShiftID = 4 OR Emp_Transfer_Shift.ShiftID = 6);"
MainComm.Execute

MainComm.CommandText = "UPDATE Download_Daily_Data SET LateHrs = Download_Daily_Data.TimeIn WHERE ShiftN = 'Y';"
MainComm.Execute
MainComm.CommandText = "UPDATE Download_Daily_Data SET TimeIn = Download_Daily_Data.TimeOut WHERE ShiftN = 'Y';"
MainComm.Execute
MainComm.CommandText = "UPDATE Download_Daily_Data SET TimeOut = Download_Daily_Data.LateHrs WHERE ShiftN = 'Y';"
MainComm.Execute

MainComm.CommandText = "DELETE FROM Download_Daily_Data WHERE (TimeIn Is Null) AND (TimeOut Is Null);"
MainComm.Execute

'"Updating Shift In/Late ..."

MainComm.CommandText = "UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftIn = Emp_General_Shift.ShiftIn," _
      & " Download_Daily_Data.ShiftLate = Emp_General_Shift.ShiftLate,Download_Daily_Data.BreakHrs = Emp_General_Shift.BreakHrs," _
      & " Download_Daily_Data.ShiftOT = Emp_General_Shift.AllowOT FROM Emp_General_Shift;"
MainComm.Execute
MainComm.CommandText = "UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftIn = Daily_Process_Others.InTime," _
      & " Download_Daily_Data.ShiftLate = Daily_Process_Others.LateTime,Download_Daily_Data.ShiftOT = Daily_Process_Others.AllowOT" _
      & " FROM Daily_Process_Others WHERE (Download_Daily_Data.ComID = Daily_Process_Others.ComID) AND (Download_Daily_Data.DailyDate = Daily_Process_Others.prDate);"
MainComm.Execute

MainComm.CommandText = "UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftID = Emp_Transfer_Shift.ShiftID FROM Emp_Transfer_Shift" _
      & " WHERE Download_Daily_Data.DailyDate = Emp_Transfer_Shift.DailyDate AND Download_Daily_Data.EmpCode = Emp_Transfer_Shift.EmpCode" _
      & " AND Download_Daily_Data.ComID = Emp_Transfer_Shift.ComID;"
MainComm.Execute
MainComm.CommandText = "UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftIn = Emp_General_Shift.ShiftIn," _
      & " Download_Daily_Data.ShiftLate = Emp_General_Shift.ShiftLate,Download_Daily_Data.ShiftOT = Emp_General_Shift.AllowOT" _
      & " FROM Emp_General_Shift WHERE Download_Daily_Data.ShiftID = Emp_General_Shift.ShiftID;"
MainComm.Execute

'"Updating Day Status ..."

MainComm.CommandText = "UPDATE Download_Daily_Data SET Download_Daily_Data.DayStatus = Daily_Process_Status.Status FROM Daily_Process_Status" _
      & " WHERE Download_Daily_Data.DailyDate = Daily_Process_Status.prDate AND Download_Daily_Data.ComID = Daily_Process_Status.ComID;"
MainComm.Execute
MainComm.CommandText = "UPDATE Download_Daily_Data SET DayStatus = 'R' WHERE DayStatus IS NULL;"
MainComm.Execute

'"Updating Daily Hours ..."

MainComm.CommandText = "UPDATE Download_Daily_Data SET TimeOut='00:00' WHERE [TimeIn]=[TimeOut];"
MainComm.Execute

dtSRegHrs = Format("08:00", "HH:mm")
StrRecord = "SELECT ComID,DailyDate,EmpCode,ShiftIn,TimeIn,ShiftLate,BreakHrs,TimeOut,ShiftOT,ShiftN,DayStatus,BusAvail FROM Download_Daily_Data;"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    strDate = Format(R![DailyDate], cnstDtFrmtQ)
    dtIn = Format(R![TimeIn], "HH:mm")
    dtOut = Format(R![TimeOut], "HH:mm")
    dtSIn = Format(R![ShiftIn], "HH:mm")
    dtSLate = Format(R![ShiftLate], "HH:mm")
    If R![BusAvail] = "Y" Then dtSLate = Format((dtSLate + "00:15"), "HH:mm")
    dtSBreak = Format(R![BreakHrs], "HH:mm")
    dtAllowOT = Format(R![ShiftOT], "HH:mm")
    strDaySt = UCase(R![DayStatus])

    strTiffin = "N"
    dtTotalHrs = "00:00"
    If Format(dtOut, "HH:mm") <> "00:00" Then
      If R![ShiftN] = "N" Then
        dtMints = Format((dtIn - dtSLate), "HH:mm")
        If (dtIn <= dtSLate Or dtMints < "00:45") And (dtOut > dtSLate) Then
          dtTotalHrs = Format(dtSIn - dtOut, "HH:mm")
        Else
          dtTotalHrs = Format(dtIn - dtOut, "HH:mm")
        End If
        If (dtTotalHrs > "7:00") And (dtOut < "19:45" Or dtOut > "20:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")

        If strDate >= strDate1 And strDate <= strDate2 Then
          If (dtTotalHrs > "7:00") And (dtOut >= "19:45" And dtOut <= "20:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
        End If
      Else
        If dtIn < dtOut Then dtTotalHrs = Format(dtIn - dtOut, "HH:mm")
        'If dtIn > dtOut Then dtTotalHrs = Format(CDate(Format("12:00", "HH:mm")) + CDate(Format("12:00", "HH:mm")) - dtIn + dtOut, "HH:mm")
        If dtIn > dtOut Then
          If dtOut > "19:00" And dtOut < "23:59" Then
            dtTotalHrs = Format(dtIn - dtOut, "HH:mm")
          Else
            dtTotalHrs = Format(CDate(Format("12:00", "HH:mm")) + CDate(Format("12:00", "HH:mm")) - dtIn + dtOut, "HH:mm")
          End If
        End If
      End If

      dtMints = "00:" & CStr(Format(dtTotalHrs, "nn"))
      If dtMints >= "00:45" And dtMints <= "00:59" Then
        dtTotalHrs = Format((dtTotalHrs + "01:00" - dtMints), "HH:mm")
      ElseIf dtMints >= "00:25" And dtMints <= "00:44" Then
        dtTotalHrs = Format((dtTotalHrs + "00:30" - dtMints), "HH:mm")
      ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
        dtTotalHrs = Format((dtTotalHrs + "00:00" - dtMints), "HH:mm")
      End If
      If dtTotalHrs >= "12:00" And dtOut < "21:00" Then strTiffin = "Y"
    End If

    dtLateHrs = "00:00"
    strEmpSt = "-"

    If strDaySt = "G" Or strDaySt = "W" Then
      If Format(dtIn, "HH:mm") <> "00:00" Then strEmpSt = strDaySt
      If dtIn > dtSLate And R![ShiftN] = "N" Then
        dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
      End If
      If dtTotalHrs >= "12:00" And dtOut < "20:00" Then strTiffin = "Y"
    Else
      If dtIn <> "00:00" And dtOut <> "00:00" And dtTotalHrs > "00:00" Then strEmpSt = "P"
      If strDaySt = "S" Then strEmpSt = strDaySt
      If dtIn > dtSLate And R![ShiftN] = "N" Then
        dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
        strEmpSt = "L"
      End If
      If dtTotalHrs > "00:00" And dtTotalHrs < "06:00" Then strEmpSt = "H" 'Half Day
      If dtTotalHrs > "00:00" And dtTotalHrs < "04:00" Then strEmpSt = "A" 'Absent Day
    End If

    dtOTHrs = "00:00"
    dtRestOT = "00:00"
    If strDaySt = "G" Or strDaySt = "W" Then
      dtOTHrs = Format((dtOTHrs + dtTotalHrs), "HH:mm")
      dtTotalHrs = "00:00"
      If dtAllowOT <> "00:00" Then
        dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
        dtOTHrs = dtAllowOT
      End If
    Else
      If dtTotalHrs > dtSRegHrs Then dtOTHrs = Format(dtOTHrs + (dtTotalHrs - dtSRegHrs), "HH:mm")
      If dtAllowOT <> "00:00" And dtOTHrs > dtAllowOT Then
        dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
        dtOTHrs = dtAllowOT
      End If
    End If

    MainComm.CommandText = "UPDATE Download_Daily_Data SET LateHrs='" & CStr(dtLateHrs) & "',DailyHrs='" & CStr(dtTotalHrs) & "',ValidOT='" & CStr(dtOTHrs) & "'," _
          & " RestOT='" & CStr(dtRestOT) & "',TiffAllow='" & strTiffin & "',EmpStatus='" & strEmpSt & "' WHERE ((EmpCode='" & R![EmpCode] & "') AND (DailyDate='" & strDate & "'));"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

MainComm.CommandText = "UPDATE Download_Daily_Data SET ExtraOT='00:00';"
MainComm.Execute
MainComm.CommandText = "UPDATE Download_Daily_Data SET Download_Daily_Data.ExtraOT = Emp_Daily_Attendance.ExtraOT FROM Emp_Daily_Attendance" _
      & " WHERE Download_Daily_Data.DailyDate = Emp_Daily_Attendance.DailyDate AND Download_Daily_Data.EmpCode = Emp_Daily_Attendance.EmpCode AND Download_Daily_Data.ComID = Emp_Daily_Attendance.ComID;"
MainComm.Execute

'"Adding Daily Attendance Finally ..."

MainComm.CommandText = "DELETE Emp_Daily_Attendance FROM Emp_Daily_Attendance INNER JOIN Download_Daily_Data ON Emp_Daily_Attendance.DailyDate = Download_Daily_Data.DailyDate" _
      & " AND Emp_Daily_Attendance.EmpCode = Download_Daily_Data.EmpCode AND Emp_Daily_Attendance.ComID = Download_Daily_Data.ComID;"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Emp_Daily_Attendance(ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,EmpStatus,DayStatus,BusAvail,MinTime)" _
      & " SELECT ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,EmpStatus,DayStatus,BusAvail,MinTime FROM Download_Daily_Data;"
MainComm.Execute

MainComm.CommandText = "DELETE FROM Download_Daily_Data;"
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
Set R = Nothing
MsgBox "Successfully Updated", vbInformation, cnstMsgQ
lstEmpCode.Clear
txtTotal.Text = ""
End Sub
Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Exit", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Emp. Transfer to Night Shift"
  DeptName cboDept
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpShiftNNEntry = Nothing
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
Private Sub txtToDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtToDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtToDate_LostFocus()
  If Len(txtToDate) = 0 Then Exit Sub
  txtToDate.Text = FormatDate(txtToDate)
  On Error Resume Next
  txtDays.Text = CInt(DateDiff("D", CDate(txtDate.Text), CDate(txtToDate.Text)) + 1)
End Sub
