VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form frmEmpExtraDayEntry 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  "
   ClientHeight    =   5070
   ClientLeft      =   2640
   ClientTop       =   2205
   ClientWidth     =   5805
   ControlBox      =   0   'False
   Icon            =   "frmEmpExtraDayEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5070
   ScaleWidth      =   5805
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtTiffDay 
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
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   2100
      TabIndex        =   5
      Top             =   3270
      Width           =   2145
   End
   Begin VB.CommandButton cmdExtra 
      BackColor       =   &H00C0C000&
      Caption         =   "E&xtra Days"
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
      Left            =   150
      TabIndex        =   35
      Top             =   6180
      Width           =   1215
   End
   Begin VB.TextBox txtPayDay 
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
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   2100
      TabIndex        =   4
      Top             =   2850
      Width           =   2145
   End
   Begin VB.TextBox txtPeriod 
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
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   2100
      TabIndex        =   6
      Top             =   3690
      Width           =   3525
   End
   Begin VB.TextBox txtJoinDate 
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
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   2100
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   14
      Top             =   2430
      Width           =   2145
   End
   Begin VB.TextBox txtDesig 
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
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   2100
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   13
      Top             =   2040
      Width           =   3525
   End
   Begin VB.Frame Frame4 
      Height          =   795
      Left            =   180
      TabIndex        =   25
      Top             =   4140
      Width           =   5445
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
         Left            =   2520
         TabIndex        =   9
         ToolTipText     =   "Delete Record"
         Top             =   270
         Width           =   885
      End
      Begin VB.CommandButton cmdSummary 
         BackColor       =   &H00C0C000&
         Caption         =   "Su&mmary"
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
         Left            =   1260
         TabIndex        =   10
         Top             =   270
         Width           =   1065
      End
      Begin VB.CommandButton cmdPreview 
         BackColor       =   &H00C0C000&
         Caption         =   "Pre&view"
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
         Left            =   150
         TabIndex        =   11
         Top             =   270
         Width           =   1035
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
         Left            =   3480
         TabIndex        =   8
         ToolTipText     =   "Click for Form Close"
         Top             =   270
         Width           =   855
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
         Left            =   4410
         TabIndex        =   7
         ToolTipText     =   "Click for Save Record"
         Top             =   270
         Width           =   885
      End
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
      Left            =   2100
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   870
      Width           =   3525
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
      Left            =   2100
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   3525
   End
   Begin VB.ComboBox cboMonth 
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
      ItemData        =   "frmEmpExtraDayEntry.frx":0442
      Left            =   2100
      List            =   "frmEmpExtraDayEntry.frx":0444
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   90
      Width           =   3525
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
      Left            =   2100
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1260
      Width           =   3525
   End
   Begin VB.TextBox txtName 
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
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   2100
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   12
      Top             =   1650
      Width           =   3525
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   1440
      Top             =   90
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.Label Label7 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1860
      TabIndex        =   36
      Top             =   3270
      Width           =   255
   End
   Begin VB.Label Label8 
      Caption         =   "Tiffin Sub Days"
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
      Height          =   255
      Left            =   180
      TabIndex        =   34
      Top             =   3270
      Width           =   1605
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1860
      TabIndex        =   33
      Top             =   2850
      Width           =   255
   End
   Begin VB.Label Label5 
      Caption         =   "Total Extra Days"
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
      Height          =   255
      Left            =   180
      TabIndex        =   32
      Top             =   2850
      Width           =   1545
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1860
      TabIndex        =   31
      Top             =   3690
      Width           =   255
   End
   Begin VB.Label Label3 
      Caption         =   "Extra Work Period"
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
      Height          =   255
      Left            =   180
      TabIndex        =   30
      Top             =   3690
      Width           =   1605
   End
   Begin VB.Label Label13 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   1860
      TabIndex        =   29
      Top             =   2430
      Width           =   255
   End
   Begin VB.Label Label2 
      Caption         =   "Joining Date"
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
      Height          =   255
      Left            =   180
      TabIndex        =   28
      Top             =   2430
      Width           =   1305
   End
   Begin VB.Label Label13 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   1860
      TabIndex        =   27
      Top             =   2040
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Designation"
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
      Height          =   255
      Left            =   180
      TabIndex        =   26
      Top             =   2040
      Width           =   1305
   End
   Begin VB.Label Label60 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1860
      TabIndex        =   24
      Top             =   870
      Width           =   255
   End
   Begin VB.Label Label59 
      Caption         =   "Sub Department"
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
      Height          =   255
      Left            =   180
      TabIndex        =   23
      Top             =   870
      Width           =   1455
   End
   Begin VB.Label Label58 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   180
      TabIndex        =   22
      Top             =   480
      Width           =   1245
   End
   Begin VB.Label Label13 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   1860
      TabIndex        =   21
      Top             =   480
      Width           =   255
   End
   Begin VB.Label Label13 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   1860
      TabIndex        =   20
      Top             =   90
      Width           =   255
   End
   Begin VB.Label Label29 
      Caption         =   "Month Name"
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
      Height          =   255
      Left            =   180
      TabIndex        =   19
      Top             =   90
      Width           =   1245
   End
   Begin VB.Label Label17 
      Caption         =   "Name"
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
      Height          =   255
      Left            =   180
      TabIndex        =   18
      Top             =   1650
      Width           =   525
   End
   Begin VB.Label Label13 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   1860
      TabIndex        =   17
      Top             =   1650
      Width           =   255
   End
   Begin VB.Label Label11 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1860
      TabIndex        =   16
      Top             =   1260
      Width           =   255
   End
   Begin VB.Label Label9 
      Caption         =   "Employee Code"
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
      Height          =   255
      Left            =   180
      TabIndex        =   15
      Top             =   1260
      Width           =   1335
   End
End
Attribute VB_Name = "frmEmpExtraDayEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then cboSubDept.SetFocus
End Sub
Private Sub cboEmpCode_Click()
If Len(cboEmpCode) = 0 Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
StrRecord = "SELECT Name,JoiningDate,Designation FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  txtName.Text = "  " & R![Name]
  txtDesig.Text = "  " & R![Designation]
  txtJoinDate.Text = Format(R![JoiningDate], cnstDtFrmtI)
End If
R.Close

txtPayDay.Text = "0"
txtTiffDay.Text = "0"
txtPeriod.Text = ""
cmdDelete.Enabled = False

StrRecord = "SELECT ExtDay,TiffinDay,ExtPeriod FROM Emp_Monthly_Extra_Day WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
          & " AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  txtPayDay.Text = R![ExtDay]
  txtTiffDay.Text = R![TiffinDay]
  txtPeriod.Text = IIf(IsNull(R![ExtPeriod]), "", R![ExtPeriod])
  cmdDelete.Enabled = True
End If
R.Close

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If
Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then txtPayDay.SetFocus
End Sub
Private Sub cboMonth_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then cboDept.SetFocus
End Sub
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then cboEmpCode.SetFocus
End Sub
Private Sub cboSubDept_LostFocus()
  If Len(cboSubDept) = 0 Then Exit Sub
  cboEmpCode.Clear
  Screen.MousePointer = vbHourglass
  Set R = New ADODB.Recordset
  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0));"
  R.Open StrRecord, MainConn, adOpenStatic
  If R.RecordCount > 0 Then
    Do Until R.EOF
      cboEmpCode.AddItem R![EmployeeCode]
      R.MoveNext
    Loop
  End If
  R.Close
  Screen.MousePointer = vbDefault
  Set R = Nothing
End Sub
Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub
Private Sub cmdDelete_Click()

If Len(cboMonth) = 0 Then
  MsgBox "Select Month Name", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub

Set R = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & cboMonth.Text & "') AND ([Year]='" & PeriodYear & "')" _
          & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Salary already Updated", vbCritical, cnstMsgInfo
  Exit Sub
End If
R.Close

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

MainComm.CommandText = "DELETE FROM Emp_Monthly_Extra_Day WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
      & " AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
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
       
txtName.Text = ""
txtDesig.Text = ""
txtJoinDate.Text = ""
txtPayDay.Text = "0"
txtTiffDay.Text = "0"
txtPeriod.Text = ""
cboEmpCode.SetFocus

Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdPreview_Click()

If Len(cboMonth) = 0 Then
  MsgBox "Select Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn

MainConn.BeginTrans

MainComm.CommandText = "DELETE FROM Temp_Pay_Advice;"
MainComm.Execute

StrRecord = "SELECT dtMonth,dtYear,EmpCode,ExtDay,TiffinDay,ExtPeriod,DeptName,SubDept,ComID FROM Emp_Monthly_Extra_Day" _
          & " WHERE ((dtMonth='" & cboMonth.Text & "') AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (ComID=" & CompanyID & "));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "INSERT INTO Temp_Pay_Advice([Month],[Year],EmpCode,AttDay,ExtDay,TiffinDay,Dept,[Section],ExtPeriod) VALUES('" & R![dtMonth] & "'," _
          & " '" & R![dtYear] & "','" & R![EmpCode] & "'," & R![ComID] & "," & R![ExtDay] & "," & R![TiffinDay] & ",'" & R![DeptName] & "','" & R![SubDept] & "','" & R![ExtPeriod] & "');"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

StrRecord = "SELECT Dept FROM Temp_Pay_Advice GROUP BY Dept;"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
R.Close

If Len(cboSubDept) > 0 Then
  MainComm.CommandText = "DELETE FROM Temp_Pay_Advice WHERE [Section] <>'" & cboSubDept.Text & "';"
  MainComm.Execute
End If

StrRecord = "SELECT Temp_Pay_Advice.EmpCode,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Designation" _
          & " FROM Employee_Information INNER JOIN Temp_Pay_Advice ON (Employee_Information.EmployeeCode = Temp_Pay_Advice.EmpCode)" _
          & " AND (Employee_Information.ComID = Temp_Pay_Advice.AttDay);"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "UPDATE Temp_Pay_Advice SET EmpName='" & R![Name] & "',JoinDate='" & R![JoiningDate] & "'," _
          & " Desig='" & R![Designation] & "' WHERE EmpCode='" & R![EmpCode] & "';"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

MainComm.CommandText = "UPDATE Temp_Pay_Advice SET ComName='" & FindCompName(CompanyID) & "',Address='" & FindCompAddress(CompanyID) & "';"
MainComm.Execute

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

Screen.MousePointer = vbDefault

CrystalReport1.ReportFileName = App.Path + "\pay advice ot.rpt"
CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdSave_Click()

If Len(cboMonth) = 0 Then
  MsgBox "Select Month Name", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If
If CSng(txtPayDay.Text) < 0 Then
  MsgBox "Invalid Payable Day", vbCritical, cnstMsgInfo
  txtPayDay.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  
Set R = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & cboMonth.Text & "') AND ([Year]='" & PeriodYear & "')" _
          & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount > 0 Then
  MsgBox "Salary already Updated", vbCritical, cnstMsgInfo
  Exit Sub
End If
R.Close

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = AttenDBConn

AttenDBConn.BeginTrans

MainComm.CommandText = "DELETE FROM Emp_Monthly_Extra_Day WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
      & " AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Emp_Monthly_Extra_Day(ComID,dtMonth,dtYear,EmpCode,ExtDay,TiffinDay,ExtPeriod,DeptName,SubDept)" _
      & " VALUES(" & CompanyID & ",'" & cboMonth.Text & "','" & PeriodYear & "','" & cboEmpCode.Text & "'," & CSng(txtPayDay.Text) & "," _
      & " " & CSng(txtTiffDay.Text) & ",'" & txtPeriod.Text & "','" & cboDept.Text & "','" & cboSubDept.Text & "');"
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
       
txtName.Text = ""
txtDesig.Text = ""
txtJoinDate.Text = ""
txtPayDay.Text = "0"
txtTiffDay.Text = "0"
txtPeriod.Text = ""
cboEmpCode.SetFocus

Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub cmdSummary_Click()

If Len(cboMonth) = 0 Then
  MsgBox "Select Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set R = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn

MainConn.BeginTrans

MainComm.CommandText = "DELETE FROM Temp_Pay_Advice;"
MainComm.Execute

StrRecord = "SELECT dtMonth,dtYear,Sum(ExtDay) AS TExtDay,Sum(TiffinDay) AS TTiffDay,DeptName,SubDept FROM Emp_Monthly_Extra_Day" _
          & " WHERE ComID=" & CompanyID & " GROUP BY dtMonth,dtYear,DeptName,SubDept HAVING ((dtMonth='" & cboMonth.Text & "')" _
          & " AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "'));"
R.Open StrRecord, AttenDBConn, adOpenStatic
If R.RecordCount > 0 Then
  Do Until R.EOF
    MainComm.CommandText = "INSERT INTO Temp_Pay_Advice([Month],[Year],ExtDay,TiffinDay,Dept,SubDept) VALUES('" & R![dtMonth] & "'," _
          & " '" & R![dtYear] & "'," & R![TExtDay] & "," & R![TTiffDay] & ",'" & R![DeptName] & "','" & R![SubDept] & "');"
    MainComm.Execute
    R.MoveNext
  Loop
End If
R.Close

StrRecord = "SELECT Dept FROM Temp_Pay_Advice GROUP BY Dept;"
R.Open StrRecord, MainConn, adOpenStatic
If R.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
R.Close

MainComm.CommandText = "UPDATE Temp_Pay_Advice SET ComName='" & FindCompName(CompanyID) & "',Address='" & FindCompAddress(CompanyID) & "';"
MainComm.Execute

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

Screen.MousePointer = vbDefault

CrystalReport1.ReportFileName = App.Path + "\pay adv summary ot.rpt"
CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set R = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Monthly Extra Days Entry"
  MonthName cboMonth
  DeptName cboDept

  ConnectAttendanceDB
  If boValidConn = False Then
    MsgBox "File/Path not found. Please check all the Connections", vbCritical, cnstMsgInfo
    Exit Sub
  End If
  prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  If boValidConn = True Then
    AttenDBConn.Close
    Set AttenDBConn = Nothing
    boValidConn = False
  End If
  Set frmEmpExtraDayEntry = Nothing
End Sub
Private Sub txtPeriod_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtPeriod_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then cmdSave.SetFocus
End Sub
Private Sub txtPeriod_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtPeriod_LostFocus()
  txtPeriod.Text = Trim(UCase(txtPeriod.Text))
End Sub
Private Sub txtDesig_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtJoinDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtName_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtPayDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtPayDay_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then txtTiffDay.SetFocus
End Sub
Private Sub txtPayDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtPayDay_LostFocus()
  If Len(txtPayDay) = 0 Then txtPayDay.Text = "0"
End Sub
Private Sub txtTiffDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTiffDay_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then txtPeriod.SetFocus
End Sub
Private Sub txtTiffDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtTiffDay_LostFocus()
  If Len(txtTiffDay) = 0 Then txtTiffDay.Text = "0"
End Sub
