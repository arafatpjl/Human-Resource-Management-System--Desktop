VERSION 5.00
Begin VB.Form frmEmpSPActivityEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5213
   ClientLeft      =   6981
   ClientTop       =   2119
   ClientWidth     =   6838
   ControlBox      =   0   'False
   Icon            =   "frmEmpSPActivityEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5213
   ScaleWidth      =   6838
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameCategory 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   180
      TabIndex        =   7
      Tag             =   "W"
      Top             =   650
      Width           =   6435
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
         Height          =   225
         Left            =   3150
         TabIndex        =   9
         Top             =   240
         Width           =   795
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Workers"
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
         Left            =   1890
         TabIndex        =   8
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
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
         Left            =   4080
         TabIndex        =   10
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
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
         Left            =   5280
         TabIndex        =   11
         Top             =   240
         Width           =   1035
      End
      Begin VB.Label Label2 
         Caption         =   "Emp. Category"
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
         Height          =   221
         Left            =   273
         TabIndex        =   25
         Top             =   234
         Width           =   1274
      End
      Begin VB.Label Label6 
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
         Index           =   7
         Left            =   1590
         TabIndex        =   24
         Top             =   240
         Width           =   255
      End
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
      Left            =   3690
      TabIndex        =   5
      Top             =   4706
      Width           =   1155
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
      Height          =   375
      Left            =   5340
      TabIndex        =   4
      Top             =   4706
      Width           =   1155
   End
   Begin VB.Frame Frame1 
      Height          =   2977
      Left            =   180
      TabIndex        =   14
      Top             =   1339
      Width           =   6435
      Begin VB.Frame Frame2 
         Height          =   465
         Left            =   1846
         TabIndex        =   29
         Top             =   2262
         Width           =   2106
         Begin VB.OptionButton optPregYes 
            Caption         =   "Yes"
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
            Left            =   299
            TabIndex        =   31
            Top             =   150
            Width           =   675
         End
         Begin VB.OptionButton optPregNo 
            Caption         =   "No"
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
            Left            =   1196
            TabIndex        =   30
            Top             =   150
            Value           =   -1  'True
            Width           =   546
         End
      End
      Begin VB.ComboBox cboSPAct 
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
         Height          =   286
         ItemData        =   "frmEmpSPActivityEntry.frx":000C
         Left            =   1860
         List            =   "frmEmpSPActivityEntry.frx":000E
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Top             =   1950
         Width           =   2080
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
         Left            =   1860
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   660
         Width           =   4305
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
         Left            =   1860
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   4305
      End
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
         Height          =   286
         ItemData        =   "frmEmpSPActivityEntry.frx":0010
         Left            =   1860
         List            =   "frmEmpSPActivityEntry.frx":0012
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1080
         Width           =   1534
      End
      Begin VB.Label Label6 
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
         Height          =   260
         Index           =   2
         Left            =   1586
         TabIndex        =   33
         Top             =   2444
         Width           =   260
      End
      Begin VB.Label Label4 
         Caption         =   "Set Pregnancy"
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
         Left            =   273
         TabIndex        =   32
         Top             =   2418
         Width           =   1287
      End
      Begin VB.Label Label6 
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
         Height          =   260
         Index           =   9
         Left            =   1586
         TabIndex        =   27
         Top             =   1950
         Width           =   260
      End
      Begin VB.Label Label11 
         Caption         =   "Special Activity"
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
         Left            =   273
         TabIndex        =   26
         Top             =   1950
         Width           =   1287
      End
      Begin VB.Label Label6 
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
         Left            =   1590
         TabIndex        =   22
         Top             =   660
         Width           =   255
      End
      Begin VB.Label lblSubDept 
         Caption         =   "Sub Dept."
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
         Left            =   270
         TabIndex        =   21
         Top             =   660
         Width           =   975
      End
      Begin VB.Label lblDept 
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
         Left            =   270
         TabIndex        =   20
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label6 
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
         Left            =   1590
         TabIndex        =   19
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label1 
         Caption         =   "Emp. Code"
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
         Left            =   270
         TabIndex        =   18
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label6 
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
         Index           =   3
         Left            =   1590
         TabIndex        =   17
         Top             =   1080
         Width           =   255
      End
      Begin VB.Label Label6 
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
         Left            =   1590
         TabIndex        =   16
         Top             =   1500
         Width           =   255
      End
      Begin VB.Label Label7 
         Caption         =   "Emp. Name"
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
         Left            =   270
         TabIndex        =   15
         Top             =   1500
         Width           =   975
      End
      Begin VB.Label lblEmpName 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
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
         ForeColor       =   &H00800080&
         Height          =   312
         Left            =   1859
         TabIndex        =   3
         Top             =   1495
         Width           =   4277
         WordWrap        =   -1  'True
      End
   End
   Begin VB.CommandButton cmdPreview 
      Caption         =   "Pre&view"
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
      Left            =   360
      TabIndex        =   6
      Top             =   4706
      Width           =   1155
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   741
      Index           =   1
      Left            =   -65
      TabIndex        =   23
      Top             =   4524
      Width           =   7007
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Employee Special Activity Entry "
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   364
      Left            =   182
      TabIndex        =   13
      Top             =   65
      Width           =   3991
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   525
      Index           =   0
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   6975
   End
End
Attribute VB_Name = "frmEmpSPActivityEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  cboEmpCode.ListIndex = -1

  lblEmpName.Caption = ""
  cboSPAct.Text = "N/A"
  
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
  cboEmpCode.Clear
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboEmpCode_Click()
  lblEmpName.Caption = ""
  cboSPAct.Text = "N/A"
  
  If Len(cboEmpCode) = 0 Then Exit Sub
  cmdShow_Click
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboSubDept_Click()
  If Len(cboSubDept) = 0 Then Exit Sub
  lblEmpName.Caption = ""
  cboEmpCode.Clear
  
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      cboEmpCode.AddItem r![EmployeeCode]
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing
End Sub

Private Sub cmdPreview_Click()

''If Len(cboDept) = 0 Then
''  MsgBox "Select Department", vbInformation, cnstMsgInfo
''  cboDept.SetFocus
''  Exit Sub
''End If
''If Len(cboSubDept) = 0 Then
''  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
''  cboSubDept.SetFocus
''  Exit Sub
''End If
''
''Screen.MousePointer = vbHourglass
''
''Set r = New ADODB.Recordset
''
''StrRecord = "select * from ViewbankAccount where comid = " & CompanyID & ""
''
''If Len(cboDept) <> 0 Then
''  StrRecord = StrRecord + " AND (Department = '" & cboDept.Text & "')"
''End If
''
''If Len(cboSubDept) <> 0 Then
''  StrRecord = StrRecord + " AND (Section = '" & cboSubDept.Text & "')"
''End If
''
''If Len(cboBank) <> 0 Then
''  StrRecord = StrRecord + " AND (BankName='" & cboBank.Text & "')"
''End If
''
''StrRecord = StrRecord + " AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "');"
''
''r.Open StrRecord, MainConn, adOpenStatic
''
''Set Report = Appl.OpenReport(ReportPath & "\rptBankAccountsInfo.rpt")
''
''Report.DiscardSavedData
''Report.Database.SetDataSource r
''Report.ParameterFields.GetItemByName("@ComName").AddCurrentValue StrComName
''
''frmMainReport.CRVIEWER.Refresh
''frmMainReport.CRVIEWER.ReportSource = Report
''
''frmMainReport.CRVIEWER.ViewReport
''frmMainReport.Show 1
''
''Screen.MousePointer = vbDefault
''Set r = Nothing
End Sub
Private Sub cmdSave_Click()

If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

If optPregYes.Value = True Then
  MainComm.CommandText = "UPDATE Employee_Information SET Reason = 'Pregnant' WHERE EmployeeCode = '" & cboEmpCode.Text & "' AND LEFT(Sex,1) = 'F';"
  MainComm.Execute
ElseIf optPregNo.Value = True Then
  MainComm.CommandText = "UPDATE Employee_Information SET Reason = '' WHERE EmployeeCode = '" & cboEmpCode.Text & "' AND Reason = 'Pregnant';"
  MainComm.Execute
End If

If Len(cboSPAct) > 0 Then
  MainComm.CommandText = "UPDATE Employee_Information SET SP_Actvt = '" & cboSPAct.Text & "' WHERE EmployeeCode = '" & cboEmpCode.Text & "';"
  MainComm.Execute
End If

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

MsgBox "Updated Successfully", vbInformation, "Confirmation"

cboEmpCode.ListIndex = -1
lblEmpName.Caption = ""
cboEmpCode.SetFocus
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdShow_Click()

lblEmpName.Caption = ""
cboSPAct.Text = "N/A"

If Len(cboEmpCode) = 0 Then
  MsgBox "Enter Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode,Name,SP_Actvt FROM Employee_Information WHERE EmployeeCode = '" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount > 0 Then
  lblEmpName.Caption = " " & r![Name]
  cboSPAct.Text = IIf(IsNull(r![SP_Actvt]), "N/A", r![SP_Actvt])
End If
r.Close
Set r = Nothing
End Sub
Private Sub Form_Load()

MDIfrmMain.lblCaption.Caption = "Employee Special Activity Entry"

DeptName cboDept

cboSPAct.AddItem "Fire Fighter"
cboSPAct.AddItem "Rescuer"
cboSPAct.AddItem "First Aider"
cboSPAct.AddItem "N/A"

End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpSPActivityEntry = Nothing
End Sub
Private Sub optJrMgt_Click()
  FrameCategory.Tag = "J"
End Sub
Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub optSrMgt_Click()
  FrameCategory.Tag = "S"
End Sub
Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub optStaff_Click()
  FrameCategory.Tag = "F"
End Sub
Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub optWorker_Click()
  FrameCategory.Tag = "W"
End Sub
Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
