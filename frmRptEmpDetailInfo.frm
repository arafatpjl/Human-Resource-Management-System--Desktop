VERSION 5.00
Begin VB.Form frmRptEmpDetailInfo 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7839
   ClientLeft      =   2821
   ClientTop       =   3003
   ClientWidth     =   5187
   ControlBox      =   0   'False
   Icon            =   "frmRptEmpDetailInfo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7839
   ScaleWidth      =   5187
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDBBL 
      BackColor       =   &H00C0C000&
      Caption         =   "DBBL Account Form"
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
      Left            =   416
      TabIndex        =   32
      Top             =   7267
      Width           =   1482
   End
   Begin VB.CommandButton cmdshow 
      Caption         =   "&-"
      Height          =   255
      Left            =   6720
      TabIndex        =   29
      Top             =   4320
      Width           =   615
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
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
      Left            =   3660
      TabIndex        =   28
      Top             =   7267
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Preview &Details"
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
      Left            =   2028
      TabIndex        =   25
      Top             =   7267
      Width           =   1469
   End
   Begin VB.CommandButton cmdJoinLetter 
      BackColor       =   &H00C0C000&
      Caption         =   "&Joining Letter"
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
      Height          =   494
      Left            =   520
      TabIndex        =   24
      Top             =   6383
      Width           =   884
   End
   Begin VB.Frame Frame2 
      Height          =   1695
      Left            =   360
      TabIndex        =   16
      Top             =   1680
      Width           =   4575
      Begin VB.CommandButton cmdNominee 
         BackColor       =   &H00C0C000&
         Caption         =   "Update Nominee Info."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   806
         Left            =   3718
         TabIndex        =   33
         Top             =   572
         Width           =   832
      End
      Begin VB.CheckBox chkLeft 
         Caption         =   "Show Left  && ML Employee"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   2067
         TabIndex        =   31
         Top             =   150
         Width           =   2235
      End
      Begin VB.CheckBox Chkshowcause 
         Caption         =   "Show Cause"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   286
         Left            =   2067
         TabIndex        =   30
         Top             =   832
         Width           =   1443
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   18
         ToolTipText     =   "Select Sub Department"
         Top             =   1200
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   17
         ToolTipText     =   "Select Name of Department"
         Top             =   480
         Width           =   3375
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
         TabIndex        =   20
         Top             =   960
         Width           =   1455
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
         TabIndex        =   19
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame FrameCategory 
      Caption         =   " Employee Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   360
      TabIndex        =   1
      Tag             =   "W"
      Top             =   1080
      Width           =   4575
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
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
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
         Left            =   1440
         TabIndex        =   4
         Top             =   240
         Width           =   885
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
         Left            =   3480
         TabIndex        =   3
         Top             =   240
         Width           =   1035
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
         Left            =   2400
         TabIndex        =   2
         Top             =   240
         Width           =   1035
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3615
      Left            =   360
      TabIndex        =   0
      Top             =   3360
      Width           =   4575
      Begin VB.CommandButton cmdSrvBook 
         BackColor       =   &H00C0C000&
         Caption         =   "Service Book"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   494
         Left            =   1170
         TabIndex        =   34
         Top             =   3016
         Width           =   884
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   1380
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   21
         ToolTipText     =   "Select Employee Code No."
         Top             =   240
         Width           =   3135
      End
      Begin VB.TextBox txtTotal 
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
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   3470
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   10
         Top             =   2910
         Width           =   1035
      End
      Begin VB.CommandButton cmdAdd 
         BackColor       =   &H00C0C000&
         Caption         =   "&Add to List"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   3240
         TabIndex        =   9
         Top             =   1020
         Width           =   1185
      End
      Begin VB.CommandButton cmdRemove 
         BackColor       =   &H00C0C000&
         Caption         =   "&Remove"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1680
         TabIndex        =   8
         Top             =   1020
         Width           =   1035
      End
      Begin VB.CommandButton cmdRemoveAll 
         BackColor       =   &H00C0C000&
         Caption         =   "Re&move All"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   120
         TabIndex        =   7
         Top             =   1020
         Width           =   1095
      End
      Begin VB.ListBox lstEmpCode 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Columns         =   3
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   1482
         ItemData        =   "frmRptEmpDetailInfo.frx":000C
         Left            =   120
         List            =   "frmRptEmpDetailInfo.frx":000E
         Sorted          =   -1  'True
         TabIndex        =   6
         Top             =   1440
         Width           =   4395
      End
      Begin VB.ComboBox cboToCode 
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
         Left            =   1380
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   600
         Width           =   3135
      End
      Begin VB.Label lblTotal 
         Caption         =   "Total : "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   221
         Left            =   2639
         TabIndex        =   15
         Top             =   3003
         Width           =   611
      End
      Begin VB.Label lblTo 
         Alignment       =   2  'Center
         Caption         =   "To"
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
         Left            =   240
         TabIndex        =   14
         Top             =   600
         Width           =   435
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
         Index           =   2
         Left            =   1080
         TabIndex        =   13
         Top             =   600
         Width           =   255
      End
      Begin VB.Label Label1 
         Caption         =   "Emp Code"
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
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   975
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
         Index           =   3
         Left            =   1092
         TabIndex        =   11
         Top             =   234
         Width           =   260
      End
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "EMPLOYEE INFORMATION"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.27
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   480
      TabIndex        =   26
      Top             =   360
      Width           =   5175
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   780
      Left            =   0
      TabIndex        =   23
      Top             =   7085
      Width           =   5889
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   27
      Top             =   0
      Width           =   5895
   End
End
Attribute VB_Name = "frmRptEmpDetailInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboSubDept_LostFocus()
  If Len(cboSubDept) = 0 Then Exit Sub
  cboEmpCode.Clear
  cboEmpCode.Refresh
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  
  If chkLeft.Value = 1 Then
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND ((MLeave = 1) or (MLeft = 1)) AND (WStatus = '" & FrameCategory.Tag & "'));"
  Else
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0)) AND (WStatus='" & FrameCategory.Tag & "');"
  End If
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
       cboEmpCode.AddItem r![EmployeeCode]
       cboToCode.AddItem r![EmployeeCode]
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing
End Sub

Private Sub cmdAdd_Click()
    Dim strStatus As String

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

    Set r = New ADODB.Recordset
    If chkLeft.Value = 1 Then
      StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "') AND ((MLeave = 1) OR (MLeft = 1)) AND (WStatus = '" & FrameCategory.Tag & "'))" _
                & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
    Else
      StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0) AND (WStatus = '" & FrameCategory.Tag & "'))" _
                & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
    End If
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      Do Until r.EOF
        lstEmpCode.AddItem r![EmployeeCode]
        txtTotal.Text = CStr(lstEmpCode.ListCount)
        r.MoveNext
      Loop
    End If
    r.Close
    Set r = Nothing
End Sub

Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub

Private Sub cmdJoinLetter_Click()

Dim intOpenRate As Integer

If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
MainComm.Execute


If strStatus = "F" Or strStatus = "W" Then

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,PreAddress,PerAddress,JoiningDate,Department,Section," _
      & " Designation,OpenRate,OpenGrade,ComName,Address) SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName," _
      & " Employee_Information.MothersName,Employee_Information.HusbandName,Employee_Information.PreAddress,Employee_Information.PerAddress,Employee_Information.JoiningDate," _
      & " Employee_Information.Department,Employee_Information.Section,Employee_Information.Designation,Employee_Information.OpenRate,Employee_Information.WStatus," _
      & " Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID" _
      & " WHERE (((Employee_Information.EmployeeCode)='" & cboEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ")) AND ((Employee_Information.WSTATUS)IN ('W','F'));"
MainComm.Execute

ElseIf strStatus = "S" Or strStatus = "J" Then

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,PreAddress,PerAddress,JoiningDate,Department,Section," _
      & " Designation,OpenRate,OpenGrade,ComName,Address) SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName," _
      & " Employee_Information.MothersName,Employee_Information.HusbandName,Employee_Information.PreAddress,Employee_Information.PerAddress,Employee_Information.JoiningDate," _
      & " Employee_Information.Department,Employee_Information.Section,Employee_Information.Designation,Employee_Information.OpenRate,Employee_Information.WStatus," _
      & " Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID" _
      & " WHERE (((Employee_Information.EmployeeCode)='" & cboEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ")) AND ((Employee_Information.WSTATUS)IN ('S','J'));"
MainComm.Execute




End If


intOpenRate = 0
StrRecord = "SELECT OpenGrade,OpenRate FROM Temp_Emp_Detail_Info;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  If r![OpenGrade] = "W" Or boJRMgt = True Then intOpenRate = r![OpenRate]
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrBasic=[OpenRate]*" & V_rateBasic / 100 & ",Remarks='" & ConvertToWords(intOpenRate) & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrHRent=[CurrBasic]*" & V_rateHRent / 100 & ",CurrMedical=0,OpenSPAllow=0;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrMedical=150,OpenSPAllow=100 WHERE OpenRate>1499;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrSPAllow=[OpenRate]-([CurrBasic]+[CurrHRent]+[CurrMedical]+[OpenSPAllow]);"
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

'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
If CompanyID = 1 Then
Set Report = Appl.OpenReport(ReportPath & "join letter PJL.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "join letter PJL.rpt"
ElseIf CompanyID = 2 Or CompanyID = 2 = 5 Then
Set Report = Appl.OpenReport(ReportPath & "join letter J2L.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "join letter J2L.rpt"
ElseIf CompanyID = 3 Then
Set Report = Appl.OpenReport(ReportPath & "join letter PAL.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "join letter PAL.rpt"
End If
Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'CrystalReport1.PrintReport

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
MainComm.Execute

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub

Private Sub cmdNominee_Click()
  Unload Me
  frmEmpBankAccountNominee.Show 1
End Sub

Private Sub cmdPrint_Click()
    If optWorker.Value = True Then
        strStatus = "W"
    ElseIf optStaff.Value = True Then
        strStatus = "F"
    ElseIf optJrMgt.Value = True Then
        strStatus = "J"
    ElseIf optSrMgt.Value = True Then
        strStatus = "S"
    End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
        Exit Sub
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
    StrRecord = "SELECT EmpCode FROM Temp_Emp_Detail_Info;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
    r.Close
    
    MainConn.BeginTrans
    
'    StrRecord = "SELECT EmployeeCode FROM Emp_Edu_Qualification WHERE ((EmployeeCode='" & cboEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
'    r.Open StrRecord, MainConn, adOpenStatic

    If strStatus = "F" Or strStatus = "W" Then
        '
        
        
           lstEmpCode.ListIndex = -1
           For intI = 1 To lstEmpCode.ListCount
           lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
               
               Set r = New ADODB.Recordset
               StrRecord = "SELECT EmployeeCode FROM Emp_Edu_Qualification WHERE ((EmployeeCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
               r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
         
         
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,Age,BirthDate,Religion,PreAddress,PerAddress," _
                & " District,BloodGroup,JoiningDate,Department,Section,Designation,OpenRate,CurrRate,OpenGrade,Remarks,ExamName,PassingYear,Institution,Division,SLNo,ComName,Address,SubSection)" _
                & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.MothersName,Employee_Information.HusbandName," _
                & " Employee_Information.Age,Employee_Information.BirthDate,Employee_Information.Religion,Employee_Information.PreAddress,Employee_Information.PerAddress," _
                & " Employee_Information.District,Employee_Information.BloodGroup,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
                & " Employee_Information.Designation,Employee_Information.OpenRate,Employee_Information.CurrRate,Employee_Information.WStatus,Employee_Information.Remarks,Emp_Edu_Qualification.ExamName," _
                & " Emp_Edu_Qualification.PassingYear,Emp_Edu_Qualification.Institution,Emp_Edu_Qualification.Division,Emp_Edu_Qualification.SLNo,Company_Information.Name," _
                & " Company_Information.Address,Employee_Information.leftdate FROM (Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID)" _
                & " INNER JOIN Emp_Edu_Qualification ON (Employee_Information.ComID = Emp_Edu_Qualification.ComID)AND(Employee_Information.EmployeeCode = Emp_Edu_Qualification.EmployeeCode)" _
                & " WHERE (((Employee_Information.EmployeeCode)='" & lstEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ") AND ((Employee_Information.WSTATUS) = '" & strStatus & "')) ORDER BY Emp_Edu_Qualification.SLNo;"
            MainComm.Execute
            
       ' Next intI
        
        Else
'        lstEmpCode.ListIndex = -1
'           For intI = 1 To lstEmpCode.ListCount
'           lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
'
        
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,Age,BirthDate,Religion,PreAddress,PerAddress,District,BloodGroup," _
                & " JoiningDate,Department,Section,Designation,OpenRate,CurrRate,OpenGrade,Remarks,ComName,Address,SubSection) SELECT Employee_Information.EmployeeCode,Employee_Information.Name," _
                & " Employee_Information.FathersName,Employee_Information.MothersName,Employee_Information.HusbandName,Employee_Information.Age,Employee_Information.BirthDate," _
                & " Employee_Information.Religion,Employee_Information.PreAddress,Employee_Information.PerAddress,Employee_Information.District,Employee_Information.BloodGroup," _
                & " Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section,Employee_Information.Designation,Employee_Information.OpenRate," _
                & " Employee_Information.CurrRate,Employee_Information.WStatus,Employee_Information.Remarks,Company_Information.Name,Company_Information.Address,Employee_Information.leftdate FROM Company_Information " _
                & " INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID  " _
                & " WHERE (((Employee_Information.EmployeeCode)='" & lstEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ")) AND ((Employee_Information.WSTATUS)= '" & strStatus & "');"
            MainComm.Execute
            
              
        End If
       
' ElseIf strStatus = "S" Or strStatus = "J" Then
' lstEmpCode.ListIndex = -1
'           For intI = 1 To lstEmpCode.ListCount
'           lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
'
'               Set r = New ADODB.Recordset
'               StrRecord = "SELECT EmployeeCode FROM Emp_Edu_Qualification WHERE ((EmployeeCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
'               r.Open StrRecord, MainConn, adOpenStatic
'               If r.EOF = False And r.BOF = False Then
'
'
'
''        If r.EOF = False And r.BOF = False Then
'            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,Age,BirthDate,Religion,PreAddress,PerAddress," _
'                & " District,BloodGroup,JoiningDate,Department,Section,Designation,OpenRate,CurrRate,OpenGrade,Remarks,ExamName,PassingYear,Institution,Division,SLNo,ComName,Address)" _
'                & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.MothersName,Employee_Information.HusbandName," _
'                & " Employee_Information.Age,Employee_Information.BirthDate,Employee_Information.Religion,Employee_Information.PreAddress,Employee_Information.PerAddress," _
'                & " Employee_Information.District,Employee_Information.BloodGroup,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
'                & " Employee_Information.Designation,Employee_Information.OpenRate,Employee_Information.CurrRate,Employee_Information.WStatus,Employee_Information.Remarks,Emp_Edu_Qualification.ExamName," _
'                & " Emp_Edu_Qualification.PassingYear,Emp_Edu_Qualification.Institution,Emp_Edu_Qualification.Division,Emp_Edu_Qualification.SLNo,Company_Information.Name," _
'                & " Company_Information.Address FROM (Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID)" _
'                & " INNER JOIN Emp_Edu_Qualification ON (Employee_Information.ComID = Emp_Edu_Qualification.ComID)AND(Employee_Information.EmployeeCode = Emp_Edu_Qualification.EmployeeCode)" _
'                & " WHERE (((Employee_Information.EmployeeCode)='" & cboEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ") AND ((Employee_Information.WSTATUS)IN ('S','J'))) ORDER BY Emp_Edu_Qualification.SLNo;"
'            MainComm.Execute
'        Else
'            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,Age,BirthDate,Religion,PreAddress,PerAddress,District,BloodGroup," _
'                & " JoiningDate,Department,Section,Designation,OpenRate,CurrRate,OpenGrade,Remarks,ComName,Address) SELECT Employee_Information.EmployeeCode,Employee_Information.Name," _
'                & " Employee_Information.FathersName,Employee_Information.MothersName,Employee_Information.HusbandName,Employee_Information.Age,Employee_Information.BirthDate," _
'                & " Employee_Information.Religion,Employee_Information.PreAddress,Employee_Information.PerAddress,Employee_Information.District,Employee_Information.BloodGroup," _
'                & " Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section,Employee_Information.Designation,Employee_Information.OpenRate," _
'                & " Employee_Information.CurrRate,Employee_Information.WStatus,Employee_Information.Remarks,Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN Employee_Information" _
'                & " ON Company_Information.ID = Employee_Information.ComID WHERE (((Employee_Information.EmployeeCode)='" & cboEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ")) AND ((Employee_Information.WSTATUS)IN ('S','J'));"
'            MainComm.Execute
 '    End If
 
     r.Close
        Next intI
        
        
     ElseIf strStatus = "S" Or strStatus = "J" Then
     
     
           lstEmpCode.ListIndex = -1
           For intI = 1 To lstEmpCode.ListCount
           lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1

               Set r = New ADODB.Recordset
               StrRecord = "SELECT EmployeeCode FROM Emp_Edu_Qualification WHERE ((EmployeeCode='" & lstEmpCode.Text & "') AND (ComID=" & CompanyID & "));"
               r.Open StrRecord, MainConn, adOpenStatic
       
        If r.EOF = False And r.BOF = False Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,Age,BirthDate,Religion,PreAddress,PerAddress," _
                & " District,BloodGroup,JoiningDate,Department,Section,Designation,OpenRate,CurrRate,OpenGrade,Remarks,ExamName,PassingYear,Institution,Division,SLNo,ComName,Address)" _
                & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.MothersName,Employee_Information.HusbandName," _
                & " Employee_Information.Age,Employee_Information.BirthDate,Employee_Information.Religion,Employee_Information.PreAddress,Employee_Information.PerAddress," _
                & " Employee_Information.District,Employee_Information.BloodGroup,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
                & " Employee_Information.Designation,Employee_Information.OpenRate,Employee_Information.CurrRate,Employee_Information.WStatus,Employee_Information.Remarks,Emp_Edu_Qualification.ExamName," _
                & " Emp_Edu_Qualification.PassingYear,Emp_Edu_Qualification.Institution,Emp_Edu_Qualification.Division,Emp_Edu_Qualification.SLNo,Company_Information.Name," _
                & " Company_Information.Address FROM (Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID)" _
                & " INNER JOIN Emp_Edu_Qualification ON (Employee_Information.ComID = Emp_Edu_Qualification.ComID)AND(Employee_Information.EmployeeCode = Emp_Edu_Qualification.EmployeeCode)" _
                & " WHERE (((Employee_Information.EmployeeCode)='" & lstEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ") AND ((Employee_Information.WSTATUS)= '" & strStatus & "')) ORDER BY Emp_Edu_Qualification.SLNo;"
            MainComm.Execute
        Else
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,Age,BirthDate,Religion,PreAddress,PerAddress,District,BloodGroup," _
                & " JoiningDate,Department,Section,Designation,OpenRate,CurrRate,OpenGrade,Remarks,ComName,Address) SELECT Employee_Information.EmployeeCode,Employee_Information.Name," _
                & " Employee_Information.FathersName,Employee_Information.MothersName,Employee_Information.HusbandName,Employee_Information.Age,Employee_Information.BirthDate," _
                & " Employee_Information.Religion,Employee_Information.PreAddress,Employee_Information.PerAddress,Employee_Information.District,Employee_Information.BloodGroup," _
                & " Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section,Employee_Information.Designation,Employee_Information.OpenRate," _
                & " Employee_Information.CurrRate,Employee_Information.WStatus,Employee_Information.Remarks,Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN Employee_Information" _
                & " ON Company_Information.ID = Employee_Information.ComID WHERE (((Employee_Information.EmployeeCode)='" & lstEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ")) AND ((Employee_Information.WSTATUS)= '" & strStatus & "');"
            MainComm.Execute
     End If

     r.Close
        Next intI

       
         
         End If
         
         If Chkshowcause.Value = 1 Then
         MainComm.CommandText = " Delete from Temp_Employee_Information_Cause "
          MainComm.Execute
         
          MainComm.CommandText = " Insert into Temp_Employee_Information_Cause SELECT Name, FathersName,HusbandName, Designation,EmployeeCode, Section, PerAddress, PreAddress, ComID FROM   Employee_Information where EmployeeCode ='" & cboToCode.Text & "'"
          MainComm.Execute
         End If
  '  r.Close
'    MainComm.CommandText = "UPDATE Temp_Emp_Detail_Info SET PFMember = 1 FROM Temp_Emp_Detail_Info " _
'        & " INNER JOIN New_Emp_PF_Member ON Temp_Emp_Detail_Info.EmpCode = New_Emp_PF_Member.EmpCode  " _
'        & " WHERE New_Emp_PF_Member.ComID = " & CompanyID & " AND New_Emp_PF_Member.PFMember = 1;"
'    MainComm.Execute
'    If boJRMgt = False Then
'      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET OpenRate=0,CurrRate=0 WHERE OpenGrade='J';"
'      MainComm.Execute
'    End If

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET Age = YEAR(GETDATE())-(YEAR(BIRTHDATE)) WHERE BirthDate <> '01-JAN-1900';"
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
    
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    If Chkshowcause.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "\Report_ShowCause_Bangla.rpt")
    Else
    Set Report = Appl.OpenReport(ReportPath & "\emp detail information.rpt")
    End If
    

    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
    
'    CrystalReport1.ReportFileName = ReportPath + "emp detail information.rpt"
'    CrystalReport1.PrintReport
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
    MainComm.Execute

    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub cboEmpCode_Click()
    If Len(cboEmpCode) = 0 Then Exit Sub
    cboToCode.Text = cboEmpCode.Text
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


Private Sub cmdShow_Click()
   ' If strUserlogvar <> cnstUserlogvar Then Exit Sub
        optJrMgt.Enabled = True
        optSrMgt.Enabled = True
   
End Sub
Private Sub cmdDBBL_Click()
  Unload Me
  frmEmpBankAccountOpen.Show 1
End Sub

Private Sub cmdSrvBook_Click()
  Unload Me
  ''frmEmpServiceDetail.Show 1
  frmEmpServiceBook.Show 1
End Sub

Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Employee Details"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
  DeptName cboDept
  
  Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJrMgt.Enabled = True
    Else
    optJrMgt.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSrMgt.Enabled = True
    Else
    optSrMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close

'  If boSRMgt = False And CompanyID = 1 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptEmpDetailInfo = Nothing
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
  
End Sub
Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
 
End Sub
Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"

End Sub
Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
 
End Sub
