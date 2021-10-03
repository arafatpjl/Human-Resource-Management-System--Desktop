VERSION 5.00
Begin VB.Form frmPayAdvOfficerOT 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7050
   ClientLeft      =   2640
   ClientTop       =   1815
   ClientWidth     =   5715
   ControlBox      =   0   'False
   Icon            =   "frmPayAdvOfficerOT.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   5715
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtTiffDay 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Top             =   5190
      Width           =   1785
   End
   Begin VB.ComboBox cboLineNo 
      BackColor       =   &H00FFFFFF&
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
      TabIndex        =   7
      Top             =   5640
      Width           =   1785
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
      Left            =   120
      TabIndex        =   35
      Top             =   7320
      Width           =   1215
   End
   Begin VB.TextBox txtPayDay 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Top             =   4290
      Width           =   1785
   End
   Begin VB.TextBox txtPeriod 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Top             =   4740
      Width           =   1785
   End
   Begin VB.TextBox txtJoinDate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Top             =   3840
      Width           =   1785
   End
   Begin VB.TextBox txtDesig 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Top             =   3390
      Width           =   3525
   End
   Begin VB.Frame Frame4 
      Height          =   2175
      Left            =   4050
      TabIndex        =   25
      Top             =   3780
      Width           =   1545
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
         Left            =   210
         TabIndex        =   11
         Top             =   1650
         Width           =   1125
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
         Left            =   210
         TabIndex        =   10
         Top             =   1230
         Width           =   1125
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
         Left            =   210
         TabIndex        =   9
         ToolTipText     =   "Click for Form Close"
         Top             =   660
         Width           =   1125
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
         Left            =   210
         TabIndex        =   8
         ToolTipText     =   "Click for Save Record"
         Top             =   240
         Width           =   1125
      End
   End
   Begin VB.ComboBox cboSubDept 
      BackColor       =   &H00FFFFFF&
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
      Top             =   2130
      Width           =   3525
   End
   Begin VB.ComboBox cboDept 
      BackColor       =   &H00FFFFFF&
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
      Top             =   1710
      Width           =   3525
   End
   Begin VB.ComboBox cboMonth 
      BackColor       =   &H00FFFFFF&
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
      ItemData        =   "frmPayAdvOfficerOT.frx":0442
      Left            =   2100
      List            =   "frmPayAdvOfficerOT.frx":0444
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1290
      Width           =   3525
   End
   Begin VB.ComboBox cboEmpCode 
      BackColor       =   &H00FFFFFF&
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
      Top             =   2550
      Width           =   3525
   End
   Begin VB.TextBox txtName 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Top             =   2970
      Width           =   3525
   End
   Begin VB.Label Label12 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   40
      Top             =   6120
      Width           =   5775
   End
   Begin VB.Label Label10 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   39
      Top             =   0
      Width           =   5775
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
      TabIndex        =   38
      Top             =   5190
      Width           =   255
   End
   Begin VB.Label Label23 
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
      TabIndex        =   37
      Top             =   5640
      Width           =   255
   End
   Begin VB.Label Label24 
      Caption         =   "Section/Line No."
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
      TabIndex        =   36
      Top             =   5640
      Width           =   1455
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
      Top             =   5190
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
      Top             =   4290
      Width           =   255
   End
   Begin VB.Label Label5 
      Caption         =   "Total Payable Days"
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
      Top             =   4290
      Width           =   1635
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
      Top             =   4740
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
      Top             =   4740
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
      Top             =   3840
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
      Top             =   3840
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
      Top             =   3390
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
      Top             =   3390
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
      Top             =   2130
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
      Top             =   2130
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
      Top             =   1710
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
      Top             =   1710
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
      Top             =   1290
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
      Top             =   1290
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
      Top             =   2970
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
      Top             =   2970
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
      Top             =   2550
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
      Top             =   2550
      Width           =   1335
   End
End
Attribute VB_Name = "frmPayAdvOfficerOT"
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
If Len(cboEmpCode) = 0 Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
StrRecord = "SELECT Name,JoiningDate,Designation FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtName.Text = "  " & r![Name]
  txtdesig.Text = "  " & r![Designation]
  txtjoindate.Text = Format(r![JoiningDate], cnstDtFrmtI)
End If
r.Close

txtPayDay.Text = "0"
txtPeriod.Text = ""
txtTiffDay.Text = "0"
cboLineNo.Text = cboSubDept.Text

StrRecord = "SELECT TiffinDay,ExtDay,ExtPeriod,Section FROM Pay_Advice_Officer WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
          & " AND (Month='" & cboMonth.Text & "') AND (Year='" & PeriodYear & "') AND (Dept='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtPayDay.Text = r![ExtDay]
  txtPeriod.Text = IIf(IsNull(r![ExtPeriod]), "", r![ExtPeriod])
  txtTiffDay.Text = r![TiffinDay]
  cboLineNo.Text = r![Section]
End If
r.Close

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If
Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboLineNo_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboMonth_KeyDown(KeyCode As Integer, Shift As Integer)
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
  cboEmpCode.Clear
  Set r = New ADODB.Recordset
  StrRecord = "SELECT EmpCode FROM Pay_Advice_Officer WHERE ((ComID=" & CompanyID & ") AND (Month='" & cboMonth.Text & "')" _
            & " AND (Year='" & PeriodYear & "') AND (Dept='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      cboEmpCode.AddItem r![empcode]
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

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Pay_Advice;"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Pay_Advice(EmpCode,EmpName,JoinDate,Desig,[Month],[Year],ExtDay,TiffinDay,Dept,SubDept,[Section],ExtPeriod)" _
      & " SELECT Pay_Advice_Officer.EmpCode,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Designation,Pay_Advice_Officer.Month," _
      & " Pay_Advice_Officer.Year,Pay_Advice_Officer.ExtDay,Pay_Advice_Officer.TiffinDay,Pay_Advice_Officer.Dept,Pay_Advice_Officer.SubDept,Pay_Advice_Officer.Section," _
      & " Pay_Advice_Officer.ExtPeriod FROM Pay_Advice_Officer INNER JOIN Employee_Information ON (Pay_Advice_Officer.ComID = Employee_Information.ComID)" _
      & " AND (Pay_Advice_Officer.EmpCode = Employee_Information.EmployeeCode) WHERE (((Pay_Advice_Officer.Month)='" & cboMonth.Text & "')" _
      & " AND ((Pay_Advice_Officer.Year)='" & PeriodYear & "') AND ((Pay_Advice_Officer.Dept)='" & cboDept.Text & "') AND ((Pay_Advice_Officer.ComID)=" & CompanyID & ")" _
      & " AND ((Pay_Advice_Officer.ExtDay)<>0 OR ((Pay_Advice_Officer.TiffinDay)<>0)));"
MainComm.Execute

StrRecord = "SELECT Dept FROM Temp_Pay_Advice GROUP BY Dept;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

If Len(cboSubDept) > 0 Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Pay_Advice WHERE SubDept<>'" & cboSubDept.Text & "';"
  MainComm.Execute
End If
If Len(cboLineNo) > 0 Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Pay_Advice WHERE Section<>'" & cboLineNo.Text & "';"
  MainComm.Execute
End If

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Pay_Advice SET ComName='" & FindCompName(CompanyID) & "',Address='" & FindCompAddress(CompanyID) & "';"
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

CrystalReport1.ReportFileName = ReportPath + "pay advice ot.rpt"
CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdSave_Click()

If Len(cboMonth) = 0 Then
  MsgBox "Select Month", vbInformation, cnstMsgInfo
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

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON UPDATE Pay_Advice_Officer SET ExtDay=" & CSng(txtPayDay.Text) & ",TiffinDay=" & CSng(txtTiffDay.Text) & "," _
      & " ExtPeriod='" & txtPeriod.Text & "' WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
      & " AND (Month='" & cboMonth.Text & "') AND (Year='" & PeriodYear & "') AND (Dept='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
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
       
txtName.Text = ""
txtdesig.Text = ""
txtjoindate.Text = ""
txtPayDay.Text = "0"
txtPeriod.Text = ""
txtTiffDay.Text = "0"
cboEmpCode.SetFocus

Screen.MousePointer = vbDefault
Set r = Nothing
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

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Pay_Advice;"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Pay_Advice([Year],[Month],Dept,SubDept,AttDay,ExtDay,TiffinDay)" _
      & " SELECT [Year],[Month],Dept,SubDept,Count(EmpCode) AS TotalEmp,Sum(ExtDay) AS TExtDay,Sum(TiffinDay) AS TTiffinDay" _
      & " From Pay_Advice_Officer Where ((ComID=" & CompanyID & ") AND (ExtDay<>0 OR (TiffinDay<>0))) GROUP BY [Year],[Month],Dept,SubDept" _
      & " HAVING (([Year]='" & PeriodYear & "') AND ([Month]='" & cboMonth.Text & "') AND (Dept='" & cboDept.Text & "'));"
MainComm.Execute

StrRecord = "SELECT Dept FROM Temp_Pay_Advice GROUP BY Dept;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Pay_Advice SET ComName='" & FindCompName(CompanyID) & "',Address='" & FindCompAddress(CompanyID) & "';"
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

CrystalReport1.ReportFileName = ReportPath + "pay adv summary ot.rpt"
CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Monthly Pay Advice for Staff && Officers - Extra Days"
  DeptName cboDept
  prcMonthName cboMonth
  
  Set r = New ADODB.Recordset
  StrRecord = "SELECT SubDeptName FROM Sub_Dept_Name WHERE ComID=" & CompanyID & " GROUP BY SubDeptName;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      cboLineNo.AddItem r![SubDeptName]
      r.MoveNext
    Loop
  End If
  r.Close
  Set r = Nothing
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmPayAdvOfficerOT = Nothing
End Sub
Private Sub txtPeriod_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtPeriod_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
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
  If KeyCode = 13 Then SendKeys "{TAB}"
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
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtTiffDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtTiffDay_LostFocus()
  If Len(txtTiffDay) = 0 Then txtTiffDay.Text = "0"
End Sub
