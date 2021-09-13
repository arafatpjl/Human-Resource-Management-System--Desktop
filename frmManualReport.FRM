VERSION 5.00
Begin VB.Form frmRptPOEditDeleteInfo 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   9191
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   6825
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9191
   ScaleWidth      =   6825
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   240
      TabIndex        =   31
      Top             =   1560
      Width           =   6255
      Begin VB.CheckBox Chkbefore 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Before"
         Height          =   255
         Left            =   2160
         TabIndex        =   33
         Top             =   160
         Width           =   1215
      End
      Begin VB.CheckBox Chkpre 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Previous"
         Height          =   195
         Left            =   720
         TabIndex        =   32
         Top             =   160
         Width           =   1215
      End
   End
   Begin VB.Frame FrameCategory 
      BackColor       =   &H00FFFFFF&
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
      Height          =   615
      Left            =   240
      TabIndex        =   25
      Tag             =   "W"
      Top             =   960
      Width           =   6255
      Begin VB.OptionButton optWorker 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Worker"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.83
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   150
         TabIndex        =   29
         Top             =   300
         Value           =   -1  'True
         Width           =   1545
      End
      Begin VB.OptionButton optJrMgt 
         BackColor       =   &H00FFFFFF&
         Caption         =   "JR. Mgt."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.83
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   3120
         TabIndex        =   28
         Top             =   300
         Width           =   1335
      End
      Begin VB.OptionButton optSrMgt 
         BackColor       =   &H00FFFFFF&
         Caption         =   "SR. Mgt."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.83
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   240
         Left            =   4800
         TabIndex        =   27
         Top             =   300
         Width           =   1275
      End
      Begin VB.OptionButton optStaff 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Staff"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.83
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   1800
         TabIndex        =   26
         Top             =   300
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   3855
      Left            =   240
      TabIndex        =   15
      Top             =   2040
      Width           =   6255
      Begin VB.OptionButton OptLeftJobCard 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Left Employee Job Card"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   39
         Top             =   3390
         Visible         =   0   'False
         Width           =   5895
      End
      Begin VB.OptionButton optLeftEmployee 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Left Employee Report"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   34
         Top             =   2950
         Width           =   5895
      End
      Begin VB.OptionButton Opttempleft 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Employee Attandance OFF/ON Entry"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   30
         Top             =   2510
         Width           =   5895
      End
      Begin VB.OptionButton OptinoutTime 
         BackColor       =   &H00C0C0C0&
         Caption         =   "In-Out Time Entry"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   20
         Top             =   240
         Width           =   5895
      End
      Begin VB.OptionButton OptTransferShift 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Transfer to Other Shift"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   19
         Top             =   690
         Width           =   5895
      End
      Begin VB.OptionButton OptTransportEntry 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Daily Transport  Entry"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   18
         Top             =   1150
         Width           =   5895
      End
      Begin VB.OptionButton chkemployee 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Employee Information "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   17
         Top             =   1600
         Width           =   5895
      End
      Begin VB.OptionButton optempleave 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Employee Leave Entry"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   16
         Top             =   2060
         Width           =   5895
      End
   End
   Begin VB.Frame frmPO 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.55
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E26101&
      Height          =   2385
      Left            =   240
      TabIndex        =   8
      Tag             =   "2"
      Top             =   5880
      Width           =   6285
      Begin VB.TextBox txtYear 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   3480
         TabIndex        =   37
         Top             =   840
         Visible         =   0   'False
         Width           =   2310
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
         Left            =   3480
         Style           =   2  'Dropdown List
         TabIndex        =   35
         Top             =   1680
         Visible         =   0   'False
         Width           =   2310
      End
      Begin VB.ComboBox cbodept 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   480
         Width           =   2310
      End
      Begin VB.ComboBox cbosubdept 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   1200
         Width           =   2310
      End
      Begin VB.ComboBox cboEmpCode 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   1920
         Width           =   2295
      End
      Begin VB.TextBox txtToDate 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   3480
         TabIndex        =   1
         Top             =   1680
         Width           =   2310
      End
      Begin VB.TextBox txtFrDate 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   3480
         TabIndex        =   0
         Top             =   840
         Width           =   2310
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "Year :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   195
         Left            =   3480
         TabIndex        =   38
         Top             =   480
         Visible         =   0   'False
         Width           =   1320
      End
      Begin VB.Label Label8 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Month Name :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   255
         Left            =   3480
         TabIndex        =   36
         Top             =   1320
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Shape Shape2 
         Height          =   1935
         Left            =   3240
         Shape           =   4  'Rounded Rectangle
         Top             =   240
         Width           =   2775
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Employee Code :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   255
         Left            =   240
         TabIndex        =   22
         Top             =   1680
         Width           =   2175
      End
      Begin VB.Line Line2 
         X1              =   3000
         X2              =   3000
         Y1              =   120
         Y2              =   2375
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Department :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   14
         Top             =   960
         Width           =   2415
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Department :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   240
         Width           =   2415
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "To Date :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   195
         Left            =   3480
         TabIndex        =   10
         Top             =   1320
         Width           =   1110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "From Date :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   195
         Left            =   3480
         TabIndex        =   9
         Top             =   480
         Width           =   1455
      End
   End
   Begin VB.CommandButton cmdReport 
      BackColor       =   &H00C0C000&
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
      Height          =   525
      Left            =   3720
      TabIndex        =   2
      ToolTipText     =   "Preview Report"
      Top             =   8520
      Width           =   1185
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
      Height          =   525
      Left            =   5160
      TabIndex        =   4
      ToolTipText     =   "Close Form"
      Top             =   8520
      Width           =   1185
   End
   Begin VB.Label lblpassword 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Label4"
      Height          =   255
      Left            =   7680
      TabIndex        =   12
      Top             =   1320
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.Label lblid 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Label4"
      Height          =   255
      Left            =   7680
      TabIndex        =   11
      Top             =   960
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Report ::  Manual Edit/Delete "
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.27
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   2
      Left            =   135
      TabIndex        =   6
      Top             =   210
      Width           =   4785
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      BackColor       =   &H00E26101&
      Height          =   855
      Index           =   3
      Left            =   0
      TabIndex        =   5
      Top             =   8400
      Width           =   9795
   End
   Begin VB.Label Label3 
      BorderStyle     =   1  'Fixed Single
      Height          =   60
      Left            =   -360
      TabIndex        =   3
      Top             =   8400
      Width           =   9915
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      BackColor       =   &H00E26101&
      Height          =   855
      Index           =   0
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   9675
   End
End
Attribute VB_Name = "frmRptPOEditDeleteInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboSubDept_Click()
cboEmpCode.Clear
End Sub

Private Sub cboSubDept_LostFocus()
    If Len(cboSubDept) = 0 Then Exit Sub
    cboEmpCode.Clear
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
  If OptLeftJobCard.Value = True Then
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeft = 1)AND (WStatus = '" & FrameCategory.Tag & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
  Else
        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "')AND (MLeave = 0) AND (MLeft = 0)AND (WStatus = '" & FrameCategory.Tag & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
  End If
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboEmpCode.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
    End If
    
    r.Close
    Set r = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdClose_Click()
    Set frmRptPOEditDeleteInfo = Nothing
    Unload Me
End Sub

Private Sub cmdReport_Click()
Call generateReport
  'If boEmptyText = True Then Exit Sub
  
  
End Sub

Private Sub Form_Load()
'    Call prcMakeCenter(Me)
    ' Call prcConReport(CrystalReport1)
    DeptName cboDept
    Call prcMonthName(cboMonth)
    TxtYear.Text = PeriodYear
End Sub

Private Sub optDelete_Click()
frmPO.Tag = 1
End Sub

Private Sub optEdit_Click()
    frmPO.Tag = 2
End Sub



Private Sub optJrMgt_Click()
FrameCategory.Tag = "J"
End Sub

Private Sub OptLeftJobCard_Click()
  Label9.Visible = True
  TxtYear.Visible = True
  Label8.Visible = True
  cboMonth.Visible = True
End Sub
Private Sub OptLeftJobCard_LostFocus()
  If OptLeftJobCard.Value = False Then
  Label9.Visible = False
  TxtYear.Visible = False
  Label8.Visible = False
  cboMonth.Visible = False
  End If
End Sub
Private Sub optSrMgt_Click()
FrameCategory.Tag = "S"
End Sub

Private Sub optStaff_Click()
FrameCategory.Tag = "F"
End Sub

Private Sub optWorker_Click()
FrameCategory.Tag = "W"
End Sub

'Private Sub txtPOFrDate_GotFocus()
''    Call txtGotFocus(txtPOFrDate)
'End Sub

'Private Sub txtPOFrDate_KeyDown(KeyCode As Integer, Shift As Integer)
'    Call prcMoveTab(KeyCode)
'End Sub

'Private Sub txtPOFrDate_KeyPress(KeyAscii As Integer)
'    Call DateFunc(KeyAscii)
'End Sub

'Private Sub txtPOFrDate_LostFocus()
''txtPOFrDate.Text = FormatDate(txtPOFrDate)
'End Sub

'Private Sub txtPOToDate_GotFocus()
'    Call txtGotFocus(txtPOToDate)
'End Sub

'Private Sub txtPOToDate_KeyDown(KeyCode As Integer, Shift As Integer)
'    Call prcMoveTab(KeyCode)
'End Sub

'Private Sub txtPOToDate_KeyPress(KeyAscii As Integer)
'    Call DateFunc(KeyAscii)
'End Sub
'
'Private Sub txtPOToDate_LostFocus()
'    txtPOToDate.Text = FormatDate(txtPOToDate)
'End Sub

Sub generateReport()
'boEmptyText = False

Dim bytMonth As Byte, strDate As String, strJoinDt As String
Dim strDept As String, strSubDept As String, sngAttDay As Single
Dim strEmpSt As String, strDaySt As String * 1

'If Len(txtPOFrDate.Text) = 0 Then
'    MsgBox "Type Starting Date..", vbInformation, cnstMsgInfo
'    txtPOFrDate.SetFocus
'    boEmptyText = True
'    Exit Sub
'  End If
'
'If Len(txtPOToDate.Text) = 0 Then
'    MsgBox "Type Ending Date", vbInformation, cnstMsgInfo
'    txtPOToDate.SetFocus
'    boEmptyText = True
'    Exit Sub
'  End If
'
If Len(cboDept.Text) = 0 Then
    MsgBox "Type Ending Date", vbInformation, cnstMsgInfo
    txtPOToDate.SetFocus
    boEmptyText = True
    Exit Sub
  End If
If OptLeftJobCard.Value = True Then
If Len(TxtYear) = 0 Then
    MsgBox "Enter Year", vbInformation, cnstMsgInfo
    TxtYear.SetFocus
    Exit Sub
End If
If Len(cboMonth) = 0 Then
    MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
    cboMonth.SetFocus
    Exit Sub
End If
If Len(cboEmpCode) = 0 Then
    MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
    cboEmpCode.SetFocus
    Exit Sub
End If
    bytMonth = 0
    Set r = New ADODB.Recordset
    StrRecord = "SELECT SLNo FROM Month_Name WHERE [Month]='" & cboMonth.Text & "' GROUP BY SLNo;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then bytMonth = r![SLNO]
    r.Close

    StrRecord = "SELECT prMonth From Daily_Process_Status Where ((prYear=" & TxtYear.Text & ")" _
        & " And (ComID=" & CompanyID & ") And (Status Is Null)) GROUP BY prMonth HAVING prMonth=" & bytMonth & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Daily Process Status is Empty", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    r.Close

    StrRecord = "SELECT Min(prDate) AS FirstDt From Daily_Process_Status GROUP BY prMonth,prYear" _
        & " HAVING ((prMonth=" & bytMonth & ") AND (prYear=" & TxtYear.Text & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then txtFrDate.Text = Format(r![FirstDt], cnstDtFrmtI)
    r.Close

    StrRecord = "SELECT Max(prDate) AS LastDt From Daily_Process_Status GROUP BY prMonth,prYear" _
        & " HAVING ((prMonth=" & bytMonth & ") AND (prYear=" & TxtYear.Text & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then txtToDate.Text = Format(r![LastDt], cnstDtFrmtI)
    r.Close

'    ProgBar.Visible = True
'    ProgBar.Min = 0
'    ProgBar.Value = 0

    On Error GoTo ErrorHandler
'    Screen.MousePointer = vbHourglass

        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Final;"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub;"
            MainComm.Execute

            strDate = Format(txtFrDate.Text, cnstDtFrmtQ)
            strJoinDt = Format(txtToDate.Text, cnstDtFrmtQ)
            
            If Chkpre.Value = 1 Then strEmpSt = "Back_PacPay.DBO.Emp_Daily_Attend_" & cboMonth.Tag & Right(TxtYear.Text, 2)

'            cboEmpCode.ListIndex = -1
            If Chkpre.Value = 1 Then
'                For intI = 1 To cboEmpCode.ListCount
'                    cboEmpCode.ListIndex = cboEmpCode.ListIndex + 1
                    
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow)" _
                        & " SELECT ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow FROM " & strEmpSt & "" _
                        & " WHERE ((ComID=" & CompanyID & ") AND (DailyDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND (EmpCode='" & cboEmpCode.Text & "'));"
                    MainComm.Execute
        
                    '=== For Absent Days (if whole month absent) ==='
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,DayStatus)VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & strDate & "','D');"
                    MainComm.Execute
'                Next intI
            Else
'                For intI = 1 To cboEmpCode.ListCount
'                    cboEmpCode.ListIndex = cboEmpCode.ListIndex + 1
                    
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow)" _
                        & " SELECT ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus,DayStatus,TransAllow,DinnerAllow FROM Emp_Daily_Attendance" _
                        & " WHERE ((ComID=" & CompanyID & ") AND (DailyDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND (EmpCode='" & cboEmpCode.Text & "'));"
                    MainComm.Execute
    
                    '=== For Absent Days (if whole month absent) ==='
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,DayStatus)VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & strDate & "','D');"
                    MainComm.Execute
'                Next intI
            End If
            cboEmpCode.ListIndex = -1

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET TimeIn='00:00',EmpStatus='A' WHERE (ShiftN='Y') AND (TimeIn < '12:00') AND (TimeOut = '00:00');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub WHERE (TimeIn = '00:00') AND (TimeOut = '00:00');"
            MainComm.Execute

            '=== For Hide/NoHide OT (without Extra OT) ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.ValidOT = Temp_Job_Card_Sub.ValidOT+Temp_Job_Card_Sub.RestOT,Temp_Job_Card_Sub.RestOT = 0 FROM Temp_Job_Card_Sub" _
                & " INNER JOIN Daily_Process_Status ON Temp_Job_Card_Sub.DailyDate = Daily_Process_Status.prDate AND Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID WHERE Daily_Process_Status.DayHide = 'N';"
            MainComm.Execute

            '=== Update Absent Days ==='
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Absent_JobCard;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Absent_JobCard(ComID,EmpCode,DailyDate,EmpStatus) SELECT Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate,Daily_Process_Status.Status" _
                & " FROM Temp_Job_Card_Sub INNER JOIN Daily_Process_Status ON Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID GROUP BY Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate," _
                & " Daily_Process_Status.Status HAVING (Daily_Process_Status.prDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND ((Daily_Process_Status.Status='W') OR (Daily_Process_Status.Status='G'));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Absent_JobCard(ComID,EmpCode,DailyDate,EmpStatus) SELECT Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate,'A' AS EmpStatus" _
                & " FROM Temp_Job_Card_Sub INNER JOIN Daily_Process_Status ON Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID GROUP BY Temp_Job_Card_Sub.ComID,Temp_Job_Card_Sub.EmpCode,Daily_Process_Status.prDate," _
                & " Daily_Process_Status.Status HAVING (Daily_Process_Status.prDate BETWEEN '" & strDate & "' And '" & strJoinDt & "') AND (Daily_Process_Status.Status<>'W') AND (Daily_Process_Status.Status<>'G');"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub WHERE DayStatus = 'D';"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON DELETE Temp_Absent_JobCard FROM Temp_Absent_JobCard INNER JOIN Temp_Job_Card_Sub ON Temp_Absent_JobCard.DailyDate = Temp_Job_Card_Sub.DailyDate" _
                & " AND Temp_Absent_JobCard.EmpCode = Temp_Job_Card_Sub.EmpCode AND Temp_Absent_JobCard.ComID = Temp_Job_Card_Sub.ComID;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Sub(ComID,EmpCode,DailyDate,TimeIn,TimeOut,LateHrs,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,BusAvail,EmpStatus) SELECT ComID,EmpCode,DailyDate," _
                & " '00:00' AS TimeIn,'00:00' AS TimeOut,'00:00' AS LateHrs,'00:00' AS DailyHrs,'00:00' AS ValidOT,'00:00' AS RestOT,'00:00' AS ExtraOT,'N' AS TiffAllow,'N' AS ShiftN,'N' as IfFullOT,'N' AS BusAvail,EmpStatus FROM Temp_Absent_JobCard;"
            MainComm.Execute

            '=== Update 'NP' (If JoinDate > ToDate / Between From and ToDate) ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = 'NA' FROM Temp_Job_Card_Sub INNER JOIN Employee_Information ON Temp_Job_Card_Sub.EmpCode = Employee_Information.EmployeeCode" _
                & " AND Temp_Job_Card_Sub.ComID = Employee_Information.ComID WHERE (Employee_Information.JoiningDate > '" & strJoinDt & "');"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = 'NA' FROM Temp_Job_Card_Sub INNER JOIN Employee_Information ON Temp_Job_Card_Sub.EmpCode = Employee_Information.EmployeeCode" _
                & " AND Temp_Job_Card_Sub.ComID = Employee_Information.ComID WHERE (Employee_Information.JoiningDate Between '" & strDate & "' And '" & strJoinDt & "') AND (Temp_Job_Card_Sub.DailyDate < Employee_Information.JoiningDate);"
            MainComm.Execute

            '=== Update Leave Days ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = Emp_Leave_Entry.LType,Temp_Job_Card_Sub.TimeIn='00:00',Temp_Job_Card_Sub.TimeOut='00:00',Temp_Job_Card_Sub.LateHrs='00:00'," _
                & " Temp_Job_Card_Sub.DailyHrs='00:00',Temp_Job_Card_Sub.ValidOT='00:00',Temp_Job_Card_Sub.RestOT='00:00' FROM Emp_Leave_Entry WHERE ((Temp_Job_Card_Sub.DailyDate Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate)" _
                & " AND (Temp_Job_Card_Sub.EmpCode = Emp_Leave_Entry.EmpCode) AND (Temp_Job_Card_Sub.ComID = Emp_Leave_Entry.ComID) AND (Emp_Leave_Entry.LType<>'NW') AND (Emp_Leave_Entry.DayHalf=0) AND (Emp_Leave_Entry.LateAtt=0));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.EmpStatus = Emp_Leave_Entry.LType,Temp_Job_Card_Sub.ValidOT='00:00',Temp_Job_Card_Sub.RestOT='00:00' FROM Emp_Leave_Entry" _
                & " WHERE ((Temp_Job_Card_Sub.DailyDate Between Emp_Leave_Entry.FrDate And Emp_Leave_Entry.ToDate) AND (Temp_Job_Card_Sub.EmpCode = Emp_Leave_Entry.EmpCode) AND (Temp_Job_Card_Sub.ComID = Emp_Leave_Entry.ComID)" _
                & " AND ((Emp_Leave_Entry.LType='NW') OR (Emp_Leave_Entry.DayHalf=1)));"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.DayStatus = Daily_Process_Status.Status FROM Daily_Process_Status" _
                & " WHERE Temp_Job_Card_Sub.DailyDate = Daily_Process_Status.prDate AND Temp_Job_Card_Sub.ComID = Daily_Process_Status.ComID AND Temp_Job_Card_Sub.DayStatus IS NULL;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET DayStatus = 'R' WHERE DayStatus IS NULL;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET Temp_Job_Card_Sub.DayHide = Daily_Process_Status.DayHide FROM Daily_Process_Status" _
                & " INNER JOIN Temp_Job_Card_Sub ON Daily_Process_Status.prDate = Temp_Job_Card_Sub.DailyDate AND Daily_Process_Status.ComID = Temp_Job_Card_Sub.ComID;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET DayHide = 'N' WHERE DayHide IS NULL;"
            MainComm.Execute
            
                        '''' Shift Status----------------
            MainComm.CommandText = "SET NOCOUNT ON Update A Set A.ShiftName=B.ShiftID From  Temp_Job_Card_Sub A " _
                                & " Inner Join Employee_Information  B On A.EmpCode=B.EmployeeCode;"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON Update A Set A.ShiftName=B.ShiftID From Temp_Job_Card_Sub A " _
                                & " Inner Join Emp_Transfer_Shift B On A.Empcode=B.EmpCode And A.DailyDate=B.DailyDate;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON Update A Set A.ShiftName=B.ShiftName From Temp_Job_Card_Sub A " _
                                & "Inner Join Emp_General_Shift B On A.ShiftName=B.ShiftID;"
            MainComm.Execute
            ''''End ---------------------------

            If boRptBuyer = True Then
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET TimeOut=([TimeOut]-[RestOT]),DailyHrs=([DailyHrs]-[RestOT]) WHERE (RestOT > '00:00') AND (DailyHrs > '08:00');"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Sub SET TimeIn='00:00',TimeOut='00:00',LateHrs='00:00',DailyHrs='00:00',ValidOT='00:00',RestOT='00:00',ExtraOT='00:00',TiffAllow='N',ShiftN='N',BusAvail='N' WHERE DayHide = 'Y';" 'WHERE DayStatus = 'G' OR DayStatus = 'W';"
                MainComm.Execute
            End If

            '''=== Save into Temp Final Table ==='
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Job_Card_Final(ComID,EmpCode) SELECT ComID,EmpCode FROM Temp_Job_Card_Sub GROUP BY ComID,EmpCode;"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET Temp_Job_Card_Final.EmpName = Employee_Information.Name,Temp_Job_Card_Final.EmpDesig = Employee_Information.Designation," _
                & " Temp_Job_Card_Final.DeptName = Employee_Information.Department,Temp_Job_Card_Final.SubDept = Employee_Information.Section,Temp_Job_Card_Final.JoinDate = Employee_Information.JoiningDate" _
                & " FROM Temp_Job_Card_Final INNER JOIN Employee_Information ON (Temp_Job_Card_Final.EmpCode = Employee_Information.EmployeeCode) AND (Temp_Job_Card_Final.ComID = Employee_Information.ComID);"
            MainComm.Execute
            
            '''=== Update from Salary_And_WagesN ==='
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET Temp_Job_Card_Final.AttDay = Salary_And_WagesN.AttenDays,Temp_Job_Card_Final.OTHrs = Salary_And_WagesN.OTHours," _
                & " Temp_Job_Card_Final.FoodDay = Salary_And_WagesN.FoodDays,Temp_Job_Card_Final.EmpEL = 1, Temp_Job_Card_Final.WorkDay = 1 FROM Temp_Job_Card_Final INNER JOIN Salary_And_WagesN ON (Temp_Job_Card_Final.EmpCode = Salary_And_WagesN.EmployeeCode)" _
                & " AND (Temp_Job_Card_Final.ComID = Salary_And_WagesN.ComID) WHERE (((Salary_And_WagesN.Month)='" & cboMonth.Text & "') AND ((Salary_And_WagesN.Year)='" & TxtYear.Text & "'));"
            MainComm.Execute

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET Temp_Job_Card_Final.LeaveDay = Emp_Monthly_AttendN.LVDay,Temp_Job_Card_Final.THoliDay = Emp_Monthly_AttendN.GHDay,Temp_Job_Card_Final.AbsDay = Emp_Monthly_AttendN.AbsDay," _
                & " Temp_Job_Card_Final.ExtFDay = Emp_Monthly_AttendN.ExtFDay,Temp_Job_Card_Final.ComAdd = Emp_Monthly_AttendN.AttBonus,Temp_Job_Card_Final.RestOt = Emp_Monthly_AttendN.RestOt,Temp_Job_Card_Final.OtFDay = Emp_Monthly_AttendN.OtFDay," _
                & " Temp_Job_Card_Final.OtExtF = Emp_Monthly_AttendN.OtExtF,Temp_Job_Card_Final.EmpEL = Emp_Monthly_AttendN.EmpEL,Temp_Job_Card_Final.EmpCL = Emp_Monthly_AttendN.EmpCL,Temp_Job_Card_Final.EmpSL = Emp_Monthly_AttendN.EmpSL," _
                & " Temp_Job_Card_Final.EmpML = Emp_Monthly_AttendN.EmpML,Temp_Job_Card_Final.EmpNP = Emp_Monthly_AttendN.EmpNP,Temp_Job_Card_Final.TransAllow = Emp_Monthly_AttendN.TransAllow,Temp_Job_Card_Final.DinnerAllow = Emp_Monthly_AttendN.DinnerAllow" _
                & " FROM Temp_Job_Card_Final INNER JOIN Emp_Monthly_AttendN ON (Temp_Job_Card_Final.EmpCode = Emp_Monthly_AttendN.EmpCode) AND (Temp_Job_Card_Final.ComID = Emp_Monthly_AttendN.ComID)" _
                & " WHERE (((Emp_Monthly_AttendN.dtMonth)='" & cboMonth.Text & "') AND ((Emp_Monthly_AttendN.dtYear)='" & TxtYear.Text & "') AND ((Temp_Job_Card_Final.EmpEL)=1));"
            MainComm.Execute
            
            strDaySt = "W"
            'If chk30Days.Value = 1 Then strDaySt = "S"
            If optStaff.Value = True Then strDaySt = "F"
            If optJrMgt.Value = True Then strDaySt = "J"
            If optSrMgt.Value = True Then strDaySt = "A"

            strEmpSt = UCase("For the month of  " & cboMonth.Text & ", " & TxtYear.Text)
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Job_Card_Final SET ComName='" & FindCompName(CompanyID) & "',AttBonus='" & strDaySt & "',SubHeader='" & strEmpSt & "';"
            MainComm.Execute
            MainComm.CommandText = "Set Nocount On Update Temp_Job_Card_Final Set Temp_Job_Card_Final.AttOff = '" & "Y" & "', Temp_Job_Card_Final.AttOffDate = Emp_Daily_Off_On.DailyDate" _
                & " From Temp_Job_Card_Final Inner Join Emp_Daily_Off_On On (Temp_Job_Card_Final.ComID = Emp_Daily_Off_On.ComID And Temp_Job_Card_Final.EmpCode = Emp_Daily_Off_On.EmpCode);"
            MainComm.Execute
            
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE  dbo.Temp_Job_Card_Sub SET   dbo.Temp_Job_Card_Sub.ExtraOT= dbo.Emp_Daily_Attendance.ExtraOT ,dbo.Temp_Job_Card_Sub.RESTOT= dbo.Emp_Daily_Attendance.RESTOT" _
            & " FROM dbo.Temp_Job_Card_Sub INNER JOIN dbo.Emp_Daily_Attendance ON dbo.Temp_Job_Card_Sub.ComID = dbo.Emp_Daily_Attendance.ComID AND" _
            & " dbo.Temp_Job_Card_Sub.DailyDate = dbo.Emp_Daily_Attendance.DailyDate And dbo.Temp_Job_Card_Sub.empcode = dbo.Emp_Daily_Attendance.empcode" _
            & " WHERE(dbo.Emp_Daily_Attendance.IfFullOT = 'Y') AND dbo.Emp_Daily_Attendance.COMID=7 AND (dbo.Emp_Daily_Attendance.DailyDate = '29-JAN-2011')"
               MainComm.Execute
           

            
            
            
            
            
            
        MainConn.CommitTrans

''  If chk30Days.Value = 1 Then
''      CrystalReport1.ReportFileName = ReportPath + "Attendance\emp job card staff.rpt"
''  Else
''      CrystalReport1.ReportFileName = ReportPath + "Attendance\emp job card.rpt"
''  End If

'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    
    
    
'    With CrystalReport1
''        report.FormulaFields(0).Text = ""
        If boRptBuyer = True Then
        
        Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\emp job card.rpt")
'            .ReportFileName = ReportPath + "Attendance\ORGIN\emp job card.rpt"
'            .PrintFileName = ReportPath + "Attendance\ORGIN\emp job card.rpt"
        Else
''            .ReportFileName = ReportPath + "Attendance\emp job card all.rpt"
''            .PrintFileName = ReportPath + "Attendance\emp job card all.rpt"
        
'========== NEWLY ADDED ON 26-FEB-2014
      If TxtYear.Text < 2013 Or (TxtYear.Text = 2013 And cboMonth.Text <> "DECEMBER") Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\rptJobCard30Days_Before.rpt")
      ElseIf (TxtYear.Text = 2013 And cboMonth.Text = "DECEMBER") Or (TxtYear.Text = 2014 And cboMonth.Text = "JANUARY") Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\rptJobCard30Days_DEC13_JAN14.rpt")
      Else
        Set Report = Appl.OpenReport(ReportPath & "Attendance\ORGIN\rptJobCard30Days.rpt")
      End If
        
        
'            .ReportFileName = ReportPath + "Attendance\ORGIN\rptJobCard30Days.rpt"
'            .PrintFileName = ReportPath + "Attendance\ORGIN\rptJobCard30Days.rpt"
        End If
''        report.FormulaFields(0).Text = "Param=" & Chkpre.Value & ""
'        .PrintReport
'''        report.FormulaFields(0).Text = ""
'    End With

'Report.DiscardSavedData
 '   frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

    Set r = Nothing

''  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Final;"
''  MainComm.Execute
''  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Job_Card_Sub;"
''  MainComm.Execute

    ProgBar.Visible = False
    Screen.MousePointer = vbDefault


Else

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn

On Error GoTo ErrorHandler
'Screen.MousePointer = vbHourglass

If Chkpre.Value = 1 Then strEmpSt = "Back_PacPay.DBO.Emp_Daily_Attend_" & Format(Month(txtFrDate), "0#") & Right(Year(txtFrDate.Text), 2)

If Chkpre.Value = 1 Then
    If Month(txtFrDate) <> Month(txtToDate) Then
      MsgBox "Month of From & To Date Must be Same", vbInformation, cnstMsgInfo
      txtToDate.SetFocus
      boEmptyText = True
      Exit Sub
    End If
End If
MainConn.BeginTrans


MainComm.CommandText = "Delete from Temp_EmpInfo_Audit"
MainComm.Execute

If Chkpre.Value = 1 Then
    
    If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 And Len(cboEmpCode) <> 0 Then
   
      If OptinoutTime = True Then
       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID, dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation,  B.TimeIn," _
                      & " B.TimeOut,B.DailyDate, B.UserName, B.ComputerName," _
                      & " B.EntryDate , B.EntryTime, dbo.Employee_Information.WStatus" _
                      & " FROM dbo.Employee_Information INNER JOIN " & strEmpSt & " B ON dbo.Employee_Information.ComID = B.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = B.EmpCode INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and B.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
         MainComm.Execute


'If Chkpre.Value = 1 Then
'
'    If Len(cbodept) <> 0 And Len(cbosubdept) <> 0 And Len(cboEmpCode) <> 0 Then
'
'      If OptinoutTime = True Then
'       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
'                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID, dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
'                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
'                      & " dbo.Employee_Information.Designation,  Emp_Daily_Attendance_Manual.TimeIn," _
'                      & " Emp_Daily_Attendance_Manual.TimeOut,Emp_Daily_Attendance_Manual.DailyDate, Emp_Daily_Attendance_Manual.UserName, Emp_Daily_Attendance_Manual.ComputerName," _
'                      & " Emp_Daily_Attendance_Manual.EntryDate , Emp_Daily_Attendance_Manual.EntryTime, dbo.Employee_Information.WStatus" _
'                      & " FROM dbo.Employee_Information INNER JOIN Emp_Daily_Attendance_Manual ON dbo.Employee_Information.ComID = Emp_Daily_Attendance_Manual.ComID AND" _
'                      & " dbo.Employee_Information.EmployeeCode = Emp_Daily_Attendance_Manual.EmpCode INNER JOIN" _
'                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
'                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cbodept & "' and dbo.Employee_Information.section= '" & cbosubdept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and Emp_Daily_Attendance_Manual.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
'         MainComm.Execute
      
      ElseIf OptTransferShift = True Then
                      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation,  Dailydate, ShiftName,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID,dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation, dbo.Emp_Transfer_Shift.DailyDate, dbo.Emp_General_Shift.ShiftName, dbo.Emp_Transfer_Shift.UserName," _
                      & " dbo.Emp_Transfer_Shift.ComputerName, dbo.Emp_Transfer_Shift.EntryDate, dbo.Emp_Transfer_Shift.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Transfer_Shift ON dbo.Employee_Information.ComID = dbo.Emp_Transfer_Shift.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Transfer_Shift.EmpCode INNER JOIN" _
                      & " dbo.Emp_General_Shift ON dbo.Employee_Information.ComID = dbo.Emp_General_Shift.ComId AND" _
                      & " dbo.Emp_Transfer_Shift.ComId = dbo.Emp_General_Shift.ComId And dbo.Emp_Transfer_Shift.ShiftID = dbo.Emp_General_Shift.ShiftID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Transfer_Shift.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf OptTransportEntry = True Then
    MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, BusStop, TrInMin, TrInMax, TrOutMin, TrOutMax, MinRate, MaxRate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.View_Transport_Rate.DailyDate,  dbo.View_Transport_Rate.BusStop,dbo.View_Transport_Rate.TrInMin," _
                      & " dbo.View_Transport_Rate.TrInMax, dbo.View_Transport_Rate.TrOutMin, dbo.View_Transport_Rate.TrOutMax, dbo.View_Transport_Rate.MinRateW," _
                      & " dbo.View_Transport_Rate.MaxRateW, dbo.View_Transport_Rate.UserID, dbo.View_Transport_Rate.IDNo, dbo.View_Transport_Rate.EntryDate," _
                      & " dbo.View_Transport_Rate.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.View_Transport_Rate ON dbo.Employee_Information.EmployeeCode = dbo.View_Transport_Rate.EmployeeCode AND" _
                      & " dbo.Employee_Information.ComID = dbo.View_Transport_Rate.ComID INNER JOIN dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and View_Transport_Rate.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      ElseIf chkemployee = True Then
      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LeftDate, Mleave,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Employee_Information.LeftDate,dbo.Employee_Information.MLeave," _
                      & " dbo.Employee_Information.UserName, dbo.Employee_Information.ComputerName, dbo.Employee_Information.EntryDate," _
                      & " dbo.Employee_Information.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                     & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Employee_Information.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf opttempleave = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LType, LDay, FromDate, ToDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Leave_Entry.LType, dbo.Emp_Leave_Entry.LDays," _
                      & " dbo.Emp_Leave_Entry.FrDate, dbo.Emp_Leave_Entry.ToDate, dbo.Emp_Leave_Entry.UserName, dbo.Emp_Leave_Entry.ComputerName," _
                      & " dbo.Emp_Leave_Entry.EntryDate , dbo.Emp_Leave_Entry.EntryTime, dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN dbo.Emp_Leave_Entry ON dbo.Employee_Information.ComID = dbo.Emp_Leave_Entry.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Leave_Entry.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Leave_Entry.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      
      ElseIf Opttempleft = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, AttOffDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Daily_Off_On.DailyDate, dbo.Emp_Daily_Off_On.EmpOff," _
                      & " dbo.Emp_Daily_Off_On.UserName, dbo.Emp_Daily_Off_On.ComputerName, dbo.Emp_Daily_Off_On.EntryDate, dbo.Emp_Daily_Off_On.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Daily_Off_On ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Off_On.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Off_On.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Off_On.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      
      MainComm.Execute
      
      
    
      End If
      

   
   ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 And Len(cboEmpCode) = 0 Then
       
       If OptinoutTime = True Then
       
       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID, dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation,  B.TimeIn," _
                      & " B.TimeOut,B.DailyDate, B.UserName, B.ComputerName," _
                      & " B.EntryDate , B.EntryTime, dbo.Employee_Information.WStatus" _
                      & " FROM dbo.Employee_Information INNER JOIN " & strEmpSt & " B ON dbo.Employee_Information.ComID = B.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = B.EmpCode INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and B.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
         
       
'       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
'                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
'                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
'                      & " dbo.Employee_Information.Designation,Emp_Daily_Attendance_Manual.TimeIn," _
'                      & " Emp_Daily_Attendance_Manual.TimeOut,Emp_Daily_Attendance_Manual.DailyDate, Emp_Daily_Attendance_Manual.UserName, Emp_Daily_Attendance_Manual.ComputerName," _
'                      & " Emp_Daily_Attendance_Manual.EntryDate , Emp_Daily_Attendance_Manual.EntryTime, dbo.Employee_Information.WStatus" _
'                      & " FROM dbo.Employee_Information INNER JOIN Emp_Daily_Attendance_Manual ON dbo.Employee_Information.ComID = Emp_Daily_Attendance_Manual.ComID AND" _
'                      & " dbo.Employee_Information.EmployeeCode = Emp_Daily_Attendance_Manual.EmpCode INNER JOIN" _
'                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
'                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cbodept & "' and dbo.Employee_Information.section= '" & cbosubdept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and Emp_Daily_Attendance_Manual.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
         MainComm.Execute
      
      ElseIf OptTransferShift = True Then
                      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation,  Dailydate, ShiftName,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.ComId,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation, dbo.Emp_Transfer_Shift.DailyDate, dbo.Emp_General_Shift.ShiftName, dbo.Emp_Transfer_Shift.UserName," _
                      & " dbo.Emp_Transfer_Shift.ComputerName, dbo.Emp_Transfer_Shift.EntryDate, dbo.Emp_Transfer_Shift.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Transfer_Shift ON dbo.Employee_Information.ComID = dbo.Emp_Transfer_Shift.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Transfer_Shift.EmpCode INNER JOIN" _
                      & " dbo.Emp_General_Shift ON dbo.Employee_Information.ComID = dbo.Emp_General_Shift.ComId AND" _
                      & " dbo.Emp_Transfer_Shift.ComId = dbo.Emp_General_Shift.ComId And dbo.Emp_Transfer_Shift.ShiftID = dbo.Emp_General_Shift.ShiftID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Transfer_Shift.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf OptTransportEntry = True Then
    MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, BusStop, TrInMin, TrInMax, TrOutMin, TrOutMax, MinRate, MaxRate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.View_Transport_Rate.DailyDate,  dbo.View_Transport_Rate.BusStop,dbo.View_Transport_Rate.TrInMin," _
                      & " dbo.View_Transport_Rate.TrInMax, dbo.View_Transport_Rate.TrOutMin, dbo.View_Transport_Rate.TrOutMax, dbo.View_Transport_Rate.MinRateW," _
                      & " dbo.View_Transport_Rate.MaxRateW, dbo.View_Transport_Rate.UserID, dbo.View_Transport_Rate.IDNo, dbo.View_Transport_Rate.EntryDate," _
                      & " dbo.View_Transport_Rate.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.View_Transport_Rate ON dbo.Employee_Information.EmployeeCode = dbo.View_Transport_Rate.EmployeeCode AND" _
                      & " dbo.Employee_Information.ComID = dbo.View_Transport_Rate.ComID INNER JOIN dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and View_Transport_Rate.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      ElseIf chkemployee = True Then
      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LeftDate, Mleave,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Employee_Information.LeftDate,dbo.Employee_Information.MLeave," _
                      & " dbo.Employee_Information.UserName, dbo.Employee_Information.ComputerName, dbo.Employee_Information.EntryDate," _
                      & " dbo.Employee_Information.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                     & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Employee_Information.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf optempleave = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LType, LDay, FromDate, ToDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Leave_Entry.LType, dbo.Emp_Leave_Entry.LDays," _
                      & " dbo.Emp_Leave_Entry.FrDate, dbo.Emp_Leave_Entry.ToDate, dbo.Emp_Leave_Entry.UserName, dbo.Emp_Leave_Entry.ComputerName," _
                      & " dbo.Emp_Leave_Entry.EntryDate , dbo.Emp_Leave_Entry.EntryTime, dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN dbo.Emp_Leave_Entry ON dbo.Employee_Information.ComID = dbo.Emp_Leave_Entry.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Leave_Entry.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Leave_Entry.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      
      ElseIf Opttempleft = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, AttOffDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Daily_Off_On.DailyDate, dbo.Emp_Daily_Off_On.EmpOff," _
                      & " dbo.Emp_Daily_Off_On.UserName, dbo.Emp_Daily_Off_On.ComputerName, dbo.Emp_Daily_Off_On.EntryDate, dbo.Emp_Daily_Off_On.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Daily_Off_On ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Off_On.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Off_On.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Off_On.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      
      MainComm.Execute
      
      
      
      End If
      
   
   
   ElseIf Len(cboDept) <> 0 And Len(cboSubDept) = 0 And Len(cboEmpCode) = 0 Then
   
     If OptinoutTime = True Then
     
     MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID, dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation,  B.TimeIn," _
                      & " B.TimeOut,B.DailyDate, B.UserName, B.ComputerName," _
                      & " B.EntryDate , B.EntryTime, dbo.Employee_Information.WStatus" _
                      & " FROM dbo.Employee_Information INNER JOIN " & strEmpSt & " B ON dbo.Employee_Information.ComID = B.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = B.EmpCode INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and B.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
         
     
'       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
'                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
'                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
'                      & " dbo.Employee_Information.Designation,Emp_Daily_Attendance_Manual.TimeIn," _
'                      & " Emp_Daily_Attendance_Manual.TimeOut,Emp_Daily_Attendance_Manual.DailyDate, Emp_Daily_Attendance_Manual.UserName, Emp_Daily_Attendance_Manual.ComputerName," _
'                      & " Emp_Daily_Attendance_Manual.EntryDate , Emp_Daily_Attendance_Manual.EntryTime, dbo.Employee_Information.WStatus" _
'                      & " FROM dbo.Employee_Information INNER JOIN Emp_Daily_Attendance_Manual ON dbo.Employee_Information.ComID = Emp_Daily_Attendance_Manual.ComID AND" _
'                      & " dbo.Employee_Information.EmployeeCode = Emp_Daily_Attendance_Manual.EmpCode INNER JOIN" _
'                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
'                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cbodept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and Emp_Daily_Attendance_Manual.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
         MainComm.Execute
      
      ElseIf OptTransferShift = True Then
                      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation,  Dailydate, ShiftName,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.ComId,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation, dbo.Emp_Transfer_Shift.DailyDate, dbo.Emp_General_Shift.ShiftName, dbo.Emp_Transfer_Shift.UserName," _
                      & " dbo.Emp_Transfer_Shift.ComputerName, dbo.Emp_Transfer_Shift.EntryDate, dbo.Emp_Transfer_Shift.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Transfer_Shift ON dbo.Employee_Information.ComID = dbo.Emp_Transfer_Shift.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Transfer_Shift.EmpCode INNER JOIN" _
                      & " dbo.Emp_General_Shift ON dbo.Employee_Information.ComID = dbo.Emp_General_Shift.ComId AND" _
                      & " dbo.Emp_Transfer_Shift.ComId = dbo.Emp_General_Shift.ComId And dbo.Emp_Transfer_Shift.ShiftID = dbo.Emp_General_Shift.ShiftID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Transfer_Shift.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf OptTransportEntry = True Then
    MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, BusStop, TrInMin, TrInMax, TrOutMin, TrOutMax, MinRate, MaxRate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.View_Transport_Rate.DailyDate,  dbo.View_Transport_Rate.BusStop,dbo.View_Transport_Rate.TrInMin," _
                      & " dbo.View_Transport_Rate.TrInMax, dbo.View_Transport_Rate.TrOutMin, dbo.View_Transport_Rate.TrOutMax, dbo.View_Transport_Rate.MinRateW," _
                      & " dbo.View_Transport_Rate.MaxRateW, dbo.View_Transport_Rate.UserID, dbo.View_Transport_Rate.IDNo, dbo.View_Transport_Rate.EntryDate," _
                      & " dbo.View_Transport_Rate.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.View_Transport_Rate ON dbo.Employee_Information.EmployeeCode = dbo.View_Transport_Rate.EmployeeCode AND" _
                      & " dbo.Employee_Information.ComID = dbo.View_Transport_Rate.ComID INNER JOIN dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and View_Transport_Rate.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      ElseIf chkemployee = True Then
      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LeftDate, Mleave,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Employee_Information.LeftDate,dbo.Employee_Information.MLeave," _
                      & " dbo.Employee_Information.UserName, dbo.Employee_Information.ComputerName, dbo.Employee_Information.EntryDate," _
                      & " dbo.Employee_Information.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                     & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Employee_Information.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf optempleave = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LType, LDay, FromDate, ToDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Leave_Entry.LType, dbo.Emp_Leave_Entry.LDays," _
                      & " dbo.Emp_Leave_Entry.FrDate, dbo.Emp_Leave_Entry.ToDate, dbo.Emp_Leave_Entry.UserName, dbo.Emp_Leave_Entry.ComputerName," _
                      & " dbo.Emp_Leave_Entry.EntryDate , dbo.Emp_Leave_Entry.EntryTime, dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN dbo.Emp_Leave_Entry ON dbo.Employee_Information.ComID = dbo.Emp_Leave_Entry.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Leave_Entry.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Leave_Entry.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      
      ElseIf Opttempleft = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, AttOffDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Daily_Off_On.DailyDate, dbo.Emp_Daily_Off_On.EmpOff," _
                      & " dbo.Emp_Daily_Off_On.UserName, dbo.Emp_Daily_Off_On.ComputerName, dbo.Emp_Daily_Off_On.EntryDate, dbo.Emp_Daily_Off_On.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Daily_Off_On ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Off_On.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Off_On.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Off_On.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      
      MainComm.Execute
   
   End If
   
     End If
   
   ElseIf Chkbefore.Value = 1 Then
   
   If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 And Len(cboEmpCode) <> 0 Then
   
      If OptinoutTime = True Then
       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID, dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation,  Emp_Daily_Attendance_Delete.TimeIn," _
                      & " Emp_Daily_Attendance_Delete.TimeOut,Emp_Daily_Attendance_Delete.DailyDate, Emp_Daily_Attendance_Delete.UserName, Emp_Daily_Attendance_Delete.ComputerName," _
                      & " Emp_Daily_Attendance_Delete.EntryDate , Emp_Daily_Attendance_Delete.EntryTime, dbo.Employee_Information.WStatus" _
                      & " FROM dbo.Employee_Information INNER JOIN Emp_Daily_Attendance_Delete ON dbo.Employee_Information.ComID = Emp_Daily_Attendance_Delete.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = Emp_Daily_Attendance_Delete.EmpCode INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and Emp_Daily_Attendance_Delete.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
        MainComm.Execute
      
      ElseIf OptTransferShift = True Then
                      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation,  Dailydate, ShiftName,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID,dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation, dbo.Emp_Transfer_Shift_DelEdit.DailyDate, dbo.Emp_General_Shift.ShiftName, dbo.Emp_Transfer_Shift_DelEdit.UserName," _
                      & " dbo.Emp_Transfer_Shift_DelEdit.ComputerName, dbo.Emp_Transfer_Shift_DelEdit.EntryDate, dbo.Emp_Transfer_Shift_DelEdit.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Transfer_Shift_DelEdit ON dbo.Employee_Information.ComID = dbo.Emp_Transfer_Shift_DelEdit.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Transfer_Shift_DelEdit.EmpCode INNER JOIN" _
                      & " dbo.Emp_General_Shift ON dbo.Employee_Information.ComID = dbo.Emp_General_Shift.ComId AND" _
                      & " dbo.Emp_Transfer_Shift_DelEdit.ComId = dbo.Emp_General_Shift.ComId And dbo.Emp_Transfer_Shift_DelEdit.ShiftID = dbo.Emp_General_Shift.ShiftID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Transfer_Shift_DelEdit.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf OptTransportEntry = True Then
    MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, BusStop, TrInMin, TrInMax, TrOutMin, TrOutMax, MinRate, MaxRate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.View_Transport_Rate_delete.DailyDate,  dbo.View_Transport_Rate_delete.BusStop,dbo.View_Transport_Rate_delete.TrInMin," _
                      & " dbo.View_Transport_Rate_delete.TrInMax, dbo.View_Transport_Rate_delete.TrOutMin, dbo.View_Transport_Rate_delete.TrOutMax, dbo.View_Transport_Rate_delete.MinRateW," _
                      & " dbo.View_Transport_Rate_delete.MaxRateW, dbo.View_Transport_Rate_delete.UserID, dbo.View_Transport_Rate_delete.IDNo, dbo.View_Transport_Rate_delete.EntryDate," _
                      & " dbo.View_Transport_Rate_delete.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.View_Transport_Rate_delete ON dbo.Employee_Information.EmployeeCode = dbo.View_Transport_Rate_delete.EmployeeCode AND" _
                      & " dbo.Employee_Information.ComID = dbo.View_Transport_Rate_delete.ComID INNER JOIN dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and View_Transport_Rate_delete.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      ElseIf chkemployee = True Then
      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LeftDate, Mleave,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Employee_Information.LeftDate,dbo.Employee_Information.MLeave," _
                      & " dbo.Employee_Information.UserName, dbo.Employee_Information.ComputerName, dbo.Employee_Information.EntryDate," _
                      & " dbo.Employee_Information.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                     & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Employee_Information.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf opttempleave = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LType, LDay, FromDate, ToDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Leave_Entry_Delete.LType, dbo.Emp_Leave_Entry_Delete.LDays," _
                      & " dbo.Emp_Leave_Entry_Delete.FrDate, dbo.Emp_Leave_Entry_Delete.ToDate, dbo.Emp_Leave_Entry_Delete.UserName, dbo.Emp_Leave_Entry_Delete.ComputerName," _
                      & " dbo.Emp_Leave_Entry_Delete.EntryDate , dbo.Emp_Leave_Entry_Delete.EntryTime, dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN dbo.Emp_Leave_Entry_Delete ON dbo.Employee_Information.ComID = dbo.Emp_Leave_Entry_Delete.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Leave_Entry_Delete.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Leave_Entry_Delete.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      
      ElseIf Opttempleft = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, AttOffDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Daily_Off_On_DelEdit.DailyDate, dbo.Emp_Daily_Off_On_DelEdit.EmpOff," _
                      & " dbo.Emp_Daily_Off_On_DelEdit.UserName, dbo.Emp_Daily_Off_On_DelEdit.ComputerName, dbo.Emp_Daily_Off_On_DelEdit.EntryDate, dbo.Emp_Daily_Off_On_DelEdit.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Daily_Off_On_DelEdit ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Off_On_DelEdit.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Off_On_DelEdit.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Off_On_DelEdit.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      
      MainComm.Execute
      
      
    
      End If
      

   
   ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 And Len(cboEmpCode) = 0 Then
       
       If OptinoutTime = True Then
       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation,Emp_Daily_Attendance_Delete.TimeIn," _
                      & " Emp_Daily_Attendance_Delete.TimeOut,Emp_Daily_Attendance_Delete.DailyDate, Emp_Daily_Attendance_Delete.UserName, Emp_Daily_Attendance_Delete.ComputerName," _
                      & " Emp_Daily_Attendance_Delete.EntryDate , Emp_Daily_Attendance_Delete.EntryTime, dbo.Employee_Information.WStatus" _
                      & " FROM dbo.Employee_Information INNER JOIN Emp_Daily_Attendance_Delete ON dbo.Employee_Information.ComID = Emp_Daily_Attendance_Delete.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = Emp_Daily_Attendance_Delete.EmpCode INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and Emp_Daily_Attendance_Delete.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
         MainComm.Execute
      
      ElseIf OptTransferShift = True Then
                      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation,  Dailydate, ShiftName,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.ComId,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation, dbo.Emp_Transfer_Shift_DelEdit.DailyDate, dbo.Emp_General_Shift.ShiftName, dbo.Emp_Transfer_Shift_DelEdit.UserName," _
                      & " dbo.Emp_Transfer_Shift_DelEdit.ComputerName, dbo.Emp_Transfer_Shift_DelEdit.EntryDate, dbo.Emp_Transfer_Shift_DelEdit.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Transfer_Shift_DelEdit ON dbo.Employee_Information.ComID = dbo.Emp_Transfer_Shift_DelEdit.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Transfer_Shift_DelEdit.EmpCode INNER JOIN" _
                      & " dbo.Emp_General_Shift ON dbo.Employee_Information.ComID = dbo.Emp_General_Shift.ComId AND" _
                      & " dbo.Emp_Transfer_Shift_DelEdit.ComId = dbo.Emp_General_Shift.ComId And dbo.Emp_Transfer_Shift_DelEdit.ShiftID = dbo.Emp_General_Shift.ShiftID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Transfer_Shift_DelEdit.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf OptTransportEntry = True Then
    MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, BusStop, TrInMin, TrInMax, TrOutMin, TrOutMax, MinRate, MaxRate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.View_Transport_Rate_delete.DailyDate,  dbo.View_Transport_Rate_delete.BusStop,dbo.View_Transport_Rate_delete.TrInMin," _
                      & " dbo.View_Transport_Rate_delete.TrInMax, dbo.View_Transport_Rate_delete.TrOutMin, dbo.View_Transport_Rate_delete.TrOutMax, dbo.View_Transport_Rate_delete.MinRateW," _
                      & " dbo.View_Transport_Rate_delete.MaxRateW, dbo.View_Transport_Rate_delete.UserID, dbo.View_Transport_Rate_delete.IDNo, dbo.View_Transport_Rate_delete.EntryDate," _
                      & " dbo.View_Transport_Rate_delete.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.View_Transport_Rate_delete ON dbo.Employee_Information.EmployeeCode = dbo.View_Transport_Rate_delete.EmployeeCode AND" _
                      & " dbo.Employee_Information.ComID = dbo.View_Transport_Rate_delete.ComID INNER JOIN dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and View_Transport_Rate_delete.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      ElseIf chkemployee = True Then
      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LeftDate, Mleave,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Employee_Information.LeftDate,dbo.Employee_Information.MLeave," _
                      & " dbo.Employee_Information.UserName, dbo.Employee_Information.ComputerName, dbo.Employee_Information.EntryDate," _
                      & " dbo.Employee_Information.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                     & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Employee_Information.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf optempleave = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LType, LDay, FromDate, ToDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Leave_Entry_Delete.LType, dbo.Emp_Leave_Entry_Delete.LDays," _
                      & " dbo.Emp_Leave_Entry_Delete.FrDate, dbo.Emp_Leave_Entry_Delete.ToDate, dbo.Emp_Leave_Entry_Delete.UserName, dbo.Emp_Leave_Entry_Delete.ComputerName," _
                      & " dbo.Emp_Leave_Entry_Delete.EntryDate , dbo.Emp_Leave_Entry_Delete.EntryTime, dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN dbo.Emp_Leave_Entry_Delete ON dbo.Employee_Information.ComID = dbo.Emp_Leave_Entry_Delete.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Leave_Entry_Delete.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Leave_Entry_Delete.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      
      ElseIf Opttempleft = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, AttOffDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Daily_Off_On_DelEdit.DailyDate, dbo.Emp_Daily_Off_On_DelEdit.EmpOff," _
                      & " dbo.Emp_Daily_Off_On_DelEdit.UserName, dbo.Emp_Daily_Off_On_DelEdit.ComputerName, dbo.Emp_Daily_Off_On_DelEdit.EntryDate, dbo.Emp_Daily_Off_On_DelEdit.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Daily_Off_On_DelEdit ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Off_On_DelEdit.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Off_On_DelEdit.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Off_On_DelEdit.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      
      MainComm.Execute
      
      
      
      End If
      
   
   
   ElseIf Len(cboDept) <> 0 And Len(cboSubDept) = 0 And Len(cboEmpCode) = 0 Then
   
   If OptinoutTime = True Then
       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation,Emp_Daily_Attendance_Delete.TimeIn," _
                      & " Emp_Daily_Attendance_Delete.TimeOut,Emp_Daily_Attendance_Delete.DailyDate, Emp_Daily_Attendance_Delete.UserName, Emp_Daily_Attendance_Delete.ComputerName," _
                      & " Emp_Daily_Attendance_Delete.EntryDate , Emp_Daily_Attendance_Delete.EntryTime, dbo.Employee_Information.WStatus" _
                      & " FROM dbo.Employee_Information INNER JOIN Emp_Daily_Attendance_Delete ON dbo.Employee_Information.ComID = Emp_Daily_Attendance_Delete.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = Emp_Daily_Attendance_Delete.EmpCode INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and Emp_Daily_Attendance_Delete.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
         MainComm.Execute
      
      ElseIf OptTransferShift = True Then
                      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation,  Dailydate, ShiftName,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.ComId,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation, dbo.Emp_Transfer_Shift_DelEdit.DailyDate, dbo.Emp_General_Shift.ShiftName, dbo.Emp_Transfer_Shift_DelEdit.UserName," _
                      & " dbo.Emp_Transfer_Shift_DelEdit.ComputerName, dbo.Emp_Transfer_Shift_DelEdit.EntryDate, dbo.Emp_Transfer_Shift_DelEdit.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Transfer_Shift_DelEdit ON dbo.Employee_Information.ComID = dbo.Emp_Transfer_Shift_DelEdit.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Transfer_Shift_DelEdit.EmpCode INNER JOIN" _
                      & " dbo.Emp_General_Shift ON dbo.Employee_Information.ComID = dbo.Emp_General_Shift.ComId AND" _
                      & " dbo.Emp_Transfer_Shift_DelEdit.ComId = dbo.Emp_General_Shift.ComId And dbo.Emp_Transfer_Shift_DelEdit.ShiftID = dbo.Emp_General_Shift.ShiftID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Transfer_Shift_DelEdit.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf OptTransportEntry = True Then
    MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, BusStop, TrInMin, TrInMax, TrOutMin, TrOutMax, MinRate, MaxRate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.View_Transport_Rate_delete.DailyDate,  dbo.View_Transport_Rate_delete.BusStop,dbo.View_Transport_Rate_delete.TrInMin," _
                      & " dbo.View_Transport_Rate_delete.TrInMax, dbo.View_Transport_Rate_delete.TrOutMin, dbo.View_Transport_Rate_delete.TrOutMax, dbo.View_Transport_Rate_delete.MinRateW," _
                      & " dbo.View_Transport_Rate_delete.MaxRateW, dbo.View_Transport_Rate_delete.UserID, dbo.View_Transport_Rate_delete.IDNo, dbo.View_Transport_Rate_delete.EntryDate," _
                      & " dbo.View_Transport_Rate_delete.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.View_Transport_Rate_delete ON dbo.Employee_Information.EmployeeCode = dbo.View_Transport_Rate_delete.EmployeeCode AND" _
                      & " dbo.Employee_Information.ComID = dbo.View_Transport_Rate_delete.ComID INNER JOIN dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and View_Transport_Rate_delete.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      ElseIf chkemployee = True Then
      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LeftDate, Mleave,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Employee_Information.LeftDate,dbo.Employee_Information.MLeave," _
                      & " dbo.Employee_Information.UserName, dbo.Employee_Information.ComputerName, dbo.Employee_Information.EntryDate," _
                      & " dbo.Employee_Information.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                     & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Employee_Information.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf optempleave = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LType, LDay, FromDate, ToDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Leave_Entry_Delete.LType, dbo.Emp_Leave_Entry_Delete.LDays," _
                      & " dbo.Emp_Leave_Entry_Delete.FrDate, dbo.Emp_Leave_Entry_Delete.ToDate, dbo.Emp_Leave_Entry_Delete.UserName, dbo.Emp_Leave_Entry_Delete.ComputerName," _
                      & " dbo.Emp_Leave_Entry_Delete.EntryDate , dbo.Emp_Leave_Entry_Delete.EntryTime, dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN dbo.Emp_Leave_Entry_Delete ON dbo.Employee_Information.ComID = dbo.Emp_Leave_Entry_Delete.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Leave_Entry_Delete.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Leave_Entry_Delete.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      
      ElseIf Opttempleft = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, AttOffDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Daily_Off_On_DelEdit.DailyDate, dbo.Emp_Daily_Off_On_DelEdit.EmpOff," _
                      & " dbo.Emp_Daily_Off_On_DelEdit.UserName, dbo.Emp_Daily_Off_On_DelEdit.ComputerName, dbo.Emp_Daily_Off_On_DelEdit.EntryDate, dbo.Emp_Daily_Off_On_DelEdit.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Daily_Off_On_DelEdit ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Off_On_DelEdit.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Off_On_DelEdit.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Off_On_DelEdit.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      
      MainComm.Execute
   
   End If
   
    End If
   
   
   
   
   
   
   
   Else
   
   
       If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 And Len(cboEmpCode) <> 0 Then
   
      If OptinoutTime = True Then
       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID, dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation,  dbo.Emp_Daily_Attendance.TimeIn," _
                      & " dbo.Emp_Daily_Attendance.TimeOut,dbo.Emp_Daily_Attendance.DailyDate, dbo.Emp_Daily_Attendance.UserName, dbo.Emp_Daily_Attendance.ComputerName," _
                      & " dbo.Emp_Daily_Attendance.EntryDate , dbo.Emp_Daily_Attendance.EntryTime, dbo.Employee_Information.WStatus" _
                      & " FROM dbo.Employee_Information INNER JOIN dbo.Emp_Daily_Attendance ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Attendance.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Attendance.EmpCode INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Attendance.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
         MainComm.Execute
      
      ElseIf OptTransferShift = True Then
                      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation,  Dailydate, ShiftName,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID,dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation, dbo.Emp_Transfer_Shift.DailyDate, dbo.Emp_General_Shift.ShiftName, dbo.Emp_Transfer_Shift.UserName," _
                      & " dbo.Emp_Transfer_Shift.ComputerName, dbo.Emp_Transfer_Shift.EntryDate, dbo.Emp_Transfer_Shift.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Transfer_Shift ON dbo.Employee_Information.ComID = dbo.Emp_Transfer_Shift.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Transfer_Shift.EmpCode INNER JOIN" _
                      & " dbo.Emp_General_Shift ON dbo.Employee_Information.ComID = dbo.Emp_General_Shift.ComId AND" _
                      & " dbo.Emp_Transfer_Shift.ComId = dbo.Emp_General_Shift.ComId And dbo.Emp_Transfer_Shift.ShiftID = dbo.Emp_General_Shift.ShiftID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Transfer_Shift.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf OptTransportEntry = True Then
    MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, BusStop, TrInMin, TrInMax, TrOutMin, TrOutMax, MinRate, MaxRate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.View_Transport_Rate.DailyDate,  dbo.View_Transport_Rate.BusStop,dbo.View_Transport_Rate.TrInMin," _
                      & " dbo.View_Transport_Rate.TrInMax, dbo.View_Transport_Rate.TrOutMin, dbo.View_Transport_Rate.TrOutMax, dbo.View_Transport_Rate.MinRateW," _
                      & " dbo.View_Transport_Rate.MaxRateW, dbo.View_Transport_Rate.UserID, dbo.View_Transport_Rate.IDNo, dbo.View_Transport_Rate.EntryDate," _
                      & " dbo.View_Transport_Rate.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.View_Transport_Rate ON dbo.Employee_Information.EmployeeCode = dbo.View_Transport_Rate.EmployeeCode AND" _
                      & " dbo.Employee_Information.ComID = dbo.View_Transport_Rate.ComID INNER JOIN dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and View_Transport_Rate.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      ElseIf chkemployee = True Then
      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LeftDate, Mleave,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Employee_Information.LeftDate,dbo.Employee_Information.MLeave," _
                      & " dbo.Employee_Information.UserName, dbo.Employee_Information.ComputerName, dbo.Employee_Information.EntryDate," _
                      & " dbo.Employee_Information.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                     & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Employee_Information.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf opttempleave = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LType, LDay, FromDate, ToDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Leave_Entry.LType, dbo.Emp_Leave_Entry.LDays," _
                      & " dbo.Emp_Leave_Entry.FrDate, dbo.Emp_Leave_Entry.ToDate, dbo.Emp_Leave_Entry.UserName, dbo.Emp_Leave_Entry.ComputerName," _
                      & " dbo.Emp_Leave_Entry.EntryDate , dbo.Emp_Leave_Entry.EntryTime, dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN dbo.Emp_Leave_Entry ON dbo.Employee_Information.ComID = dbo.Emp_Leave_Entry.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Leave_Entry.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Leave_Entry.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      
      ElseIf Opttempleft = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, AttOffDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Daily_Off_On.DailyDate, dbo.Emp_Daily_Off_On.EmpOff," _
                      & " dbo.Emp_Daily_Off_On.UserName, dbo.Emp_Daily_Off_On.ComputerName, dbo.Emp_Daily_Off_On.EntryDate, dbo.Emp_Daily_Off_On.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Daily_Off_On ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Off_On.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Off_On.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.employeecode='" & cboEmpCode & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Off_On.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      
      MainComm.Execute
      
      
    
      End If
      

   
   ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 And Len(cboEmpCode) = 0 Then
       
       If OptinoutTime = True Then
       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation,dbo.Emp_Daily_Attendance.TimeIn," _
                      & " dbo.Emp_Daily_Attendance.TimeOut,dbo.Emp_Daily_Attendance.DailyDate, dbo.Emp_Daily_Attendance.UserName, dbo.Emp_Daily_Attendance.ComputerName," _
                      & " dbo.Emp_Daily_Attendance.EntryDate , dbo.Emp_Daily_Attendance.EntryTime, dbo.Employee_Information.WStatus" _
                      & " FROM dbo.Employee_Information INNER JOIN dbo.Emp_Daily_Attendance ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Attendance.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Attendance.EmpCode INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Attendance.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
         MainComm.Execute
      
      ElseIf OptTransferShift = True Then
                      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation,  Dailydate, ShiftName,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.ComId,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation, dbo.Emp_Transfer_Shift.DailyDate, dbo.Emp_General_Shift.ShiftName, dbo.Emp_Transfer_Shift.UserName," _
                      & " dbo.Emp_Transfer_Shift.ComputerName, dbo.Emp_Transfer_Shift.EntryDate, dbo.Emp_Transfer_Shift.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Transfer_Shift ON dbo.Employee_Information.ComID = dbo.Emp_Transfer_Shift.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Transfer_Shift.EmpCode INNER JOIN" _
                      & " dbo.Emp_General_Shift ON dbo.Employee_Information.ComID = dbo.Emp_General_Shift.ComId AND" _
                      & " dbo.Emp_Transfer_Shift.ComId = dbo.Emp_General_Shift.ComId And dbo.Emp_Transfer_Shift.ShiftID = dbo.Emp_General_Shift.ShiftID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Transfer_Shift.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf OptTransportEntry = True Then
    MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, BusStop, TrInMin, TrInMax, TrOutMin, TrOutMax, MinRate, MaxRate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.View_Transport_Rate.DailyDate,  dbo.View_Transport_Rate.BusStop,dbo.View_Transport_Rate.TrInMin," _
                      & " dbo.View_Transport_Rate.TrInMax, dbo.View_Transport_Rate.TrOutMin, dbo.View_Transport_Rate.TrOutMax, dbo.View_Transport_Rate.MinRateW," _
                      & " dbo.View_Transport_Rate.MaxRateW, dbo.View_Transport_Rate.UserID, dbo.View_Transport_Rate.IDNo, dbo.View_Transport_Rate.EntryDate," _
                      & " dbo.View_Transport_Rate.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.View_Transport_Rate ON dbo.Employee_Information.EmployeeCode = dbo.View_Transport_Rate.EmployeeCode AND" _
                      & " dbo.Employee_Information.ComID = dbo.View_Transport_Rate.ComID INNER JOIN dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and View_Transport_Rate.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      ElseIf chkemployee = True Then
      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LeftDate, Mleave,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Employee_Information.LeftDate,dbo.Employee_Information.MLeave," _
                      & " dbo.Employee_Information.UserName, dbo.Employee_Information.ComputerName, dbo.Employee_Information.EntryDate," _
                      & " dbo.Employee_Information.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                     & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Employee_Information.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf optempleave = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LType, LDay, FromDate, ToDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Leave_Entry.LType, dbo.Emp_Leave_Entry.LDays," _
                      & " dbo.Emp_Leave_Entry.FrDate, dbo.Emp_Leave_Entry.ToDate, dbo.Emp_Leave_Entry.UserName, dbo.Emp_Leave_Entry.ComputerName," _
                      & " dbo.Emp_Leave_Entry.EntryDate , dbo.Emp_Leave_Entry.EntryTime, dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN dbo.Emp_Leave_Entry ON dbo.Employee_Information.ComID = dbo.Emp_Leave_Entry.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Leave_Entry.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Leave_Entry.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      
      ElseIf Opttempleft = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, AttOffDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Daily_Off_On.DailyDate, dbo.Emp_Daily_Off_On.EmpOff," _
                      & " dbo.Emp_Daily_Off_On.UserName, dbo.Emp_Daily_Off_On.ComputerName, dbo.Emp_Daily_Off_On.EntryDate, dbo.Emp_Daily_Off_On.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Daily_Off_On ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Off_On.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Off_On.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.section= '" & cboSubDept & "'and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Off_On.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      
      MainComm.Execute
      
      
        ElseIf optLeftEmployee = True Then
     
      
       Mysql = "Exec prcAlterviewEmployeeInformation " & CompanyID & ", '" & cboDept.Text & "', '" & cboSubDept.Text & "', '" & txtToDate.Text & "', '" & FrameCategory.Tag & "', 1"
        MainComm.CommandText = Mysql
        MainComm.Execute
       
       End If
   
   ElseIf Len(cboDept) <> 0 And Len(cboSubDept) = 0 And Len(cboEmpCode) = 0 Then
   
   If OptinoutTime = True Then
       MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, InTime, OutTime, Dailydate,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.COMID,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation,dbo.Emp_Daily_Attendance.TimeIn," _
                      & " dbo.Emp_Daily_Attendance.TimeOut,dbo.Emp_Daily_Attendance.DailyDate, dbo.Emp_Daily_Attendance.UserName, dbo.Emp_Daily_Attendance.ComputerName," _
                      & " dbo.Emp_Daily_Attendance.EntryDate , dbo.Emp_Daily_Attendance.EntryTime, dbo.Employee_Information.WStatus" _
                      & " FROM dbo.Employee_Information INNER JOIN dbo.Emp_Daily_Attendance ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Attendance.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Attendance.EmpCode INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Attendance.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
         MainComm.Execute
      
      ElseIf OptTransferShift = True Then
                      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation,  Dailydate, ShiftName,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name,dbo.Employee_Information.ComId,dbo.Employee_Information.EmployeeCode, dbo.Employee_Information.Name AS empname," _
                      & " dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department, dbo.Employee_Information.[Section]," _
                      & " dbo.Employee_Information.Designation, dbo.Emp_Transfer_Shift.DailyDate, dbo.Emp_General_Shift.ShiftName, dbo.Emp_Transfer_Shift.UserName," _
                      & " dbo.Emp_Transfer_Shift.ComputerName, dbo.Emp_Transfer_Shift.EntryDate, dbo.Emp_Transfer_Shift.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Transfer_Shift ON dbo.Employee_Information.ComID = dbo.Emp_Transfer_Shift.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Transfer_Shift.EmpCode INNER JOIN" _
                      & " dbo.Emp_General_Shift ON dbo.Employee_Information.ComID = dbo.Emp_General_Shift.ComId AND" _
                      & " dbo.Emp_Transfer_Shift.ComId = dbo.Emp_General_Shift.ComId And dbo.Emp_Transfer_Shift.ShiftID = dbo.Emp_General_Shift.ShiftID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Transfer_Shift.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf OptTransportEntry = True Then
    MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, BusStop, TrInMin, TrInMax, TrOutMin, TrOutMax, MinRate, MaxRate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.View_Transport_Rate.DailyDate,  dbo.View_Transport_Rate.BusStop,dbo.View_Transport_Rate.TrInMin," _
                      & " dbo.View_Transport_Rate.TrInMax, dbo.View_Transport_Rate.TrOutMin, dbo.View_Transport_Rate.TrOutMax, dbo.View_Transport_Rate.MinRateW," _
                      & " dbo.View_Transport_Rate.MaxRateW, dbo.View_Transport_Rate.UserID, dbo.View_Transport_Rate.IDNo, dbo.View_Transport_Rate.EntryDate," _
                      & " dbo.View_Transport_Rate.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.View_Transport_Rate ON dbo.Employee_Information.EmployeeCode = dbo.View_Transport_Rate.EmployeeCode AND" _
                      & " dbo.Employee_Information.ComID = dbo.View_Transport_Rate.ComID INNER JOIN dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and View_Transport_Rate.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      ElseIf chkemployee = True Then
      
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LeftDate, Mleave,UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Employee_Information.LeftDate,dbo.Employee_Information.MLeave," _
                      & " dbo.Employee_Information.UserName, dbo.Employee_Information.ComputerName, dbo.Employee_Information.EntryDate," _
                      & " dbo.Employee_Information.EntryTime , dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID" _
                     & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Employee_Information.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      ElseIf optempleave = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, LType, LDay, FromDate, ToDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS empname, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Leave_Entry.LType, dbo.Emp_Leave_Entry.LDays," _
                      & " dbo.Emp_Leave_Entry.FrDate, dbo.Emp_Leave_Entry.ToDate, dbo.Emp_Leave_Entry.UserName, dbo.Emp_Leave_Entry.ComputerName," _
                      & " dbo.Emp_Leave_Entry.EntryDate , dbo.Emp_Leave_Entry.EntryTime, dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN dbo.Emp_Leave_Entry ON dbo.Employee_Information.ComID = dbo.Emp_Leave_Entry.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Leave_Entry.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Leave_Entry.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      MainComm.Execute
      
      
      ElseIf Opttempleft = True Then
      MainComm.CommandText = "Insert into Temp_EmpInfo_Audit ( ComName, ComId, EmpCode, EmpName, JoiningDate,Department, [Section], Designation, Dailydate, AttOffDate, UserName,ComputerName,EntryDate, EntryTime,wstatus)" _
                      & " SELECT dbo.Company_Information.Name, dbo.Employee_Information.ComID, dbo.Employee_Information.EmployeeCode," _
                      & " dbo.Employee_Information.Name AS Expr1, dbo.Employee_Information.JoiningDate, dbo.Employee_Information.Department," _
                      & " dbo.Employee_Information.[Section], dbo.Employee_Information.Designation, dbo.Emp_Daily_Off_On.DailyDate, dbo.Emp_Daily_Off_On.EmpOff," _
                      & " dbo.Emp_Daily_Off_On.UserName, dbo.Emp_Daily_Off_On.ComputerName, dbo.Emp_Daily_Off_On.EntryDate, dbo.Emp_Daily_Off_On.EntryTime," _
                      & " dbo.Employee_Information.WStatus FROM dbo.Employee_Information INNER JOIN" _
                      & " dbo.Company_Information ON dbo.Employee_Information.ComID = dbo.Company_Information.ID INNER JOIN" _
                      & " dbo.Emp_Daily_Off_On ON dbo.Employee_Information.ComID = dbo.Emp_Daily_Off_On.ComID AND" _
                      & " dbo.Employee_Information.EmployeeCode = dbo.Emp_Daily_Off_On.empcode" _
                      & " where dbo.Employee_Information.comid=" & CompanyID & " and dbo.Employee_Information.department='" & cboDept & "' and dbo.Employee_Information.wstatus= '" & FrameCategory.Tag & "' and dbo.Emp_Daily_Off_On.Entrydate between '" & txtFrDate & "' and '" & txtToDate & "';"
      
      MainComm.Execute
      
      
        ElseIf optLeftEmployee = True Then
     
      
       Mysql = "Exec prcAlterviewEmployeeInformation " & CompanyID & ", '" & cboDept.Text & "', '" & cboSubDept.Text & "', '" & txtToDate.Text & "', '" & FrameCategory.Tag & "', 1"
        MainComm.CommandText = Mysql
        MainComm.Execute
   
  End If
  
   
    End If

   
   
   
   End If

MainConn.CommitTrans


    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report


'Screen.MousePointer = vbDefault

If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 And Len(cboEmpCode) <> 0 Then


   
      If OptinoutTime = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptIn&OutTimeEditEmployeeCodeWise.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptIn&OutTimeEditEmployeeCodeWise.rpt"
      ElseIf OptTransferShift = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptTransferShiftEmployeeCodeWiseEdit.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptTransferShiftEmployeeCodeWiseEdit.rpt"
      ElseIf OptTransportEntry = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptEditDailyTransportEntryEmployeeCodeWise.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptEditDailyTransportEntryEmployeeCodeWise.rpt"
      ElseIf chkemployee = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptEmployeeCodeWiseEdit.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptEmployeeCodeWiseEdit.rpt"
      ElseIf optempleave = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptLeaveEntryEmployeeCodeWiseEdit.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptLeaveEntryEmployeeCodeWiseEdit.rpt"
      ElseIf Opttempleft = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptTempLefEmployeeCodeWiseEdit.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptTempLefEmployeeCodeWiseEdit.rpt"
      End If
      



Else
   
      If OptinoutTime = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptIn&OutTimeEditDepartmentWise.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptIn&OutTimeEditDepartmentWise.rpt"
      ElseIf OptTransferShift = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptTransferShiftDepartmentWiseEdit.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptTransferShiftDepartmentWiseEdit.rpt"
      ElseIf OptTransportEntry = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptEditDailyTransportEntryDepartmentWise.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptEditDailyTransportEntryDepartmentWise.rpt"
      ElseIf chkemployee = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptDepartmentWiseEdit.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptDepartmentWiseEdit.rpt"
      ElseIf optempleave = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptLeaveEntryDepartmentWiseEdit.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptLeaveEntryDepartmentWiseEdit.rpt"
      ElseIf Opttempleft = True Then
      Set Report = Appl.OpenReport(ReportPath & "Audit\rptTempLeftDepartmentWiseEdit.rpt")
'      CrystalReport1.ReportFileName = ReportPath + "Audit\rptTempLeftDepartmentWiseEdit.rpt"
      End If
      
End If


If optLeftEmployee = True Then
                
Set Report = Appl.OpenReport(ReportPath & "Audit\rptEmployeeLeftAudit.rpt")
Set r = New ADODB.Recordset
Mysql = "Select * From viewEmployeeInformation Where (LeftDate Between '" & txtFrDate.Text & "' and '" & txtToDate.Text & "') Order By Department, Section, EmployeeCode"
r.Open Mysql, MainConn, adOpenStatic
Report.Database.SetDataSource r
      
End If


'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'  Screen.MousePointer = vbHourglass
'  CrystalReport1.Destination = crptToWindow
'  CrystalReport1.PrintReport
  Screen.MousePointer = vbDefault

End If

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If

End Sub



Private Sub txtFrDate_LostFocus()
If Len(txtFrDate) = 0 Then Exit Sub
    txtFrDate.Text = FormatDate(txtFrDate)
End Sub
Private Sub cboMonth_Click()
    cboMonth.Tag = ""
    If Len(cboMonth) = 0 Then Exit Sub
    cboMonth.Tag = cboMonth.ItemData(cboMonth.ListIndex)
    'cboMonth.Tag = FindMonthSLNo(cboMonth.Text)
    If Len(cboMonth.Tag) = 1 Then cboMonth.Tag = "0" + cboMonth.Tag
End Sub


Private Sub txtToDate_LostFocus()
If Len(txtToDate) = 0 Then Exit Sub
    txtToDate.Text = FormatDate(txtToDate)
End Sub
