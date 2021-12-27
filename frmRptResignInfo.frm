VERSION 5.00
Begin VB.Form frmRptResignInfo 
   Caption         =   " Report - Resign Information"
   ClientHeight    =   5115
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4920
   ControlBox      =   0   'False
   Icon            =   "frmRptResignInfo.frx":0000
   LinkTopic       =   "Resign Info"
   LockControls    =   -1  'True
   ScaleHeight     =   5115
   ScaleWidth      =   4920
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkDesig 
      Caption         =   "Show Designation wise Summary"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   225
      Left            =   1950
      TabIndex        =   24
      Top             =   2700
      Width           =   2685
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
      Left            =   1620
      TabIndex        =   5
      Top             =   4530
      Width           =   1185
   End
   Begin VB.Frame FrameCategory 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   210
      TabIndex        =   6
      Tag             =   "W"
      Top             =   60
      Width           =   4455
      Begin VB.OptionButton optWorker 
         Caption         =   "Workers"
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
         Height          =   255
         Left            =   180
         TabIndex        =   10
         Top             =   210
         Value           =   -1  'True
         Width           =   1035
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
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
         Height          =   255
         Left            =   2190
         TabIndex        =   9
         Top             =   210
         Width           =   975
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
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
         Height          =   255
         Left            =   3300
         TabIndex        =   8
         Top             =   210
         Width           =   1005
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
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
         Height          =   255
         Left            =   1350
         TabIndex        =   7
         Top             =   210
         Width           =   735
      End
   End
   Begin VB.Frame FrameHappy 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   210
      TabIndex        =   13
      Tag             =   "False"
      Top             =   570
      Width           =   4455
      Begin VB.OptionButton rdbSummary 
         Caption         =   "Summary"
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
         Left            =   3030
         TabIndex        =   15
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton rdbDetail 
         Caption         =   "Details"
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
         Left            =   1890
         TabIndex        =   14
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Show Report in : "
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
         Top             =   210
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1545
      Left            =   210
      TabIndex        =   16
      Tag             =   "False"
      Top             =   1080
      Width           =   4455
      Begin VB.OptionButton rdbDisc 
         Caption         =   "Discontinue Date"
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
         Left            =   330
         TabIndex        =   21
         Top             =   600
         Value           =   -1  'True
         Width           =   1845
      End
      Begin VB.TextBox txtToDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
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
         Left            =   2430
         TabIndex        =   1
         Top             =   1080
         Width           =   1695
      End
      Begin VB.TextBox txtDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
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
         Left            =   2430
         TabIndex        =   0
         Top             =   510
         Width           =   1695
      End
      Begin VB.OptionButton rdbResign 
         Caption         =   "Left Date"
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
         Left            =   330
         TabIndex        =   18
         Top             =   870
         Width           =   1185
      End
      Begin VB.OptionButton rdbFinalPayment 
         Caption         =   "Final Payment Date"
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
         Left            =   330
         TabIndex        =   17
         Top             =   1170
         Width           =   1995
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "  Report Option : "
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
         Left            =   330
         TabIndex        =   23
         Top             =   240
         Width           =   1965
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   2430
         TabIndex        =   20
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   2430
         TabIndex        =   19
         Top             =   810
         Width           =   1695
      End
   End
   Begin VB.CommandButton btnPreview 
      BackColor       =   &H8000000D&
      Caption         =   "Preview"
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
      Left            =   3000
      TabIndex        =   4
      Top             =   4530
      Width           =   1395
   End
   Begin VB.ComboBox cboSubDept 
      BackColor       =   &H8000000E&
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
      Left            =   240
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   3960
      Width           =   4425
   End
   Begin VB.ComboBox cboDept 
      BackColor       =   &H8000000E&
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
      Left            =   240
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   3270
      Width           =   4425
   End
   Begin VB.Label lblDept 
      Caption         =   "Department : "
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
      Left            =   240
      TabIndex        =   12
      Top             =   3030
      Width           =   1305
   End
   Begin VB.Label lblSubDept 
      Caption         =   "Sub Department : "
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
      Left            =   240
      TabIndex        =   11
      Top             =   3720
      Width           =   1695
   End
End
Attribute VB_Name = "frmRptResignInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
  Call DateFunc(KeyAscii)
End Sub

Private Sub txtDate_LostFocus()
    txtDate.Text = FormatDate(txtDate)
    If Len(txtToDate.Text) = 0 And Len(txtDate.Text) > 0 Then
        txtToDate.Text = txtDate.Text
    End If
End Sub

Private Sub txtTo_GotFocus()
  Call fncGotFocus(txtToDate)
End Sub

Private Sub btnPreview_Click()

If Len(txtDate.Text) = 0 Then
  MsgBox "Enter From Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If Len(txtToDate.Text) = 0 Then
  MsgBox "Enter To Date", vbInformation, cnstMsgInfo
  txtToDate.SetFocus
  Exit Sub
End If
   
If rdbDetail.Value = True Then
  If Len(cboDept.Text) = 0 Then
    MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
    cboDept.SetFocus
    Exit Sub
  End If
  If Len(cboSubDept.Text) = 0 Then
    MsgBox "Select Name of Sub Department", vbInformation, cnstMsgInfo
    cboDept.SetFocus
    Exit Sub
   End If
End If

If rdbDetail.Value = True Then
  StrRecord = "SELECT * from ViewResignEmpInfo where WStatus = '" & FrameCategory.Tag & "'"
Else
  StrRecord = "SELECT * from ViewResignReason where WStatus = '" & FrameCategory.Tag & "'"
End If
 
If Len(cboDept.Text) > 0 Then StrRecord = StrRecord + " and Department ='" + cboDept.Text + "'"
If Len(cboSubDept.Text) > 0 Then StrRecord = StrRecord + " and  section ='" + cboSubDept.Text + "'"

If rdbDisc.Value = True Then
  StrRecord = StrRecord + " and DiscDate between '" & txtDate.Text & "' and '" & txtToDate.Text & "'"
ElseIf rdbResign.Value = True Then
  StrRecord = StrRecord + " and LeftDate between '" & txtDate.Text & "' and '" & txtToDate.Text & "'"
Else
  StrRecord = StrRecord + " and FinalPayDate between '" & txtDate.Text & "' and '" & txtToDate.Text & "'"
End If

'--- set report ----------

Dim ReportHeader As String, HeaderDept As String
   
If Len(cboDept.Text) > 0 Then HeaderDept = "Dept: " + cboDept.Text + ""

If Len(cboSubDept.Text) > 0 Then HeaderDept = HeaderDept + ", SubDept: " + cboSubDept.Text + ""

If rdbDisc.Value = True Then
  ReportHeader = "Discontinue Date : "
ElseIf rdbResign.Value = True Then
  ReportHeader = "Left Date : "
Else
  ReportHeader = "Final Payment Date : "
End If

If rdbDetail.Value = True Then
   
  ReportHeader = "Resigned Employee Deatils - " & HeaderDept & ", " & ReportHeader & txtDate.Text & " To " & txtToDate.Text
   
  Set Report = Appl.OpenReport(ReportPath & "rptEmpRegInfo.rpt")
   
ElseIf chkDesig.Value = 1 Then
  
  ReportHeader = "Resigned Employee Designation wise Summary - " & HeaderDept & ", " & ReportHeader & txtDate.Text & " To " & txtToDate.Text
  
  Set Report = Appl.OpenReport(ReportPath & "rptEmpRegInfoSummaryDesg.rpt")

Else

''If rdbSummary.Value = True Then
  ReportHeader = "Resigned Employee Summary - " & HeaderDept & ", " & ReportHeader & txtDate.Text & " To " & txtToDate.Text
  
  Set Report = Appl.OpenReport(ReportPath & "rptEmpRegInfoSummary.rpt")
End If
 
Report.FormulaFields(1).Text = "'" & ReportHeader & "'"
 
Set r = New ADODB.Recordset

r.Open StrRecord, MainConn, adOpenStatic

'--- Preview report ----------

Report.DiscardSavedData
frmMainReport.CRVIEWER.Refresh
'frmMainReport.Show 1
frmMainReport.CRVIEWER.ReportSource = Report
Report.Database.SetDataSource r
frmMainReport.CRVIEWER.ViewReport
frmMainReport.Show 1

r.Close
Set r = Nothing
    
End Sub

Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
   
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
   
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
   
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
    
End Sub

Private Sub Form_Load()
 Call DeptName(cboDept)
End Sub

Private Sub txtToDate_KeyPress(KeyAscii As Integer)
  Call DateFunc(KeyAscii)
End Sub

Private Sub txtToDate_LostFocus()
  txtToDate.Text = FormatDate(txtToDate)
End Sub
