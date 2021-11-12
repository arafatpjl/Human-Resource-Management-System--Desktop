VERSION 5.00
Begin VB.Form frmrptEmpBUSLISTSUMMARY 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3255
   ClientLeft      =   3210
   ClientTop       =   2760
   ClientWidth     =   5190
   Icon            =   "frmrptEmpBUSLISTSUMMARY.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3255
   ScaleWidth      =   5190
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   600
      Left            =   2430
      TabIndex        =   16
      Top             =   90
      Width           =   2385
      Begin VB.CheckBox ChkBusLine 
         Caption         =   "Bus Line"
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
         Height          =   255
         Left            =   1290
         TabIndex        =   18
         Top             =   240
         Width           =   1005
      End
      Begin VB.CheckBox ChkSummary 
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
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   75
         TabIndex        =   17
         Top             =   240
         Width           =   1125
      End
   End
   Begin VB.Frame FrmBusCatList 
      Caption         =   "Report Category"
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
      Height          =   600
      Left            =   150
      TabIndex        =   13
      Top             =   90
      Width           =   2310
      Begin VB.OptionButton OptMonthly 
         Caption         =   "Monthly"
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
         Height          =   195
         Left            =   1125
         TabIndex        =   15
         Top             =   255
         Width           =   1005
      End
      Begin VB.OptionButton OptPresent 
         Caption         =   "Present "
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
         Height          =   195
         Left            =   105
         TabIndex        =   14
         Top             =   255
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdPrintPreview 
      BackColor       =   &H00C0C000&
      Caption         =   "Preview Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   3360
      TabIndex        =   12
      Top             =   2640
      Width           =   1695
   End
   Begin VB.ComboBox cmbYear 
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
      Left            =   2010
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   1470
      Width           =   2775
   End
   Begin VB.ComboBox cmbEmpStatus 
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
      Left            =   2010
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   8
      ToolTipText     =   "Select Employee Status"
      Top             =   1035
      Width           =   2775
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
      Left            =   2010
      Style           =   2  'Dropdown List
      TabIndex        =   6
      ToolTipText     =   "Select Month"
      Top             =   1905
      Width           =   2775
   End
   Begin VB.ComboBox cmbsubDepartment 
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
      Left            =   2010
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   4350
      Width           =   2775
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
      Height          =   390
      Left            =   450
      TabIndex        =   2
      Top             =   2610
      Width           =   1095
   End
   Begin VB.ComboBox cmbDepartment 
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
      Left            =   2010
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   3960
      Width           =   2775
   End
   Begin VB.PictureBox CrystalReport1 
      Height          =   480
      Left            =   2010
      ScaleHeight     =   420
      ScaleWidth      =   1140
      TabIndex        =   19
      Top             =   2595
      Width           =   1200
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Year : "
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
      Left            =   90
      TabIndex        =   11
      Top             =   1470
      Width           =   1845
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Employee Status   : "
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
      Left            =   240
      TabIndex        =   9
      Top             =   1035
      Width           =   1725
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Month Name   :"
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
      TabIndex        =   7
      Top             =   1905
      Width           =   1695
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   45
      Left            =   0
      TabIndex        =   5
      Top             =   2490
      Width           =   5205
   End
   Begin VB.Label lblSubDept 
      Alignment       =   1  'Right Justify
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
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   4410
      Width           =   1695
   End
   Begin VB.Label lblDept 
      Alignment       =   1  'Right Justify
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
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   3990
      Width           =   1695
   End
End
Attribute VB_Name = "frmrptEmpBUSLISTSUMMARY"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


Private Sub cmbDepartment_Click()
  If Len(cmbDepartment) = 0 Then Exit Sub
  SubDeptName cmbsubDepartment, cmbDepartment
End Sub


Private Sub cmbEmpStatus_Click()
If cmbEmpStatus.Text = "JR. MGT." Then
    cmbEmpStatus.Tag = "J"
    ElseIf cmbEmpStatus.Text = "SR. MGT." Then
        cmbEmpStatus.Tag = "S"
        ElseIf cmbEmpStatus.Text = "Worker" Then
            cmbEmpStatus.Tag = "W"
            ElseIf cmbEmpStatus.Text = "Staff" Then
                cmbEmpStatus.Tag = "F"
End If
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub


Private Sub cmdPrintPreview_Click()

    If Len(cmbEmpStatus.Text) = 0 Then
        MsgBox "You should provide Employee Status.", vbCritical, App.Title
        cmbEmpStatus.SetFocus
    Exit Sub
    End If
    
    If Len(cmbYear.Text) = 0 Then
        MsgBox "You should provide Year.", vbCritical, App.Title
        cmbYear.SetFocus
    Exit Sub
    End If

    If Len(cboMonth.Text) = 0 Then
        MsgBox "You should provide Month.", vbCritical, App.Title
        cboMonth.SetFocus
    Exit Sub
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    MainConn.BeginTrans
    
    MainComm.CommandText = "Set Nocount On Delete From TempBuyerleave1;"
    MainComm.Execute

    MainComm.CommandText = "Set Nocount On Insert Into TempBuyerleave1(EmpStatus,SL,name,address,[Year],Dept,Subdept) Values('" & cmbEmpStatus.Tag & "'," & CompanyID & ", '" & cboMonth.Text & "', '" & StrComName & "','" & cmbYear.Text & "','" & cmbDepartment.Text & "','" & cmbsubDepartment.Text & "');"
    MainComm.Execute
    MainConn.CommitTrans
    
'
' With CrystalReport1
'
'    If OptPresent.Value = True And ChkSummary.Value = 1 And ChkBusLine.Value = 1 Then
        
        ' If cmbDepartment.Text = "" And cmbsubDepartment = "" Then
         MainComm.CommandText = "Exec procbus  7 "
         MainComm.Execute
'         ElseIf cmbDepartment.Text = "" And cmbsubDepartment <> "" Then
'         MainComm.CommandText = "Exec procbus  44 "
'         MainComm.Execute
'
'         ElseIf cmbDepartment.Text <> "" And cmbsubDepartment <> "" Then
'
'         MainComm.CommandText = "Exec procbus  444 "
'         MainComm.Execute
'         End If
''
'        .ReportFileName = ReportPath & "PresentBusAvailerSumBusLine.rpt"
'        .PrintFileName = ReportPath & "PresentBusAvailerSumBusLine.rpt"
'        .ReportTitle = "Present Bus Availer Summary According To Bus Line."
'        .Destination = crptToWindow
'

    End If
'   .PrintReport
   
 End With
 
ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If
    Screen.MousePointer = vbDefault
    
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Employee List [Bus Stopage]"
    'Call DeptName(cmbDepartment)
    Call prcMonthName(cboMonth)
    Call prcYearName(cmbYear)
    Call prcEmpStatusID(cmbEmpStatus)
    Call prcConReport(CrystalReport1)
    
    DeptName cmbDepartment
End Sub

Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmrptServiceLengthInformation = Nothing
End Sub

Private Sub optJR_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSR_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFrom_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFrom_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub

Private Sub txtFrom_LostFocus()
  'txtFrom.Text = FormatDate(txtFrom)
End Sub
