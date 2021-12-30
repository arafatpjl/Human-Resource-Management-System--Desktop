VERSION 5.00
Begin VB.Form frmrptServiceLengthInformation 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4732
   ClientLeft      =   3211
   ClientTop       =   2366
   ClientWidth     =   4875
   ControlBox      =   0   'False
   Icon            =   "frmrptServiceLengthInformation.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4732
   ScaleWidth      =   4875
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameCategory 
      Caption         =   "  Employee Category  "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   675
      Left            =   30
      TabIndex        =   13
      Tag             =   "W"
      Top             =   1200
      Width           =   4755
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   1350
         TabIndex        =   1
         Top             =   300
         Width           =   855
      End
      Begin VB.OptionButton optSR 
         Caption         =   "SR. MGT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   3510
         TabIndex        =   3
         Top             =   300
         Width           =   1185
      End
      Begin VB.OptionButton optJR 
         Caption         =   "JR. MGT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   2340
         TabIndex        =   2
         Top             =   300
         Width           =   1095
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Worker"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   150
         TabIndex        =   0
         Top             =   270
         Value           =   -1  'True
         Width           =   1125
      End
   End
   Begin VB.ComboBox cmbsubDepartment 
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2580
      Width           =   2775
   End
   Begin VB.TextBox txtFrom 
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
      Height          =   315
      Left            =   1830
      TabIndex        =   6
      ToolTipText     =   "Type Employee Code"
      Top             =   3060
      Width           =   2775
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Preview Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   2970
      TabIndex        =   7
      Top             =   4080
      Width           =   1695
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
      Height          =   390
      Left            =   360
      TabIndex        =   8
      Top             =   4080
      Width           =   1095
   End
   Begin VB.ComboBox cmbDepartment 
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2130
      Width           =   2775
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   16
      Top             =   3840
      Width           =   4935
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Service Length Information"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   150
      TabIndex        =   15
      Top             =   240
      Width           =   4035
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   4935
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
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
      Height          =   45
      Left            =   -30
      TabIndex        =   12
      Top             =   3720
      Width           =   4845
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "To Joining Date :"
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
      Left            =   60
      TabIndex        =   11
      Top             =   3060
      Width           =   1695
   End
   Begin VB.Label lblSubDept 
      Alignment       =   1  'Right Justify
      Caption         =   "Sub Department : "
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
      Left            =   60
      TabIndex        =   10
      Top             =   2640
      Width           =   1695
   End
   Begin VB.Label lblDept 
      Alignment       =   1  'Right Justify
      Caption         =   "Department : "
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
      Left            =   60
      TabIndex        =   9
      Top             =   2160
      Width           =   1695
   End
End
Attribute VB_Name = "frmrptServiceLengthInformation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmbDepartment_Click()
    If Len(CmbDepartment) = 0 Then Exit Sub
    Call SubDeptName(cmbSubDepartment, CmbDepartment)
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub cmdPrint_Click()
On Error GoTo x
    If Len(CmbDepartment.Text) = 0 Then
        MsgBox "You should provide department.", vbCritical, App.Title
        CmbDepartment.SetFocus
    Exit Sub
    End If

    If Len(txtFrom.Text) = 0 Then
        MsgBox "You should provide to joinig date.", vbCritical, App.Title
        txtFrom.SetFocus
    Exit Sub
    End If

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    
    Me.MousePointer = 11
        Mysql = "Exec prcAlterviewEmployeeInformation " & CompanyID & ", '" & CmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtFrom.Text & "', '" & FrameCategory.Tag & "', 0"
        MainComm.CommandText = Mysql
        MainComm.Execute
        
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    Set Report = Appl.OpenReport(ReportPath & "rptServiceLength.rpt")
'    Report.SQLQueryString = "Select * from viewEmployeeInformation Order By Department, Section, EmployeeCode"
    
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
        
        
'        With CrystalReport1
'            .ReportFileName = ReportPath & "rptServiceLength.rpt"
'            .PrintFileName = ReportPath & "rptServiceLength.rpt"
'
'            Mysql = "Select * from viewEmployeeInformation Order By Department, Section, EmployeeCode"
'            .SQLQuery = Mysql
'
'            .Destination = crptToWindow
'            .PrintReport
'        End With
    Me.MousePointer = 0
Exit Sub
x:
Me.MousePointer = 0
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Employee Service Length Information"
    Call DeptName(CmbDepartment)
  
    ' Call prcConReport(CrystalReport1)
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJR.Enabled = True
    Else
    optJR.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSR.Enabled = True
    Else
    optSR.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
    
'    If boSRMgt = False And CompanyID = 1 Then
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
  MDIfrmMain.lblCaption.Caption = ""
  Set frmrptServiceLengthInformation = Nothing
End Sub



Private Sub optJR_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJR_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSR_Click()
    FrameCategory.Tag = "S"
End Sub

Private Sub optSR_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub txtFrom_GotFocus()
'  SendKeys "{Home}+{End}"
End Sub

Private Sub txtFrom_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFrom_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub

Private Sub txtFrom_LostFocus()
  txtFrom.Text = FormatDate(txtFrom)
End Sub
