VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form frmrptEmployeeListBlankBusStopage 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3150
   ClientLeft      =   3210
   ClientTop       =   2760
   ClientWidth     =   4815
   Icon            =   "frmrptEmployeeListBlankBusStopage.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3150
   ScaleWidth      =   4815
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "  Employee Category  "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   675
      Left            =   30
      TabIndex        =   12
      Tag             =   "W"
      Top             =   0
      Width           =   4755
      Begin VB.OptionButton optSR 
         Caption         =   "SR. MGT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   3270
         TabIndex        =   2
         Top             =   300
         Width           =   1335
      End
      Begin VB.OptionButton optJR 
         Caption         =   "JR. MGT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2070
         TabIndex        =   1
         Top             =   300
         Width           =   1095
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Worker && Staff"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   150
         TabIndex        =   0
         Top             =   270
         Value           =   -1  'True
         Width           =   1845
      End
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1380
      Width           =   2775
   End
   Begin VB.TextBox txtFrom 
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
      Left            =   1830
      TabIndex        =   5
      ToolTipText     =   "Type Employee Code"
      Top             =   1860
      Width           =   2775
   End
   Begin VB.CommandButton cmdPrint 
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
      Left            =   2970
      TabIndex        =   6
      Top             =   2640
      Width           =   1695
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
      Left            =   90
      TabIndex        =   7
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   930
      Width           =   2775
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   1830
      Top             =   2610
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowSearchBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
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
      Left            =   -30
      TabIndex        =   11
      Top             =   2520
      Width           =   4845
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "To Joining Date :"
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
      Left            =   60
      TabIndex        =   10
      Top             =   1860
      Width           =   1695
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
      Left            =   60
      TabIndex        =   9
      Top             =   1440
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
      Left            =   60
      TabIndex        =   8
      Top             =   960
      Width           =   1695
   End
End
Attribute VB_Name = "frmrptEmployeeListBlankBusStopage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmbDepartment_Click()
    If Len(cmbDepartment) = 0 Then Exit Sub
    Call SubDeptName(cmbsubDepartment, cmbDepartment)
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

    If Len(cmbDepartment.Text) = 0 Then
        MsgBox "You should provide department.", vbCritical, App.Title
        cmbDepartment.SetFocus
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
        Mysql = "Exec prcAlterViewServiceLength " & CompanyID & ", '" & cmbDepartment.Text & "', '" & cmbsubDepartment.Text & "', '" & txtFrom.Text & "'"
        MainComm.CommandText = Mysql
        MainComm.Execute
        
        With CrystalReport1
            .ReportFileName = strRptPath & "rptBusStopageBlan.rpt"
            .PrintFileName = strRptPath & "rptBusStopageBlan.rpt"
            
            Mysql = "Select * from viewServiceLength Where WStatus = '" & Frame1.Tag & "' Order By Department, Section, EmployeeCode"
            .SQLQuery = Mysql
            
            .Destination = crptToWindow
            .PrintReport
        End With
    Me.MousePointer = 0

Exit Sub
x:
Me.MousePointer = 0
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Employee List [Bus Stopage]"
    Call DeptName(cmbDepartment)
  
    Call prcConReport(CrystalReport1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmrptServiceLengthInformation = Nothing
End Sub

Private Sub optJR_Click()
    Frame1.Tag = "J"
End Sub

Private Sub optJR_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSR_Click()
    Frame1.Tag = "S"
End Sub

Private Sub optSR_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorker_Click()
    Frame1.Tag = "W"
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFrom_GotFocus()
  SendKeys "{Home}+{End}"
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
