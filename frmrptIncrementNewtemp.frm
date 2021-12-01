VERSION 5.00
Begin VB.Form frmrptIncrementNewtemp 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6135
   ClientLeft      =   3555
   ClientTop       =   2565
   ClientWidth     =   5295
   ControlBox      =   0   'False
   Icon            =   "frmrptIncrementNewtemp.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6135
   ScaleWidth      =   5295
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox ChkPro 
      Caption         =   "Process"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   3960
      TabIndex        =   25
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CheckBox Chksum 
      Caption         =   "Summary"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   2880
      TabIndex        =   21
      Top             =   2040
      Width           =   1575
   End
   Begin VB.CheckBox Chkstoj 
      Caption         =   "Staff to Jr.mgt"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   1560
      TabIndex        =   20
      Top             =   2040
      Width           =   1575
   End
   Begin VB.CheckBox Chkwtos 
      Caption         =   "Worker to Staff"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   120
      TabIndex        =   19
      Top             =   2040
      Width           =   1695
   End
   Begin VB.Frame FrameCategory 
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
      Height          =   705
      Left            =   300
      TabIndex        =   18
      Tag             =   "W"
      Top             =   1140
      Width           =   4815
      Begin VB.OptionButton optJRMgt 
         Caption         =   "JR. Mgt"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   3300
         TabIndex        =   2
         Top             =   270
         Width           =   1155
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2010
         TabIndex        =   1
         Top             =   270
         Width           =   1005
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Worker"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   480
         TabIndex        =   0
         Top             =   270
         Value           =   -1  'True
         Width           =   1155
      End
   End
   Begin VB.TextBox txtFromDate 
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
      Height          =   345
      Left            =   2130
      TabIndex        =   6
      Top             =   3990
      Width           =   2895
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
      Height          =   345
      Left            =   2130
      TabIndex        =   7
      Top             =   4440
      Width           =   2895
   End
   Begin VB.TextBox txtIncrementDate 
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
      Height          =   345
      Left            =   2130
      TabIndex        =   3
      Top             =   2670
      Width           =   2895
   End
   Begin VB.CommandButton cmdRefresh 
      BackColor       =   &H00C0C000&
      Caption         =   "&Refresh"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   2550
      TabIndex        =   10
      Top             =   5400
      Width           =   1245
   End
   Begin VB.ComboBox cmbSubDepartment 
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
      Left            =   2130
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   3570
      Width           =   2925
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "&Preview"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   3960
      TabIndex        =   8
      Top             =   5400
      Width           =   1245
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
      Height          =   420
      Left            =   120
      TabIndex        =   9
      Top             =   5400
      Width           =   1275
   End
   Begin VB.ComboBox cmbDepartment 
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
      Left            =   2130
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   3120
      Width           =   2925
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Temporary Increment Report"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   120
      TabIndex        =   24
      Top             =   240
      Width           =   6615
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   23
      Top             =   5160
      Width           =   6855
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   6855
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Joining Date From  :"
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
      Left            =   300
      TabIndex        =   17
      Top             =   3990
      Width           =   1755
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Joining Date To  :"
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
      Left            =   300
      TabIndex        =   16
      Top             =   4440
      Width           =   1755
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Increment Date  :"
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
      Left            =   300
      TabIndex        =   15
      Top             =   2670
      Width           =   1755
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   0
      TabIndex        =   14
      Top             =   2550
      Width           =   5745
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   -30
      TabIndex        =   13
      Top             =   4980
      Width           =   5625
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Sub Department  :"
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
      Left            =   300
      TabIndex        =   12
      Top             =   3570
      Width           =   1755
   End
   Begin VB.Label lblDept 
      Alignment       =   1  'Right Justify
      Caption         =   "Department  :"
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
      Left            =   300
      TabIndex        =   11
      Top             =   3120
      Width           =   1755
   End
End
Attribute VB_Name = "frmrptIncrementNewtemp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub chkProposed_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub



Private Sub chkSummary_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbDepartment_Click()
    If Len(cmbDepartment.Text) = 0 Then Exit Sub
    Call SubDeptName(cmbSubDepartment, cmbDepartment)
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    If Len(txtIncrementDate.Text) = 0 Then
        MsgBox "Enter increment date ", vbInformation, App.Title
        txtIncrementDate.SetFocus
    Exit Sub
    End If
    
    
        

    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
        
        If Chkwtos.Value = 1 Then
        Mysql = "Exec prcAlterViewIncrementNewtemp " & CompanyID & ", '" & txtIncrementDate.Text & "', '" & cmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtFromDate.Text & "', '" & txtToDate.Text & "', 1," & Year(txtIncrementDate.Text) & ",1"
        ElseIf Chkstoj.Value = 1 Then
        Mysql = "Exec prcAlterViewIncrementNewtemp " & CompanyID & ", '" & txtIncrementDate.Text & "', '" & cmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtFromDate.Text & "', '" & txtToDate.Text & "', 1," & Year(txtIncrementDate.Text) & ",2"
        Else
        Mysql = "Exec prcAlterViewIncrementNewtemp " & CompanyID & ", '" & txtIncrementDate.Text & "', '" & cmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtFromDate.Text & "', '" & txtToDate.Text & "', 1," & Year(txtIncrementDate.Text) & ",0"
        End If
        
        MainComm.CommandText = Mysql
        MainComm.Execute
  
  
        '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
  
'    With CrystalReport1
        
'          If Chkwtos.Value = 1 Or Chkstoj.Value = 1 Then

    If Chksum.Value = 1 Then
    
Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew_Proposed_Summary_TEMP.rpt")

'                    .ReportFileName = ReportPath + "rptIncrementNew_Proposed_Summary_TEMP.rpt"
'                    .PrintFileName = ReportPath + "rptIncrementNew_Proposed_Summary_TEMP.rpt"


Else


Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew_ProposedTemp1.rpt")

'                    .ReportFileName = ReportPath + "rptIncrementNew_ProposedTemp1.rpt"
'                    .PrintFileName = ReportPath + "rptIncrementNew_ProposedTemp1.rpt"



End If




'          Else
'                    .ReportFileName = ReportPath + "rptIncrementNew_ProposedTemp.rpt"
'                    .PrintFileName = ReportPath + "rptIncrementNew_ProposedTemp.rpt"
'
'          End If
'
          
'            .WindowTitle = "Increment Information"

           Report.SQLQueryString = "Select * From ViewIncrementNew_Temp Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section, EmpCode"
        
'      Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'        .Destination = crptToWindow
'        .PrintReport
'    End With
End Sub

Private Sub cmdRefresh_Click()
    cmbDepartment.ListIndex = -1
    'cmbSubDepartment.ListIndex = -1
    cmbSubDepartment.Clear
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Increment Information [New]"
    
    optJRMgt.Enabled = boJRMgt
    Call DeptName(cmbDepartment)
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
    optJRMgt.Enabled = True
    Else
    optJRMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmrptIncrementNew = Nothing
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub txtFromDate_GotFocus()
    Call fncGotFocus(txtFromDate)
End Sub

Private Sub txtIncrementDate_GotFocus()
    Call fncGotFocus(txtIncrementDate)
End Sub

Private Sub txtIncrementDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtIncrementDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtIncrementDate_LostFocus()
    Call FormatDate(txtIncrementDate)
End Sub

Private Sub txtFromDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFromDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtFromDate_LostFocus()
    Call FormatDate(txtFromDate)
End Sub

Private Sub txtToDate_GotFocus()
    Call fncGotFocus(txtToDate)
End Sub

Private Sub txtToDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtToDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtToDate_LostFocus()
    Call FormatDate(txtToDate)
End Sub


