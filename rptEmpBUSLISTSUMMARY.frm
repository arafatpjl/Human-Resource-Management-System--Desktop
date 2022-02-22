VERSION 5.00
Begin VB.Form rptEmpBUSLISTSUMMARY 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4830
   ClientLeft      =   3210
   ClientTop       =   2370
   ClientWidth     =   5805
   ControlBox      =   0   'False
   Icon            =   "rptEmpBUSLISTSUMMARY.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4830
   ScaleWidth      =   5805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1695
      Left            =   120
      TabIndex        =   15
      Top             =   2040
      Width           =   5535
      Begin VB.ComboBox cboMonth 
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
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   18
         ToolTipText     =   "Select Month"
         Top             =   1230
         Width           =   2775
      End
      Begin VB.ComboBox cmbEmpStatus 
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
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   17
         ToolTipText     =   "Select Employee Status"
         Top             =   360
         Width           =   2775
      End
      Begin VB.ComboBox cmbYear 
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
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   795
         Width           =   2775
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
         Left            =   360
         TabIndex        =   21
         Top             =   1230
         Width           =   1695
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
         Left            =   390
         TabIndex        =   20
         Top             =   360
         Width           =   1725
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
         Left            =   240
         TabIndex        =   19
         Top             =   795
         Width           =   1845
      End
   End
   Begin VB.Frame Frame1 
      Height          =   600
      Left            =   2310
      TabIndex        =   9
      Top             =   1290
      Width           =   3465
      Begin VB.CheckBox BUS1 
         Caption         =   "Wet Processing"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   1560
         TabIndex        =   11
         Top             =   240
         Width           =   1815
      End
      Begin VB.CheckBox ChkDesignation 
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
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   75
         TabIndex        =   10
         Top             =   240
         Width           =   2085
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
      Left            =   30
      TabIndex        =   6
      Top             =   1290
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
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   1125
         TabIndex        =   8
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
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   105
         TabIndex        =   7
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
      Left            =   3960
      TabIndex        =   5
      Top             =   4200
      Width           =   1695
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
      Left            =   1890
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   5310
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
      Left            =   330
      TabIndex        =   2
      Top             =   4170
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
      Left            =   1890
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   4920
      Width           =   2775
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   14
      Top             =   3840
      Width           =   5895
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Bus Summary"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   60
      TabIndex        =   13
      Top             =   240
      Width           =   2295
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   5895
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
      Left            =   120
      TabIndex        =   4
      Top             =   5370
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
      Left            =   120
      TabIndex        =   3
      Top             =   4950
      Width           =   1695
   End
End
Attribute VB_Name = "rptEmpBUSLISTSUMMARY"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


Private Sub cmbDepartment_Click()
  If Len(cmbDepartment) = 0 Then Exit Sub
  SubDeptName cmbSubDepartment, cmbDepartment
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

'    If Len(cmbEmpStatus.Text) = 0 Then
'        MsgBox "You should provide Employee Status.", vbCritical, App.Title
'        cmbEmpStatus.SetFocus
'    Exit Sub
'    End If
    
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

    MainComm.CommandText = "Set Nocount On Insert Into TempBuyerleave1(EmpStatus,SL,name,address,[Year],Dept,Subdept) Values('" & cmbEmpStatus.Tag & "'," & CompanyID & ", '" & cboMonth.Text & "', '" & StrComName & "','" & cmbYear.Text & "','" & cmbDepartment.Text & "','" & cmbSubDepartment.Text & "');"
    MainComm.Execute
    MainConn.CommitTrans
    

    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
' With CrystalReport1

'    If OptPresent.Value = True And ChkSummary.Value = 1 And ChkBusLine.Value = 1 Then
        
        ' If cmbDepartment.Text = "" And cmbsubDepartment = "" Then
         
   If optPresent.Value = True Then
             
             
             If ChkDesignation.Value = 1 Then
         
                                 MainComm.CommandText = "Exec procbus  8 "
                                 MainComm.Execute
                            
                        If BUS1.Value = 0 Then
                            Set Report = Appl.OpenReport(ReportPath & "\DesignationWiseBusAvailerList.rpt")
                            
             
'                                .ReportFileName = ReportPath & "DesignationWiseBusAvailerList.rpt"
'                                .PrintFileName = ReportPath & "DesignationWiseBusAvailerList.rpt"
'                                .ReportTitle = "Designation Wise Bus Availer List"
'                                .Destination = crptToWindow
                         Else
                         Set Report = Appl.OpenReport(ReportPath & "\DesignationWisebusAvailerListWiseBusLine.rpt")
                         
'                               .ReportFileName = ReportPath & "DesignationWisebusAvailerListWiseBusLine.rpt"
'                               .PrintFileName = ReportPath & "DesignationWisebusAvailerListWiseBusLine.rpt"
'                               .ReportTitle = "Designation Wise bus Availer List Wise BusLine"
'                               .Destination = crptToWindow
                        
             
                         End If
             
             
             
             
             
             Else
            
                                MainComm.CommandText = "Exec procbus  88 "
                                MainComm.Execute
                                           
                   Set Report = Appl.OpenReport(ReportPath & "\LineWiseBusAvailerReport.rpt")
                   
'                               .ReportFileName = ReportPath & "LineWiseBusAvailerReport.rpt"
'                               .PrintFileName = ReportPath & "LineWiseBusAvailerReport.rpt"
'                               .ReportTitle = "Line Wise Bus Availer Report."
'                               .Destination = crptToWindow
                        
                   
                   
                   
             End If
    
    
    
 ElseIf OptMonthly.Value = True Then
         
         
         
         
         
            If ChkDesignation.Value = 1 Then
             
                                  MainComm.CommandText = "Exec procbus  7 "
                                  MainComm.Execute
                            
                         If BUS1.Value = 0 Then
                Set Report = Appl.OpenReport(ReportPath & "\DesignationWiseBusAvailerList.rpt")
'                                .ReportFileName = ReportPath & "DesignationWiseBusAvailerList.rpt"
'                                .PrintFileName = ReportPath & "DesignationWiseBusAvailerList.rpt"
'                                .ReportTitle = "Designation Wise Bus Availer List"
'                                .Destination = crptToWindow
                         Else
                         Set Report = Appl.OpenReport(ReportPath & "\DesignationWisebusAvailerListWiseBusLine.rpt")
                         
'                               .ReportFileName = ReportPath & "DesignationWisebusAvailerListWiseBusLine.rpt"
'                               .PrintFileName = ReportPath & "DesignationWisebusAvailerListWiseBusLine.rpt"
'                               .ReportTitle = "Designation Wise bus Availer List Wise BusLine"
'                               .Destination = crptToWindow
                        
             
                         End If
             
    
             Else
              
                                MainComm.CommandText = "Exec procbus  77 "
                                MainComm.Execute
                                
            Set Report = Appl.OpenReport(ReportPath & "\LineWiseBusAvailerReport.rpt")
            
'                               .ReportFileName = ReportPath & "LineWiseBusAvailerReport.rpt"
'                               .PrintFileName = ReportPath & "LineWiseBusAvailerReport.rpt"
'                               .ReportTitle = "Line Wise Bus Availer Report."
'                               .Destination = crptToWindow
                        
            
            End If
         
         
         
         
         
         
         
     End If
         
'
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
'  .PrintReport
' End With
 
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
    MDIfrmMain.lblCaption.Caption = "Report - Employee List [Bus Summary]"
    'Call DeptName(cmbDepartment)
    Call prcMonthName(cboMonth)
    Call prcYearName(cmbYear)
    Call prcEmpStatusID(cmbEmpStatus)
'    ' Call prcConReport(CrystalReport1)
    
    DeptName cmbDepartment
End Sub

Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set rptEmpBUSLISTSUMMARY = Nothing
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
