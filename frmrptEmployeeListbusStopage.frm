VERSION 5.00
Begin VB.Form frmrptEmployeeListbusStopage 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5535
   ClientLeft      =   3210
   ClientTop       =   2370
   ClientWidth     =   4935
   ControlBox      =   0   'False
   Icon            =   "frmrptEmployeeListbusStopage.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5535
   ScaleWidth      =   4935
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox ChkAllSumm 
      Caption         =   "Bus Availer Summary"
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
      Height          =   375
      Left            =   240
      TabIndex        =   26
      Top             =   2160
      Width           =   2175
   End
   Begin VB.Frame Frame2 
      Height          =   495
      Left            =   120
      TabIndex        =   22
      Top             =   1680
      Width           =   4665
      Begin VB.OptionButton OptDepartment 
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
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   3120
         TabIndex        =   25
         Top             =   120
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.OptionButton Optbusline 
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
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   1800
         TabIndex        =   24
         Top             =   120
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CheckBox ChkBusstop 
         Caption         =   "Bus Stop"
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
         Left            =   120
         TabIndex        =   23
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Height          =   600
      Left            =   2400
      TabIndex        =   16
      Top             =   1080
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
         ForeColor       =   &H00800080&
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
         ForeColor       =   &H00800080&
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
      Left            =   120
      TabIndex        =   13
      Top             =   1080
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
         ForeColor       =   &H00800080&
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
      Left            =   2850
      TabIndex        =   12
      Top             =   4980
      Width           =   1695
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
      Left            =   2010
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   3030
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
      Left            =   2010
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   8
      ToolTipText     =   "Select Employee Status"
      Top             =   2595
      Width           =   2775
   End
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
      Left            =   2010
      Style           =   2  'Dropdown List
      TabIndex        =   6
      ToolTipText     =   "Select Month"
      Top             =   3465
      Width           =   2775
   End
   Begin VB.ComboBox cmbsubDepartment 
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
      Left            =   2010
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   4230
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
      Top             =   4980
      Width           =   1095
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
      Left            =   2010
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   3840
      Width           =   2775
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   735
      Left            =   0
      TabIndex        =   21
      Top             =   4800
      Width           =   4935
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Bus Stopage"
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
      Left            =   240
      TabIndex        =   20
      Top             =   240
      Width           =   1815
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   19
      Top             =   0
      Width           =   4935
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
      Left            =   210
      TabIndex        =   11
      Top             =   3030
      Width           =   1725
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
      Top             =   2595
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
      Top             =   3465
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
      Top             =   4650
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
      Top             =   4290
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
      Top             =   3870
      Width           =   1695
   End
End
Attribute VB_Name = "frmrptEmployeeListbusStopage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub ChkBusstop_Click()
If ChkBusstop.Value = 1 Then
Optbusline.Visible = True
OptDepartment.Visible = True
Else
Optbusline.Visible = False
OptDepartment.Visible = False

End If
End Sub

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
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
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
    
    
' With CrystalReport1
 
    If OptPresent.Value = True And ChkSummary.Value = 1 And ChkBusLine.Value = 1 Then
        
         If cmbDepartment.Text = "" And cmbsubDepartment = "" Then
         MainComm.CommandText = "Exec procbus  4 "
         MainComm.Execute
         ElseIf cmbDepartment.Text = "" And cmbsubDepartment <> "" Then
         MainComm.CommandText = "Exec procbus  44 "
         MainComm.Execute
         
         ElseIf cmbDepartment.Text <> "" And cmbsubDepartment <> "" Then
         
         MainComm.CommandText = "Exec procbus  444 "
         MainComm.Execute
         End If
                  
        Set Report = Appl.OpenReport(ReportPath & "PresentBusAvailerSumBusLine.rpt")
'        .ReportFileName = ReportPath & "PresentBusAvailerSumBusLine.rpt"
'        .PrintFileName = ReportPath & "PresentBusAvailerSumBusLine.rpt"
        Report.ReportTitle = "Present Bus Availer Summary According To Bus Line."
        
'        .Destination = crptToWindow
    ElseIf OptPresent.Value = True And ChkBusLine.Value = 1 Then
         
        If cmbDepartment.Text = "" And cmbsubDepartment = "" Then
         MainComm.CommandText = "Exec procbus  6"
         MainComm.Execute
         ElseIf cmbDepartment.Text = "" And cmbsubDepartment <> "" Then
         MainComm.CommandText = "Exec procbus  66 "
         MainComm.Execute
         
         ElseIf cmbDepartment.Text <> "" And cmbsubDepartment <> "" Then
         
         MainComm.CommandText = "Exec procbus  666 "
         MainComm.Execute
         End If
                 
'         MainComm.CommandText = "Exec procbus  6 "
'         MainComm.Execute
        If ChkBusstop.Value = 1 And Optbusline.Value = True Then
        
        Set Report = Appl.OpenReport(ReportPath & "\PresentBusAvailerBusLine_BusStop.rpt")
'        .ReportFileName = ReportPath & "PresentBusAvailerBusLine_BusStop.rpt"
'        .PrintFileName = ReportPath & "PresentBusAvailerBusLine_BusStop.rpt"
        Report.ReportTitle = "Present Bus Availer According To Bus Bus Stop."
'        .Destination = crptToWindow
        ElseIf ChkBusstop.Value = 1 And OptDepartment.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "\PresentBusAvailerBusLine_Dept.rpt")
'        .ReportFileName = ReportPath & "PresentBusAvailerBusLine_Dept.rpt"
'        .PrintFileName = ReportPath & "PresentBusAvailerBusLine_Dept.rpt"
        Report.ReportTitle = "Present Bus Availer According To Department."
'        .Destination = crptToWindow
        Else
        Set Report = Appl.OpenReport(ReportPath & "PresentBusAvailerBusLine.rpt")
'        .ReportFileName = ReportPath & "PresentBusAvailerBusLine.rpt"
'        .PrintFileName = ReportPath & "PresentBusAvailerBusLine.rpt"
        Report.ReportTitle = "Present Bus Availer According To Bus Line."
'        .Destination = crptToWindow
        End If
        
    ElseIf OptPresent.Value = True And ChkSummary.Value = 1 Then
    
         If cmbDepartment.Text = "" And cmbsubDepartment = "" Then
         MainComm.CommandText = "Exec procbus  3 "
         MainComm.Execute
         ElseIf cmbDepartment.Text = "" And cmbsubDepartment <> "" Then
         MainComm.CommandText = "Exec procbus  333 "
         MainComm.Execute
         
         ElseIf cmbDepartment.Text <> "" And cmbsubDepartment <> "" Then
         
         MainComm.CommandText = "Exec procbus  333 "
         MainComm.Execute
         End If
         
    
    
'         MainComm.CommandText = "Exec procbus  3 "
'         MainComm.Execute
    Set Report = Appl.OpenReport(ReportPath & "PresentBusAvailerSum.rpt")
'        .ReportFileName = ReportPath & "PresentBusAvailerSum.rpt"
'        .PrintFileName = ReportPath & "PresentBusAvailerSum.rpt"
        Report.ReportTitle = "Present Bus Availer Summary."
'        .Destination = crptToWindow
    
    ElseIf OptMonthly.Value = True And ChkSummary.Value = 1 Then
         
         
         If cmbDepartment.Text = "" And cmbsubDepartment = "" Then
         MainComm.CommandText = "Exec procbus  1 "
         MainComm.Execute
         ElseIf cmbDepartment.Text = "" And cmbsubDepartment <> "" Then
         MainComm.CommandText = "Exec procbus  11 "
         MainComm.Execute
         
         ElseIf cmbDepartment.Text <> "" And cmbsubDepartment <> "" Then
         
         MainComm.CommandText = "Exec procbus  111 "
         MainComm.Execute
         End If
         
'         MainComm.CommandText = "Exec procbus  1"
'         MainComm.Execute
         Set Report = Appl.OpenReport(ReportPath & "MonthlyBusAvailerSum.rpt")
'        .ReportFileName = ReportPath & "MonthlyBusAvailerSum.rpt"
'        .PrintFileName = ReportPath & "MonthlyBusAvailerSum.rpt"
        Report.ReportTitle = "Monthly Bus Availer Summary."
'        .Destination = crptToWindow
 
 
     ElseIf OptMonthly.Value = True And ChkAllSumm.Value = 1 Then
         
         If cmbDepartment.Text = "" And cmbsubDepartment = "" Then
         MainComm.CommandText = "Exec procbus  9"
         MainComm.Execute
         ElseIf cmbDepartment.Text <> "" And cmbsubDepartment = "" Then
         MainComm.CommandText = "Exec procbus  99 "
         MainComm.Execute
         
         ElseIf cmbDepartment.Text <> "" And cmbsubDepartment <> "" Then
         
         MainComm.CommandText = "Exec procbus  999 "
         MainComm.Execute

         End If

        Set Report = Appl.OpenReport(ReportPath & "PRESENT BUS AVAILER MONTHLY.rpt")
 
 
    ElseIf OptPresent.Value = True Then
'         MainComm.CommandText = "Exec procbus  5"
'         MainComm.Execute
'

         If cmbDepartment.Text = "" And cmbsubDepartment = "" Then
         MainComm.CommandText = "Exec procbus  5 "
         MainComm.Execute
         ElseIf cmbDepartment.Text = "" And cmbsubDepartment <> "" Then
         MainComm.CommandText = "Exec procbus  55 "
         MainComm.Execute
         
         ElseIf cmbDepartment.Text <> "" And cmbsubDepartment <> "" Then
         
         MainComm.CommandText = "Exec procbus  555"
         MainComm.Execute
         End If
         
Set Report = Appl.OpenReport(ReportPath & "PresentBusAvailer.rpt")
'        .ReportFileName = ReportPath & "PresentBusAvailer.rpt"
'        .PrintFileName = ReportPath & "PresentBusAvailer.rpt"
        Report.ReportTitle = "Present Bus Availer."
'        .Destination = crptToWindow
   
    ElseIf OptMonthly.Value = True Then
         
         If cmbDepartment.Text = "" And cmbsubDepartment = "" Then
         MainComm.CommandText = "Exec procbus  2"
         MainComm.Execute
         ElseIf cmbDepartment.Text = "" And cmbsubDepartment <> "" Then
         MainComm.CommandText = "Exec procbus  22 "
         MainComm.Execute
         
         ElseIf cmbDepartment.Text <> "" And cmbsubDepartment <> "" Then
         
         MainComm.CommandText = "Exec procbus  222 "
         MainComm.Execute
'
'        ElseIf cmbDepartment.Text <> "" And cmbsubDepartment <> "" And ChkAllSumm.Value = 1 Then
'
'         MainComm.CommandText = "Exec procbus  2222 "
'         MainComm.Execute
         
         
         End If
         
'         MainComm.CommandText = "Exec procbus  2"
'         MainComm.Execute
        Set Report = Appl.OpenReport(ReportPath & "MonthBusAvailer.rpt")
'        .ReportFileName = ReportPath & "MonthBusAvailer.rpt"
'        .PrintFileName = ReportPath & "MonthBusAvailer.rpt"
'        Report.ReportTitle = "Monthly Bus Availer."
'        .Destination = crptToWindow


    ElseIf ChkAllSumm.Value = 1 Then
        MainComm.CommandTimeout = 500
        MainConn.BeginTrans
        
        MainComm.CommandText = "Set Nocount On Delete From TemprptBus;"
        MainComm.Execute
    
            If cmbDepartment.Text = "" And cmbsubDepartment = "" Then
            MainComm.CommandText = "Set Nocount On Insert Into TemprptBus(Comid, Empstatus, Busline, Busstop, Total)SELECT     ComID, WStatus, BusLine, BusStop, COUNT(*) AS TOTAL_PERSON" _
                                  & " From Employee_Information" _
                                  & " WHERE     (MLeft = 0) AND (BusAvail = 'Y') AND WSTATUS='" & cmbEmpStatus.Tag & "'" _
                                  & " GROUP BY ComID, WStatus, BusLine, BusStop" _
                                  & " ORDER BY ComID, WStatus, BusLine, BusStop"
            MainComm.Execute
            ElseIf cmbDepartment.Text <> "" And cmbsubDepartment = "" Then
            MainComm.CommandText = "Set Nocount On Insert Into TemprptBus(Comid, Empstatus, DEPARTMENT, Busline, Busstop, Total)SELECT     ComID, WStatus, DEPARTMENT, BusLine, BusStop, COUNT(*) AS TOTAL_PERSON" _
                                  & " From Employee_Information" _
                                  & " WHERE     (MLeft = 0) AND (BusAvail = 'Y')AND DEPARTMENT='" & cmbDepartment.Text & "' AND WSTATUS='" & cmbEmpStatus.Tag & "'" _
                                  & " GROUP BY ComID, WStatus, DEPARTMENT, BusLine, BusStop" _
                                  & " ORDER BY ComID, WStatus, DEPARTMENT, BusLine, BusStop"
            MainComm.Execute
            ElseIf cmbDepartment.Text <> "" And cmbsubDepartment <> "" Then
            MainComm.CommandText = "Set Nocount On Insert Into TemprptBus(Comid, Empstatus, Department, [Section], Busline, Busstop, Total)SELECT     ComID, WStatus, Department, [Section], BusLine, BusStop, COUNT(*) AS TOTAL_PERSON" _
                                  & " From Employee_Information" _
                                  & " WHERE     (MLeft = 0) AND (BusAvail = 'Y') AND DEPARTMENT='" & cmbDepartment.Text & "'AND SECTION='" & cmbsubDepartment.Text & "' AND WSTATUS='" & cmbEmpStatus.Tag & "'" _
                                  & " GROUP BY ComID, WStatus, Department, [Section], BusLine, BusStop" _
                                  & " ORDER BY ComID, WStatus, Department, [Section], BusLine, BusStop"
            MainComm.Execute
            End If
        MainConn.CommitTrans
        Set Report = Appl.OpenReport(ReportPath & "PRESENT BUS AVAILER.rpt")

    End If
    
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'   .PrintReport
   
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
    MDIfrmMain.lblCaption.Caption = "Report - Employee List [Bus Stopage]"
    'Call DeptName(cmbDepartment)
    Call prcMonthName(cboMonth)
    Call prcYearName(cmbYear)
    Call prcEmpStatusID(cmbEmpStatus)
    ' Call prcConReport(CrystalReport1)
    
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
