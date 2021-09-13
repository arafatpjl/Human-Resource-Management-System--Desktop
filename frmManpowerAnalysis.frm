VERSION 5.00
Begin VB.Form frmManpowerAnalysis 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4035
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   4950
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4035
   ScaleWidth      =   4950
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtSingleDate 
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
      Left            =   1800
      TabIndex        =   0
      ToolTipText     =   "Type Date of Joining"
      Top             =   2280
      Width           =   1815
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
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
      Height          =   450
      Left            =   3105
      TabIndex        =   2
      Top             =   3270
      Width           =   1425
   End
   Begin VB.CommandButton cmdGenerate 
      BackColor       =   &H00C0C000&
      Caption         =   "Generate Data"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   1545
      TabIndex        =   1
      Top             =   3270
      Width           =   1425
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   465
      TabIndex        =   3
      Top             =   3270
      Width           =   975
   End
   Begin VB.Frame FrameDept 
      Caption         =   "Analysis Department"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   645
      Left            =   135
      TabIndex        =   4
      Tag             =   "FINISHING"
      Top             =   1260
      Width           =   4695
      Begin VB.OptionButton OptFinish 
         Caption         =   "Finishing"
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
         Left            =   1005
         TabIndex        =   6
         Tag             =   "FINISHING"
         Top             =   255
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton OptSewing 
         Caption         =   "Sewing"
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
         Left            =   2325
         TabIndex        =   5
         Top             =   255
         Width           =   975
      End
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   11
      Top             =   3120
      Width           =   5055
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Report: Daily Manpower Analysis"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   345
      Left            =   195
      TabIndex        =   10
      Top             =   240
      Width           =   4545
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   5055
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Date    :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404000&
      Height          =   195
      Left            =   975
      TabIndex        =   8
      Top             =   2325
      Width           =   630
   End
   Begin VB.Label Label1 
      BorderStyle     =   1  'Fixed Single
      Height          =   75
      Left            =   -45
      TabIndex        =   7
      Top             =   3000
      Width           =   5055
   End
End
Attribute VB_Name = "frmManpowerAnalysis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdGenerate_Click()
        If Len(txtSingleDate.Text) = 0 Then
            MsgBox "Enter Valid Date..", vbCritical
            txtSingleDate.SetFocus
        Exit Sub
        End If
        
        Set r = New ADODB.Recordset
        
        StrRecord = "SELECT * From Emp_Daily_Attendance Where (ComID=" & CompanyID & ") And (DailyDate='" & txtSingleDate.Text & "' );"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.RecordCount = 0 Then
            MsgBox "Daily Data Not Found....", vbInformation, cnstMsgInfo
            Exit Sub
        End If
        r.Close
        
        Set r = New ADODB.Recordset
        StrRecord = "SELECT DeptName FROM TempEmpGroupManpower  GROUP BY DeptName;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Another User busy with same Process", vbCritical, "Error"
        Screen.MousePointer = vbDefault
        Exit Sub
        End If
        r.Close
        
        
        
        On Error GoTo ErrorHandler
        Screen.MousePointer = vbHourglass

        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
        If MsgBox("Are you sure to Generate Information", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
            MainComm.CommandText = "SET NOCOUNT ON Exec PrcTempEmpManpower " & CompanyID & "," & FrameDept.Tag & ",'" & txtSingleDate.Text & "';"
            MainComm.Execute
            
            MainComm.CommandText = "Exec ProcEmpGroupManpower"
            MainComm.Execute
                    
            MainComm.CommandText = "SET NOCOUNT ON Exec TempSetEmpGroupManpower " & FrameDept.Tag & ";"
            MainComm.Execute
                    
            MainComm.CommandText = "SET NOCOUNT ON  Exec TempUpdateEmpGroupManpower " & FrameDept.Tag & ";"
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
MsgBox "Data Successfully Processed..", vbOKOnly, cnstMsgInfo
Set r = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdGenerate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


Private Sub cmdPrint_Click()
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500
        Set Rs_rpt = New ADODB.Recordset
'        MainConn.BeginTrans
'    With CrystalReport1

'-----Dim Appl As New CRAXDRT.Application
'-----Dim Report As New CRAXDRT.Report


   
'' MainComm.CommandText = "DELETE FROM TempEmpGroupManpower_2"
''            MainComm.Execute --off
        If FrameDept.Tag = "FINISHING" Then
        Set Report = Appl.OpenReport(ReportPath & "EmpManpowerForFinishing.rpt")
        
'            .ReportFileName = ReportPath & "EmpManpowerForFinishing.rpt"
'            .PrintFileName = ReportPath & "EmpManpowerForFinishing.rpt"
            StrRecord = "Select * from TempEmpGroupManpower Where Comid = " & CompanyID & " And  DeptName='" & FrameDept.Tag & "' Order By SubDeptName"
''            MainComm.CommandText = "Insert into TempEmpGroupManpower_2 " & StrRecord & " "
''            MainComm.Execute --off
        Rs_rpt.Open StrRecord, MainConn, 3, 3
            
'            .ReportTitle = "Manpower Information"
'            .Destination = crptToWindow
        ElseIf FrameDept.Tag = "SEWING" Then
        Set Report = Appl.OpenReport(ReportPath & "EmpManpowerForSewing.rpt")
'            .ReportFileName = ReportPath & "EmpManpowerForSewing.rpt"
'            .PrintFileName = ReportPath & "EmpManpowerForSewing.rpt"
            StrRecord = "Select * from TempEmpGroupManpower Where Comid = " & CompanyID & " And  DeptName='" & FrameDept.Tag & "'  Order By SubDeptName"
            Rs_rpt.Open StrRecord, MainConn, 3, 3
            
''            MainComm.CommandText = "Insert into TempEmpGroupManpower_2 " & StrRecord & " "
''            MainComm.Execute --off
'            .ReportTitle = "Manpower Information"
'            .Destination = crptToWindow
        End If
'        MainConn.CommitTrans
'            .PrintReport
'        End With
    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

        MainConn.BeginTrans
        
        MainComm.CommandText = "SET NOCOUNT ON Delete From TempEmpManpower"
        MainComm.Execute
        MainComm.CommandText = "SET NOCOUNT ON Delete From TempEmpGroupManpower"
        MainComm.Execute
        MainConn.CommitTrans
End Sub

Private Sub cmdPrint_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub Form_Load()
   
    Call prcMakeCenter(Me)
    MDIfrmMain.lblCaption.Caption = "Report - Manpower Analysis Information"
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
    ' Call prcConReport(CrystalReport1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmManpowerAnalysis = Nothing
End Sub

Private Sub OptFinish_Click()
FrameDept.Tag = "FINISHING"
End Sub

Private Sub OptSewing_Click()
FrameDept.Tag = "SEWING"
End Sub

Private Sub txtSingleDate_GotFocus()
    Call fncGotFocus(txtSingleDate)
End Sub

Private Sub txtSingleDate_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub txtSingleDate_LostFocus()
    Call FormatDate(txtSingleDate)
End Sub
