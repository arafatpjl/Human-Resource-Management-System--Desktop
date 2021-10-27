VERSION 5.00
Begin VB.Form frmrptBloodGroup 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3965
   ClientLeft      =   39
   ClientTop       =   -65
   ClientWidth     =   4563
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.15
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmrptBloodGroup.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3965
   ScaleWidth      =   4563
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdPreview 
      Caption         =   "&Preview"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   377
      Left            =   3090
      TabIndex        =   5
      Top             =   3432
      Width           =   1155
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   377
      Left            =   1755
      TabIndex        =   6
      Top             =   3432
      Width           =   1155
   End
   Begin VB.ComboBox cmbBloodGroup 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   286
      Left            =   750
      TabIndex        =   4
      Top             =   2470
      Width           =   3135
   End
   Begin VB.Frame FrameCategory 
      Caption         =   ":: Employee Category ::"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   360
      TabIndex        =   7
      Tag             =   "W"
      Top             =   1040
      Width           =   3945
      Begin VB.OptionButton optSRMgt 
         Caption         =   "SR. MGT."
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
         Left            =   1980
         TabIndex        =   3
         Top             =   570
         Width           =   1185
      End
      Begin VB.OptionButton optJRMgt 
         Caption         =   "JR. MGT."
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
         Left            =   390
         TabIndex        =   2
         Top             =   570
         Width           =   1185
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "STAFF"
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
         Left            =   1980
         TabIndex        =   1
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "WORKER"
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
         Left            =   390
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1155
      End
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   715
      Left            =   0
      TabIndex        =   11
      Top             =   3263
      Width           =   4576
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Blood Group wise"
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
      Height          =   351
      Left            =   299
      TabIndex        =   10
      Top             =   208
      Width           =   2613
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   793
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   4576
   End
   Begin VB.Label Label1 
      Caption         =   "Blood Group  :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   221
      Left            =   780
      TabIndex        =   8
      Top             =   2210
      Width           =   1547
   End
End
Attribute VB_Name = "frmrptBloodGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmbBloodGroup_Click()
    cmbBloodGroup.Tag = ""
    
    Select Case cmbBloodGroup.Text
        Case "A Positive"
            cmbBloodGroup.Tag = "A +VE"
        Case "A Negative"
            cmbBloodGroup.Tag = "A -VE"
        Case "B Positive"
            cmbBloodGroup.Tag = "B +VE"
        Case "B Negative"
            cmbBloodGroup.Tag = "B -VE"
        Case "AB Positive"
            cmbBloodGroup.Tag = "AB +VE"
        Case "AB Negative"
            cmbBloodGroup.Tag = "AB -VE"
        Case "O Positive"
            cmbBloodGroup.Tag = "O +VE"
        Case "O Negative"
            cmbBloodGroup.Tag = "O -VE"
        Case "Unknown"
            cmbBloodGroup.Tag = "UNKNOWN"
    End Select
End Sub

Private Sub cmbBloodGroup_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPreview_Click()

On Error GoTo x
    If Len(cmbBloodGroup.Text) = 0 Then
      MsgBox "Please provide blood group.", vbCritical, App.Title
      cmbBloodGroup.SetFocus
      Exit Sub
    End If
    
'    With CrystalReport1
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
        
 Set Report = Appl.OpenReport(ReportPath & "\rptBloodGroup.rpt")
'        .ReportFileName = ReportPath & "rptBloodGroup.rpt"
'        .PrintFileName = ReportPath & "rptBloodGroup.rpt"
    Report.FormulaFields(1).Text = ""
        If optWorker.Value = True Then
            Report.FormulaFields(1).Text = "'WORKER'"
        ElseIf optStaff.Value = True Then
            Report.FormulaFields(1).Text = "'STAFF'"
        ElseIf optJRMgt.Value = True Then
            Report.FormulaFields(1).Text = "'JUNIOR MANAGEMENT'"
        ElseIf optSRMgt.Value = True Then
            Report.FormulaFields(1).Text = "'SENIOR MANAGEMENT'"
        End If
        
        Mysql = " Select * from viewBloodGroup where BloodGroup = '" & Trim(cmbBloodGroup.Tag) & "' and Comid = " & CompanyID & " and WStatus = '" & FrameCategory.Tag & "' and mleave = 0 and mleft = 0 Order By Department, Section, EmployeeCode"
'        Report.SQLQueryString = Mysql
        
        Set rs = New ADODB.Recordset
        rs.Open Mysql, MainConn, adOpenStatic
    Report.Database.SetDataSource rs
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1


        
'        .Destination = crptToWindow
'        .PrintReport
        Report.FormulaFields(1).Text = ""
'    End With

Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
    Move (Screen.width - width) / 2, (Screen.Height - Height) / 2
    
'    Call prcConReport(CrystalReport1)
    
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    Call prcADDBloodGroup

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
    If r![SRmgt] = 1 Then
    optSRMgt.Enabled = True
    Else
    optSRMgt.Enabled = False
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

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
End Sub

Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Public Sub prcADDBloodGroup()
    Dim tmprst As New Recordset
    Mysql = "Select * from New_Blood_Group where Comid=" & CompanyID & ""
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmbBloodGroup.Clear
    If tmprst.BOF = False And tmprst.EOF = False Then
        Do While Not tmprst.EOF
            Select Case tmprst("BloodGroup")
                Case "A +VE"
                    cmbBloodGroup.AddItem "A Positive"
                Case "A -VE"
                    cmbBloodGroup.AddItem "A Negative"
                Case "B +VE"
                    cmbBloodGroup.AddItem "B Positive"
                Case "B -VE"
                    cmbBloodGroup.AddItem "B Negative"
                Case "AB +VE"
                    cmbBloodGroup.AddItem "AB Positive"
                Case "AB -VE"
                    cmbBloodGroup.AddItem "AB Negative"
                Case "O +VE"
                    cmbBloodGroup.AddItem "O Positive"
                Case "O -VE"
                    cmbBloodGroup.AddItem "O Negative"
                Case "UNKNOWN"
                    cmbBloodGroup.AddItem "Unknown"
            End Select
        tmprst.MoveNext
        Loop
    End If

    Set tmprst = Nothing
End Sub
