VERSION 5.00
Begin VB.Form frmEmpAttendAnalysisReport 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4380
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   5205
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4380
   ScaleWidth      =   5205
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1245
      Left            =   3360
      TabIndex        =   13
      Top             =   2250
      Width           =   1710
      Begin VB.CheckBox chkGraphByTime 
         Caption         =   "Graphical By Time"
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
         Height          =   420
         Left            =   105
         TabIndex        =   15
         Top             =   705
         Width           =   1290
      End
      Begin VB.CheckBox chkGraphByName 
         Caption         =   "Graphical By Month Name"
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
         Height          =   435
         Left            =   105
         TabIndex        =   14
         Top             =   240
         Width           =   1530
      End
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
      Height          =   375
      Left            =   2835
      TabIndex        =   8
      Top             =   3810
      Width           =   1080
   End
   Begin VB.CommandButton cmdPreview 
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
      Left            =   1680
      TabIndex        =   7
      Top             =   3810
      Width           =   1080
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
      Left            =   1500
      TabIndex        =   6
      Top             =   2370
      Width           =   1635
   End
   Begin VB.Frame FrameCategory 
      Caption         =   " Employee Category"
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
      Left            =   105
      TabIndex        =   10
      Tag             =   "W"
      Top             =   1200
      Width           =   4965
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
         Left            =   540
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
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
         Left            =   2685
         TabIndex        =   2
         Top             =   240
         Width           =   1035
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
         Left            =   3840
         TabIndex        =   3
         Top             =   240
         Width           =   1035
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
         Left            =   1770
         TabIndex        =   1
         Top             =   240
         Width           =   885
      End
   End
   Begin VB.Frame frmMonth 
      Height          =   465
      Left            =   90
      TabIndex        =   9
      Tag             =   "1"
      Top             =   1755
      Width           =   4980
      Begin VB.OptionButton optPrevious 
         Caption         =   "Previous Month"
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
         Left            =   2400
         TabIndex        =   5
         Top             =   150
         Width           =   1815
      End
      Begin VB.OptionButton optPresent 
         Caption         =   "Present Month"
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
         Left            =   540
         TabIndex        =   4
         Top             =   150
         Value           =   -1  'True
         Width           =   1695
      End
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   18
      Top             =   3600
      Width           =   5295
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Emp Attendance Analysis"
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
      Left            =   165
      TabIndex        =   17
      Top             =   240
      Width           =   3765
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   5295
   End
   Begin VB.Label Label2 
      Caption         =   "Date"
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
      Left            =   705
      TabIndex        =   12
      Top             =   2370
      Width           =   510
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      Caption         =   ":"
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
      Index           =   4
      Left            =   1260
      TabIndex        =   11
      Top             =   2370
      Width           =   255
   End
End
Attribute VB_Name = "frmEmpAttendAnalysisReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdPreview_Click()
Dim strMonth As String
Dim bytYear As Integer
Dim i, J As Integer
On Error GoTo ErrHandler
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
Screen.MousePointer = vbHourglass
MainConn.BeginTrans
    bytMonth = DatePart("m", txtDate.Text)
    bytYear = DatePart("YYYY", txtDate.Text)
    i = bytMonth
  
  If Len(txtDate.Text) = 0 Then
    MsgBox "Please Enter Date...", vbInformation, cnstMsgInfo
  End If
  
    
    If chkGraphByName.Value = 1 Or chkGraphByTime.Value = 1 Then
    For J = 1 To 3
        MainComm.CommandText = "Exec procgrtimeout " & CompanyID & "," & i & "," & bytYear & ",'" & FrameCategory.Tag & "' ;"
        MainComm.Execute
        i = i - 1
        Next J
    Else
        If frmMonth.Tag = 1 Then
            MainComm.CommandText = "Exec outsum " & frmMonth.Tag & "," & CompanyID & "," & bytMonth & "," & bytYear & ",'" & FrameCategory.Tag & "' ;"
            MainComm.Execute
        Else
            MainComm.CommandText = "Exec outsum " & frmMonth.Tag & "," & CompanyID & "," & bytMonth & "," & bytYear & ",'" & FrameCategory.Tag & "' ;"
            MainComm.Execute
        End If
    End If
MainConn.CommitTrans
With CrystalReport1
 If chkGraphByName.Value = 1 Then
     .ReportFileName = ReportPath & "OutTimeByGraphMonthWise.rpt"
     .PrintFileName = ReportPath & "OutTimeByGraphMonthWise.rpt"
    ElseIf chkGraphByTime.Value = 1 Then
     .ReportFileName = ReportPath & "OutTimeByGraphTimeWise.rpt"
     .PrintFileName = ReportPath & "OutTimeByGraphTimeWise.rpt"
     Else
     .ReportFileName = ReportPath & "Outtime_Update.rpt"
     .PrintFileName = ReportPath & "Outtime_Update.rpt"
    End If
    .PrintReport
End With
ErrHandler:
If Err.Number <> 0 Then
MsgBox Err.Description, vbCritical, cnstMsgErDB
MainConn.RollbackTrans
Screen.MousePointer = vbDefault
Exit Sub
End If
Screen.MousePointer = vbDefault
End Sub

Private Sub optGraphByTime_Click()

End Sub

Private Sub Form_Load()
 Call prcMakeCenter(Me)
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
    optJrMgt.Enabled = True
    Else
    optJrMgt.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSrMgt.Enabled = True
    Else
    optSrMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optPresent_Click()
    frmMonth.Tag = 1
End Sub

Private Sub optPrevious_Click()
    frmMonth.Tag = 0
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

Private Sub txtDate_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtdate_LostFocus()
    If Len(txtDate) = 0 Then Exit Sub
    txtDate.Text = FormatDate(txtDate)
End Sub
