VERSION 5.00
Begin VB.Form frmrptAcknowBonusPayPkts 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5148
   ClientLeft      =   3276
   ClientTop       =   3003
   ClientWidth     =   5109
   ControlBox      =   0   'False
   Icon            =   "frmrptAcknowBonusPayPkts.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5148
   ScaleWidth      =   5109
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameCategory 
      Caption         =   " Employee Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   0
      TabIndex        =   13
      Tag             =   "W"
      Top             =   960
      Width           =   5055
      Begin VB.OptionButton optWorker 
         Caption         =   "Workers"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   540
         TabIndex        =   17
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   2790
         TabIndex        =   16
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   3930
         TabIndex        =   15
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   1770
         TabIndex        =   14
         Top             =   240
         Width           =   885
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2295
      Left            =   600
      TabIndex        =   5
      Top             =   1680
      Width           =   3975
      Begin VB.ComboBox cboMonth 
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
         Left            =   270
         Style           =   2  'Dropdown List
         TabIndex        =   9
         ToolTipText     =   "Select Name of Month"
         Top             =   420
         Width           =   3525
      End
      Begin VB.ComboBox cboDept 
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
         Left            =   270
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   1140
         Width           =   3525
      End
      Begin VB.ComboBox cboSubDept 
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
         Left            =   270
         Sorted          =   -1  'True
         TabIndex        =   7
         Top             =   1860
         Width           =   3525
      End
      Begin VB.CheckBox chkOnePkts 
         Caption         =   "Show all Sub Department in one pkts."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   270
         TabIndex        =   6
         Top             =   2340
         Width           =   3015
      End
      Begin VB.Label Label29 
         Caption         =   "Month :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   270
         TabIndex        =   12
         Top             =   150
         Width           =   825
      End
      Begin VB.Label lblDept 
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
         Left            =   270
         TabIndex        =   11
         Top             =   870
         Width           =   1215
      End
      Begin VB.Label Label1 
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
         Left            =   270
         TabIndex        =   10
         Top             =   1590
         Width           =   1575
      End
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Generate &Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2280
      TabIndex        =   0
      Top             =   4560
      Width           =   2085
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
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   4560
      Width           =   1335
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Acknow Bonus Pay Pkts"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   150
      TabIndex        =   4
      Top             =   240
      Width           =   3555
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   3
      Top             =   4200
      Width           =   5175
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   5175
   End
End
Attribute VB_Name = "frmrptAcknowBonusPayPkts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrorHandler
    If Len(cboMonth) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonth.SetFocus
    Exit Sub
    End If
'    If Len(cboDept) = 0 Then
'        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
'        cboDept.SetFocus
'    Exit Sub
'    End If
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
'    With CrystalReport1
  '     Report.FormulaFields(1).Text = ""
       Set Report = Appl.OpenReport(ReportPath & "\rptAcknowPayPackets.rpt")
'        .PrintFileName = ReportPath + "rptAcknowPayPackets.rpt"
'        .ReportFileName = ReportPath + "rptAcknowPayPackets.rpt"
        
        
       Set r = New ADODB.Recordset
        
        If Len(cboDept.Text) = 0 And Len(cboSubDept.Text) = 0 Then
            Mysql = "Select * from viewBonusAcknow Where comid = " & CompanyID & " and [Year] = " & PeriodYear & " and [Month] = '" & cboMonth.Text & "' AND WSTATUS = '" & FrameCategory.Tag & "' Order By Deptname, SubDeptName "
        ElseIf Len(cboDept.Text) <> 0 And Len(cboSubDept.Text) = 0 Then
            Mysql = "Select * from viewBonusAcknow Where comid = " & CompanyID & " and [Year] = " & PeriodYear & " and [Month] = '" & cboMonth.Text & "' and DeptName = '" & cboDept.Text & "' AND WSTATUS = '" & FrameCategory.Tag & "' Order By Deptname, SubDeptName "
        ElseIf Len(cboDept.Text) <> 0 And Len(cboSubDept.Text) <> 0 Then
            Mysql = "Select * from viewBonusAcknow Where comid = " & CompanyID & " and [Year] = " & PeriodYear & " and [Month] = '" & cboMonth.Text & "' and DeptName = '" & cboDept.Text & "' and SubDeptName = '" & cboSubDept.Text & "'AND WSTATUS = '" & FrameCategory.Tag & "'  Order By Deptname, SubDeptName "
        End If
       r.Open Mysql, MainConn, adOpenStatic
       
'        .Destination = crptToWindow
   Report.FormulaFields(12).Text = "" & chkOnePkts.Value & ""
'        Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    Report.Database.SetDataSource r
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

    
'        .PrintReport
        
'        Report.FormulaFields(1).Text = "''"
'   End With
Exit Sub
ErrorHandler:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Bonus Acknow. of Fund && Pay Pkts."
    
    Call DeptName(cboDept)
    Call prcMonthName(cboMonth)
    cboMonth.Text = UCase(Format(Date, "MMMM"))
    
'    Call prcConReport(CrystalReport1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmrptAcknowBonusPayPkts = Nothing
End Sub

Private Sub optJrMgt_Click()
FrameCategory.Tag = "J"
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
