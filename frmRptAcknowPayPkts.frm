VERSION 5.00
Begin VB.Form frmRptAcknowPayPkts 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5629
   ClientLeft      =   3276
   ClientTop       =   3003
   ClientWidth     =   5044
   ControlBox      =   0   'False
   Icon            =   "frmRptAcknowPayPkts.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5629
   ScaleWidth      =   5044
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
      Height          =   663
      Left            =   364
      TabIndex        =   13
      Tag             =   "W"
      Top             =   1053
      Width           =   4329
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
         Left            =   1248
         TabIndex        =   17
         Top             =   286
         Width           =   754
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
         Left            =   3250
         TabIndex        =   16
         Top             =   286
         Width           =   1014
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
         Left            =   2119
         TabIndex        =   15
         Top             =   286
         Width           =   988
      End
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
         Left            =   156
         TabIndex        =   14
         Top             =   286
         Value           =   -1  'True
         Width           =   988
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3016
      Left            =   360
      TabIndex        =   5
      Top             =   1612
      Width           =   4335
      Begin VB.CheckBox chkCash 
         Caption         =   "Show Cash Payment only."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   390
         TabIndex        =   18
         Top             =   2652
         Width           =   2210
      End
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
         Left            =   390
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
         Left            =   390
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
         Left            =   390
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
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   390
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
         Left            =   390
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
         Left            =   390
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
         Left            =   390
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
      Left            =   2366
      TabIndex        =   0
      Top             =   5005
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
      Left            =   793
      TabIndex        =   1
      Top             =   5005
      Width           =   1335
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   4
      Top             =   4680
      Width           =   5055
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Acknowledgement Pay Packets"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.27
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   403
      Left            =   312
      TabIndex        =   3
      Top             =   286
      Width           =   4238
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   5055
   End
End
Attribute VB_Name = "frmRptAcknowPayPkts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()

Dim strBankCash As String
    
    If Len(cboMonth) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonth.SetFocus
        Exit Sub
    End If
    If Len(cboDept) = 0 Then
        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
        Exit Sub
    End If
    
    If chkCash.Value = 1 Then
      strBankCash = " AND ((Salary_And_Wages.EmployeeCode) NOT IN (SELECT DISTINCT Empcode FROM Emp_Account WHERE (AccNo IS NOT NULL AND AccNo <> '' AND AccNo <> '=N/A=') AND LEFT(HeldUp,1) = 'N'))"
    ''ElseIf chkBankPay.Value = 1 Then
    ''  strBankCash = " AND ((Salary_And_Wages.EmployeeCode) IN (SELECT DISTINCT Empcode FROM Emp_Account WHERE (AccNo IS NOT NULL AND AccNo <> '' AND AccNo <> '=N/A=') AND LEFT(HeldUp,1) = 'N'))"
    Else
      strBankCash = ""
    End If
    
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
        MainComm.Execute
        If Len(cboSubDept) = 0 Then
            If chkOnePkts.Value = 1 Then
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Month],[Year],DeptName,TotalEmp,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,ComName)" _
                  & " SELECT Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.DeptName,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
                  & " Sum(Salary_And_Wages.OneT) AS Total1000,Sum(Salary_And_Wages.FiveH) AS Total500,Sum(Salary_And_Wages.OneH) AS Total100,Sum(Salary_And_Wages.Fifty) AS Total50,Sum(Salary_And_Wages.Twenty) AS Total20," _
                  & " Sum(Salary_And_Wages.Ten) AS TotalTen,Sum(Salary_And_Wages.Five) AS Total5,Sum(Salary_And_Wages.Two) AS Total2,Sum(Salary_And_Wages.One) AS Total1," _
                  & " Company_Information.Name FROM Salary_And_Wages INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID" _
                  & " Where (((Salary_And_Wages.WSTATUS)='" & FrameCategory.Tag & "') AND ((Salary_And_Wages.ComID) = " & CompanyID & ")" & strBankCash & ") GROUP BY Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.DeptName,Company_Information.Name" _
                  & " HAVING (((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "'));"
                  
                MainComm.Execute
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET SubDeptName='ALL';"
                MainComm.Execute
    
                MainComm.CommandText = " UPDATE A SET A.EMPWITHOUTSTAMP= (SELECT COUNT(Salary_And_Wages.STAMP)FROM Salary_And_Wages WHERE Salary_And_Wages.stamp =10 And Salary_And_Wages.MONTH='" & cboMonth.Text & "' AND Salary_And_Wages.YEAR='" & PeriodYear & "' AND DEPTNAME='" & cboDept.Text & "' AND Salary_And_Wages.COMID=" & CompanyID & " AND Salary_And_Wages.WSTATUS='" & FrameCategory.Tag & "')" _
                 & " FROM TEMP_SUMMARY A, Salary_And_Wages B WHERE A.MONTH=B.MONTH AND A.YEAR=B.YEAR AND A.DEPTNAME=B.DEPTNAME;"
                MainComm.Execute
            Else
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Month],[Year],DeptName,SubDeptName,TotalEmp,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,ComName)" _
                  & " SELECT Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
                  & " Sum(Salary_And_Wages.OneT) AS Total1000,Sum(Salary_And_Wages.FiveH) AS Total500,Sum(Salary_And_Wages.OneH) AS Total100,Sum(Salary_And_Wages.Fifty) AS Total50,Sum(Salary_And_Wages.Twenty) AS Total20," _
                  & " Sum(Salary_And_Wages.Ten) AS TotalTen,Sum(Salary_And_Wages.Five) AS Total5,Sum(Salary_And_Wages.Two) AS Total2,Sum(Salary_And_Wages.One) AS Total1,Company_Information.Name " _
                  & " FROM Salary_And_Wages INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID Where (((Salary_And_Wages.WSTATUS)='" & FrameCategory.Tag & "') AND ((Salary_And_Wages.ComID) = " & CompanyID & ")" & strBankCash & ")" _
                  & " GROUP BY Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name " _
                  & " HAVING (((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "'));"
                MainComm.Execute
                Set r = New ADODB.Recordset
                StrRecord = "Select DeptName,SubDeptName From Temp_summary Group By DeptName,SubDeptName"
                r.Open StrRecord, MainConn, adOpenStatic
                While Not r.EOF
                    MainComm.CommandText = " UPDATE A SET A.EMPWITHOUTSTAMP= (SELECT COUNT(Salary_And_Wages.STAMP)FROM Salary_And_Wages WHERE Salary_And_Wages.stamp =10 And Salary_And_Wages.MONTH='" & cboMonth.Text & "' AND Salary_And_Wages.YEAR=" & PeriodYear & " AND DEPTNAME='" & r.Fields(0) & "' AND SUBDEPTNAME='" & r.Fields(1) & "' AND Salary_And_Wages.COMID=" & CompanyID & " AND Salary_And_Wages.WSTATUS='" & FrameCategory.Tag & "')" _
                     & " FROM TEMP_SUMMARY A WHERE A.MONTH='" & cboMonth.Text & "' AND A.YEAR=" & PeriodYear & " AND A.DEPTNAME='" & r.Fields(0) & "' AND A.SUBDEPTNAME='" & r.Fields(1) & "';"
                    MainComm.Execute
                r.MoveNext
                Wend
                Set r = Nothing
            End If
        Else
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Month],[Year],DeptName,SubDeptName,TotalEmp,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,ComName)" _
                & " SELECT Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
                & " Sum(Salary_And_Wages.OneT) AS Total1000,Sum(Salary_And_Wages.FiveH) AS Total500,Sum(Salary_And_Wages.OneH) AS Total100,Sum(Salary_And_Wages.Fifty) AS Total50,Sum(Salary_And_Wages.Twenty) AS Total20," _
                & " Sum(Salary_And_Wages.Ten) AS TotalTen,Sum(Salary_And_Wages.Five) AS Total5,Sum(Salary_And_Wages.Two) AS Total2,Sum(Salary_And_Wages.One) AS Total1,Company_Information.Name " _
                & " FROM Salary_And_Wages INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID Where (((Salary_And_Wages.WSTATUS)='" & FrameCategory.Tag & "') AND ((Salary_And_Wages.ComID) = " & CompanyID & ")" & strBankCash & ")" _
                & " GROUP BY Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name HAVING (((Salary_And_Wages.Month)='" & cboMonth.Text & "')" _
                & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "'));"
            MainComm.Execute
          
            MainComm.CommandText = " UPDATE A SET A.EMPWITHOUTSTAMP= (SELECT COUNT(Salary_And_Wages.STAMP)FROM Salary_And_Wages WHERE Salary_And_Wages.stamp = 10 And Salary_And_Wages.MONTH='" & cboMonth.Text & "' AND Salary_And_Wages.YEAR= " & PeriodYear & " AND DEPTNAME='" & cboDept.Text & "' And SubDeptName='" & cboSubDept.Text & "' AND Salary_And_Wages.COMID=" & CompanyID & " AND Salary_And_Wages.WSTATUS='" & FrameCategory.Tag & "')" _
                & " FROM TEMP_SUMMARY A, Salary_And_Wages B WHERE A.MONTH=B.MONTH AND A.YEAR=B.YEAR AND A.DEPTNAME=B.DEPTNAME And A.SubDeptName=B.SubDeptName;"
            MainComm.Execute
        End If
        Set r = New ADODB.Recordset
        StrRecord = "SELECT DeptName FROM Temp_Summary;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.RecordCount = 0 Then
            MsgBox "Record not found", vbCritical, cnstMsgInfo
            MainConn.RollbackTrans
            Screen.MousePointer = vbDefault
        Exit Sub
        End If
        r.Close
    MainConn.CommitTrans
ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
        Exit Sub
    End If
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    Set Report = Appl.OpenReport(ReportPath & "\acknow pay pkts.rpt")
    
'    CrystalReport1.ReportFileName = ReportPath + "acknow pay pkts.rpt"
'    CrystalReport1.PrintReport
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

    Screen.MousePointer = vbDefault
    Set r = Nothing
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
    MainComm.Execute
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Acknow. of Fund && Pay Pkts."
  DeptName cboDept
  prcMonthName cboMonth
  cboMonth.Text = UCase(Format(Date, "MMMM"))
'  prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptAcknowPayPkts = Nothing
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
