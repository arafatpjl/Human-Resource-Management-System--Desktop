VERSION 5.00
Begin VB.Form frmRptAcknowPayPktsC 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5730
   ClientLeft      =   3270
   ClientTop       =   3000
   ClientWidth     =   5115
   ControlBox      =   0   'False
   Icon            =   "frmRptAcknowPayPktsC.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5730
   ScaleWidth      =   5115
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Left            =   0
      TabIndex        =   13
      Tag             =   "W"
      Top             =   1080
      Width           =   5055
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
         TabIndex        =   17
         Top             =   240
         Width           =   885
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
         Left            =   3930
         TabIndex        =   16
         Top             =   240
         Width           =   1035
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
         Left            =   2790
         TabIndex        =   15
         Top             =   240
         Width           =   1035
      End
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
         TabIndex        =   14
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2775
      Left            =   480
      TabIndex        =   5
      Top             =   1800
      Width           =   4215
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
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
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
            Size            =   8.25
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
            Size            =   8.25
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
            Size            =   8.25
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2070
      TabIndex        =   0
      Top             =   4920
      Width           =   2205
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
      Height          =   375
      Left            =   180
      TabIndex        =   1
      Top             =   4920
      Width           =   1695
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "Acknow Pay Pkts (C)"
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
      Left            =   840
      TabIndex        =   4
      Top             =   240
      Width           =   3375
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   3
      Top             =   4680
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
Attribute VB_Name = "frmRptAcknowPayPktsC"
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

On Error GoTo ErrorHandler
'Screen.MousePointer = vbHourglass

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
              & " SELECT Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.DeptName,Count(Salary_And_WagesN.EmployeeCode) AS TotalEmp," _
              & " Sum(Salary_And_WagesN.OneT) AS Total1000,Sum(Salary_And_WagesN.FiveH) AS Total500,Sum(Salary_And_WagesN.OneH) AS Total100,Sum(Salary_And_WagesN.Fifty) AS Total50,Sum(Salary_And_WagesN.Twenty) AS Total20," _
              & " Sum(Salary_And_WagesN.Ten) AS TotalTen,Sum(Salary_And_WagesN.Five) AS Total5,Sum(Salary_And_WagesN.Two) AS Total2,Sum(Salary_And_WagesN.One) AS Total1," _
              & " Company_Information.Name FROM Salary_And_WagesN INNER JOIN Company_Information ON Salary_And_WagesN.ComID = Company_Information.ID" _
              & " Where ((Salary_And_WagesN.WSTATUS) = '" & FrameCategory.Tag & "') AND (((Salary_And_WagesN.ComID) = " & CompanyID & ")) GROUP BY Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.DeptName,Company_Information.Name" _
              & " HAVING (((Salary_And_WagesN.Month)='" & cboMonth.Text & "') AND ((Salary_And_WagesN.Year)='" & PeriodYear & "') AND ((Salary_And_WagesN.DeptName)='" & cboDept.Text & "'));"
        MainComm.Execute
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET SubDeptName='ALL';"
        MainComm.Execute
        
        MainComm.CommandText = " UPDATE A SET A.EMPWITHOUTSTAMP= (SELECT COUNT(Salary_And_WagesN.STAMP)FROM Salary_And_WagesN WHERE Salary_And_WagesN.stamp =10 And Salary_And_WagesN.MONTH='" & cboMonth.Text & "' AND Salary_And_WagesN.YEAR='" & PeriodYear & "' AND DEPTNAME='" & cboDept.Text & "' AND Salary_And_WagesN.COMID=" & CompanyID & ")" _
            & " FROM TEMP_SUMMARY A, Salary_And_WagesN B WHERE A.MONTH=B.MONTH AND A.YEAR=B.YEAR AND A.DEPTNAME=B.DEPTNAME;"
        MainComm.Execute
        
      Else
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Month],[Year],DeptName,SubDeptName,TotalEmp,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,ComName)" _
              & " SELECT Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Count(Salary_And_WagesN.EmployeeCode) AS TotalEmp," _
              & " Sum(Salary_And_WagesN.OneT) AS Total1000,Sum(Salary_And_WagesN.FiveH) AS Total500,Sum(Salary_And_WagesN.OneH) AS Total100,Sum(Salary_And_WagesN.Fifty) AS Total50,Sum(Salary_And_WagesN.Twenty) AS Total20," _
              & " Sum(Salary_And_WagesN.Ten) AS TotalTen,Sum(Salary_And_WagesN.Five) AS Total5,Sum(Salary_And_WagesN.Two) AS Total2,Sum(Salary_And_WagesN.One) AS Total1,Company_Information.Name" _
              & " FROM Salary_And_WagesN INNER JOIN Company_Information ON Salary_And_WagesN.ComID = Company_Information.ID Where ((Salary_And_WagesN.WSTATUS) = '" & FrameCategory.Tag & "') AND(((Salary_And_WagesN.ComID) = " & CompanyID & "))" _
              & " GROUP BY Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name" _
              & " HAVING (((Salary_And_WagesN.Month)='" & cboMonth.Text & "') AND ((Salary_And_WagesN.Year)='" & PeriodYear & "') AND ((Salary_And_WagesN.DeptName)='" & cboDept.Text & "'));"
        MainComm.Execute
        
        MainComm.CommandText = " UPDATE A SET A.EMPWITHOUTSTAMP= (SELECT COUNT(Salary_And_WagesN.STAMP)FROM Salary_And_WagesN WHERE Salary_And_WagesN.stamp =10 And Salary_And_WagesN.MONTH='" & cboMonth.Text & "' AND Salary_And_WagesN.YEAR='" & PeriodYear & "' AND DEPTNAME='" & cboDept.Text & "' AND Salary_And_WagesN.COMID=" & CompanyID & ")" _
            & " FROM TEMP_SUMMARY A, Salary_And_WagesN B WHERE A.MONTH=B.MONTH AND A.YEAR=B.YEAR AND A.DEPTNAME=B.DEPTNAME;"
        MainComm.Execute
        
      End If
    Else
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Month],[Year],DeptName,SubDeptName,TotalEmp,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,ComName)" _
            & " SELECT Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Count(Salary_And_WagesN.EmployeeCode) AS TotalEmp," _
            & " Sum(Salary_And_WagesN.OneT) AS Total1000,Sum(Salary_And_WagesN.FiveH) AS Total500,Sum(Salary_And_WagesN.OneH) AS Total100,Sum(Salary_And_WagesN.Fifty) AS Total50,Sum(Salary_And_WagesN.Twenty) AS Total20," _
            & " Sum(Salary_And_WagesN.Ten) AS TotalTen,Sum(Salary_And_WagesN.Five) AS Total5,Sum(Salary_And_WagesN.Two) AS Total2,Sum(Salary_And_WagesN.One) AS Total1,Company_Information.Name" _
            & " FROM Salary_And_WagesN INNER JOIN Company_Information ON Salary_And_WagesN.ComID = Company_Information.ID Where ((Salary_And_WagesN.WSTATUS) = '" & FrameCategory.Tag & "') AND(((Salary_And_WagesN.ComID) = " & CompanyID & "))" _
            & " GROUP BY Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name HAVING (((Salary_And_WagesN.Month)='" & cboMonth.Text & "')" _
            & " AND ((Salary_And_WagesN.Year)='" & PeriodYear & "') AND ((Salary_And_WagesN.DeptName)='" & cboDept.Text & "') AND ((Salary_And_WagesN.SubDeptName)='" & cboSubDept.Text & "'));"
      MainComm.Execute
      
    MainComm.CommandText = " UPDATE A SET A.EMPWITHOUTSTAMP= (SELECT COUNT(Salary_And_WagesN.STAMP)FROM Salary_And_WagesN WHERE Salary_And_WagesN.stamp =10 And Salary_And_WagesN.MONTH='" & cboMonth.Text & "' AND Salary_And_WagesN.YEAR='" & PeriodYear & "' AND DEPTNAME='" & cboDept.Text & "' And SubDeptName='" & cboSubDept.Text & "' AND Salary_And_WagesN.COMID=" & CompanyID & ")" _
            & " FROM TEMP_SUMMARY A, Salary_And_WagesN B WHERE A.MONTH=B.MONTH AND A.YEAR=B.YEAR AND A.DEPTNAME=B.DEPTNAME And A.SubDeptName=B.SubDeptName;"
    MainComm.Execute
      
    End If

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
'CrystalReport1.ReportFileName = ReportPath + "acknow pay pkts.rpt"
'CrystalReport1.PrintReport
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
