VERSION 5.00
Begin VB.Form frmRptAttendanceStatus 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4215
   ClientLeft      =   3555
   ClientTop       =   2565
   ClientWidth     =   4845
   ControlBox      =   0   'False
   Icon            =   "frmRptAttendanceStatus.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4215
   ScaleWidth      =   4845
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   4575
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
         Left            =   1590
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1140
         Width           =   2895
      End
      Begin VB.ComboBox cboMonthName 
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
         Left            =   1590
         Style           =   2  'Dropdown List
         TabIndex        =   8
         ToolTipText     =   "Select Name of Month"
         Top             =   240
         Width           =   2895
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
         Left            =   1590
         Sorted          =   -1  'True
         TabIndex        =   7
         Top             =   1590
         Width           =   2895
      End
      Begin VB.ComboBox cboToMonth 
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
         Left            =   1590
         Style           =   2  'Dropdown List
         TabIndex        =   6
         ToolTipText     =   "Select Name of Month"
         Top             =   690
         Width           =   2895
      End
      Begin VB.Label lblDept 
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
         Height          =   255
         Left            =   150
         TabIndex        =   17
         Top             =   1140
         Width           =   1095
      End
      Begin VB.Label Label29 
         Caption         =   "From Month"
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
         Left            =   150
         TabIndex        =   16
         Top             =   240
         Width           =   1035
      End
      Begin VB.Label Label1 
         Caption         =   "Sub Dept."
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
         Left            =   150
         TabIndex        =   15
         Top             =   1590
         Width           =   1095
      End
      Begin VB.Label Label13 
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
         Index           =   5
         Left            =   1350
         TabIndex        =   14
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label13 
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
         Index           =   0
         Left            =   1350
         TabIndex        =   13
         Top             =   1140
         Width           =   255
      End
      Begin VB.Label Label13 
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
         Index           =   1
         Left            =   1350
         TabIndex        =   12
         Top             =   1590
         Width           =   255
      End
      Begin VB.Label Label13 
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
         Index           =   2
         Left            =   1350
         TabIndex        =   11
         Top             =   690
         Width           =   255
      End
      Begin VB.Label Label2 
         Caption         =   "To Month"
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
         Left            =   150
         TabIndex        =   10
         Top             =   690
         Width           =   1005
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
      Left            =   2790
      TabIndex        =   0
      Top             =   3660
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
      Height          =   375
      Left            =   1590
      TabIndex        =   1
      Top             =   3660
      Width           =   1095
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   4
      Top             =   3240
      Width           =   5055
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Workers Attendance Status"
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
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   3975
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   5055
   End
End
Attribute VB_Name = "frmRptAttendanceStatus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboSubDept_KeyPress(KeyAscii As Integer)
  KeyAscii = 0
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()

Dim bytFromM As Byte, bytToM As Byte

If Len(cboMonthName) = 0 Then
  MsgBox "Select From Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If Len(cboToMonth) = 0 Then
  MsgBox "Select To Month", vbInformation, cnstMsgInfo
  cboToMonth.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

StrRecord = "SELECT TotalEmp FROM Temp_Summary;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
 MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

StrRecord = "SELECT SLNo From Month_Name Where [Month] ='" & cboMonthName.Text & "' GROUP BY SLNo;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then bytFromM = r![SLNO]
r.Close
StrRecord = "SELECT SLNo From Month_Name Where [Month] ='" & cboToMonth.Text & "' GROUP BY SLNo;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then bytToM = r![SLNO]
r.Close

MainConn.BeginTrans

If Len(cboDept) = 0 And Len(cboSubDept) = 0 Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(FiveH,[Year],[Month],TotalEmp,DeptName,SubDeptName,ComName,Address)" _
        & " SELECT Month_Name.SLNo,Salary_And_Wages.Year,Salary_And_Wages.Month,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
        & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address" _
        & " FROM Month_Name INNER JOIN (Salary_And_Wages INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID)" _
        & " ON Month_Name.Month = Salary_And_Wages.Month Where (((Salary_And_Wages.HeldUp) = 0) And ((Salary_And_Wages.ComID) = " & CompanyID & "))" _
        & " GROUP BY Month_Name.SLNo,Salary_And_Wages.Year,Salary_And_Wages.Month,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
        & " Company_Information.Name,Company_Information.Address HAVING (((Month_Name.SLNo) Between " & bytFromM & " And " & bytToM & ")" _
        & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "'));"
ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(FiveH,[Year],[Month],TotalEmp,DeptName,SubDeptName,ComName,Address)" _
        & " SELECT Month_Name.SLNo,Salary_And_Wages.Year,Salary_And_Wages.Month,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
        & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address" _
        & " FROM Month_Name INNER JOIN (Salary_And_Wages INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID)" _
        & " ON Month_Name.Month = Salary_And_Wages.Month Where (((Salary_And_Wages.HeldUp) = 0) And ((Salary_And_Wages.ComID) = " & CompanyID & "))" _
        & " GROUP BY Month_Name.SLNo,Salary_And_Wages.Year,Salary_And_Wages.Month,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
        & " Company_Information.Name,Company_Information.Address HAVING (((Month_Name.SLNo) Between " & bytFromM & " And " & bytToM & ")" _
        & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "')" _
        & " AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "'));"
Else
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(FiveH,[Year],[Month],TotalEmp,DeptName,SubDeptName,ComName,Address)" _
        & " SELECT Month_Name.SLNo,Salary_And_Wages.Year,Salary_And_Wages.Month,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
        & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address" _
        & " FROM Month_Name INNER JOIN (Salary_And_Wages INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID)" _
        & " ON Month_Name.Month = Salary_And_Wages.Month Where (((Salary_And_Wages.HeldUp) = 0) And ((Salary_And_Wages.ComID) = " & CompanyID & "))" _
        & " GROUP BY Month_Name.SLNo,Salary_And_Wages.Year,Salary_And_Wages.Month,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
        & " Company_Information.Name,Company_Information.Address HAVING (((Month_Name.SLNo) Between " & bytFromM & " And " & bytToM & ")" _
        & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "'));"
End If
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET TotalWorkDay=0,TotalOTHours=0,NetPayTK=0;"
MainComm.Execute

StrRecord = "SELECT Temp_Summary.FiveH,Salary_And_Wages.Year,Count(Salary_And_Wages.AttenBonus) AS AttenA,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName" _
          & " FROM Temp_Summary INNER JOIN Salary_And_Wages ON (Temp_Summary.SubDeptName = Salary_And_Wages.SubDeptName) AND (Temp_Summary.DeptName = Salary_And_Wages.DeptName)" _
          & " AND (Temp_Summary.Month = Salary_And_Wages.Month) AND (Temp_Summary.Year = Salary_And_Wages.Year) Where (((Salary_And_Wages.AttenBonus) = 100)" _
          & " And ((Salary_And_Wages.HeldUp) = 0) And ((Salary_And_Wages.ComID) = " & CompanyID & ")) GROUP BY Temp_Summary.FiveH,Salary_And_Wages.Year," _
          & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET TotalWorkDay=" & r![AttenA] & " WHERE ((DeptName='" & r![DeptName] & "')" _
          & " AND (SubDeptName='" & r![SubDeptName] & "') AND (FiveH=" & r![FiveH] & ") AND ([Year]='" & r![Year] & "'));"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close
  
StrRecord = "SELECT Temp_Summary.FiveH,Salary_And_Wages.Year,Count(Salary_And_Wages.AttenBonus) AS AttenB,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName" _
          & " FROM Temp_Summary INNER JOIN Salary_And_Wages ON (Temp_Summary.SubDeptName = Salary_And_Wages.SubDeptName) AND (Temp_Summary.DeptName = Salary_And_Wages.DeptName)" _
          & " AND (Temp_Summary.Month = Salary_And_Wages.Month) AND (Temp_Summary.Year = Salary_And_Wages.Year) Where (((Salary_And_Wages.AttenBonus) = 50)" _
          & " And ((Salary_And_Wages.HeldUp) = 0) And ((Salary_And_Wages.ComID) = " & CompanyID & ")) GROUP BY Temp_Summary.FiveH,Salary_And_Wages.Year," _
          & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET TotalOTHours=" & r![AttenB] & " WHERE ((DeptName='" & r![DeptName] & "')" _
          & " AND (SubDeptName='" & r![SubDeptName] & "') AND (FiveH=" & r![FiveH] & ") AND ([Year]='" & r![Year] & "'));"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

StrRecord = "SELECT Temp_Summary.FiveH,Salary_And_Wages.Year,Count(Salary_And_Wages.AttenBonus) AS AttenN,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName" _
          & " FROM Temp_Summary INNER JOIN Salary_And_Wages ON (Temp_Summary.SubDeptName = Salary_And_Wages.SubDeptName) AND (Temp_Summary.DeptName = Salary_And_Wages.DeptName)" _
          & " AND (Temp_Summary.Month = Salary_And_Wages.Month) AND (Temp_Summary.Year = Salary_And_Wages.Year) Where (((Salary_And_Wages.AttenBonus) = 0)" _
          & " And ((Salary_And_Wages.HeldUp) = 0) And ((Salary_And_Wages.ComID) = " & CompanyID & ")) GROUP BY Temp_Summary.FiveH,Salary_And_Wages.Year," _
          & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET NetPayTK=" & r![AttenN] & " WHERE ((DeptName='" & r![DeptName] & "')" _
          & " AND (SubDeptName='" & r![SubDeptName] & "') AND (FiveH=" & r![FiveH] & ") AND ([Year]='" & r![Year] & "'));"
    MainComm.Execute
    r.MoveNext
  Loop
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
    
    Set Report = Appl.OpenReport(ReportPath & "\attendance status.rpt")
'CrystalReport1.ReportFileName = ReportPath + "attendance status.rpt"
'CrystalReport1.PrintReport
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
MainComm.Execute

Screen.MousePointer = vbDefault
Set r = Nothing
Set R1 = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Workers Attendance Status"
  prcMonthName cboMonthName
  prcMonthName cboToMonth
  DeptName cboDept
'  prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptAttendanceStatus = Nothing
End Sub
