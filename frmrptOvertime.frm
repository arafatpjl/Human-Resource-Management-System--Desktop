VERSION 5.00
Begin VB.Form frmrptOvertime 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7176
   ClientLeft      =   3211
   ClientTop       =   2366
   ClientWidth     =   6032
   ControlBox      =   0   'False
   Icon            =   "frmrptOvertime.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7176
   ScaleWidth      =   6032
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkMP 
      Caption         =   "Daily Manpower Report"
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
      Height          =   234
      Left            =   3406
      TabIndex        =   27
      Top             =   6084
      Visible         =   0   'False
      Width           =   2470
   End
   Begin VB.CheckBox chkOTSummary 
      Caption         =   "OT Summary"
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
      Height          =   255
      Left            =   4590
      TabIndex        =   26
      Top             =   5746
      Width           =   1275
   End
   Begin VB.ListBox List2 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2760
      Left            =   3240
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   24
      Top             =   2795
      Width           =   2625
   End
   Begin VB.ComboBox cboOpt 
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
      ForeColor       =   &H00800080&
      Height          =   286
      Left            =   1890
      Style           =   2  'Dropdown List
      TabIndex        =   23
      Top             =   5746
      Width           =   735
   End
   Begin VB.TextBox txtOT 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   2670
      TabIndex        =   21
      Top             =   5746
      Width           =   675
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00C0C000&
      Caption         =   "Show Details"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1920
      TabIndex        =   19
      Top             =   6604
      Width           =   1695
   End
   Begin VB.CheckBox Chkbot 
      Caption         =   "OT 2 Hrs. && Less"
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
      Height          =   255
      Left            =   3990
      TabIndex        =   15
      Top             =   2041
      Width           =   1545
   End
   Begin VB.CheckBox Chkaot 
      Caption         =   "OT 2 Hrs. Above"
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
      Height          =   255
      Left            =   2250
      TabIndex        =   14
      Top             =   2041
      Width           =   1575
   End
   Begin VB.ListBox List1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3172
      Left            =   150
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   13
      Top             =   2392
      Width           =   3015
   End
   Begin VB.TextBox txtTo 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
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
      Left            =   3930
      TabIndex        =   5
      Top             =   1560
      Width           =   1515
   End
   Begin VB.Frame FrameCategory 
      Caption         =   " ::  Employee Category  ::"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   675
      Left            =   225
      TabIndex        =   10
      Tag             =   "W"
      Top             =   715
      Width           =   5610
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         Enabled         =   0   'False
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
         Left            =   1620
         TabIndex        =   1
         Top             =   300
         Width           =   855
      End
      Begin VB.OptionButton optSR 
         Caption         =   "SR. MGT"
         Enabled         =   0   'False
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
         Height          =   225
         Left            =   4140
         TabIndex        =   3
         Top             =   300
         Width           =   1185
      End
      Begin VB.OptionButton optJR 
         Caption         =   "JR. MGT"
         Enabled         =   0   'False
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
         Height          =   225
         Left            =   2760
         TabIndex        =   2
         Top             =   300
         Width           =   1095
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Worker"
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
         Left            =   300
         TabIndex        =   0
         Top             =   270
         Value           =   -1  'True
         Width           =   1125
      End
   End
   Begin VB.TextBox txtFrom 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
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
      Left            =   1830
      TabIndex        =   4
      Top             =   1560
      Width           =   1515
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Show Summary"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   4050
      TabIndex        =   6
      Top             =   6604
      Width           =   1695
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
      Height          =   390
      Left            =   330
      TabIndex        =   7
      Top             =   6604
      Width           =   1095
   End
   Begin VB.Label Label10 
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
      Height          =   221
      Left            =   3276
      TabIndex        =   25
      Top             =   2522
      Width           =   1664
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      Caption         =   "Hours Only."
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
      Left            =   3390
      TabIndex        =   22
      Top             =   5746
      Width           =   1065
   End
   Begin VB.Label Label8 
      Caption         =   "Show OT "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   260
      Left            =   1014
      TabIndex        =   20
      Top             =   5746
      Width           =   819
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   819
      Left            =   0
      TabIndex        =   18
      Top             =   6383
      Width           =   6136
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Overtime Report"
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
      Height          =   390
      Left            =   156
      TabIndex        =   17
      Top             =   78
      Width           =   2600
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   585
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   6136
   End
   Begin VB.Label Label4 
      Caption         =   "Select Department :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   221
      Left            =   156
      TabIndex        =   12
      Top             =   2041
      Width           =   1820
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Caption         =   "To : "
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
      Left            =   3420
      TabIndex        =   11
      Top             =   1560
      Width           =   465
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   39
      Left            =   -26
      TabIndex        =   9
      Top             =   6357
      Width           =   6643
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "From Date  :"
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
      Left            =   450
      TabIndex        =   8
      Top             =   1560
      Width           =   1275
   End
End
Attribute VB_Name = "frmrptOvertime"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboOpt_Click()
  If Len(cboOpt.Text) = 0 Then Exit Sub
  If cboOpt.Text = " = " Then cboOpt.Tag = " : = "
  If cboOpt.Text = " > " Then cboOpt.Tag = " : MORE THAN "
  If cboOpt.Text = " < " Then cboOpt.Tag = " : LESS THAN "
  If cboOpt.Text = " <> " Then cboOpt.Tag = " : NOT EQUAL TO "
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub cmdPreview_Click()

Dim strFromTo As String, strDept As String, strSubDept As String
  
If Len(txtFrom.Text) = 0 Then
  MsgBox "You should provide From Date.", vbCritical, App.Title
  txtFrom.SetFocus
  Exit Sub
End If
If Len(txtTo.Text) = 0 Then
  MsgBox "You should provide To Date.", vbCritical, App.Title
  txtFrom.SetFocus
  Exit Sub
End If
If Len(txtOT.Text) = 0 Then txtOT.Text = "0"
strFromTo = "Date from " + txtFrom.Text + " To " + txtTo.Text + "."

strDept = ""
For i = 0 To List1.ListCount - 1
  If List1.Selected(i) = True Then strDept = strDept + "'" + Trim(List1.List(i)) + "',"
Next i
If Len(strDept) > 0 Then strDept = Mid(strDept, 1, Len(strDept) - 1)

strSubDept = ""
For i = 0 To List2.ListCount - 1
  If List2.Selected(i) = True Then strSubDept = strSubDept + "'" + Trim(List2.List(i)) + "',"
Next i
If Len(strSubDept) > 0 Then strSubDept = Mid(strSubDept, 1, Len(strSubDept) - 1)

On Error GoTo ErrorX
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset

If chkOTSummary.Value = 1 Then
  Mysql = "SELECT DISTINCT D.DeptName,D.dtMonth,D.dtYear,COUNT(C.prDate) AS WorkDay,D.EMP,D.OTEmp,D.EMP52,D.EMP60,D.EMP70,D.EMP80,D.EMP90,D.EMP90Up FROM (SELECT DeptName,dtMonth,dtYear,COUNT(EmpCode) AS EMP,SUM(OTEmp) AS OTEmp,SUM(EMP52) AS EMP52,SUM(EMP60) AS EMP60,SUM(EMP70) AS EMP70,SUM(EMP80) AS EMP80,SUM(EMP90) AS EMP90,SUM(EMP90Up) AS EMP90Up" _
        & " FROM (SELECT DeptName,dtMonth,dtYear,EmpCode,CASE WHEN OTHrs > 0 THEN 1 ELSE 0 END AS OTEmp,CASE WHEN ROUND(OTHrs,2) BETWEEN 0.01 AND 52 THEN 1 ELSE 0 END AS EMP52,CASE WHEN ROUND(OTHrs,2) BETWEEN 52.01 AND 60 THEN 1 ELSE 0 END AS EMP60,CASE WHEN ROUND(OTHrs,2) BETWEEN 60.01 AND 70 THEN 1 ELSE 0 END AS EMP70,CASE WHEN ROUND(OTHrs,2) BETWEEN 70.01 AND 80 THEN 1 ELSE 0 END AS EMP80," _
        & " CASE WHEN ROUND(OTHrs,2) BETWEEN 80.01 AND 90 THEN 1 ELSE 0 END AS EMP90,CASE WHEN ROUND(OTHrs,2) > 90 THEN 1 ELSE 0 END AS EMP90Up FROM dbo.Emp_Monthly_AttendN WHERE (dtMonth = '" & UCase(Format(txtFrom.Text, "MMMM")) & "') AND (dtYear = " & Format(txtFrom.Text, "YYYY") & ") AND (Wstatus = 'W')) AS A GROUP BY DeptName,dtMonth,dtYear) AS D INNER JOIN dbo.Month_Name AS B ON D.dtMonth = B.Month" _
        & " INNER JOIN dbo.Daily_Process_Status AS C ON B.SLNo = C.prMonth AND D.dtYear = C.prYear WHERE (C.Status IN ('R', 'S')) GROUP BY D.DeptName,D.dtMonth,D.dtYear,D.EMP,D.OTEmp,D.EMP52,D.EMP60,D.EMP70,D.EMP80,D.EMP90,D.EMP90Up ORDER BY D.DeptName"

ElseIf chkMP.Value = 1 Then
  ''MsgBox DateDiff("D", CDate(txtFrom.Text), CDate(txtTo.Text))
  If DateDiff("D", CDate(txtFrom.Text), CDate(txtTo.Text)) > 0 Then
    Mysql = "SELECT ComID,ComSN,DailyDate,DayStatus,SUM(ExistW) AS ExistW,SUM(PresentW) AS PresentW,SUM(AbsentW) AS AbsentW,SUM(LeaveW) AS LeaveW,SUM(UdpW) AS UdpW,SUM(JoinW) AS JoinW,SUM(LeftW) AS LeftW,SUM(ExistF) AS ExistF,SUM(PresentF) AS PresentF,SUM(AbsentF) AS AbsentF,SUM(LeaveF) AS LeaveF,SUM(UdpF) AS UdpF,SUM(JoinF) AS JoinF,SUM(LeftF) AS LeftF,SUM(ExistJR) AS ExistJR,SUM(PresentJR) AS PresentJR," _
          & " SUM(ExistSR) AS ExistSR,SUM(PresentSR) AS PresentSR FROM View_Manpower_Daily WHERE ComID = " & CompanyID & " AND DailyDate BETWEEN '" & Format(txtFrom.Text, cnstDtFrmtQ) & "' AND '" & Format(txtTo.Text, cnstDtFrmtQ) & "' GROUP BY ComID,ComSN,DailyDate,DayStatus ORDER BY DailyDate;"
  Else
    Mysql = "SELECT * FROM View_Manpower_Daily WHERE ComID = " & CompanyID & " AND DailyDate = '" & Format(txtFrom.Text, cnstDtFrmtQ) & "' ORDER BY Department;"
  End If

Else

  Mysql = "SELECT Department,Section,EmpCode,Name,JoiningDate,Designation,AttDay,NormalHrs,NormalOTHrs,ExtraOTHrs,TotalOTHrs FROM (SELECT EmpCode,Name,JoiningDate,Designation,COUNT(DailyDate) AS AttDay,ROUND(SUM(NormalHrs), 2) AS NormalHrs,ROUND(SUM(NormalOTHrs), 2) AS NormalOTHrs,ROUND(SUM(ExtraOTHrs), 2) AS ExtraOTHrs,ROUND(SUM(NormalOTHrs) + SUM(ExtraOTHrs), 2) AS TotalOTHrs,Department,Section" _
        & " FROM (SELECT A.EmpCode,B.Name,B.JoiningDate,B.Designation,B.Department,B.Section,A.DailyDate,CASE WHEN A.DayStatus IN ('R', 'S') THEN SUM(DATEPART(HH, CASE WHEN DailyHrs <= '08:00:00' THEN DailyHrs ELSE '08:00:00' END) + (DATEPART(N, CASE WHEN DailyHrs <= '08:00:00' THEN DailyHrs ELSE '08:00:00' END) / 60.0)) END AS NormalHrs,CASE WHEN A.DailyHrs >= '08:00:00' AND A.DayStatus IN ('R', 'S')" _
        & " THEN SUM(DATEPART(HH, CASE WHEN ValidOT + RestOT <= '02:00:00' THEN ValidOT + RestOT ELSE '02:00:00' END) + (DATEPART(N, CASE WHEN ValidOT + RestOT <= '02:00:00' THEN ValidOT + RestOT ELSE '02:00:00' END) / 60.0)) ELSE 0 END AS NormalOTHrs,CASE WHEN A.DailyHrs > '10:00:00' OR ExtraOT > 0 OR A.DayStatus NOT IN ('R', 'S') THEN SUM(DATEPART(HH, CASE WHEN A.DayStatus IN ('R', 'S') AND ValidOT + RestOT >= '02:00:00'" _
        & " THEN ValidOT + RestOT + ExtraOT - '02:00:00' ELSE ValidOT + RestOT + ExtraOT END) + (DATEPART(N, CASE WHEN A.DayStatus IN ('R', 'S') AND ValidOT + RestOT + ExtraOT >= '02:00:00' THEN ValidOT + RestOT + ExtraOT - '02:00:00' ELSE ValidOT + RestOT + ExtraOT END) / 60.0)) ELSE 0 END AS ExtraOTHrs FROM dbo.Emp_Daily_Attendance AS A INNER JOIN dbo.Employee_Information AS B ON A.ComID = B.ComID AND A.EmpCode = B.EmployeeCode" _
        & " WHERE (B.WStatus = 'W') AND (A.DailyDate Between '" & Format(txtFrom.Text, cnstDtFrmtQ) & "' AND '" & Format(txtTo.Text, cnstDtFrmtQ) & "') GROUP BY A.EmpCode,B.Name,B.JoiningDate,B.Designation,B.Department,B.Section,A.DailyDate,A.DailyHrs,A.DayStatus,A.ValidOT,A.RestOT,A.ExtraOT) AS C GROUP BY EmpCode,Name,JoiningDate,Designation,Department,Section) AS D WHERE (TotalOTHrs " & cboOpt.Text & " " & CCur(txtOT.Text) & ")"
          
  If Len(strDept) > 0 Then Mysql = Mysql + " AND Department IN (" + strDept + ")"

  If Len(strSubDept) > 0 Then Mysql = Mysql + " AND Section IN (" + strSubDept + ")"

  Mysql = Mysql + " UNION ALL SELECT 'zz(Pregnant Employee)zz' AS Department,Section,EmpCode,Name,JoiningDate,Designation,AttDay,NormalHrs,NormalOTHrs,ExtraOTHrs,TotalOTHrs FROM (SELECT EmpCode,Name,JoiningDate,Designation,COUNT(DailyDate) AS AttDay,ROUND(SUM(NormalHrs), 2) AS NormalHrs,ROUND(SUM(NormalOTHrs), 2) AS NormalOTHrs,ROUND(SUM(ExtraOTHrs), 2) AS ExtraOTHrs,ROUND(SUM(NormalOTHrs) + SUM(ExtraOTHrs), 2) AS TotalOTHrs," _
                & " Department,Section FROM (SELECT A.EmpCode,B.Name,B.JoiningDate,B.Designation,B.Department,B.Section,A.DailyDate,CASE WHEN A.DayStatus IN ('R', 'S') THEN SUM(DATEPART(HH, CASE WHEN DailyHrs <= '08:00:00' THEN DailyHrs ELSE '08:00:00' END) + (DATEPART(N, CASE WHEN DailyHrs <= '08:00:00' THEN DailyHrs ELSE '08:00:00' END) / 60.0)) END AS NormalHrs,CASE WHEN A.DailyHrs >= '08:00:00' AND A.DayStatus IN ('R', 'S')" _
                & " THEN SUM(DATEPART(HH, CASE WHEN ValidOT + RestOT <= '02:00:00' THEN ValidOT + RestOT ELSE '02:00:00' END) + (DATEPART(N, CASE WHEN ValidOT + RestOT <= '02:00:00' THEN ValidOT + RestOT ELSE '02:00:00' END) / 60.0)) ELSE 0 END AS NormalOTHrs,CASE WHEN A.DailyHrs > '10:00:00' OR ExtraOT > 0 OR A.DayStatus NOT IN ('R', 'S') THEN SUM(DATEPART(HH, CASE WHEN A.DayStatus IN ('R', 'S') AND ValidOT + RestOT >= '02:00:00'" _
                & " THEN ValidOT + RestOT + ExtraOT - '02:00:00' ELSE ValidOT + RestOT + ExtraOT END) + (DATEPART(N, CASE WHEN A.DayStatus IN ('R', 'S') AND ValidOT + RestOT + ExtraOT >= '02:00:00' THEN ValidOT + RestOT + ExtraOT - '02:00:00' ELSE ValidOT + RestOT + ExtraOT END) / 60.0)) ELSE 0 END AS ExtraOTHrs FROM dbo.Emp_Daily_Attendance AS A INNER JOIN dbo.Employee_Information AS B ON A.ComID = B.ComID AND A.EmpCode = B.EmployeeCode" _
                & " WHERE B.WStatus = 'W' AND LEFT(Sex,1) = 'F' AND B.Reason = 'Pregnant' AND A.DailyDate Between '" & Format(txtFrom.Text, cnstDtFrmtQ) & "' AND '" & Format(txtTo.Text, cnstDtFrmtQ) & "' GROUP BY A.EmpCode,B.Name,B.JoiningDate,B.Designation,B.Department,B.Section,A.DailyDate,A.DailyHrs,A.DayStatus,A.ValidOT,A.RestOT,A.ExtraOT) AS C GROUP BY EmpCode,Name,JoiningDate,Designation,Department,Section) AS D"
  
  Mysql = Mysql + " ORDER BY Department,Section,TotalOTHrs DESC"

End If

r.Open Mysql, MainConn, adOpenStatic

If chkOTSummary.Value = 1 Then
  Set Report = Appl.OpenReport(ReportPath & "rptEmpDailyOTSummary.rpt")
ElseIf chkMP.Value = 1 Then
  If DateDiff("D", CDate(txtFrom.Text), CDate(txtTo.Text)) > 0 Then
    Set Report = Appl.OpenReport(ReportPath & "rptDailyManpowerSummary.rpt")
    Report.FormulaFields(1).Text = "'" & strFromTo & "'"
  Else
    Set Report = Appl.OpenReport(ReportPath & "rptDailyManpower.rpt")
    Report.FormulaFields(1).Text = "'" & strFromTo & "'"
  End If
Else
  Set Report = Appl.OpenReport(ReportPath & "rptEmpDailyOTHrs_New.rpt")
  ''Report.FormulaFields(1).Text = "'" & strFromTo & "'"
  ''Report.FormulaFields(2).Text = "'" & cboOpt.Tag + txtOT.Text & "'"
  
  Report.FormulaFields.GetItemByName("FromTo").Text = "'" & strFromTo & "'"
  Report.FormulaFields.GetItemByName("OTHrs").Text = "'" & cboOpt.Tag + txtOT.Text & "'"
  Report.FormulaFields.GetItemByName("ValComp").Text = "" & CompanyID & ""
End If

Report.DiscardSavedData
frmMainReport.CRVIEWER.ReportSource = Report
Report.Database.SetDataSource r
frmMainReport.CRVIEWER.ViewReport
frmMainReport.Show 1

ErrorX:
If Err.Number <> 0 Then MsgBox Err.Description, vbCritical, App.Title
Screen.MousePointer = vbDefault

Set r = Nothing
End Sub

Private Sub cmdPrint_Click()
On Error GoTo x
    Dim param As String, boSingleDt As Boolean, strDept As String
    
    If Len(txtFrom.Text) = 0 Then
        MsgBox "You should provide From Date.", vbCritical, App.Title
        txtFrom.SetFocus
        Exit Sub
    End If
    If Len(txtTo.Text) = 0 Then
        MsgBox "You should provide To Date.", vbCritical, App.Title
        txtFrom.SetFocus
        Exit Sub
    End If
    If txtFrom.Text = txtTo.Text Then boSingleDt = True Else boSingleDt = False
    
    strDept = ""
    For i = 0 To List1.ListCount - 1
'        If List1.Selected(i) = True Then strDept = strDept + "'" + Trim(List1.List(i)) + "',"
        If List1.Selected(i) = True Then strDept = strDept + "|" + Trim(List1.List(i)) + "|,"
    Next
    If Len(strDept) = 0 And chkMP.Value = 0 Then
      MsgBox "Select department", vbCritical
      List1.SetFocus
      Exit Sub
    End If
    If chkMP.Value = 0 Then strDept = Mid(strDept, 1, Len(strDept) - 1)

    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    If chkMP.Value = 1 Then
      If MsgBox("Are you sure to Update Daily Manpower Report", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
      Screen.MousePointer = vbHourglass
      MainComm.CommandText = "SET NOCOUNT ON Exec prcUpdateManpowerDaily " & CompanyID & ",'" & Format(txtFrom.Text, cnstDtFrmtQ) & "','" & Format(txtTo.Text, cnstDtFrmtQ) & "';"
      MainComm.Execute
      Screen.MousePointer = vbDefault
      MsgBox "Successfully Updated", vbInformation, cnstMsgQ
      Exit Sub
    End If
    
    If Chkaot.Value = 0 And Chkbot.Value = 0 Then
    
    If boSingleDt = True Then
        param = "DAILY OT HOURS SUMMARY OF : " & Format(txtFrom.Text, "DD.MM.YY") & ""
        Mysql = "Exec prcDailyOT1 " & CompanyID & ", '" & txtFrom.Text & "', '" & txtFrom.Text & "', 0, '" & strDept & "'"
    Else
        param = "OVERTIME (HOURS) SUMMARY DATE FROM : " & Format(txtFrom.Text, "DD.MM.YY") & "  TO  " & Format(txtTo.Text, "DD.MM.YY") & ""
        Mysql = "Exec prcDailyOT1 " & CompanyID & ", '" & txtFrom.Text & "', '" & txtTo.Text & "', 1, '" & strDept & "'"
    End If
    
    ElseIf Chkaot.Value = 1 Then
    
    If boSingleDt = True Then
        param = "DAILY OT HOURS SUMMARY OF : " & Format(txtFrom.Text, "DD.MM.YY") & ""
        Mysql = "Exec prcDailyOT1 " & CompanyID & ", '" & txtFrom.Text & "', '" & txtFrom.Text & "', 2, '" & strDept & "'"
    Else
        param = "OVERTIME (HOURS) SUMMARY (AFTER 06:30) DATE FROM : " & Format(txtFrom.Text, "DD.MM.YY") & "  TO  " & Format(txtTo.Text, "DD.MM.YY") & ""
        Mysql = "Exec prcDailyOT1 " & CompanyID & ", '" & txtFrom.Text & "', '" & txtTo.Text & "', 3, '" & strDept & "'"
    End If
    
    ElseIf Chkbot.Value = 1 Then
    
    If boSingleDt = True Then
        param = "DAILY OT HOURS SUMMARY OF : " & Format(txtFrom.Text, "DD.MM.YY") & ""
        Mysql = "Exec prcDailyOT1 " & CompanyID & ", '" & txtFrom.Text & "', '" & txtFrom.Text & "', 4, '" & strDept & "'"
    Else
        param = "OVERTIME (HOURS) SUMMARY (BEFORE 06:30) DATE FROM : " & Format(txtFrom.Text, "DD.MM.YY") & "  TO  " & Format(txtTo.Text, "DD.MM.YY") & ""
        Mysql = "Exec prcDailyOT1 " & CompanyID & ", '" & txtFrom.Text & "', '" & txtTo.Text & "', 5, '" & strDept & "'"
    End If
    
    
    End If
    
    MainComm.CommandText = Mysql
    MainComm.Execute

    
'    With CrystalReport1
'       report.FormulaFields(18).Text = ""
'report.FormulaFields(18).Text = ""
Set Report = Appl.OpenReport(ReportPath & "rptDailyOTSum.rpt")


Mysql = "Select * from viewDailyOT Order By Department, Section"

   MainComm.CommandText = "dELETE  FROM Temp_Dailyot_2 "
   MainComm.Execute

   MainComm.CommandText = "INSERT INTO  Temp_Dailyot_2 " & Mysql & ""
   MainComm.Execute

Report.FormulaFields(22).Text = "'" & param & "'"
'Report.FormulaFields(18).Text = " "
'Report.FormulaFields
Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh

    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'        .ReportFileName = ReportPath + "rptDailyOTSum.rpt"
'        .PrintFileName = ReportPath + "rptDailyOTSum.rpt"

        'Mysql = "Select * from viewDailyOT Where Department In (" & strDept & ") Order By Department, Section"
'        Mysql = "Select * from viewDailyOT  Order By Department, Section"
'         Report.SQLQueryString = Mysql

'        report.FormulaFields(0).Text = "Param = '" & param & "'"

'        .Destination = crptToWindow
'        .PrintReport
'        report.FormulaFields(0).Text = "''"
'    End With
'
'    Me.MousePointer = 0
    Set MainComm = Nothing
Exit Sub
x:
Me.MousePointer = 0
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
  Call prcMakeCenter(Me)
  
  MDIfrmMain.lblCaption.Caption = "Overtime Report"
  Call prcAddDepartmentList(List1)

  Set r = New ADODB.Recordset
  StrRecord = "SELECT UserName,Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r![Worker] = 1 Then optWorker.Enabled = True Else optWorker.Enabled = False
  If r![JRmgt] = 1 Then optJR.Enabled = True Else optJR.Enabled = False
  If r![SRmgt] = 1 Then optSR.Enabled = True Else optSR.Enabled = False
  If r![Staff] = 1 Then optStaff.Enabled = True Else optStaff.Enabled = False
  If r![UserName] = "PACIFIC" Then
    chkOTSummary.Visible = True
    chkMP.Visible = True
  Else
    chkOTSummary.Visible = False
    chkMP.Visible = False
  End If
  r.Close

  cboOpt.AddItem " = "
  cboOpt.AddItem " > "
  cboOpt.AddItem " < "
  cboOpt.AddItem " <> "
  cboOpt.Text = " > "
  cboOpt.Tag = " : MORE THAN "
  txtOT.Text = "45"
  txtFrom.Text = "01-" + Format(Date, "MMM") + "-" + Format(Date, "YYYY")
  txtTo.Text = Format(Date - 1, cnstDtFrmtD)
  End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmrptOvertime = Nothing
End Sub

Private Sub List1_ItemCheck(Item As Integer)
  List2.Clear
  If List1.Selected(List1.ListIndex) = True Then
    Call prcAddSubDeptList(List2, Trim(List1.List(List1.ListIndex)))
  End If
End Sub

Private Sub optJR_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJR_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSR_Click()
    FrameCategory.Tag = "S"
End Sub

Private Sub optSR_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub txtFrom_GotFocus()
    Call fncGotFocus(txtFrom)
End Sub

Private Sub txtFrom_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFrom_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtFrom_LostFocus()
    txtFrom.Text = FormatDate(txtFrom)
    
    If Len(txtTo.Text) = 0 And Len(txtFrom.Text) > 0 Then
        txtTo.Text = txtFrom.Text
    End If
End Sub

Private Sub txtOT_GotFocus()
  Call fncGotFocus(txtOT)
End Sub

Private Sub txtOT_KeyPress(KeyAscii As Integer)
  Call DateFunc(KeyAscii)
End Sub

Private Sub txtTo_GotFocus()
    Call fncGotFocus(txtTo)
End Sub

Private Sub txtTo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtTo_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtTo_LostFocus()
    txtTo.Text = FormatDate(txtTo)
End Sub


Private Sub Old_cmdPrint_Click()
On Error GoTo x
    Dim param As String
    
    If chkOTSum.Value = 1 Then
        If Len(txtFrom.Text) = 0 Then
            MsgBox "You should provide From Date.", vbCritical, App.Title
            txtFrom.SetFocus
            Exit Sub
        End If
        If Len(txtTo.Text) = 0 Then
            MsgBox "You should provide To Date.", vbCritical, App.Title
            txtFrom.SetFocus
            Exit Sub
        End If
        
        Set MainComm = New Command
        MainComm.ActiveConnection = MainConn
        
        If optOTDaily.Value = True Then
            param = "DAILY OT HOURS SUMMARY OF : " & Format(txtFrom.Text, "DD.MM.YY") & ""
            Mysql = "Exec prcDailyOT1 " & CompanyID & ", '" & txtFrom.Text & "', '" & txtFrom.Text & "', 0"
        Else
            param = "OVERTIME (HOURS) SUMMARY DATE FROM : " & Format(txtFrom.Text, "DD.MM.YY") & "  TO  " & Format(txtTo.Text, "DD.MM.YY") & ""
            Mysql = "Exec prcDailyOT1 " & CompanyID & ", '" & txtFrom.Text & "', '" & txtTo.Text & "', 1"
        End If
        MainComm.CommandText = Mysql
        MainComm.Execute
        
'        With CrystalReport1
            Report.FormulaFields(0).Text = ""
            Set Report = Appl.OpenReport(ReportPath & "\rptDailyOTSum.rpt")
'            .ReportFileName = ReportPath + "rptDailyOTSum.rpt"
'            .PrintFileName = ReportPath + "rptDailyOTSum.rpt"
            
            Mysql = "Select * from viewDailyOT Order By Department, Section"
            Report.SQLQueryString = Mysql
            
            
            Report.FormulaFields(0).Text = "Param = '" & param & "'"
            
'            .Destination = crptToWindow
'            .PrintReport
            Report.FormulaFields(0).Text = "''"
'        End With
        Set MainComm = Nothing
    Else
        Dim strFromDate As String, strToDate As String
        Dim strDeptName As String, strSubDeptName As String
        
        strFromDate = Format(txtFrom, cnstDtFrmtQ)
        strToDate = Format(txtTo, cnstDtFrmtQ)
        
        If Len(CmbDepartment.Text) = 0 Then
            'MsgBox "You should provide department.", vbCritical, App.Title
            'cmbDepartment.SetFocus
            'Exit Sub
            CmbDepartment.Tag = 0
        Else
            strDeptName = CmbDepartment.Text
            CmbDepartment.Tag = 1
        End If
    
        If Len(cmbSubDepartment.Text) = 0 Then
            'MsgBox "You should provide to joinig date.", vbCritical, App.Title
            'txtFrom.SetFocus
            'Exit Sub
            cmbSubDepartment.Tag = 0
        Else
            strSubDeptName = cmbSubDepartment.Text
            cmbSubDepartment.Tag = 1
        End If
    
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        
        Me.MousePointer = 11
            'Back_PacPay.dbo.Emp_Daily_Attend_0208 --Chagne for Required Month
            Mysql = "alter view viewOTCalculate" _
                    & " as" _
                    & " SELECT  DISTINCT (Company_Information.Name) AS ComName, (employee_information.Department) AS Department, employee_information.Section," _
                    & " count(distinct employee_information.EmployeeCode) as TotalEmpCode, Emp_Daily_Attendance.DayStatus," _
                    & " count(DISTINCT Emp_Daily_Attendance.DailyDate) as TotalWorkingDay," _
                    & " sum((datepart(hh,Emp_Daily_Attendance.ValidOT) + ROUND((datepart(n,Emp_Daily_Attendance.ValidOT)/60.0),2)))as TotalValidOT," _
                    & " sum((datepart(hh,Emp_Daily_Attendance.RestOT) +  round((datepart(mi,Emp_Daily_Attendance.RestOT)/60.0),2)))as TotalRestOT," _
                    & " sum((datepart(hh,Emp_Daily_Attendance.ExtraOT) + round((datepart(mi,Emp_Daily_Attendance.ExtraOT)/60.0),2))) as TotalExtraOT," _
                    & " ((sum(datepart(hh,Emp_Daily_Attendance.ValidOT) + ROUND((datepart(n,Emp_Daily_Attendance.ValidOT)/60.0),2)))" _
                    & " + (sum(datepart(hh,Emp_Daily_Attendance.RestOT) +  round((datepart(mi,Emp_Daily_Attendance.RestOT)/60.0),2)))" _
                    & " + (sum(datepart(hh,Emp_Daily_Attendance.ExtraOT) + round((datepart(mi,Emp_Daily_Attendance.ExtraOT)/60.0),2)))" _
                    & " )as TotalOT" _
                    & " FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID AND employee_information.EmployeeCode = Emp_Daily_Attendance.EmpCode " _
                    & " Inner Join Company_Information on Company_Information.Id = Emp_Daily_Attendance.ComID " _
                    & " WHERE Emp_Daily_Attendance.ComID = " & CompanyID & " and Employee_Information.MLEFT = 0 And Emp_Daily_Attendance.DAILYDATE BETWEEN '" & txtFrom.Text & "' AND '" & txtTo.Text & "'" _
                    & " Group By Emp_Daily_Attendance.ComID, Company_Information.Name, employee_information.Department,employee_information.Section," _
                    & " employee_information.WStatus , Emp_Daily_Attendance.DayStatus" _
                    & " Having employee_information.WStatus = 'w'"
                    '& " Order By employee_information.Department, employee_information.Section"
            MainComm.CommandText = Mysql
            MainComm.Execute
            
'            With CrystalReport1

                If CDate(txtFrom.Text) <> CDate(txtTo.Text) Then
                    param = "Date From : " + txtFrom.Text + " To " + txtTo.Text
                Else
                    param = "Date : " + txtFrom.Text
                End If
                
                Report.FormulaFields(0).Text = ""
                
                'rptOT_Calculate_Daily
                Set Report = Appl.OpenReport(ReportPath & "Attendance\" + "rptOT_Calculate_Daily.rpt")
'                .ReportFileName = ReportPath + "Attendance\" + "rptOT_Calculate_Daily.rpt"
'                .PrintFileName = ReportPath + "Attendance\" + "rptOT_Calculate_Daily.rpt"
                
                If cmbSubDepartment.Tag = 1 And CmbDepartment.Tag = 1 Then
                    Mysql = "Select * From viewOTCalculate Where Department = '" & CmbDepartment.Text & "' And Section = '" & cmbSubDepartment.Text & "' Order By Department, Section"
                ElseIf CmbDepartment.Tag = 1 And cmbSubDepartment.Tag = 0 Then
                    Mysql = "Select * From viewOTCalculate Where Department = '" & CmbDepartment.Text & "'Order By Department, Section"
                ElseIf CmbDepartment.Tag = 0 And cmbSubDepartment.Tag = 0 Then
                    Mysql = "Select * From viewOTCalculate Order By Department, Section"
                End If
                 Report.SQLQueryString = Mysql
'                .Destination = crptToWindow
                
                Report.FormulaFields(0).Text = "Param = '" & param & "'"
'                .PrintReport
                
                Report.FormulaFields(0).Text = "''"
'            End With
        Me.MousePointer = 0
    End If
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
Exit Sub
x:
    Me.MousePointer = 0
    MsgBox Err.Description, vbCritical, App.Title
End Sub




