VERSION 5.00
Begin VB.Form frmRptRelegion 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4935
   ClientLeft      =   3555
   ClientTop       =   2565
   ClientWidth     =   5010
   ControlBox      =   0   'False
   Icon            =   "frmRptRelegion.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   5010
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1935
      Left            =   240
      TabIndex        =   8
      Top             =   1920
      Width           =   4575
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
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   11
         ToolTipText     =   "Select Name of Month"
         Top             =   360
         Width           =   2895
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
         Left            =   1560
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   840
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
         Left            =   1560
         Sorted          =   -1  'True
         TabIndex        =   9
         Top             =   1320
         Width           =   2895
      End
      Begin VB.Label Label29 
         Caption         =   "Month"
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
         Left            =   120
         TabIndex        =   17
         Top             =   360
         Width           =   615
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
         Left            =   120
         TabIndex        =   16
         Top             =   840
         Width           =   1095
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
         Left            =   120
         TabIndex        =   15
         Top             =   1320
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
         Left            =   1320
         TabIndex        =   14
         Top             =   360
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
         Left            =   1320
         TabIndex        =   13
         Top             =   840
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
         Left            =   1320
         TabIndex        =   12
         Top             =   1320
         Width           =   255
      End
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
      Height          =   415
      Left            =   1800
      TabIndex        =   3
      Top             =   4200
      Width           =   1095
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
      Height          =   415
      Left            =   3000
      TabIndex        =   2
      Top             =   4200
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   615
      Left            =   240
      TabIndex        =   4
      Top             =   1200
      Width           =   4575
      Begin VB.OptionButton OptDept 
         Caption         =   "Department Wise"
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
         Left            =   840
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   240
         Width           =   1815
      End
      Begin VB.OptionButton OptAll 
         Caption         =   "All"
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
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   615
      End
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   7
      Top             =   3960
      Width           =   5175
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Religion Wise List"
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
      Left            =   195
      TabIndex        =   6
      Top             =   240
      Width           =   2685
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   5175
   End
End
Attribute VB_Name = "frmRptRelegion"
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

If Len(cboMonthName) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If Optdept.Value = True And Len(cboDept) = 0 Then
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

StrRecord = "SELECT Religion FROM Temp_Religion_Information;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
 MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

MainConn.BeginTrans

If optAll.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Religion_Information(Religion,Department,Section,TotalEmp,ComName,Address,Month,Year)" _
        & " SELECT Employee_Information.Religion,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
        & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID)" _
        & " AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)) INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID" _
        & " WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp)=0)" _
        & " AND ((Salary_And_Wages.ComID)=" & CompanyID & ")) GROUP BY Employee_Information.Religion,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"

ElseIf Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Religion_Information(Religion,Department,Section,TotalEmp,ComName,Address,Month,Year)" _
        & " SELECT Employee_Information.Religion,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
        & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID)" _
        & " AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)) INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID" _
        & " WHERE (((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
        & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp)=0) AND ((Salary_And_Wages.ComID)=" & CompanyID & ")) GROUP BY Employee_Information.Religion," _
        & " Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"
Else
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Religion_Information(Religion,Department,Section,TotalEmp,ComName,Address,Month,Year)" _
        & " SELECT Employee_Information.Religion,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Count(Salary_And_Wages.EmployeeCode) AS TotalEmp," _
        & " Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year" _
        & " FROM (Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.ComID = Salary_And_Wages.ComID)" _
        & " AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)) INNER JOIN Company_Information ON Salary_And_Wages.ComID = Company_Information.ID" _
        & " WHERE (((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "')" _
        & " AND ((Salary_And_Wages.HeldUp)=0) AND ((Salary_And_Wages.ComID)=" & CompanyID & ")) GROUP BY Employee_Information.Religion,Salary_And_Wages.DeptName," _
        & " Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.ComID;"
End If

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
'-----Dim Appl As New CRAXDRT.Application
'-----Dim Report As New CRAXDRT.Report
Set Report = Appl.OpenReport(ReportPath & "religion information.rpt")
'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'CrystalReport1.ReportFileName = ReportPath + "religion information.rpt"
'CrystalReport1.PrintReport

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Religion_Information;"
MainComm.Execute

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Religion wise Emp Information"
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  DeptName cboDept
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptRelegion = Nothing
End Sub

Private Sub Label3_Click()

End Sub
