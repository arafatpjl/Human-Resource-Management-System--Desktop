VERSION 5.00
Begin VB.Form frmRptCompStatementCon 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4095
   ClientLeft      =   2655
   ClientTop       =   2895
   ClientWidth     =   4680
   ControlBox      =   0   'False
   Icon            =   "frmRptCompStatementCon.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4095
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Height          =   2175
      Left            =   240
      TabIndex        =   4
      Top             =   960
      Width           =   4215
      Begin VB.ComboBox cboLastMonth 
         BackColor       =   &H00FFFFFF&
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
         Height          =   315
         Left            =   600
         Style           =   2  'Dropdown List
         TabIndex        =   1
         ToolTipText     =   "Select Name of Month"
         Top             =   1560
         Width           =   2895
      End
      Begin VB.ComboBox cboPrevMonth 
         BackColor       =   &H00FFFFFF&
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
         Height          =   315
         Left            =   600
         Style           =   2  'Dropdown List
         TabIndex        =   0
         ToolTipText     =   "Select Name of Month"
         Top             =   720
         Width           =   2895
      End
      Begin VB.Label Label1 
         Caption         =   "Last Month"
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
         Left            =   600
         TabIndex        =   6
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label29 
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   600
         TabIndex        =   5
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.CommandButton cmdSave 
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
      Left            =   2040
      TabIndex        =   2
      Top             =   3360
      Width           =   2055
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
      Left            =   480
      TabIndex        =   3
      Top             =   3360
      Width           =   1455
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   855
      Left            =   0
      TabIndex        =   9
      Top             =   3240
      Width           =   4815
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Comp. Statement Between Two Months"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   150
      TabIndex        =   8
      Top             =   240
      Width           =   4395
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   855
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   4815
   End
End
Attribute VB_Name = "frmRptCompStatementCon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClose_Click()
Unload Me
End Sub
Private Sub cmdSave_Click()

If cboPrevMonth.Text = "" Then
  MsgBox "Select Name of Previous Month", vbInformation, cnstMsgInfo
  cboPrevMonth.SetFocus
  Exit Sub
End If
If cboLastMonth.Text = "" Then
  MsgBox "Select Name of Last Month", vbInformation, cnstMsgInfo
  cboLastMonth.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler

Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command

Set r = New ADODB.Recordset

Set R1 = New ADODB.Recordset

MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"

r.Open StrRecord, MainConn, adOpenStatic

If r.EOF = False And r.BOF = False Then
  MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If

r.Close

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(AttenDays,Month,Year,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,DeptName)" _
      & " SELECT Count(EmployeeCode) AS TotalEmp,Month,Year,Sum(WEarned) AS TotalWEarned,Sum(OTPay) AS TotalOTPay,Sum(FoodPay) AS TotalFoodPay," _
      & " Sum(AttenBonus) AS TotalAttenBonus,Sum(OthersE) AS TotalOthersE,Sum(TransportD) AS TotalTransportD,Sum(OthersD) AS TotalOthersD,Sum(NetPayTK) AS TotalNetPayTK,DeptName" _
      & " FROM Salary_And_Wages WHERE ComID=" & CompanyID & " AND HeldUp=0 AND Month='" & cboPrevMonth.Text & "'AND Year='" & PeriodYear & "'GROUP BY Month,DeptName,ComID;"

MainComm.Execute

StrRecord = "SELECT Sum(OTPay) AS TotalOTPay,Sum(FoodPay) AS TotalFoodPay,Sum(OthersE) AS TotalOthersE,Sum(TransportD) AS TotalTransportD,Sum(OthersD) AS TotalOthersD," _
          & " Sum(NetPayTK) AS TotalNetPayTK,DeptName FROM OverTime_Entry WHERE ComID=" & CompanyID & " AND HeldUp=0 AND Month='" & cboPrevMonth.Text & "'AND Year='" & PeriodYear & "'GROUP BY Month,DeptName,ComID;"

r.Open StrRecord, MainConn, adOpenStatic

If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
  
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET OTPay=OTPay+R![OTPay],FoodPay=FoodPay+R![FoodPay],OthersE=OthersE+R![OthersE],TransportD=TransportD+R![TransportD]," _
          & " OthersD=OthersD+R![OthersD],NetPayTK=NetPayTK+R![NetPayTK] WHERE DeptName='" & r![DeptName] & "';"

    MainComm.Execute
 
    r.MoveNext
  Loop
End If

r.Close

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(AttenDays,Month,Year,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,DeptName)" _
      & " SELECT Count(EmployeeCode) AS TotalEmp,Month,Year,Sum(WEarned) AS TotalWEarned,Sum(OTPay) AS TotalOTPay,Sum(FoodPay) AS TotalFoodPay," _
      & " Sum(AttenBonus) AS TotalAttenBonus,Sum(OthersE) AS TotalOthersE,Sum(TransportD) AS TotalTransportD,Sum(OthersD) AS TotalOthersD,Sum(NetPayTK) AS TotalNetPayTK,DeptName" _
      & " FROM Salary_And_Wages WHERE ComID=" & CompanyID & " AND HeldUp=0 AND Month='" & cboLastMonth.Text & "'AND Year='" & PeriodYear & "'GROUP BY Month,DeptName,ComID;"

MainComm.Execute

StrRecord = "SELECT Sum(OTPay) AS TotalOTPay,Sum(FoodPay) AS TotalFoodPay,Sum(OthersE) AS TotalOthersE,Sum(TransportD) AS TotalTransportD,Sum(OthersD) AS TotalOthersD," _
          & " Sum(NetPayTK) AS TotalNetPayTK,DeptName FROM OverTime_Entry WHERE ComID=" & CompanyID & " AND HeldUp=0 AND Month='" & cboLastMonth.Text & "'AND Year='" & PeriodYear & "'GROUP BY Month,DeptName,ComID;"

r.Open StrRecord, MainConn, adOpenStatic

If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
  
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET OTPay=OTPay+R![OTPay],FoodPay=FoodPay+R![FoodPay],OthersE=OthersE+R![OthersE],TransportD=TransportD+R![TransportD]," _
          & " OthersD=OthersD+R![OthersD],NetPayTK=NetPayTK+R![NetPayTK] WHERE DeptName='" & r![DeptName] & "';"

    MainComm.Execute
 
    r.MoveNext
  Loop
End If

r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FoodDays=1 WHERE Month='" & cboPrevMonth.Text & "';"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET FoodDays=2 WHERE Month='" & cboLastMonth.Text & "';"
MainComm.Execute

StrRecord = "SELECT Name,Address FROM Company_Information WHERE ID=" & CompanyID & ";"

r.Open StrRecord, MainConn, adOpenStatic

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET EmpName='" & cboLastMonth.Text & "',ComName='" & r![Name] & "',Address='" & r![Address] & "';"

MainComm.Execute

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

Screen.MousePointer = vbDefault

'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    Set Report = Appl.OpenReport(ReportPath & "\comp statement con.rpt")
    
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'
'CrystalReport1.ReportFileName = ReportPath + "comp statement con.rpt"
'CrystalReport1.PrintReport

Screen.MousePointer = vbDefault

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
MainComm.Execute

End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Comparative Statement(Consolidated)"
  prcMonthName cboPrevMonth
  prcMonthName cboLastMonth
'  prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptCompStatementCon = Nothing
End Sub
