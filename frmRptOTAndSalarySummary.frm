VERSION 5.00
Begin VB.Form frmRptOTAndSalarySummary 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4905
   ClientLeft      =   3270
   ClientTop       =   3000
   ClientWidth     =   4170
   ControlBox      =   0   'False
   Icon            =   "frmRptOTAndSalarySummary.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4905
   ScaleWidth      =   4170
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1935
      Left            =   240
      TabIndex        =   8
      Top             =   1920
      Width           =   3735
      Begin VB.ComboBox cboMonthName 
         BackColor       =   &H80000016&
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
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   10
         ToolTipText     =   "Select Name of Month"
         Top             =   600
         Width           =   3255
      End
      Begin VB.ComboBox cboDept 
         BackColor       =   &H80000016&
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
         Left            =   240
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1440
         Width           =   3255
      End
      Begin VB.Label Label29 
         Caption         =   "Name of Month"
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
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   1335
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
         Left            =   240
         TabIndex        =   11
         Top             =   1080
         Width           =   1095
      End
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
      TabIndex        =   2
      Top             =   1200
      Width           =   3735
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
         Left            =   240
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   615
      End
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
         Left            =   1200
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   240
         Width           =   1935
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
      Height          =   415
      Left            =   1920
      TabIndex        =   0
      Top             =   4200
      Width           =   1815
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
      TabIndex        =   1
      Top             =   4200
      Width           =   1335
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   7
      Top             =   3960
      Width           =   4215
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "OT and Salary Summary"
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
      Height          =   390
      Left            =   240
      TabIndex        =   6
      Top             =   360
      Width           =   3645
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   4215
   End
End
Attribute VB_Name = "frmRptOTAndSalarySummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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

StrRecord = "SELECT DeptName FROM Temp_Summary;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

MainConn.BeginTrans

If OptAll.Value = True Then
  
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary_Consolidated(TotalEmp,Month,Year,TotalWorkDay,TotalOTHours,WEarned,OTAmount,FoodAmount,FoodAllow,AttenBonus," _
        & " OthersE,TransportD,Subs,Loan,Interest,OthersD,NetPayTK,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName,Address)" _
        & " SELECT Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Salary_And_Wages.Month,Salary_And_Wages.Year,Sum(Salary_And_Wages.AttenDays) AS TotalAttenDays," _
        & " Sum(Salary_And_Wages.OTHours) AS TotalOTHours,Sum(Salary_And_Wages.WEarned) AS TotalWEarned,Sum(Salary_And_Wages.OTPay) AS TotalOTPay," _
        & " Sum(Salary_And_Wages.FoodPay) AS TotalFoodPay,Sum(Salary_And_Wages.FoodAllow) AS TotalFoodAllow,Sum(Salary_And_Wages.AttenBonus) AS TotalAttenBonus," _
        & " Sum(Salary_And_Wages.OthersE) AS TotalOthersE,Sum(Salary_And_Wages.TransportD) AS TotalTransportD,Sum(Salary_And_Wages.Subs) AS TotalSubs," _
        & " Sum(Salary_And_Wages.Loan) AS TotalLoan,Sum(Salary_And_Wages.Interest) AS TotalInterest,Sum(Salary_And_Wages.OthersD) AS TotalOthersD," _
        & " Sum(Salary_And_Wages.NetPayTK) AS TotalNetPayTK,Sum(Salary_And_Wages.OneT) AS TotalOneT,Sum(Salary_And_Wages.FiveH) AS TotalFiveH,Sum(Salary_And_Wages.OneH) AS TotalOneH,Sum(Salary_And_Wages.Fifty) AS TotalFifty," _
        & " Sum(Salary_And_Wages.Twenty) AS TotalTwenty,Sum(Salary_And_Wages.Ten) AS TotalTen,Sum(Salary_And_Wages.Five) AS TotalFive,Sum(Salary_And_Wages.Two) AS TotalTwo," _
        & " Sum(Salary_And_Wages.One) AS TotalOne,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address" _
        & " FROM Company_Information INNER JOIN Salary_And_Wages ON Company_Information.ID = Salary_And_Wages.ComID WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
        & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp)=0) AND ((Salary_And_Wages.ComID)=" & CompanyID & ")) GROUP BY Salary_And_Wages.Month," _
        & " Salary_And_Wages.Year,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.ComID;"
  MainComm.Execute
  
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary_Consolidated(Month,Year,TotalOTHours,OTAmount,FoodAmount,FoodAllow,OthersE," _
        & " TransportD,OthersD,NetPayTK,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName,Address)" _
        & " SELECT OverTime_Entry.Month,OverTime_Entry.Year,Sum(OverTime_Entry.OTHours) AS TotalOTHours," _
        & " Sum(OverTime_Entry.OTPay) AS TotalOTPay,Sum(OverTime_Entry.FoodPay) AS TotalFoodPay,Sum(OverTime_Entry.FoodAllow) AS TotalFoodAllow," _
        & " Sum(OverTime_Entry.OthersE) AS TotalOthersE,Sum(OverTime_Entry.TransportD) AS TotalTransportD,Sum(OverTime_Entry.OthersD) AS TotalOthersD," _
        & " Sum(OverTime_Entry.NetPayTK) AS TotalNetPayTK,Sum(OverTime_Entry.FiveH) AS TotalFiveH,Sum(OverTime_Entry.OneH) AS TotalOneH,Sum(OverTime_Entry.Fifty) AS TotalFifty," _
        & " Sum(OverTime_Entry.Twenty) AS TotalTwenty,Sum(OverTime_Entry.Ten) AS TotalTen,Sum(OverTime_Entry.Five) AS TotalFive,Sum(OverTime_Entry.Two) AS TotalTwo," _
        & " Sum(OverTime_Entry.One) AS TotalOne,OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address" _
        & " FROM (Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID) INNER JOIN Salary_And_Wages ON (OverTime_Entry.Year = Salary_And_Wages.Year)" _
        & " AND (OverTime_Entry.Month = Salary_And_Wages.Month) AND (Company_Information.ID = Salary_And_Wages.ComID) AND (Company_Information.ID = Salary_And_Wages.ComID)" _
        & " AND (OverTime_Entry.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (OverTime_Entry.ComID = Salary_And_Wages.ComID)" _
        & " WHERE (((OverTime_Entry.Month)='" & cboMonthName.Text & "') AND ((OverTime_Entry.Year)='" & PeriodYear & "') AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & "))" _
        & " GROUP BY OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.ComID;"
  MainComm.Execute
  
Else

  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary_Consolidated(TotalEmp,Month,Year,TotalWorkDay,TotalOTHours,WEarned,OTAmount,FoodAmount,FoodAllow,AttenBonus," _
        & " OthersE,TransportD,Subs,Loan,Interest,OthersD,NetPayTK,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName,Address)" _
        & " SELECT Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Salary_And_Wages.Month,Salary_And_Wages.Year,Sum(Salary_And_Wages.AttenDays) AS TotalAttenDays," _
        & " Sum(Salary_And_Wages.OTHours) AS TotalOTHours,Sum(Salary_And_Wages.WEarned) AS TotalWEarned,Sum(Salary_And_Wages.OTPay) AS TotalOTPay," _
        & " Sum(Salary_And_Wages.FoodPay) AS TotalFoodPay,Sum(Salary_And_Wages.FoodAllow) AS TotalFoodAllow,Sum(Salary_And_Wages.AttenBonus) AS TotalAttenBonus," _
        & " Sum(Salary_And_Wages.OthersE) AS TotalOthersE,Sum(Salary_And_Wages.TransportD) AS TotalTransportD,Sum(Salary_And_Wages.Subs) AS TotalSubs," _
        & " Sum(Salary_And_Wages.Loan) AS TotalLoan,Sum(Salary_And_Wages.Interest) AS TotalInterest,Sum(Salary_And_Wages.OthersD) AS TotalOthersD," _
        & " Sum(Salary_And_Wages.NetPayTK) AS TotalNetPayTK,Sum(Salary_And_Wages.OneT) AS TotalOneT,Sum(Salary_And_Wages.FiveH) AS TotalFiveH,Sum(Salary_And_Wages.OneH) AS TotalOneH,Sum(Salary_And_Wages.Fifty) AS TotalFifty," _
        & " Sum(Salary_And_Wages.Twenty) AS TotalTwenty,Sum(Salary_And_Wages.Ten) AS TotalTen,Sum(Salary_And_Wages.Five) AS TotalFive,Sum(Salary_And_Wages.Two) AS TotalTwo," _
        & " Sum(Salary_And_Wages.One) AS TotalOne,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address" _
        & " FROM Company_Information INNER JOIN Salary_And_Wages ON Company_Information.ID = Salary_And_Wages.ComID WHERE (((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
        & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.HeldUp)=0) AND ((Salary_And_Wages.ComID)=" & CompanyID & "))" _
        & " GROUP BY Salary_And_Wages.Month,Salary_And_Wages.Year,Salary_And_Wages.DeptName,Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.ComID;"
  MainComm.Execute
  
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary_Consolidated(Month,Year,TotalOTHours,OTAmount,FoodAmount,FoodAllow,OthersE," _
        & " TransportD,OthersD,NetPayTK,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName,Address)" _
        & " SELECT OverTime_Entry.Month,OverTime_Entry.Year,Sum(OverTime_Entry.OTHours) AS TotalOTHours," _
        & " Sum(OverTime_Entry.OTPay) AS TotalOTPay,Sum(OverTime_Entry.FoodPay) AS TotalFoodPay,Sum(OverTime_Entry.FoodAllow) AS TotalFoodAllow," _
        & " Sum(OverTime_Entry.OthersE) AS TotalOthersE,Sum(OverTime_Entry.TransportD) AS TotalTransportD,Sum(OverTime_Entry.OthersD) AS TotalOthersD," _
        & " Sum(OverTime_Entry.NetPayTK) AS TotalNetPayTK,Sum(OverTime_Entry.FiveH) AS TotalFiveH,Sum(OverTime_Entry.OneH) AS TotalOneH,Sum(OverTime_Entry.Fifty) AS TotalFifty," _
        & " Sum(OverTime_Entry.Twenty) AS TotalTwenty,Sum(OverTime_Entry.Ten) AS TotalTen,Sum(OverTime_Entry.Five) AS TotalFive,Sum(OverTime_Entry.Two) AS TotalTwo," _
        & " Sum(OverTime_Entry.One) AS TotalOne,OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address" _
        & " FROM (Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID) INNER JOIN Salary_And_Wages ON (OverTime_Entry.Year = Salary_And_Wages.Year)" _
        & " AND (OverTime_Entry.Month = Salary_And_Wages.Month) AND (Company_Information.ID = Salary_And_Wages.ComID) AND (Company_Information.ID = Salary_And_Wages.ComID)" _
        & " AND (OverTime_Entry.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (OverTime_Entry.ComID = Salary_And_Wages.ComID) WHERE (((OverTime_Entry.Month)='" & cboMonthName.Text & "')" _
        & " AND ((OverTime_Entry.Year)='" & PeriodYear & "') AND ((OverTime_Entry.DeptName)='" & cboDept.Text & "') AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & "))" _
        & " GROUP BY OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.ComID;"
  MainComm.Execute
  
End If

StrRecord = "SELECT DeptName FROM Temp_Summary_Consolidated;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(Year,Month,TotalEmp,TotalWorkDay,TotalOTHours,WEarned,OTAmount,FoodAmount,FoodAllow,AttenBonus,OthersE,TotalAmount," _
      & " TransportD,Subs,Loan,Interest,OthersD,NetPayTK,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName,Address)" _
      & " SELECT Year,Month, Sum(TotalEmp) AS TTotalEmp,Sum(TotalWorkDay) AS TTotalWorkDay,Sum(TotalOTHours) AS TTotalOTHours,Sum(WEarned) AS TWEarned," _
      & " Sum(OTAmount) AS TotalOTAmount,Sum(FoodAmount) AS TotalFoodAmount,Sum(FoodAllow) AS TotalFoodAllow,Sum(AttenBonus) AS TotalAttenBonus," _
      & " Sum(OthersE) AS TotalOthersE,Sum(TotalAmount) AS TTotalAmount,Sum(TransportD) AS TotalTransportD,Sum(Subs) AS TotalSubs,Sum(Loan) AS TotalLoan," _
      & " Sum(Interest) AS TotalInterest,Sum(OthersD) AS TotalOthersD,Sum(NetPayTK) AS TotalNetPayTK,Sum(FiveH) AS TotalFiveH,Sum(OneH) AS TotalOneH," _
      & " Sum(Fifty) AS TotalFifty,Sum(Twenty) AS TotalTwenty,Sum(Ten) AS TotalTen,Sum(Five) AS TotalFive,Sum(Two) AS TotalTwo,Sum(One) AS TotalOne," _
      & " DeptName,SubDeptName,ComName,Address FROM Temp_Summary_Consolidated GROUP BY Year,Month,DeptName,SubDeptName,ComName,Address;"
MainComm.Execute

StrRecord = "SELECT DeptName,SubDeptName,[WEarned]+[OTAmount]+[FoodAmount]+[FoodAllow]+[AttenBonus]+[OthersE] AS TotalAmount FROM Temp_Summary;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET TotalAmount= " & r![TotalAmount] & " WHERE DeptName='" & r![DeptName] & "'AND SubDeptName='" & r![SubDeptName] & "';"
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

Set Report = Appl.OpenReport(ReportPath & "ot and salary summary.rpt")
    
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
'CrystalReport1.ReportFileName = ReportPath + "ot and salary summary.rpt"
'CrystalReport1.PrintReport

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary_Consolidated;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
MainComm.Execute

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - OT + Salary Summary(Consolidated)"
  DeptName cboDept
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptOTAndSalarySummary = Nothing
End Sub

