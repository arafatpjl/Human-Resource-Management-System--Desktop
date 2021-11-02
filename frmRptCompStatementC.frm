VERSION 5.00
Begin VB.Form frmRptCompStatementC 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4212
   ClientLeft      =   2652
   ClientTop       =   2899
   ClientWidth     =   4446
   ControlBox      =   0   'False
   Icon            =   "frmRptCompStatementC.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4212
   ScaleWidth      =   4446
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   1905
      Left            =   180
      TabIndex        =   6
      Top             =   1140
      Width           =   4095
      Begin VB.TextBox txtCurrYear 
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
         IMEMode         =   3  'DISABLE
         Left            =   300
         MaxLength       =   4
         TabIndex        =   2
         Top             =   1290
         Width           =   885
      End
      Begin VB.TextBox txtPrevYear 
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
         IMEMode         =   3  'DISABLE
         Left            =   300
         MaxLength       =   4
         TabIndex        =   0
         Top             =   510
         Width           =   885
      End
      Begin VB.ComboBox cboCurrMonth 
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
         Left            =   1260
         Style           =   2  'Dropdown List
         TabIndex        =   3
         ToolTipText     =   "Select Name of Month"
         Top             =   1290
         Width           =   2415
      End
      Begin VB.ComboBox cboPrevMonth 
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
         Left            =   1260
         Style           =   2  'Dropdown List
         TabIndex        =   1
         ToolTipText     =   "Select Name of Month"
         Top             =   510
         Width           =   2415
      End
      Begin VB.Label Label1 
         Caption         =   "Current Month"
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
         Height          =   225
         Left            =   300
         TabIndex        =   8
         Top             =   990
         Width           =   1335
      End
      Begin VB.Label Label29 
         Caption         =   "Previous Month"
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
         Height          =   225
         Left            =   300
         TabIndex        =   7
         Top             =   210
         Width           =   1455
      End
   End
   Begin VB.CommandButton cmdSave 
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
      Left            =   1800
      TabIndex        =   4
      Top             =   3570
      Width           =   2115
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
      Left            =   180
      TabIndex        =   5
      Top             =   3570
      Width           =   1395
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Comp. Statement Between Two Months"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.55
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   120
      TabIndex        =   11
      Top             =   360
      Width           =   4155
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   10
      Top             =   3240
      Width           =   4575
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   4575
   End
End
Attribute VB_Name = "frmRptCompStatementC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdSave_Click()

If Len(txtPrevYear) = 0 Then
  MsgBox "Enter Previous Year", vbInformation, cnstMsgInfo
  txtPrevYear.SetFocus
  Exit Sub
End If
If Len(cboPrevMonth) = 0 Then
  MsgBox "Select Previous Month", vbInformation, cnstMsgInfo
  cboPrevMonth.SetFocus
  Exit Sub
End If
If Len(txtCurrYear) = 0 Then
  MsgBox "Enter Current Year", vbInformation, cnstMsgInfo
  txtCurrYear.SetFocus
  Exit Sub
End If
If Len(cboCurrMonth) = 0 Then
  MsgBox "Select Current Month", vbInformation, cnstMsgInfo
  cboCurrMonth.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary_Consolidated;"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary_Consolidated([Year],[Month],OneT,FiveH,TotalEmp,TotalWorkDay,WEarned,TotalOTHours,OTAmount,FoodAmount,AttenBonus,OthersE,TransportD,Subs,OthersD,NetPayTK)" _
      & " SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.WorkDays,Count(Salary_And_WagesN.EmployeeCode) AS [TEmp],Sum(Salary_And_WagesN.AttenDays) AS TDays,Sum(Salary_And_WagesN.WEarned) AS TWEarned," _
      & " Sum(Salary_And_WagesN.OTHours) AS TOTHrs,Sum(Salary_And_WagesN.OTPay) AS TOTPay,Sum(Salary_And_WagesN.FoodPay) AS TFoodPay,Sum(Salary_And_WagesN.AttenBonus) AS TAttenBonus,Sum(Salary_And_WagesN.OthersE) AS TOthersE," _
      & " Sum(Salary_And_WagesN.TransportD) AS TTransD,Sum(Salary_And_WagesN.Subs) AS TSubs,Sum(Salary_And_WagesN.OthersD) AS TOthersD,Sum(Salary_And_WagesN.NetPayTK) AS TNetPayTK From Salary_And_WagesN" _
      & " Where (((Salary_And_WagesN.ComID) = " & CompanyID & ") And ((Salary_And_WagesN.HeldUp) = 0)) GROUP BY Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.WorkDays" _
      & " HAVING (((Salary_And_WagesN.Year)='" & txtPrevYear.Text & "') AND ((Salary_And_WagesN.Month)='" & cboPrevMonth.Text & "'));"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary_Consolidated([Year],[Month],OneT,FiveH,TotalEmp,TotalWorkDay,WEarned,TotalOTHours,OTAmount,FoodAmount,AttenBonus,OthersE,TransportD,Subs,OthersD,NetPayTK)" _
      & " SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.WorkDays,Count(Salary_And_WagesN.EmployeeCode) AS [TEmp],Sum(Salary_And_WagesN.AttenDays) AS TDays,Sum(Salary_And_WagesN.WEarned) AS TWEarned," _
      & " Sum(Salary_And_WagesN.OTHours) AS TOTHrs,Sum(Salary_And_WagesN.OTPay) AS TOTPay,Sum(Salary_And_WagesN.FoodPay) AS TFoodPay,Sum(Salary_And_WagesN.AttenBonus) AS TAttenBonus,Sum(Salary_And_WagesN.OthersE) AS TOthersE," _
      & " Sum(Salary_And_WagesN.TransportD) AS TTransD,Sum(Salary_And_WagesN.Subs) AS TSubs,Sum(Salary_And_WagesN.OthersD) AS TOthersD,Sum(Salary_And_WagesN.NetPayTK) AS TNetPayTK From Salary_And_WagesN" _
      & " Where (((Salary_And_WagesN.ComID) = " & CompanyID & ") And ((Salary_And_WagesN.HeldUp) = 0)) GROUP BY Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.WorkDays" _
      & " HAVING (((Salary_And_WagesN.Year)='" & txtCurrYear.Text & "') AND ((Salary_And_WagesN.Month)='" & cboCurrMonth.Text & "'));"
MainComm.Execute

StrRecord = "SELECT FiveH FROM Temp_Summary_Consolidated GROUP BY FiveH;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary_Consolidated SET OneH=1 WHERE [Month]='" & cboPrevMonth.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary_Consolidated SET OneH=2 WHERE [Month]='" & cboCurrMonth.Text & "';"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary_Consolidated SET DeptName='WORKFORCE' WHERE FiveH=26;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary_Consolidated SET DeptName='JR. MANAGEMENT & STAFF' WHERE FiveH=30;"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary_Consolidated SET ComName='" & FindCompName(CompanyID) & "',Address='" & FindCompAddress(CompanyID) & "';"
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

Screen.MousePointer = vbDefault

'CrystalReport1.ReportFileName = ReportPath + "comp statement.rpt"
'CrystalReport1.PrintReport
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    Set Report = Appl.OpenReport(ReportPath & "\comp statement.rpt")
    
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

Screen.MousePointer = vbDefault
Set r = Nothing


MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary_Consolidated;"
MainComm.Execute

End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Comparative Statement"
  prcMonthName cboPrevMonth
  prcMonthName cboCurrMonth
  txtPrevYear.Text = PeriodYear
  txtCurrYear.Text = PeriodYear
'  prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptCompStatement = Nothing
End Sub
Private Sub txtCurrYear_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtCurrYear_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then cboCurrMonth.SetFocus
End Sub
Private Sub txtCurrYear_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtCurrYear_LostFocus()
  If Len(txtCurrYear) = 0 Then Exit Sub
  txtCurrYear.Text = Trim(txtCurrYear.Text)
''  If CInt(txtCurrYear.Text) < 2001 Or CInt(txtCurrYear.Text) > 2015 Then
''    MsgBox "Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''    txtCurrYear.SetFocus
''  End If
End Sub
Private Sub txtPrevYear_GotFocus()
'  SendKeys "{Home}+{End}"
End Sub
Private Sub txtPrevYear_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then cboPrevMonth.SetFocus
End Sub
Private Sub txtPrevYear_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtPrevYear_LostFocus()
  If Len(txtPrevYear) = 0 Then Exit Sub
  txtPrevYear.Text = Trim(txtPrevYear.Text)
''  If CInt(txtPrevYear.Text) < 2001 Or CInt(txtPrevYear.Text) > 2015 Then
''    MsgBox "Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''    txtPrevYear.SetFocus
''  End If
End Sub

