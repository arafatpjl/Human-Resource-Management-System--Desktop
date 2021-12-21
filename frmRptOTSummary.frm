VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmRptOTSummary 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7530
   ClientLeft      =   3360
   ClientTop       =   2970
   ClientWidth     =   5835
   ControlBox      =   0   'False
   Icon            =   "frmRptOTSummary.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7530
   ScaleWidth      =   5835
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdAddDept 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   4920
      TabIndex        =   20
      Top             =   2280
      Width           =   675
   End
   Begin VB.CheckBox chkAllSDept 
      Caption         =   "Add all Sub Dept. Under Selected Dept."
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
      Left            =   2070
      TabIndex        =   19
      Top             =   3120
      Width           =   3255
   End
   Begin VB.CheckBox chkDept 
      Caption         =   "Show Dept. Summary (List added)."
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
      Height          =   255
      Left            =   240
      TabIndex        =   18
      Top             =   6270
      Width           =   2805
   End
   Begin VB.CheckBox chkRest 
      Caption         =   "Show All Dept. && Sub Dept. without List added."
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
      Height          =   255
      Left            =   240
      TabIndex        =   17
      Top             =   5910
      Width           =   3735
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
      Left            =   2760
      TabIndex        =   5
      Top             =   6840
      Width           =   1305
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "&Preview"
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
      Left            =   1200
      TabIndex        =   4
      Top             =   6840
      Width           =   1305
   End
   Begin VB.ComboBox cboMonthName 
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
      Height          =   315
      Left            =   2070
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "Select Name of Month"
      Top             =   1860
      Width           =   3525
   End
   Begin VB.ComboBox cboDept 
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
      Height          =   315
      Left            =   2070
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2280
      Width           =   2775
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
      Height          =   525
      Left            =   240
      TabIndex        =   9
      Top             =   1200
      Width           =   5355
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
         Left            =   960
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   180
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
         Left            =   210
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   180
         Value           =   -1  'True
         Width           =   615
      End
      Begin VB.OptionButton optSubDept 
         Caption         =   "Sub Department Wise"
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
         Left            =   3000
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   180
         Width           =   2205
      End
   End
   Begin VB.ComboBox cboSubDept 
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
      Height          =   315
      Left            =   2070
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2700
      Width           =   2775
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   4920
      TabIndex        =   3
      Top             =   2700
      Width           =   675
   End
   Begin MSFlexGridLib.MSFlexGrid flexDetails 
      Height          =   2370
      Left            =   240
      TabIndex        =   10
      Top             =   3420
      Width           =   5355
      _ExtentX        =   9446
      _ExtentY        =   4180
      _Version        =   393216
      Rows            =   1
      FixedCols       =   0
      RowHeightMin    =   285
      BackColor       =   -2147483626
      ForeColor       =   12582912
      BackColorFixed  =   -2147483645
      ForeColorFixed  =   16776960
      BackColorSel    =   -2147483642
      ForeColorSel    =   -2147483633
      BackColorBkg    =   -2147483626
      GridColor       =   -2147483630
      GridColorFixed  =   -2147483630
      AllowBigSelection=   -1  'True
      ScrollBars      =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "OT Summary"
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
      Height          =   375
      Left            =   480
      TabIndex        =   23
      Top             =   240
      Width           =   3135
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   22
      Top             =   6600
      Width           =   5895
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   5895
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
      TabIndex        =   16
      Top             =   1860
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
      TabIndex        =   15
      Top             =   2280
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Sub Department"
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
      TabIndex        =   14
      Top             =   2700
      Width           =   1455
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
      Left            =   1800
      TabIndex        =   13
      Top             =   1860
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
      Left            =   1800
      TabIndex        =   12
      Top             =   2280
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
      Left            =   1800
      TabIndex        =   11
      Top             =   2700
      Width           =   255
   End
End
Attribute VB_Name = "frmRptOTSummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cmdAdd_Click()

If Len(cboSubDept) = 0 And chkAllSDept.Value = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If
If chkAllSDept.Value = 1 Then
  Set r = New ADODB.Recordset
  StrRecord = "SELECT * FROM Sub_Dept_Name WHERE ComID=" & CompanyID & " AND DeptName='" & cboDept.Text & "';"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      With flexDetails
        .Rows = .Rows + 1
        .row = .Rows - 1
        .col = 0
        .Text = cboDept.Text
        .col = 1
        .Text = r![SubDeptName]
      End With
      r.MoveNext
    Loop
  End If
  r.Close
  Set r = Nothing
Else
  With flexDetails
    .Rows = .Rows + 1
    .row = .Rows - 1
    .col = 0
    .Text = cboDept.Text
    .col = 1
    .Text = cboSubDept.Text
  End With
  cboSubDept.SetFocus
End If
End Sub
Private Sub cmdAddDept_Click()
If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
With flexDetails
  .Rows = .Rows + 1
  .row = .Rows - 1
  .col = 0
  .Text = cboDept.Text
End With
cboDept.SetFocus
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()

Dim strDept As String, strSubDept As String

If Len(cboMonthName) = 0 Then
  MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
  cboMonthName.SetFocus
  Exit Sub
End If
If Optdept.Value = True And Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If optSubDept.Value = True And flexDetails.Rows = 1 Then
  MsgBox "Add Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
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

If optAll.Value = True Then
  If chkDept.Value = 1 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(TotalEmp,Month,Year,TotalOTHours,OTAmount,FoodAmount,FoodAllow,OthersE,TransportD,OthersD,NetPayTK,FracPay," _
          & " FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,ComName,Address) SELECT Count(OverTime_Entry.EmployeeCode) AS TotalEmp,OverTime_Entry.Month," _
          & " OverTime_Entry.Year,Sum(OverTime_Entry.OTHours) AS TotalOTHours,Sum(OverTime_Entry.OTPay) AS TotalOTPay,Sum(OverTime_Entry.FoodPay) AS TotalFoodPay," _
          & " Sum(OverTime_Entry.FoodAllow) AS TotalFoodAllow,Sum(OverTime_Entry.OthersE) AS TotalOthersE,Sum(OverTime_Entry.TransportD) AS TotalTransportD," _
          & " Sum(OverTime_Entry.OthersD) AS TotalOthersD,Sum(OverTime_Entry.NetPayTK) AS TotalNetPayTK,Sum(OverTime_Entry.FracPayOT) AS TotalFracPay,Sum(OverTime_Entry.FracPayOTD) AS TotalFracPayD," _
          & " Sum(OverTime_Entry.FiveH) AS TotalFiveH,Sum(OverTime_Entry.OneH) AS TotalOneH,Sum(OverTime_Entry.Fifty) AS TotalFifty,Sum(OverTime_Entry.Twenty) AS TotalTwenty," _
          & " Sum(OverTime_Entry.Ten) AS TotalTen,Sum(OverTime_Entry.Five) AS TotalFive,Sum(OverTime_Entry.Two) AS TotalTwo,Sum(OverTime_Entry.One) AS TotalOne,OverTime_Entry.DeptName," _
          & " Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID" _
          & " WHERE (((OverTime_Entry.Month)='" & cboMonthName.Text & "') AND ((OverTime_Entry.Year)='" & PeriodYear & "') AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & "))" _
          & " GROUP BY OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.DeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.ComID;"
  Else
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(TotalEmp,Month,Year,TotalOTHours,OTAmount,FoodAmount,FoodAllow,OthersE,TransportD,OthersD,NetPayTK,FracPay," _
          & " FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName,Address) SELECT Count(OverTime_Entry.EmployeeCode) AS TotalEmp,OverTime_Entry.Month," _
          & " OverTime_Entry.Year,Sum(OverTime_Entry.OTHours) AS TotalOTHours,Sum(OverTime_Entry.OTPay) AS TotalOTPay,Sum(OverTime_Entry.FoodPay) AS TotalFoodPay," _
          & " Sum(OverTime_Entry.FoodAllow) AS TotalFoodAllow,Sum(OverTime_Entry.OthersE) AS TotalOthersE,Sum(OverTime_Entry.TransportD) AS TotalTransportD," _
          & " Sum(OverTime_Entry.OthersD) AS TotalOthersD,Sum(OverTime_Entry.NetPayTK) AS TotalNetPayTK,Sum(OverTime_Entry.FracPayOT) AS TotalFracPay,Sum(OverTime_Entry.FracPayOTD) AS TotalFracPayD," _
          & " Sum(OverTime_Entry.FiveH) AS TotalFiveH,Sum(OverTime_Entry.OneH) AS TotalOneH,Sum(OverTime_Entry.Fifty) AS TotalFifty,Sum(OverTime_Entry.Twenty) AS TotalTwenty," _
          & " Sum(OverTime_Entry.Ten) AS TotalTen,Sum(OverTime_Entry.Five) AS TotalFive,Sum(OverTime_Entry.Two) AS TotalTwo,Sum(OverTime_Entry.One) AS TotalOne,OverTime_Entry.DeptName," _
          & " OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID" _
          & " WHERE (((OverTime_Entry.Month)='" & cboMonthName.Text & "') AND ((OverTime_Entry.Year)='" & PeriodYear & "') AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & "))" _
          & " GROUP BY OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.ComID;"
  End If
  MainComm.Execute

ElseIf Optdept.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(TotalEmp,Month,Year,TotalOTHours,OTAmount,FoodAmount,FoodAllow,OthersE,TransportD,OthersD,NetPayTK,FracPay," _
        & " FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName,Address) SELECT Count(OverTime_Entry.EmployeeCode) AS TotalEmp,OverTime_Entry.Month," _
        & " OverTime_Entry.Year,Sum(OverTime_Entry.OTHours) AS TotalOTHours,Sum(OverTime_Entry.OTPay) AS TotalOTPay,Sum(OverTime_Entry.FoodPay) AS TotalFoodPay," _
        & " Sum(OverTime_Entry.FoodAllow) AS TotalFoodAllow,Sum(OverTime_Entry.OthersE) AS TotalOthersE,Sum(OverTime_Entry.TransportD) AS TotalTransportD,Sum(OverTime_Entry.OthersD) AS TotalOthersD," _
        & " Sum(OverTime_Entry.NetPayTK) AS TotalNetPayTK,Sum(OverTime_Entry.FracPayOT) AS TotalFracPay,Sum(OverTime_Entry.FracPayOTD) AS TotalFracPayD,Sum(OverTime_Entry.FiveH) AS TotalFiveH," _
        & " Sum(OverTime_Entry.OneH) AS TotalOneH,Sum(OverTime_Entry.Fifty) AS TotalFifty,Sum(OverTime_Entry.Twenty) AS TotalTwenty,Sum(OverTime_Entry.Ten) AS TotalTen,Sum(OverTime_Entry.Five) AS TotalFive," _
        & " Sum(OverTime_Entry.Two) AS TotalTwo,Sum(OverTime_Entry.One) AS TotalOne,OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address" _
        & " FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID WHERE (((OverTime_Entry.Month)='" & cboMonthName.Text & "')" _
        & " AND ((OverTime_Entry.Year)='" & PeriodYear & "') AND ((OverTime_Entry.DeptName)='" & cboDept.Text & "') AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & "))" _
        & " GROUP BY OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.ComID;"
  MainComm.Execute
End If

If optSubDept.Value = True And flexDetails.Rows = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(TotalEmp,Month,Year,TotalOTHours,OTAmount,FoodAmount,FoodAllow,OthersE,TransportD,OthersD,NetPayTK,FracPay," _
        & " FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName,Address) SELECT Count(OverTime_Entry.EmployeeCode) AS TotalEmp,OverTime_Entry.Month," _
        & " OverTime_Entry.Year,Sum(OverTime_Entry.OTHours) AS TotalOTHours,Sum(OverTime_Entry.OTPay) AS TotalOTPay,Sum(OverTime_Entry.FoodPay) AS TotalFoodPay," _
        & " Sum(OverTime_Entry.FoodAllow) AS TotalFoodAllow,Sum(OverTime_Entry.OthersE) AS TotalOthersE,Sum(OverTime_Entry.TransportD) AS TotalTransportD,Sum(OverTime_Entry.OthersD) AS TotalOthersD," _
        & " Sum(OverTime_Entry.NetPayTK) AS TotalNetPayTK,Sum(OverTime_Entry.FracPayOT) AS TotalFracPay,Sum(OverTime_Entry.FracPayOTD) AS TotalFracPayD,Sum(OverTime_Entry.FiveH) AS TotalFiveH," _
        & " Sum(OverTime_Entry.OneH) AS TotalOneH,Sum(OverTime_Entry.Fifty) AS TotalFifty,Sum(OverTime_Entry.Twenty) AS TotalTwenty,Sum(OverTime_Entry.Ten) AS TotalTen,Sum(OverTime_Entry.Five) AS TotalFive," _
        & " Sum(OverTime_Entry.Two) AS TotalTwo,Sum(OverTime_Entry.One) AS TotalOne,OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address" _
        & " FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID WHERE (((OverTime_Entry.Month)='" & cboMonthName.Text & "')" _
        & " AND ((OverTime_Entry.Year)='" & PeriodYear & "') AND ((OverTime_Entry.DeptName)='" & cboDept.Text & "') AND ((OverTime_Entry.SubDeptName)='" & cboSubDept.Text & "')" _
        & " AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & ")) GROUP BY OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.DeptName," _
        & " OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.ComID;"
  MainComm.Execute

ElseIf optSubDept.Value = True And flexDetails.Rows > 1 Then
  If chkRest.Value = 0 Then
    With flexDetails
      For intI = 1 To .Rows - 1
        .row = intI
        .col = 0
        strDept = .Text
        .col = 1
        strSubDept = .Text
        
        If Len(strSubDept) = 0 Then
          MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(TotalEmp,Month,Year,TotalOTHours,OTAmount,FoodAmount,FoodAllow,OthersE,TransportD,OthersD,NetPayTK,FracPay," _
                & " FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,ComName,Address) SELECT Count(OverTime_Entry.EmployeeCode) AS TotalEmp,OverTime_Entry.Month," _
                & " OverTime_Entry.Year,Sum(OverTime_Entry.OTHours) AS TotalOTHours,Sum(OverTime_Entry.OTPay) AS TotalOTPay,Sum(OverTime_Entry.FoodPay) AS TotalFoodPay," _
                & " Sum(OverTime_Entry.FoodAllow) AS TotalFoodAllow,Sum(OverTime_Entry.OthersE) AS TotalOthersE,Sum(OverTime_Entry.TransportD) AS TotalTransportD,Sum(OverTime_Entry.OthersD) AS TotalOthersD," _
                & " Sum(OverTime_Entry.NetPayTK) AS TotalNetPayTK,Sum(OverTime_Entry.FracPayOT) AS TotalFracPay,Sum(OverTime_Entry.FracPayOTD) AS TotalFracPayD,Sum(OverTime_Entry.FiveH) AS TotalFiveH," _
                & " Sum(OverTime_Entry.OneH) AS TotalOneH,Sum(OverTime_Entry.Fifty) AS TotalFifty,Sum(OverTime_Entry.Twenty) AS TotalTwenty,Sum(OverTime_Entry.Ten) AS TotalTen," _
                & " Sum(OverTime_Entry.Five) AS TotalFive,Sum(OverTime_Entry.Two) AS TotalTwo,Sum(OverTime_Entry.One) AS TotalOne,OverTime_Entry.DeptName,Company_Information.Name,Company_Information.Address" _
                & " FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID WHERE (((OverTime_Entry.Month)='" & cboMonthName.Text & "')" _
                & " AND ((OverTime_Entry.Year)='" & PeriodYear & "') AND ((OverTime_Entry.DeptName)='" & strDept & "') AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & "))" _
                & " GROUP BY OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.DeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.ComID;"
        Else
          MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(TotalEmp,Month,Year,TotalOTHours,OTAmount,FoodAmount,FoodAllow,OthersE,TransportD,OthersD,NetPayTK,FracPay," _
                & " FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName,Address) SELECT Count(OverTime_Entry.EmployeeCode) AS TotalEmp,OverTime_Entry.Month," _
                & " OverTime_Entry.Year,Sum(OverTime_Entry.OTHours) AS TotalOTHours,Sum(OverTime_Entry.OTPay) AS TotalOTPay,Sum(OverTime_Entry.FoodPay) AS TotalFoodPay," _
                & " Sum(OverTime_Entry.FoodAllow) AS TotalFoodAllow,Sum(OverTime_Entry.OthersE) AS TotalOthersE,Sum(OverTime_Entry.TransportD) AS TotalTransportD," _
                & " Sum(OverTime_Entry.OthersD) AS TotalOthersD,Sum(OverTime_Entry.NetPayTK) AS TotalNetPayTK,Sum(OverTime_Entry.FracPayOT) AS TotalFracPay,Sum(OverTime_Entry.FracPayOTD) AS TotalFracPayD," _
                & " Sum(OverTime_Entry.FiveH) AS TotalFiveH,Sum(OverTime_Entry.OneH) AS TotalOneH,Sum(OverTime_Entry.Fifty) AS TotalFifty,Sum(OverTime_Entry.Twenty) AS TotalTwenty," _
                & " Sum(OverTime_Entry.Ten) AS TotalTen,Sum(OverTime_Entry.Five) AS TotalFive,Sum(OverTime_Entry.Two) AS TotalTwo,Sum(OverTime_Entry.One) AS TotalOne,OverTime_Entry.DeptName," _
                & " OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID" _
                & " WHERE (((OverTime_Entry.Month)='" & cboMonthName.Text & "') AND ((OverTime_Entry.Year)='" & PeriodYear & "') AND ((OverTime_Entry.DeptName)='" & strDept & "')" _
                & " AND ((OverTime_Entry.SubDeptName)='" & strSubDept & "') AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & ")) GROUP BY OverTime_Entry.Month," _
                & " OverTime_Entry.Year,OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.ComID;"
        End If
        MainComm.Execute
      Next intI
    End With
  
  ElseIf chkRest.Value = 1 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(TotalEmp,Month,Year,TotalOTHours,OTAmount,FoodAmount,FoodAllow,OthersE,TransportD,OthersD,NetPayTK,FracPay," _
          & " FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName,Address) SELECT Count(OverTime_Entry.EmployeeCode) AS TotalEmp,OverTime_Entry.Month," _
          & " OverTime_Entry.Year,Sum(OverTime_Entry.OTHours) AS TotalOTHours,Sum(OverTime_Entry.OTPay) AS TotalOTPay,Sum(OverTime_Entry.FoodPay) AS TotalFoodPay," _
          & " Sum(OverTime_Entry.FoodAllow) AS TotalFoodAllow,Sum(OverTime_Entry.OthersE) AS TotalOthersE,Sum(OverTime_Entry.TransportD) AS TotalTransportD," _
          & " Sum(OverTime_Entry.OthersD) AS TotalOthersD,Sum(OverTime_Entry.NetPayTK) AS TotalNetPayTK,Sum(OverTime_Entry.FracPayOT) AS TotalFracPay,Sum(OverTime_Entry.FracPayOTD) AS TotalFracPayD," _
          & " Sum(OverTime_Entry.FiveH) AS TotalFiveH,Sum(OverTime_Entry.OneH) AS TotalOneH,Sum(OverTime_Entry.Fifty) AS TotalFifty,Sum(OverTime_Entry.Twenty) AS TotalTwenty," _
          & " Sum(OverTime_Entry.Ten) AS TotalTen,Sum(OverTime_Entry.Five) AS TotalFive,Sum(OverTime_Entry.Two) AS TotalTwo,Sum(OverTime_Entry.One) AS TotalOne,OverTime_Entry.DeptName," _
          & " OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN OverTime_Entry ON Company_Information.ID = OverTime_Entry.ComID" _
          & " WHERE (((OverTime_Entry.Month)='" & cboMonthName.Text & "') AND ((OverTime_Entry.Year)='" & PeriodYear & "') AND ((OverTime_Entry.HeldUp)=0) AND ((OverTime_Entry.ComID)=" & CompanyID & "))" _
          & " GROUP BY OverTime_Entry.Month,OverTime_Entry.Year,OverTime_Entry.DeptName,OverTime_Entry.SubDeptName,Company_Information.Name,Company_Information.Address,OverTime_Entry.ComID;"
    MainComm.Execute
    
    With flexDetails
      For intI = 1 To .Rows - 1
        .row = intI
        .col = 0
        strDept = .Text
        .col = 1
        strSubDept = .Text
        If Len(strSubDept) = 0 Then
          MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary WHERE DeptName='" & strDept & "';"
        Else
          MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary WHERE ((DeptName='" & strDept & "') AND (SubDeptName='" & strSubDept & "'));"
        End If
        MainComm.Execute
      Next intI
    End With
  End If
End If

If chkDept.Value = 1 Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET SubDeptName='ALL SUB DEPT';"
  MainComm.Execute
End If

StrRecord = "SELECT DeptName,SubDeptName,[OTAmount]+[FoodAmount]+[FoodAllow]+[FracPay]+[OthersE] AS TotalAmount FROM Temp_Summary;"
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

'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report

If chkDept.Value = 1 Then
Set Report = Appl.OpenReport(ReportPath & "overtime summary dept.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "overtime summary dept.rpt"
Else
Set Report = Appl.OpenReport(ReportPath & "overtime summary.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "overtime summary.rpt"
End If

'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub flexDetails_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDelete Then
  With flexDetails
    If .RowSel = 0 Then
      Beep
    Else
      If MsgBox("Are you sure to Remove", vbYesNo + vbQuestion + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
      If (.RowSel = 1) And (.Rows = 2) Then .Rows = 1 Else .RemoveItem .RowSel
    End If
  End With
End If
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Overtime Summary"
  DeptName cboDept
  prcMonthName cboMonthName
  cboMonthName.Text = UCase(Format(Date, "MMMM"))
  With flexDetails
    .ColAlignment(0) = flexAlignLeftCenter
    .ColAlignment(1) = flexAlignLeftCenter
    .ColWidth(0) = 2500
    .ColWidth(1) = 2500
    .row = 0
    .col = 0
    .Text = "Department"
    .col = 1
    .Text = "Sub Department"
  End With
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptOTSummary = Nothing
End Sub
