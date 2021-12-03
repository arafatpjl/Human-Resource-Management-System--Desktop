VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmRptIncrSummary 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6960
   ClientLeft      =   2730
   ClientTop       =   2805
   ClientWidth     =   6840
   ControlBox      =   0   'False
   Icon            =   "frmRptIncrSummary.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6960
   ScaleWidth      =   6840
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkDept 
      Caption         =   "Add Department only"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   2310
      TabIndex        =   22
      Top             =   2400
      Width           =   1965
   End
   Begin VB.Frame Frame1 
      Height          =   2735
      Left            =   150
      TabIndex        =   16
      Top             =   3105
      Width           =   1875
      Begin VB.OptionButton optDept 
         Caption         =   "Show Particular Department"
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
         Height          =   405
         Left            =   120
         TabIndex        =   21
         Top             =   510
         Width           =   1455
      End
      Begin VB.OptionButton optSubDept 
         Caption         =   "Show Particular Dept. && Sub Dept."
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
         Height          =   405
         Left            =   120
         TabIndex        =   20
         Top             =   990
         Width           =   1635
      End
      Begin VB.OptionButton optList 
         Caption         =   "Show Dept. && Sub Dept. (List added)"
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
         Height          =   405
         Left            =   120
         TabIndex        =   19
         Top             =   1470
         Width           =   1635
      End
      Begin VB.OptionButton optRestList 
         Caption         =   "Show Dept. && Sub Dept. (without List added)"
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
         Height          =   585
         Left            =   120
         TabIndex        =   18
         Top             =   1950
         Width           =   1635
      End
      Begin VB.OptionButton optAll 
         Caption         =   "Show All Dept."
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
         Left            =   120
         TabIndex        =   17
         Top             =   210
         Value           =   -1  'True
         Width           =   1455
      End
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
      Left            =   2310
      Sorted          =   -1  'True
      TabIndex        =   2
      Top             =   2010
      Width           =   4365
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
      Left            =   2310
      Sorted          =   -1  'True
      TabIndex        =   3
      Top             =   2760
      Width           =   3585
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
      Left            =   6030
      TabIndex        =   4
      Top             =   2760
      Width           =   675
   End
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
      Left            =   2310
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1590
      Width           =   2415
   End
   Begin VB.TextBox txtIncrDate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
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
      Left            =   2310
      TabIndex        =   0
      Top             =   1170
      Width           =   2415
   End
   Begin VB.CommandButton cmdReport 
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
      Left            =   4350
      TabIndex        =   5
      Top             =   6360
      Width           =   1845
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
      Left            =   2700
      TabIndex        =   6
      Top             =   6360
      Width           =   1515
   End
   Begin MSFlexGridLib.MSFlexGrid flexDetails 
      Height          =   2670
      Left            =   2040
      TabIndex        =   11
      Top             =   3180
      Width           =   4665
      _ExtentX        =   8229
      _ExtentY        =   4710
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
      BackColorBkg    =   -2147483633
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
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   25
      Top             =   6000
      Width           =   6855
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Increment Info Summary"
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
      TabIndex        =   24
      Top             =   240
      Width           =   3705
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   6855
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
      TabIndex        =   15
      Top             =   2010
      Width           =   1095
   End
   Begin VB.Label Label3 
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
      Left            =   150
      TabIndex        =   14
      Top             =   2760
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
      Left            =   2040
      TabIndex        =   13
      Top             =   2010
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
      Left            =   2040
      TabIndex        =   12
      Top             =   2760
      Width           =   255
   End
   Begin VB.Label Label2 
      Caption         =   "Base Month of Salary"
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
      TabIndex        =   10
      Top             =   1590
      Width           =   1785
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
      Left            =   2040
      TabIndex        =   9
      Top             =   1590
      Width           =   255
   End
   Begin VB.Label Label6 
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
      Left            =   2040
      TabIndex        =   8
      Top             =   1170
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Increment Date"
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
      TabIndex        =   7
      Top             =   1170
      Width           =   1455
   End
End
Attribute VB_Name = "frmRptIncrSummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub chkDept_Click()
  If chkDept.Value = 0 Then flexDetails.Rows = 1
End Sub
Private Sub cmdAdd_Click()
If Len(cboSubDept) = 0 And chkDept.Value = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If
With flexDetails
    .Rows = .Rows + 1
    .row = .Rows - 1
    .col = 0
    .Text = cboDept.Text
    .col = 1
    .Text = cboSubDept.Text
End With
cboSubDept.Text = ""
cboSubDept.SetFocus
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdReport_Click()

Dim strDate As String, strYear As String
Dim strDept As String, strSubDept As String

If Len(txtIncrDate) = 0 Then
  MsgBox "Enter Increment Date", vbInformation, cnstMsgInfo
  txtIncrDate.SetFocus
  Exit Sub
End If
If Len(cboMonth) = 0 Then
  MsgBox "Select Base Month of Salary", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If

If Optdept.Value = True Then
  If Len(cboDept) = 0 Then
    MsgBox "Select Department", vbInformation, cnstMsgInfo
    cboDept.SetFocus
    Exit Sub
  End If
ElseIf optSubDept.Value = True Then
  If Len(cboDept) = 0 Then
    MsgBox "Select Department", vbInformation, cnstMsgInfo
    cboDept.SetFocus
    Exit Sub
  End If
  If Len(cboSubDept) = 0 Then
    MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
    cboSubDept.SetFocus
    Exit Sub
  End If
ElseIf optList.Value = True Or optRestList.Value = True Then
  If flexDetails.Rows = 1 Then
    MsgBox "Add Dept. into List", vbInformation, cnstMsgInfo
    Exit Sub
  End If
End If

strDate = Format(txtIncrDate.Text, cnstDtFrmtQ)
strYear = Format(CDate(txtIncrDate.Text), "YYYY")

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
MainComm.Execute

If OptAll.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(DeptName,SubDeptName,TotalEmp,WEarned,OTAmount) SELECT Employee_Information.Department,Employee_Information.Section," _
        & " Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Sum(Salary_And_Wages.Basic) AS TBasic,Sum(Salary_And_Wages.RatePay) AS TGross FROM Employee_Information" _
        & " INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages.ComID)" _
        & " WHERE (((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & strYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "))" _
        & " GROUP BY Employee_Information.Department,Employee_Information.Section;"
  MainComm.Execute

ElseIf Optdept.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(DeptName,SubDeptName,TotalEmp,WEarned,OTAmount) SELECT Employee_Information.Department,Employee_Information.Section," _
        & " Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Sum(Salary_And_Wages.Basic) AS TBasic,Sum(Salary_And_Wages.RatePay) AS TGross FROM Employee_Information" _
        & " INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages.ComID)" _
        & " WHERE (((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & strYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "))" _
        & " GROUP BY Employee_Information.Department,Employee_Information.Section HAVING (((Employee_Information.Department)='" & cboDept.Text & "'));"
  MainComm.Execute

ElseIf optSubDept.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(DeptName,SubDeptName,TotalEmp,WEarned,OTAmount) SELECT Employee_Information.Department,Employee_Information.Section," _
        & " Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Sum(Salary_And_Wages.Basic) AS TBasic,Sum(Salary_And_Wages.RatePay) AS TGross FROM Employee_Information" _
        & " INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages.ComID)" _
        & " WHERE (((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & strYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "))" _
        & " GROUP BY Employee_Information.Department,Employee_Information.Section HAVING (((Employee_Information.Department)='" & cboDept.Text & "')" _
        & " AND ((Employee_Information.Section)='" & cboSubDept.Text & "'));"
  MainComm.Execute

ElseIf optList.Value = True Then
  With flexDetails
    For intI = 1 To .Rows - 1
      .row = intI
      .col = 0
      strDept = .Text
      .col = 1
      strSubDept = .Text
      If chkDept.Value = 1 Then
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(DeptName,SubDeptName,TotalEmp,WEarned,OTAmount) SELECT Employee_Information.Department,Employee_Information.Section," _
              & " Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Sum(Salary_And_Wages.Basic) AS TBasic,Sum(Salary_And_Wages.RatePay) AS TGross FROM Employee_Information" _
              & " INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages.ComID)" _
              & " WHERE (((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & strYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "))" _
              & " GROUP BY Employee_Information.Department,Employee_Information.Section HAVING (((Employee_Information.Department)='" & strDept & "'));"
      Else
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(DeptName,SubDeptName,TotalEmp,WEarned,OTAmount) SELECT Employee_Information.Department,Employee_Information.Section," _
              & " Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Sum(Salary_And_Wages.Basic) AS TBasic,Sum(Salary_And_Wages.RatePay) AS TGross FROM Employee_Information" _
              & " INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages.ComID)" _
              & " WHERE (((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & strYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "))" _
              & " GROUP BY Employee_Information.Department,Employee_Information.Section HAVING (((Employee_Information.Department)='" & strDept & "') AND ((Employee_Information.Section)='" & strSubDept & "'));"
      End If
      MainComm.Execute
    Next intI
  End With

ElseIf optRestList.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(DeptName,SubDeptName,TotalEmp,WEarned,OTAmount) SELECT Employee_Information.Department,Employee_Information.Section," _
        & " Count(Salary_And_Wages.EmployeeCode) AS TotalEmp,Sum(Salary_And_Wages.Basic) AS TBasic,Sum(Salary_And_Wages.RatePay) AS TGross FROM Employee_Information" _
        & " INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode) AND (Employee_Information.ComID = Salary_And_Wages.ComID)" _
        & " WHERE (((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & strYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "))" _
        & " GROUP BY Employee_Information.Department,Employee_Information.Section;"
  MainComm.Execute
  
  With flexDetails
    For intI = 1 To .Rows - 1
      .row = intI
      .col = 0
      strDept = .Text
      .col = 1
      strSubDept = .Text
      If chkDept.Value = 1 Then
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary WHERE DeptName='" & strDept & "';"
      Else
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary WHERE ((DeptName='" & strDept & "') AND (SubDeptName='" & strSubDept & "'));"
      End If
      MainComm.Execute
    Next intI
  End With
End If

If boJRMgt = True Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary WHERE Left(DeptName,6)<>'JUNIOR';"
Else
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary WHERE Left(DeptName,6)='JUNIOR';"
End If
MainComm.Execute

If Optdept.Value = True Then
  StrRecord = "SELECT Employee_Information.Department,Employee_Information.Section,Count(Increment_Information.EmpCode) AS TotalEmp,Sum(Increment_Information.IncrRate) AS TotalIncr" _
            & " FROM Employee_Information INNER JOIN Increment_Information ON (Employee_Information.EmployeeCode = Increment_Information.EmpCode)" _
            & " AND (Employee_Information.ComID = Increment_Information.ComID) WHERE (((Increment_Information.IncrDate)='" & strDate & "') AND ((Increment_Information.ComID)=" & CompanyID & "))" _
            & " GROUP BY Employee_Information.Department,Employee_Information.Section HAVING (((Employee_Information.Department)='" & cboDept.Text & "'));"
ElseIf optSubDept.Value = True Then
  StrRecord = "SELECT Employee_Information.Department,Employee_Information.Section,Count(Increment_Information.EmpCode) AS TotalEmp,Sum(Increment_Information.IncrRate) AS TotalIncr" _
            & " FROM Employee_Information INNER JOIN Increment_Information ON (Employee_Information.EmployeeCode = Increment_Information.EmpCode) AND (Employee_Information.ComID = Increment_Information.ComID)" _
            & " WHERE (((Increment_Information.IncrDate)='" & strDate & "') AND ((Increment_Information.ComID)=" & CompanyID & ")) GROUP BY Employee_Information.Department,Employee_Information.Section" _
            & " HAVING (((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.Section)='" & cboSubDept.Text & "'));"
Else
  StrRecord = "SELECT Employee_Information.Department,Employee_Information.Section,Count(Increment_Information.EmpCode) AS TotalEmp,Sum(Increment_Information.IncrRate) AS TotalIncr" _
            & " FROM Employee_Information INNER JOIN Increment_Information ON (Employee_Information.EmployeeCode = Increment_Information.EmpCode)" _
            & " AND (Employee_Information.ComID = Increment_Information.ComID) WHERE (((Increment_Information.IncrDate)='" & strDate & "') AND ((Increment_Information.ComID)=" & CompanyID & "))" _
            & " GROUP BY Employee_Information.Department,Employee_Information.Section;"
End If
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET TotalWorkDay=" & r![TotalEmp] & ",TotalAmount=" & r![TotalIncr] & " WHERE ((DeptName='" & r![Department] & "') AND (SubDeptName='" & r![Section] & "'));"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary WHERE TotalAmount IS NULL;"
MainComm.Execute

If Optdept.Value = True Then
  StrRecord = "SELECT Employee_Information.Department,Employee_Information.Section,Sum(Salary_And_Wages.RatePay) AS TGross FROM (Employee_Information INNER JOIN Salary_And_Wages" _
            & " ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)) INNER JOIN Increment_Information" _
            & " ON (Salary_And_Wages.EmployeeCode = Increment_Information.EmpCode) AND (Salary_And_Wages.ComID = Increment_Information.ComID) WHERE (((Increment_Information.IncrDate)='" & strDate & "')" _
            & " AND ((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & strYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "))" _
            & " GROUP BY Employee_Information.Department,Employee_Information.Section HAVING (((Employee_Information.Department)='" & cboDept.Text & "'));"
ElseIf optSubDept.Value = True Then
  StrRecord = "SELECT Employee_Information.Department,Employee_Information.Section,Sum(Salary_And_Wages.RatePay) AS TGross FROM (Employee_Information INNER JOIN Salary_And_Wages" _
            & " ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)) INNER JOIN Increment_Information" _
            & " ON (Salary_And_Wages.EmployeeCode = Increment_Information.EmpCode) AND (Salary_And_Wages.ComID = Increment_Information.ComID) WHERE (((Increment_Information.IncrDate)='" & strDate & "')" _
            & " AND ((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & strYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "))" _
            & " GROUP BY Employee_Information.Department,Employee_Information.Section HAVING (((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.Section)='" & cboSubDept.Text & "'));"
Else
  StrRecord = "SELECT Employee_Information.Department,Employee_Information.Section,Sum(Salary_And_Wages.RatePay) AS TGross FROM (Employee_Information INNER JOIN Salary_And_Wages" _
            & " ON (Employee_Information.ComID = Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)) INNER JOIN Increment_Information" _
            & " ON (Salary_And_Wages.EmployeeCode = Increment_Information.EmpCode) AND (Salary_And_Wages.ComID = Increment_Information.ComID) WHERE (((Increment_Information.IncrDate)='" & strDate & "')" _
            & " AND ((Salary_And_Wages.Month)='" & cboMonth.Text & "') AND ((Salary_And_Wages.Year)='" & strYear & "') AND ((Salary_And_Wages.ComID)=" & CompanyID & "))" _
            & " GROUP BY Employee_Information.Department,Employee_Information.Section;"
End If
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET OthersE=" & r![TGross] & " WHERE ((DeptName='" & r![Department] & "') AND (SubDeptName='" & r![Section] & "'));"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close
Set r = Nothing




Dim x As Integer
Dim y As Integer

Set r = New ADODB.Recordset

StrRecord = "Select * from Temp_Summary"
r.Open StrRecord, MainConn, adOpenStatic

If r.EOF = False And r.BOF = False Then

Do Until r.EOF
   If r![TotalAmount] <= 0 Or r![OthersE] <= 0 Then
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET TransportD=(" & r![OTAmount] & " + " & r![TotalAmount] & "),TotalOTHours=0;"
    MainComm.Execute
 
   Else
   
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET TransportD=(" & r![OTAmount] & " + " & r![TotalAmount] & ") , TotalOTHours=(" & r![TotalAmount] & " / " & r![OthersE] & ") * 100 ;"
    MainComm.Execute
   End If
   
   
    r.MoveNext
  Loop
End If
r.Close
Set r = Nothing




'MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET TransportD=([OTAmount]+[TotalAmount]),TotalOTHours=([TotalAmount]/[OthersE])*100;"
'MainComm.Execute






If boJRMgt = True Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET OthersD=([TransportD])/2;"
Else
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET OthersD=([TransportD]) * " & V_rateBasic & " /100;"
End If
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET Month='" & Format(CDate(txtIncrDate.Text), "MMMM") & "',Year='" & Format(CDate(txtIncrDate.Text), "YYYY") & "';"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET ComName='" & FindCompName(CompanyID) & "',Address='" & FindCompAddress(CompanyID) & "',SubSubDept='" & txtIncrDate.Text & "';"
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
Set Report = Appl.OpenReport(ReportPath & "increment summary.rpt")
'CrystalReport1.ReportFileName = ReportPath + "increment summary.rpt"
'CrystalReport1.PrintReport

'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

Screen.MousePointer = vbDefault

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
MainComm.Execute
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
  MDIfrmMain.lblCaption.Caption = "Report - Increment Info.(Summary)"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
  prcMonthName cboMonth
  DeptName cboDept
  With flexDetails
    .ColAlignment(0) = flexAlignLeftCenter
    .ColAlignment(1) = flexAlignLeftCenter
    .ColWidth(0) = 2200
    .ColWidth(1) = 2100
    .row = 0
    .col = 0
    .Text = "Department"
    .col = 1
    .Text = "Sub Department"
  End With
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptIncrSummary = Nothing
End Sub
Private Sub txtIncrDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtIncrDate_LostFocus()
  If Len(txtIncrDate) = 0 Then Exit Sub
  txtIncrDate.Text = FormatDate(txtIncrDate)
End Sub
