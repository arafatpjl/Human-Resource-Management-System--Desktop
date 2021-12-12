VERSION 5.00
Begin VB.Form frmRptMatLeaveBenifit 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5250
   ClientLeft      =   2295
   ClientTop       =   2085
   ClientWidth     =   4875
   ControlBox      =   0   'False
   Icon            =   "frmRptMatLeaveBenifit.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5250
   ScaleWidth      =   4875
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkList 
      Caption         =   "Employee List"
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
      Left            =   180
      TabIndex        =   19
      Top             =   3930
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   630
      Left            =   180
      TabIndex        =   11
      Top             =   1200
      Width           =   4545
      Begin VB.OptionButton optSummary 
         Caption         =   "Summary"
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
         Left            =   2850
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   225
         Width           =   1155
      End
      Begin VB.OptionButton optPaySlip 
         Caption         =   "Pay Slip"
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
         Left            =   1620
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   225
         Width           =   1005
      End
      Begin VB.OptionButton optSheet 
         Caption         =   "Sheet"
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
         Left            =   450
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   225
         Value           =   -1  'True
         Width           =   795
      End
   End
   Begin VB.Frame FrameDetails 
      Height          =   1995
      Left            =   180
      TabIndex        =   6
      Top             =   1830
      Width           =   4545
      Begin VB.TextBox txtLastDate 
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
         Left            =   1950
         TabIndex        =   3
         Top             =   1500
         Width           =   2385
      End
      Begin VB.TextBox txtFirstDate 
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
         Left            =   1950
         TabIndex        =   2
         Top             =   1080
         Width           =   2385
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
         Left            =   1950
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   660
         Width           =   2385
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
         Left            =   1950
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   2385
      End
      Begin VB.Label Label2 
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
         Height          =   255
         Left            =   1710
         TabIndex        =   18
         Top             =   1500
         Width           =   255
      End
      Begin VB.Label Label3 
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
         Height          =   255
         Left            =   1710
         TabIndex        =   17
         Top             =   1080
         Width           =   255
      End
      Begin VB.Label Label4 
         Caption         =   "From Pay Date"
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
         TabIndex        =   16
         Top             =   1080
         Width           =   1305
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "To"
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
         Left            =   1410
         TabIndex        =   15
         Top             =   1500
         Width           =   375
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
         Index           =   0
         Left            =   1710
         TabIndex        =   10
         Top             =   660
         Width           =   255
      End
      Begin VB.Label lblSubDept 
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
         TabIndex        =   9
         Top             =   660
         Width           =   1425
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
         TabIndex        =   8
         Top             =   240
         Width           =   1215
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
         Left            =   1710
         TabIndex        =   7
         Top             =   240
         Width           =   255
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
      Left            =   3060
      TabIndex        =   4
      Top             =   4500
      Width           =   1665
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
      Left            =   2130
      TabIndex        =   5
      Top             =   4500
      Width           =   885
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   22
      Top             =   4320
      Width           =   4935
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Mat Leave Benefit Report"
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
      Left            =   60
      TabIndex        =   21
      Top             =   240
      Width           =   3885
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   20
      Top             =   0
      Width           =   4935
   End
End
Attribute VB_Name = "frmRptMatLeaveBenifit"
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

Dim strStatus As String, strFirstDate As String, strLastDate As String

If Len(txtFirstDate) = 0 Then
  MsgBox "Type From Date", vbInformation, cnstMsgInfo
  txtFirstDate.SetFocus
  Exit Sub
End If
If Len(txtLastDate) = 0 Then
  MsgBox "Type To Date", vbInformation, cnstMsgInfo
  txtLastDate.SetFocus
  Exit Sub
End If

strFirstDate = Format(txtFirstDate, cnstDtFrmtQ)
strLastDate = Format(txtLastDate, cnstDtFrmtQ)
strStatus = UCase("Payment Date  from  " & txtFirstDate.Text & " To " & txtLastDate.Text)

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

If optSummary.Value = True Then
  StrRecord = "SELECT TotalEmp FROM Temp_Summary;"
Else
  StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
End If
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

If optSummary.Value = True Then
  If Len(cboDept) = 0 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(TotalEmp,TotalWorkDay,WEarned,TotalOTHours,OTAmount,OthersE,OthersD,TotalAmount,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName)" _
          & " SELECT Count(Mat_Leave_Benifit.EmployeeCode) AS TotalEmp,Sum(Mat_Leave_Benifit.PreDay) AS TotalPreDay,Sum(Mat_Leave_Benifit.PreAmount) AS TPreAmount,Sum(Mat_Leave_Benifit.PostDay) AS TotalPostDay," _
          & " Sum(Mat_Leave_Benifit.PostAmount) AS TPostAmount,Sum(Mat_Leave_Benifit.Others) AS TotalOthers,Sum(Mat_Leave_Benifit.TDeduc) AS TTotalDeduc,Sum(Mat_Leave_Benifit.TotalAmount) AS TTotalAmount," _
          & " Sum(Mat_Leave_Benifit.FiveH) AS TotalFiveH,Sum(Mat_Leave_Benifit.OneH) AS TotalOneH,Sum(Mat_Leave_Benifit.Fifty) AS TotalFifty,Sum(Mat_Leave_Benifit.Twenty) AS TotalTwenty," _
          & " Sum(Mat_Leave_Benifit.Ten) AS TotalTen,Sum(Mat_Leave_Benifit.Five) AS TotalFive,Sum(Mat_Leave_Benifit.Two) AS TotalTwo,Sum(Mat_Leave_Benifit.One) AS TotalOne,Mat_Leave_Benifit.DeptName," _
          & " Mat_Leave_Benifit.SubDeptName,Company_Information.Name FROM Company_Information INNER JOIN Mat_Leave_Benifit ON Company_Information.ID = Mat_Leave_Benifit.ComID WHERE (((Mat_Leave_Benifit.PayDate)" _
          & " Between '" & strFirstDate & "' And '" & strLastDate & "') AND ((Mat_Leave_Benifit.ComID)=" & CompanyID & ")) GROUP BY Mat_Leave_Benifit.DeptName,Mat_Leave_Benifit.SubDeptName,Company_Information.Name;"

  Else
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(TotalEmp,TotalWorkDay,WEarned,TotalOTHours,OTAmount,OthersE,OthersD,TotalAmount,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,DeptName,SubDeptName,ComName)" _
          & " SELECT Count(Mat_Leave_Benifit.EmployeeCode) AS TotalEmp,Sum(Mat_Leave_Benifit.PreDay) AS TotalPreDay,Sum(Mat_Leave_Benifit.PreAmount) AS TPreAmount,Sum(Mat_Leave_Benifit.PostDay) AS TotalPostDay," _
          & " Sum(Mat_Leave_Benifit.PostAmount) AS TPostAmount,Sum(Mat_Leave_Benifit.Others) AS TotalOthers,Sum(Mat_Leave_Benifit.TDeduc) AS TTotalDeduc,Sum(Mat_Leave_Benifit.TotalAmount) AS TTotalAmount," _
          & " Sum(Mat_Leave_Benifit.FiveH) AS TotalFiveH,Sum(Mat_Leave_Benifit.OneH) AS TotalOneH,Sum(Mat_Leave_Benifit.Fifty) AS TotalFifty,Sum(Mat_Leave_Benifit.Twenty) AS TotalTwenty," _
          & " Sum(Mat_Leave_Benifit.Ten) AS TotalTen,Sum(Mat_Leave_Benifit.Five) AS TotalFive,Sum(Mat_Leave_Benifit.Two) AS TotalTwo,Sum(Mat_Leave_Benifit.One) AS TotalOne,Mat_Leave_Benifit.DeptName," _
          & " Mat_Leave_Benifit.SubDeptName,Company_Information.Name FROM Company_Information INNER JOIN Mat_Leave_Benifit ON Company_Information.ID = Mat_Leave_Benifit.ComID WHERE (((Mat_Leave_Benifit.PayDate)" _
          & " Between '" & strFirstDate & "' And '" & strLastDate & "') AND ((Mat_Leave_Benifit.ComID)=" & CompanyID & ")) GROUP BY Mat_Leave_Benifit.DeptName,Mat_Leave_Benifit.SubDeptName,Company_Information.Name" _
          & " HAVING (((Mat_Leave_Benifit.DeptName)='" & cboDept.Text & "'));"
  End If

Else
  If Len(cboDept) = 0 And Len(cboSubDept) = 0 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,Month,Year,EmpName,Designation,JoiningDate,Basic,HouseRent,Medical,Transport,SpAllow,RatePay," _
          & " AttenDays,WEarned,FoodDays,FoodPay,OthersE,OthersD,NetPayTK,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,IncrDate,SubSubDept,GradeNo,DeptName,SubDeptName,ComName,Address)" _
          & " SELECT Mat_Leave_Benifit.EmployeeCode,Mat_Leave_Benifit.Month,Mat_Leave_Benifit.Year,Employee_Information.Name,Employee_Information.Designation,Employee_Information.JoiningDate," _
          & " Salary_And_Wages.Basic,Salary_And_Wages.HouseRent,Salary_And_Wages.Medical,Salary_And_Wages.Transport,Salary_And_Wages.SpAllow,Salary_And_Wages.RatePay,Mat_Leave_Benifit.PreDay," _
          & " Mat_Leave_Benifit.PreAmount,Mat_Leave_Benifit.PostDay,Mat_Leave_Benifit.PostAmount,Mat_Leave_Benifit.Others,Mat_Leave_Benifit.TDeduc,Mat_Leave_Benifit.TotalAmount," _
          & " Mat_Leave_Benifit.FiveH,Mat_Leave_Benifit.OneH,Mat_Leave_Benifit.Fifty,Mat_Leave_Benifit.Twenty,Mat_Leave_Benifit.Ten,Mat_Leave_Benifit.Five,Mat_Leave_Benifit.Two,Mat_Leave_Benifit.One," _
          & " Mat_Leave_Benifit.PayDate,Mat_Leave_Benifit.MemoNo,Mat_Leave_Benifit.MemoDate,Mat_Leave_Benifit.DeptName,Mat_Leave_Benifit.SubDeptName,Company_Information.Name AS CompName," _
          & " Company_Information.Address FROM ((Company_Information INNER JOIN Mat_Leave_Benifit ON Company_Information.ID = Mat_Leave_Benifit.ComID) INNER JOIN Employee_Information" _
          & " ON (Mat_Leave_Benifit.EmployeeCode = Employee_Information.EmployeeCode) AND (Mat_Leave_Benifit.ComID = Employee_Information.ComID)) INNER JOIN Salary_And_Wages" _
          & " ON (Mat_Leave_Benifit.Year = Salary_And_Wages.Year) AND (Mat_Leave_Benifit.Month = Salary_And_Wages.Month) AND (Mat_Leave_Benifit.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
          & " AND (Mat_Leave_Benifit.ComID = Salary_And_Wages.ComID) WHERE (((Mat_Leave_Benifit.PayDate) Between '" & strFirstDate & "' And '" & strLastDate & "')" _
          & " AND ((Mat_Leave_Benifit.ComID)=" & CompanyID & "))ORDER BY Mat_Leave_Benifit.EmployeeCode;"
  
  ElseIf Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,Month,Year,EmpName,Designation,JoiningDate,Basic,HouseRent,Medical,Transport,SpAllow,RatePay," _
          & " AttenDays,WEarned,FoodDays,FoodPay,OthersE,OthersD,NetPayTK,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,IncrDate,SubSubDept,GradeNo,DeptName,SubDeptName,ComName,Address)" _
          & " SELECT Mat_Leave_Benifit.EmployeeCode,Mat_Leave_Benifit.Month,Mat_Leave_Benifit.Year,Employee_Information.Name,Employee_Information.Designation,Employee_Information.JoiningDate," _
          & " Salary_And_Wages.Basic,Salary_And_Wages.HouseRent,Salary_And_Wages.Medical,Salary_And_Wages.Transport,Salary_And_Wages.SpAllow,Salary_And_Wages.RatePay,Mat_Leave_Benifit.PreDay," _
          & " Mat_Leave_Benifit.PreAmount,Mat_Leave_Benifit.PostDay,Mat_Leave_Benifit.PostAmount,Mat_Leave_Benifit.Others,Mat_Leave_Benifit.TDeduc,Mat_Leave_Benifit.TotalAmount," _
          & " Mat_Leave_Benifit.FiveH,Mat_Leave_Benifit.OneH,Mat_Leave_Benifit.Fifty,Mat_Leave_Benifit.Twenty,Mat_Leave_Benifit.Ten,Mat_Leave_Benifit.Five,Mat_Leave_Benifit.Two,Mat_Leave_Benifit.One," _
          & " Mat_Leave_Benifit.PayDate,Mat_Leave_Benifit.MemoNo,Mat_Leave_Benifit.MemoDate,Mat_Leave_Benifit.DeptName,Mat_Leave_Benifit.SubDeptName,Company_Information.Name AS CompName," _
          & " Company_Information.Address FROM ((Company_Information INNER JOIN Mat_Leave_Benifit ON Company_Information.ID = Mat_Leave_Benifit.ComID) INNER JOIN Employee_Information" _
          & " ON (Mat_Leave_Benifit.EmployeeCode = Employee_Information.EmployeeCode) AND (Mat_Leave_Benifit.ComID = Employee_Information.ComID)) INNER JOIN Salary_And_Wages" _
          & " ON (Mat_Leave_Benifit.Year = Salary_And_Wages.Year) AND (Mat_Leave_Benifit.Month = Salary_And_Wages.Month) AND (Mat_Leave_Benifit.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
          & " AND (Mat_Leave_Benifit.ComID = Salary_And_Wages.ComID) WHERE (((Mat_Leave_Benifit.PayDate) Between '" & strFirstDate & "' And '" & strLastDate & "')" _
          & " AND ((Mat_Leave_Benifit.DeptName)='" & cboDept.Text & "') AND ((Mat_Leave_Benifit.ComID)=" & CompanyID & "))ORDER BY Mat_Leave_Benifit.EmployeeCode;"

  Else 'If Len(cboDept) <> 0 And Len(cboSubDept) <> 0 Then
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,Month,Year,EmpName,Designation,JoiningDate,Basic,HouseRent,Medical,Transport,SpAllow,RatePay," _
          & " AttenDays,WEarned,FoodDays,FoodPay,OthersE,OthersD,NetPayTK,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,IncrDate,SubSubDept,GradeNo,DeptName,SubDeptName,ComName,Address)" _
          & " SELECT Mat_Leave_Benifit.EmployeeCode,Mat_Leave_Benifit.Month,Mat_Leave_Benifit.Year,Employee_Information.Name,Employee_Information.Designation,Employee_Information.JoiningDate," _
          & " Salary_And_Wages.Basic,Salary_And_Wages.HouseRent,Salary_And_Wages.Medical,Salary_And_Wages.Transport,Salary_And_Wages.SpAllow,Salary_And_Wages.RatePay,Mat_Leave_Benifit.PreDay," _
          & " Mat_Leave_Benifit.PreAmount,Mat_Leave_Benifit.PostDay,Mat_Leave_Benifit.PostAmount,Mat_Leave_Benifit.Others,Mat_Leave_Benifit.TDeduc,Mat_Leave_Benifit.TotalAmount," _
          & " Mat_Leave_Benifit.FiveH,Mat_Leave_Benifit.OneH,Mat_Leave_Benifit.Fifty,Mat_Leave_Benifit.Twenty,Mat_Leave_Benifit.Ten,Mat_Leave_Benifit.Five,Mat_Leave_Benifit.Two,Mat_Leave_Benifit.One," _
          & " Mat_Leave_Benifit.PayDate,Mat_Leave_Benifit.MemoNo,Mat_Leave_Benifit.MemoDate,Mat_Leave_Benifit.DeptName,Mat_Leave_Benifit.SubDeptName,Company_Information.Name AS CompName," _
          & " Company_Information.Address FROM ((Company_Information INNER JOIN Mat_Leave_Benifit ON Company_Information.ID = Mat_Leave_Benifit.ComID) INNER JOIN Employee_Information" _
          & " ON (Mat_Leave_Benifit.EmployeeCode = Employee_Information.EmployeeCode) AND (Mat_Leave_Benifit.ComID = Employee_Information.ComID)) INNER JOIN Salary_And_Wages" _
          & " ON (Mat_Leave_Benifit.Year = Salary_And_Wages.Year) AND (Mat_Leave_Benifit.Month = Salary_And_Wages.Month) AND (Mat_Leave_Benifit.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
          & " AND (Mat_Leave_Benifit.ComID = Salary_And_Wages.ComID) WHERE (((Mat_Leave_Benifit.PayDate) Between '" & strFirstDate & "' And '" & strLastDate & "')" _
          & " AND ((Mat_Leave_Benifit.DeptName)='" & cboDept.Text & "') AND ((Mat_Leave_Benifit.SubDeptName)='" & cboSubDept.Text & "') AND ((Mat_Leave_Benifit.ComID)=" & CompanyID & "))ORDER BY Mat_Leave_Benifit.EmployeeCode;"
  End If
End If

MainConn.BeginTrans

MainComm.Execute

If optSummary.Value = True Then
  StrRecord = "SELECT TotalEmp FROM Temp_Summary;"
Else
  StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
End If
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

If boJRMgt = False And optSummary.Value = False Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE Left(EmployeeCode,2)='JR';"
  MainComm.Execute
End If

If optSummary.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET Address='" & strStatus & "';"
  MainComm.Execute
Else
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Status='" & strStatus & "',GradeNo = LEFT([GradeNo],11);"
  MainComm.Execute
End If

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
    
If chkList.Value = 1 Then
Set Report = Appl.OpenReport(ReportPath & "mat leave list.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "mat leave list.rpt"
Else
  If optSheet.Value = True Then
  Set Report = Appl.OpenReport(ReportPath & "mat leave sheet.rpt")
'    CrystalReport1.ReportFileName = ReportPath + "mat leave sheet.rpt"
  ElseIf optPaySlip.Value = True Then
  Set Report = Appl.OpenReport(ReportPath & "mat leave pay slip.rpt")
'    CrystalReport1.ReportFileName = ReportPath + "mat leave pay slip.rpt"
  Else
  Set Report = Appl.OpenReport(ReportPath & "mat leave summary.rpt")
'    CrystalReport1.ReportFileName = ReportPath + "mat leave summary.rpt"
  End If
End If
'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set r = Nothing

If optSummary.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
Else
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
End If
MainComm.Execute

End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Maternity Leave Benefit"
  DeptName cboDept
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptMatLeaveBenifit = Nothing
End Sub
Private Sub txtFirstDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFirstDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtFirstDate_LostFocus()
  If Len(txtFirstDate) = 0 Then Exit Sub
  txtFirstDate.Text = FormatDate(txtFirstDate)
  txtLastDate.Text = txtFirstDate.Text
End Sub
Private Sub txtLastDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtLastDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtLastDate_LostFocus()
  txtLastDate.Text = FormatDate(txtLastDate)
End Sub
