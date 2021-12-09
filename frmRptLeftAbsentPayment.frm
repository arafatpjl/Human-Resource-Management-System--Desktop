VERSION 5.00
Begin VB.Form frmRptLeftAbsentPayment 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5902
   ClientLeft      =   3211
   ClientTop       =   2470
   ClientWidth     =   6188
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   15.63
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmRptLeftAbsentPayment.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5902
   ScaleWidth      =   6188
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   2835
      Left            =   120
      TabIndex        =   11
      Top             =   2040
      Width           =   5895
      Begin VB.TextBox txtTo 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Height          =   315
         Left            =   2460
         TabIndex        =   17
         Top             =   960
         Width           =   2775
      End
      Begin VB.TextBox txtFrom 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Height          =   315
         Left            =   2460
         TabIndex        =   16
         Top             =   480
         Width           =   2775
      End
      Begin VB.ComboBox cboSubDept 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Height          =   315
         Left            =   2490
         Sorted          =   -1  'True
         TabIndex        =   15
         Top             =   1920
         Width           =   2775
      End
      Begin VB.ComboBox cboDept 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Height          =   315
         Left            =   2490
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   1440
         Width           =   2775
      End
      Begin VB.CheckBox chkFraction 
         Caption         =   "Show Fraction Report"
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
         Height          =   225
         Left            =   510
         TabIndex        =   13
         Top             =   2400
         Width           =   1905
      End
      Begin VB.CheckBox chkPaySlip 
         Caption         =   "Show Pay Slip"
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
         Height          =   225
         Left            =   2550
         TabIndex        =   12
         Top             =   2400
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Payment Date From"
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
         Left            =   480
         TabIndex        =   25
         Top             =   480
         Width           =   1695
      End
      Begin VB.Label lblFrom1 
         Alignment       =   2  'Center
         Caption         =   ":"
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
         Height          =   255
         Index           =   2
         Left            =   2220
         TabIndex        =   24
         Top             =   480
         Width           =   255
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         Caption         =   ":"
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
         Left            =   2220
         TabIndex        =   23
         Top             =   960
         Width           =   255
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "To"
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
         Left            =   1740
         TabIndex        =   22
         Top             =   960
         Width           =   435
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   ":"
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
         Height          =   255
         Index           =   0
         Left            =   2250
         TabIndex        =   21
         Top             =   1920
         Width           =   255
      End
      Begin VB.Label lblSubDept 
         Caption         =   "Sub Department"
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
         Left            =   510
         TabIndex        =   20
         Top             =   1920
         Width           =   1455
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   ":"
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
         Height          =   255
         Index           =   1
         Left            =   2250
         TabIndex        =   19
         Top             =   1440
         Width           =   255
      End
      Begin VB.Label lblDept 
         Caption         =   "Department"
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
         Left            =   510
         TabIndex        =   18
         Top             =   1440
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   3855
      Begin VB.CheckBox chkJun16 
         Caption         =   "June 2016"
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
         Height          =   390
         Left            =   2444
         TabIndex        =   27
         Top             =   480
         Width           =   1183
      End
      Begin VB.CheckBox ChkAck 
         Caption         =   "Acknowledgement"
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
         Height          =   390
         Left            =   360
         TabIndex        =   26
         Top             =   480
         Width           =   1937
      End
      Begin VB.OptionButton optAbsent 
         Caption         =   "Absent"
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
         Height          =   255
         Left            =   1469
         TabIndex        =   7
         Top             =   240
         Width           =   945
      End
      Begin VB.OptionButton optleft 
         Caption         =   "Left"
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
         Height          =   255
         Left            =   360
         TabIndex        =   6
         Top             =   240
         Value           =   -1  'True
         Width           =   728
      End
   End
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
      Height          =   915
      Left            =   4050
      TabIndex        =   2
      Top             =   1080
      Width           =   1965
      Begin VB.OptionButton OptDept 
         Caption         =   "Particular Dept."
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
         Height          =   255
         Left            =   240
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   480
         Width           =   1665
      End
      Begin VB.OptionButton OptAll 
         Caption         =   "All Dept. "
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
         Height          =   255
         Left            =   240
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   180
         Value           =   -1  'True
         Width           =   1035
      End
   End
   Begin VB.CommandButton cmdPrint 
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
      Height          =   405
      Left            =   4260
      TabIndex        =   0
      Top             =   5280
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
      Height          =   405
      Left            =   2970
      TabIndex        =   1
      Top             =   5280
      Width           =   1095
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   6240
      Y1              =   4980
      Y2              =   4980
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      ForeColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   10
      Top             =   4980
      Width           =   6255
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Left\Absent Payment Report "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   240
      Width           =   5175
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   6255
   End
End
Attribute VB_Name = "frmRptLeftAbsentPayment"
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

Dim strBeginDate As String, strEndDate As String, strCashPay As String
Dim V_OneT As Long, V_FiveH As Long, V_OneH As Integer, V_Fifty As Integer, V_Twenty As Integer
Dim V_Ten As Integer, V_Five As Integer, V_Two As Integer, V_One As Integer, dblNetPay As Double
Dim optEmp As Integer

    If OptDept.Value = True And Len(cboDept) = 0 Then
        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
        Exit Sub
    End If
    If Len(txtFrom) = 0 Then
        MsgBox "Type From Payment Date", vbInformation, cnstMsgInfo
        txtFrom.SetFocus
        Exit Sub
    End If
    If Len(txtTo) = 0 Then
        MsgBox "Type To Payment Date", vbInformation, cnstMsgInfo
        txtTo.SetFocus
        Exit Sub
    End If

    strBeginDate = Format(txtFrom, cnstDtFrmtQ)
    strEndDate = Format(txtTo, cnstDtFrmtQ)
    
    On Error GoTo ErrorHandler
'    Screen.MousePointer = vbHourglass

    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
   ' If optCash.Value = True Then strCashPay = "Y" Else strCashPay = "N"
    If optleft.Value = True Then optEmp = 1 Else optEmp = 0
    MainConn.BeginTrans
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Recruit_Information;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
    MainComm.Execute

    If OptAll.Value = True Then
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Recruit_Information(JoiningDate,EmpCode,Designation,District,CurrRate,CurrBasic,CurrOthers,ELAmount,OneH,CurrSPAllow," _
            & " CurrMedical,CurrHRent,OthersD,Department,[Section],ComName,Address,Othadd,cash) SELECT Left_Absent_Payment.PayDate,Left_Absent_Payment.EmpCode,Left_Absent_Payment.Month," _
            & " Left_Absent_Payment.Year,Left_Absent_Payment.Salary,Left_Absent_Payment.OT,Left_Absent_Payment.Bonus,Left_Absent_Payment.ELPay,Left_Absent_Payment.AddFracD,Left_Absent_Payment.IDCardD," _
            & " Left_Absent_Payment.UniformD,Left_Absent_Payment.NoticePayD,Left_Absent_Payment.OthersD,Left_Absent_Payment.DeptName,Left_Absent_Payment.SubDeptName,Company_Information.Name," _
            & " Company_Information.Address,Othadd,cashpay FROM Company_Information INNER JOIN Left_Absent_Payment ON Company_Information.ID = Left_Absent_Payment.ComID" _
            & " WHERE Left_Absent_Payment.PayDate Between '" & strBeginDate & "' And '" & strEndDate & "' AND Left_Absent_Payment.ComID = " & CompanyID & " AND Left_Absent_Payment.absent = " & optEmp & ";"
    Else
        If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
              MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Recruit_Information(JoiningDate,EmpCode,Designation,District,CurrRate,CurrBasic,CurrOthers,ELAmount,OneH,CurrSPAllow," _
                    & " CurrMedical,CurrHRent,OthersD,Department,[Section],ComName,Address,Othadd,cash) SELECT Left_Absent_Payment.PayDate,Left_Absent_Payment.EmpCode,Left_Absent_Payment.Month," _
                    & " Left_Absent_Payment.Year,Left_Absent_Payment.Salary,Left_Absent_Payment.OT,Left_Absent_Payment.Bonus,Left_Absent_Payment.ELPay,Left_Absent_Payment.AddFracD,Left_Absent_Payment.IDCardD," _
                    & " Left_Absent_Payment.UniformD,Left_Absent_Payment.NoticePayD,Left_Absent_Payment.OthersD,Left_Absent_Payment.DeptName,Left_Absent_Payment.SubDeptName,Company_Information.Name,Company_Information.Address,Othadd,cashpay" _
                    & " FROM Company_Information INNER JOIN Left_Absent_Payment ON Company_Information.ID = Left_Absent_Payment.ComID WHERE Left_Absent_Payment.PayDate Between '" & strBeginDate & "' And '" & strEndDate & "'" _
                    & " AND Left_Absent_Payment.DeptName = '" & cboDept.Text & "' AND Left_Absent_Payment.ComID = " & CompanyID & " AND Left_Absent_Payment.absent = " & optEmp & ";"
        Else
              MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Recruit_Information(JoiningDate,EmpCode,Designation,District,CurrRate,CurrBasic,CurrOthers,ELAmount,OneH,CurrSPAllow," _
                    & " CurrMedical,CurrHRent,OthersD,Department,[Section],ComName,Address,Othadd,cash) SELECT Left_Absent_Payment.PayDate,Left_Absent_Payment.EmpCode,Left_Absent_Payment.Month," _
                    & " Left_Absent_Payment.Year,Left_Absent_Payment.Salary,Left_Absent_Payment.OT,Left_Absent_Payment.Bonus,Left_Absent_Payment.ELPay,Left_Absent_Payment.AddFracD,Left_Absent_Payment.IDCardD," _
                    & " Left_Absent_Payment.UniformD,Left_Absent_Payment.NoticePayD,Left_Absent_Payment.OthersD,Left_Absent_Payment.DeptName,Left_Absent_Payment.SubDeptName,Company_Information.Name,Company_Information.Address,Othadd,cashpay" _
                    & " FROM Company_Information INNER JOIN Left_Absent_Payment ON Company_Information.ID = Left_Absent_Payment.ComID WHERE Left_Absent_Payment.PayDate Between '" & strBeginDate & "' And '" & strEndDate & "'" _
                    & " AND Left_Absent_Payment.DeptName = '" & cboDept.Text & "' AND Left_Absent_Payment.SubDeptName = '" & cboSubDept.Text & "' AND Left_Absent_Payment.ComID = " & CompanyID & " AND Left_Absent_Payment.absent = " & optEmp & ";"
        End If
    End If
    MainComm.Execute

    If boJRMgt = False Then
      MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Recruit_Information WHERE Left(EmpCode,2)='JR';"
      MainComm.Execute
    End If

    '=== For Total Pkts ==='
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET TotalEmp=0;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET TotalEmp=1 WHERE CurrRate=1;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET TotalEmp = (Temp_Recruit_Information.TotalEmp)+1 WHERE CurrBasic=1;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET TotalEmp = (Temp_Recruit_Information.TotalEmp)+1 WHERE CurrOthers=1;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET TotalEmp = (Temp_Recruit_Information.TotalEmp)+1 WHERE ELAmount=1;"
    MainComm.Execute
    
''    StrRecord = "SELECT Salary_And_Wages.FracPayD,Left_Absent_Payment.EmpCode,Left_Absent_Payment.Month,Left_Absent_Payment.Year FROM Temp_Recruit_Information" _
''              & " INNER JOIN (Left_Absent_Payment INNER JOIN Salary_And_Wages ON (Left_Absent_Payment.Year = Salary_And_Wages.Year) AND (Left_Absent_Payment.Month = Salary_And_Wages.Month)" _
''              & " AND (Left_Absent_Payment.EmpCode = Salary_And_Wages.EmployeeCode) AND (Left_Absent_Payment.ComID = Salary_And_Wages.ComID)) ON (Temp_Recruit_Information.District = Salary_And_Wages.Year)" _
''              & " AND (Temp_Recruit_Information.Designation = Salary_And_Wages.Month) AND (Temp_Recruit_Information.EmpCode = Salary_And_Wages.EmployeeCode)" _
''              & " WHERE (((Temp_Recruit_Information.CurrRate)=1) AND ((Temp_Recruit_Information.OneH)=1) AND ((Left_Absent_Payment.ComID)=" & CompanyID & "));"
''    r.Open StrRecord, MainConn, adOpenStatic
''    If r.EOF = False And r.BOF = False Then
''        Do Until r.EOF
''            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET AddFracD='" & r![FracPayD] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (Designation='" & r![Month] & "') AND (District='" & r![Year] & "'));"
''            MainComm.Execute
''            r.MoveNext
''        Loop
''    End If
''    r.Close

    If chkJun16.Value = 1 Then
      StrRecord = "SELECT Salary_And_Wages_June16.NetPayTK,Left_Absent_Payment.EmpCode,Left_Absent_Payment.Month,Left_Absent_Payment.Year FROM Temp_Recruit_Information" _
                & " INNER JOIN (Left_Absent_Payment INNER JOIN Salary_And_Wages_June16 ON (Left_Absent_Payment.Year = Salary_And_Wages_June16.Year) AND (Left_Absent_Payment.Month = Salary_And_Wages_June16.Month)" _
                & " AND (Left_Absent_Payment.EmpCode = Salary_And_Wages_June16.EmployeeCode) AND (Left_Absent_Payment.ComID = Salary_And_Wages_June16.ComID)) ON (Temp_Recruit_Information.District = Salary_And_Wages_June16.Year)" _
                & " AND (Temp_Recruit_Information.Designation = Salary_And_Wages_June16.Month) AND (Temp_Recruit_Information.EmpCode = Salary_And_Wages_June16.EmployeeCode)" _
                & " WHERE (((Temp_Recruit_Information.CurrRate)=1) AND ((Left_Absent_Payment.ComID)=" & CompanyID & "));"
    Else
      StrRecord = "SELECT Salary_And_Wages.NetPayTK,Left_Absent_Payment.EmpCode,Left_Absent_Payment.Month,Left_Absent_Payment.Year FROM Temp_Recruit_Information" _
                & " INNER JOIN (Left_Absent_Payment INNER JOIN Salary_And_Wages ON (Left_Absent_Payment.Year = Salary_And_Wages.Year) AND (Left_Absent_Payment.Month = Salary_And_Wages.Month)" _
                & " AND (Left_Absent_Payment.EmpCode = Salary_And_Wages.EmployeeCode) AND (Left_Absent_Payment.ComID = Salary_And_Wages.ComID)) ON (Temp_Recruit_Information.District = Salary_And_Wages.Year)" _
                & " AND (Temp_Recruit_Information.Designation = Salary_And_Wages.Month) AND (Temp_Recruit_Information.EmpCode = Salary_And_Wages.EmployeeCode)" _
                & " WHERE (((Temp_Recruit_Information.CurrRate)=1) AND ((Left_Absent_Payment.ComID)=" & CompanyID & "));"
    End If
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrRate='" & r![NetPayTK] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (Designation='" & r![Month] & "') AND (District='" & r![Year] & "'));"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close
    
    StrRecord = "SELECT Overtime_Entry.FracPayOTD,Left_Absent_Payment.EmpCode,Left_Absent_Payment.Month,Left_Absent_Payment.Year FROM Temp_Recruit_Information" _
              & " INNER JOIN (Left_Absent_Payment INNER JOIN Overtime_Entry ON (Left_Absent_Payment.Year = Overtime_Entry.Year) AND (Left_Absent_Payment.Month = Overtime_Entry.Month)" _
              & " AND (Left_Absent_Payment.EmpCode = Overtime_Entry.EmployeeCode) AND (Left_Absent_Payment.ComID = Overtime_Entry.ComID)) ON (Temp_Recruit_Information.District = Overtime_Entry.Year)" _
              & " AND (Temp_Recruit_Information.Designation = Overtime_Entry.Month) AND (Temp_Recruit_Information.EmpCode = Overtime_Entry.EmployeeCode)" _
              & " WHERE (((Temp_Recruit_Information.CurrBasic)=1) AND ((Temp_Recruit_Information.OneH)=1) AND ((Left_Absent_Payment.ComID)=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET AddFracD=[AddFracD]+'" & r![FracPayOTD] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (Designation='" & r![Month] & "') AND (District='" & r![Year] & "'));"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close

    StrRecord = "SELECT Overtime_Entry.NetPayTK,Left_Absent_Payment.EmpCode,Left_Absent_Payment.Month,Left_Absent_Payment.Year FROM Temp_Recruit_Information" _
              & " INNER JOIN (Left_Absent_Payment INNER JOIN Overtime_Entry ON (Left_Absent_Payment.Year = Overtime_Entry.Year) AND (Left_Absent_Payment.Month = Overtime_Entry.Month)" _
              & " AND (Left_Absent_Payment.EmpCode = Overtime_Entry.EmployeeCode) AND (Left_Absent_Payment.ComID = Overtime_Entry.ComID)) ON (Temp_Recruit_Information.District = Overtime_Entry.Year)" _
              & " AND (Temp_Recruit_Information.Designation = Overtime_Entry.Month) AND (Temp_Recruit_Information.EmpCode = Overtime_Entry.EmployeeCode)" _
              & " WHERE (((Temp_Recruit_Information.CurrBasic)=1) AND ((Left_Absent_Payment.ComID)=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      Do Until r.EOF
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrBasic='" & r![NetPayTK] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (Designation='" & r![Month] & "') AND (District='" & r![Year] & "'));"
        MainComm.Execute
        r.MoveNext
      Loop
    End If
    r.Close
    
    StrRecord = "SELECT Bonus_Entry.Basic,Left_Absent_Payment.EmpCode,Left_Absent_Payment.Month,Left_Absent_Payment.Year FROM Temp_Recruit_Information" _
              & " INNER JOIN (Left_Absent_Payment INNER JOIN Bonus_Entry ON (Left_Absent_Payment.Year = Bonus_Entry.Year) AND (Left_Absent_Payment.Month = Bonus_Entry.Month)" _
              & " AND (Left_Absent_Payment.EmpCode = Bonus_Entry.EmployeeCode) AND (Left_Absent_Payment.ComID = Bonus_Entry.ComID)) ON (Temp_Recruit_Information.District = Bonus_Entry.Year)" _
              & " AND (Temp_Recruit_Information.Designation = Bonus_Entry.Month) AND (Temp_Recruit_Information.EmpCode = Bonus_Entry.EmployeeCode)" _
              & " WHERE (((Temp_Recruit_Information.CurrOthers)=1) AND ((Left_Absent_Payment.ComID)=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrOthers='" & r![BASIC] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (Designation='" & r![Month] & "') AND (District='" & r![Year] & "'));"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close

    StrRecord = "SELECT Emp_EL_Payment.NetAmount,Left_Absent_Payment.EmpCode,Left_Absent_Payment.Month,Left_Absent_Payment.Year,Emp_EL_Payment.Stamp FROM Temp_Recruit_Information" _
              & " INNER JOIN (Left_Absent_Payment INNER JOIN Emp_EL_Payment ON (Left_Absent_Payment.Year = Emp_EL_Payment.Year) AND (Left_Absent_Payment.EmpCode = Emp_EL_Payment.EmpCode)" _
              & " AND (Left_Absent_Payment.ComID = Emp_EL_Payment.ComID)) ON (Temp_Recruit_Information.District = Emp_EL_Payment.Year) AND (Temp_Recruit_Information.EmpCode = Emp_EL_Payment.EmpCode)" _
              & " WHERE (((Temp_Recruit_Information.ELAmount)=1) AND ((Left_Absent_Payment.ComID)=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET ELAmount='" & r![NetAmount] + r![Stamp] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (District='" & r![Year] & "'));"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close
''    '''''''''' FOR STAMP ONLY YEAR 2007
''        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET ELAmount = (ELAmount + 10) WHERE ELAmount > 1000;"
''        MainComm.Execute
''    '''''''''
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET ELAmount = 0 WHERE ELAmount IS NULL;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET OthersD = 0 WHERE OthersD IS NULL;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET AddFracD = 0 WHERE AddFracD IS NULL;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrRate=0 WHERE CurrRate=1;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrBasic=0 WHERE CurrBasic=1;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrOthers=0 WHERE CurrOthers=1;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET ELAmount=0 WHERE ELAmount=1;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET OneH=0 WHERE OneH=1;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET BeginDate='" & strBeginDate & "',EndDate='" & strEndDate & "';"
    MainComm.Execute

    StrRecord = "SELECT Employee_Information.EmployeeCode,Employee_Information.Name FROM Employee_Information INNER JOIN Temp_Recruit_Information ON Employee_Information.EmployeeCode = Temp_Recruit_Information.EmpCode" _
              & " Where (((Employee_Information.ComID) = " & CompanyID & ")) GROUP BY Employee_Information.EmployeeCode,Employee_Information.Name;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET Name='" & r![Name] & "' WHERE EmpCode='" & r![EmployeeCode] & "';"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close
    
    If chkJun16.Value = 1 Then
      StrRecord = "SELECT Salary_And_Wages_June16.EmployeeCode,Salary_And_Wages_June16.RATEPAY,Salary_And_Wages_June16.BASIC FROM Salary_And_Wages_June16 INNER JOIN Temp_Recruit_Information ON Salary_And_Wages_June16.EmployeeCode = Temp_Recruit_Information.EmpCode" _
                & " AND Salary_And_Wages_June16.YEAR = Temp_Recruit_Information.District AND Salary_And_Wages_June16.MONTH = Temp_Recruit_Information.Designation Where (((Salary_And_Wages_June16.ComID) = " & CompanyID & "));"
    Else
      StrRecord = "SELECT Salary_And_Wages.EmployeeCode,Salary_And_Wages.RATEPAY,Salary_And_Wages.BASIC FROM Salary_And_Wages INNER JOIN Temp_Recruit_Information ON Salary_And_Wages.EmployeeCode = Temp_Recruit_Information.EmpCode" _
                & " AND Salary_And_Wages.YEAR = Temp_Recruit_Information.District AND Salary_And_Wages.MONTH = Temp_Recruit_Information.Designation Where (((Salary_And_Wages.ComID) = " & CompanyID & "));"
    End If
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CURRATEOR=" & r![RatePay] & ",BASICOR=" & r![BASIC] & " WHERE EmpCode='" & r![EmployeeCode] & "';"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close
    
    '------
    
'    MainComm.CommandText = "SET NOCOUNT ON UPDATE  Temp_Recruit_Information SET Temp_Recruit_Information.Cash = dbo.Left_Absent_Payment.CashPay FROM dbo.Left_Absent_Payment INNER JOIN" _
'    & " dbo.Temp_Recruit_Information ON dbo.Left_Absent_Payment.EmpCode = dbo.Temp_Recruit_Information.EmpCode WHERE (dbo.Left_Absent_Payment.PayDate Between '" & strBeginDate & "' And '" & strEndDate & "');"
'    MainComm.Execute
    
        If chkPaySlip.Value = 0 Then
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET pktWages  = CurrRate WHERE cash='N' and BeginDate='" & strBeginDate & "' and EndDate='" & strEndDate & "';"
    MainComm.Execute
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET pktBonus  = CurrOthers WHERE cash='N' and BeginDate='" & strBeginDate & "' and EndDate='" & strEndDate & "';"
    MainComm.Execute

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET pktEL  = ELAmount WHERE cash='N' and BeginDate='" & strBeginDate & "' and EndDate='" & strEndDate & "';"
    MainComm.Execute

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET pktOT  = CurrBasic WHERE cash='N' and BeginDate='" & strBeginDate & "' and EndDate='" & strEndDate & "';"
    MainComm.Execute

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET  CurrRate = 0 WHERE cash='N' and BeginDate='" & strBeginDate & "' and EndDate='" & strEndDate & "';"
    MainComm.Execute
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrOthers = 0 WHERE cash='N' and BeginDate='" & strBeginDate & "' and EndDate='" & strEndDate & "';"
    MainComm.Execute

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET  ELAmount = 0  WHERE cash='N' and BeginDate='" & strBeginDate & "' and EndDate='" & strEndDate & "';"
    MainComm.Execute

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET  CurrBasic = 0  WHERE cash='N' and BeginDate='" & strBeginDate & "' and EndDate='" & strEndDate & "';"
    MainComm.Execute
    
    End If
    
    
   '''===================
    
  ' If optCash.Value = True Then  '---------------
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET FiveH = 0,ONEH = 0,FIFTY = 0,TWENTY = 0,TEN = 0,FIVE = 0,TWO = 0,ONE = 0 ;"
        MainComm.Execute
      
        StrRecord = "SELECT EmpCode,CurrRate,CurrBasic,CurrOthers,ELAmount,CurrSPAllow,CurrMedical,CurrHRent,OthersD,District,Designation,AddFracD,OTHADD,PKTOT,PKTEL,PKTBONUS,PKTWAGES FROM Temp_Recruit_Information;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF

               ''dblNetPay = (r![CurrRate] + r![CurrBasic] + r![CurrOthers] + r![ELAmount] + r![AddFracD] + r![Othadd] + r![PKTWAGES] + r![PKTEL] + r![PKTOT] + r![PKTBONUS]) - (r![CurrSPAllow] + r![CurrMedical] + r![CurrHRent] + r![OthersD])
               dblNetPay = (r![CurrRate] + r![CurrBasic] + r![CurrOthers] + r![ELAmount] + r![AddFracD] + r![Othadd] + r![PKTWAGES] + r![PKTEL] + r![PKTOT] + r![PKTBONUS]) - (r![CurrMedical] + r![CurrHRent] + r![OthersD])
               

                NoteCountingBonus dblNetPay, V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET OneT=" & V_OneT & ",FiveH=" & V_FiveH & ",OneH=" & V_OneH & ",Fifty=" & V_Fifty & ",Twenty=" & V_Twenty & ",Ten=" & V_Ten & "," _
                       & " Five=" & V_Five & ",Two=" & V_Two & ",One1=" & V_One & " WHERE ((EmpCode='" & r![empcode] & "') AND (District='" & r![District] & "') AND (Designation='" & r![Designation] & "'));"
                MainComm.Execute
             
                
                r.MoveNext
            Loop
        End If
        r.Close
   ' End If

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET Temp_Recruit_Information.One = Month_Name.SLNo FROM Temp_Recruit_Information INNER JOIN Month_Name ON Temp_Recruit_Information.Designation = Month_Name.Month;"
    MainComm.Execute
    
    '=== For Sub Report ==='
    
'    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
'    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Notecount;"
   MainComm.Execute



MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Notecount(Fiveh,Oneh,Fifty,Twenty,Ten,Five,Two,One) SELECT " _
            & " Sum(FiveH) AS TFiveH,Sum(OneH) AS TOneH,Sum(Fifty) AS TFifty,Sum(Twenty) AS TTwenty,Sum(Ten) AS TTen,Sum(Five) AS TFive,Sum(Two) AS TTwo,Sum(One1) AS TOne From Temp_Recruit_Information where cash='Y';"

MainComm.Execute

'MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Notecount(PFiveh,POneh,PFifty,PTwenty,PTen,PFive,PTwo,POne) SELECT " _
'            & " Sum(FiveH) AS TFiveH,Sum(OneH) AS TOneH,Sum(Fifty) AS TFifty,Sum(Twenty) AS TTwenty,Sum(Ten) AS TTen,Sum(Five) AS TFive,Sum(Two) AS TTwo,Sum(One) AS TOne From Temp_Recruit_Information where cash='N';"
'MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Notecount SET " _
& " Notecount.POneT=(SELECT SUM(OneT)From Temp_Recruit_Information where Temp_Recruit_Information.cash='N')," _
& " Notecount.PFiveh=(SELECT SUM(FiveH)From Temp_Recruit_Information where Temp_Recruit_Information.cash='N')," _
& " Notecount.POneh=(SELECT SUM(OneH)From Temp_Recruit_Information where Temp_Recruit_Information.cash='N')," _
& " Notecount.PFifty =(SELECT SUM(Fifty)From Temp_Recruit_Information where Temp_Recruit_Information.cash='N')," _
& " Notecount.PTwenty=(SELECT SUM(Twenty)From Temp_Recruit_Information where Temp_Recruit_Information.cash='N')," _
& " Notecount.PTen=(SELECT SUM(Ten)From Temp_Recruit_Information where Temp_Recruit_Information.cash='N')," _
& " Notecount.PFive=(SELECT SUM(Five)From Temp_Recruit_Information where Temp_Recruit_Information.cash='N')," _
& " Notecount.PTwo=(SELECT SUM(Two)From Temp_Recruit_Information where Temp_Recruit_Information.cash='N')," _
& " Notecount.POne=(SELECT SUM(One1)From Temp_Recruit_Information where Temp_Recruit_Information.cash='N');"
'& " From Temp_Recruit_Information,Notecount where Temp_Recruit_Information.cash='N';"
MainComm.Execute


'=== For Sub Report ==='
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
    MainComm.Execute
    
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(Year,Month,TotalEmp,TotalWorkDay,TotalOTHours,WEarned,OTAmount,FoodAmount,AttenBonus,OthersE,TransportD,OthersD,FoodAllow,FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One) SELECT District,Designation,Sum(TotalEmp) AS TotalPkts,SUM(OTHADD)AS ADDITION," _
            & " 0,Sum(pktWages) AS Salary,Sum(pktOT) AS OT,Sum(pktBonus) AS Bonus,Sum(pktEL) AS EL,Sum(CurrSPAllow) AS IDCard,Sum(CurrMedical) AS Uniform,Sum(CurrHRent) AS NoticePay,Sum(OthersD) AS OthersD,Sum(AddFracD) AS AddFracD,Sum(OneT) as TOneT,Sum(FiveH) AS TFiveH," _
            & " Sum(OneH) AS TOneH,Sum(Fifty) AS TFifty,Sum(Twenty) AS TTwenty,Sum(Ten) AS TTen,Sum(Five) AS TFive,Sum(Two) AS TTwo,Sum(One1) AS TOne From Temp_Recruit_Information WHERE cash='N' GROUP BY District,Designation;"
 
    MainComm.Execute
    

    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(Year,Month,TotalEmp,TotalWorkDay,TotalOTHours, WEarned,OTAmount,FoodAmount,AttenBonus,OthersE,TransportD,OthersD,FoodAllow,FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One) SELECT District,Designation,Sum(TotalEmp) AS TotalPkts,SUM(OTHADD)AS ADDITION," _
            & " 1,Sum(CurrRate) AS Salary,Sum(CurrBasic) AS OT,Sum(CurrOthers) AS Bonus,Sum(ELAmount) AS EL,Sum(CurrSPAllow) AS IDCard,Sum(CurrMedical) AS Uniform,Sum(CurrHRent) AS NoticePay,Sum(OthersD) AS OthersD,Sum(AddFracD) AS AddFracD,Sum(OneT) as TOneT,Sum(FiveH) AS TFiveH," _
            & " Sum(OneH) AS TOneH,Sum(Fifty) AS TFifty,Sum(Twenty) AS TTwenty,Sum(Ten) AS TTen,Sum(Five) AS TFive,Sum(Two) AS TTwo,Sum(One1) AS TOne From Temp_Recruit_Information WHERE cash='Y' GROUP BY District,Designation;"
 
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
    
    
    If chkFraction.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "left absent fraction.rpt")
'        CrystalReport1.ReportFileName = ReportPath + "left absent fraction.rpt"
    ElseIf chkPaySlip.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "left absent pay slip.rpt")
'        CrystalReport1.ReportFileName = ReportPath + "left absent pay slip.rpt"
    Else
        If optleft.Value = True And ChkAck.Value = 0 Then
        Set Report = Appl.OpenReport(ReportPath & "LeftWorkerPayment.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "LeftWorkerPayment.rpt"
        ElseIf optAbsent.Value = True And ChkAck.Value = 0 Then
        Set Report = Appl.OpenReport(ReportPath & "AbsentWorkerPayment.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "AbsentWorkerPayment.rpt"
         ElseIf ChkAck.Value = 1 And optAbsent.Value = True Then
         Set Report = Appl.OpenReport(ReportPath & "AcknoAbsentWorkerPayment.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "AcknoAbsentWorkerPayment.rpt"
         ElseIf ChkAck.Value = 1 And optleft.Value = True Then
         Set Report = Appl.OpenReport(ReportPath & "AcknoLeftWorkerPayment.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "AcknoLeftWorkerPayment.rpt"
        End If
    End If
'    CrystalReport1.PrintReport
Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
'    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Left && Absent Payment Sheet"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
  DeptName cboDept
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptLeftAbsentPayment = Nothing
End Sub
Private Sub txtFrom_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFrom_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtFrom_LostFocus()
  txtFrom.Text = FormatDate(txtFrom)
End Sub
Private Sub txtTo_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTo_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtTo_LostFocus()
  txtTo.Text = FormatDate(txtTo)
End Sub
