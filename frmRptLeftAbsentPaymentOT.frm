VERSION 5.00
Begin VB.Form frmRptLeftAbsentPaymentOT 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6240
   ClientLeft      =   3210
   ClientTop       =   2475
   ClientWidth     =   5820
   ControlBox      =   0   'False
   Icon            =   "frmRptLeftAbsentPaymentOT.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6240
   ScaleWidth      =   5820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   2895
      Left            =   120
      TabIndex        =   9
      Top             =   2280
      Width           =   5535
      Begin VB.TextBox txtTo 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Left            =   2220
         TabIndex        =   15
         Top             =   720
         Width           =   2775
      End
      Begin VB.TextBox txtFrom 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Left            =   2220
         TabIndex        =   14
         Top             =   240
         Width           =   2775
      End
      Begin VB.ComboBox cboSubDept 
         Appearance      =   0  'Flat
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
         Left            =   2250
         Sorted          =   -1  'True
         TabIndex        =   13
         Top             =   1680
         Width           =   2775
      End
      Begin VB.ComboBox cboDept 
         Appearance      =   0  'Flat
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
         Left            =   2250
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1200
         Width           =   2775
      End
      Begin VB.CheckBox chkFraction 
         Caption         =   "Show Fraction Report"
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
         Left            =   180
         TabIndex        =   11
         Top             =   2220
         Width           =   1905
      End
      Begin VB.CheckBox chkPaySlip 
         Caption         =   "Show Pay Slip"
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
         Left            =   180
         TabIndex        =   10
         Top             =   2460
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Payment Date From"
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
         TabIndex        =   23
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label lblFrom1 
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
         Left            =   1980
         TabIndex        =   22
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label11 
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
         Left            =   1980
         TabIndex        =   21
         Top             =   720
         Width           =   255
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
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
         Height          =   255
         Left            =   1500
         TabIndex        =   20
         Top             =   720
         Width           =   435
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
         Left            =   2010
         TabIndex        =   19
         Top             =   1680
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
         Left            =   270
         TabIndex        =   18
         Top             =   1680
         Width           =   1455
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
         Left            =   2010
         TabIndex        =   17
         Top             =   1200
         Width           =   255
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
         Left            =   270
         TabIndex        =   16
         Top             =   1200
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1065
      Left            =   120
      TabIndex        =   5
      Top             =   1200
      Width           =   3495
      Begin VB.OptionButton OptResign 
         Caption         =   "Resignation"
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
         Left            =   1920
         TabIndex        =   27
         Top             =   240
         Width           =   1455
      End
      Begin VB.CheckBox ChkAck 
         Caption         =   "Acknowledment"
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
         TabIndex        =   26
         Top             =   600
         Width           =   2655
      End
      Begin VB.OptionButton optabsent 
         Caption         =   "Absent"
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
         Top             =   240
         Width           =   1785
      End
      Begin VB.OptionButton optleft 
         Caption         =   "Left"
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
         TabIndex        =   6
         Top             =   240
         Value           =   -1  'True
         Width           =   885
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
      Height          =   1035
      Left            =   3720
      TabIndex        =   2
      Top             =   1200
      Width           =   1965
      Begin VB.OptionButton OptDept 
         Caption         =   "Particular Dept."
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
         Top             =   600
         Width           =   1665
      End
      Begin VB.OptionButton OptAll 
         Caption         =   "All Dept. "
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
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1035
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
      Left            =   3960
      TabIndex        =   0
      Top             =   5640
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
      Left            =   2880
      TabIndex        =   1
      Top             =   5640
      Width           =   975
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "Left\Absent Payment OT"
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
      Height          =   495
      Left            =   120
      TabIndex        =   25
      Top             =   240
      Width           =   5535
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   24
      Top             =   0
      Width           =   6135
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   8
      Top             =   5280
      Width           =   6135
   End
End
Attribute VB_Name = "frmRptLeftAbsentPaymentOT"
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
Dim V_Ten As Integer, V_Five As Integer, V_Two As Integer, V_One As Byte, dblNetPay As Double
Dim optEmp As Integer


    If Optdept.Value = True And Len(cboDept) = 0 Then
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
    
    'If optCash.Value = True Then strCashPay = "Y" Else strCashPay = "N"
    If optleft.Value = True Then optEmp = 1 Else If OptResign.Value = True Then optEmp = 2 Else optEmp = 0
    
    
    
    MainConn.BeginTrans
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Recruit_Information;"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
    MainComm.Execute

    If OptAll.Value = True Then
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Recruit_Information(JoiningDate,EmpCode,Designation,District,CurrRate,CurrBasic,CurrOthers,ELAmount,OneH,CurrSPAllow," _
            & " CurrMedical,NotPayD,OthersD,Department,[Section],ComName,Address,Othadd,cash) SELECT Left_Absent_PaymentOT.PayDate,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month," _
            & " Left_Absent_PaymentOT.Year,Left_Absent_PaymentOT.Salary,Left_Absent_PaymentOT.OT,Left_Absent_PaymentOT.Bonus,Left_Absent_PaymentOT.ELPay,Left_Absent_PaymentOT.AddFracD,Left_Absent_PaymentOT.IDCardD," _
            & " Left_Absent_PaymentOT.UniformD,Left_Absent_PaymentOT.NoticePayD,Left_Absent_PaymentOT.OthersD,Left_Absent_PaymentOT.DeptName,Left_Absent_PaymentOT.SubDeptName,Company_Information.Name," _
            & " Company_Information.Address,Othadd,cashpay FROM Company_Information INNER JOIN Left_Absent_PaymentOT ON Company_Information.ID = Left_Absent_PaymentOT.ComID WHERE (((Left_Absent_PaymentOT.PayDate)" _
            & " Between '" & strBeginDate & "' And '" & strEndDate & "') AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & ") AND ((Left_Absent_PaymentOT.absent)=" & optEmp & ") );"
    Else
        If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
              MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Recruit_Information(JoiningDate,EmpCode,Designation,District,CurrRate,CurrBasic,CurrOthers,ELAmount,OneH,CurrSPAllow," _
                & " CurrMedical,NotPayD,OthersD,Department,[Section],ComName,Address,Othadd,cash) SELECT Left_Absent_PaymentOT.PayDate,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month," _
                & " Left_Absent_PaymentOT.Year,Left_Absent_PaymentOT.Salary,Left_Absent_PaymentOT.OT,Left_Absent_PaymentOT.Bonus,Left_Absent_PaymentOT.ELPay,Left_Absent_PaymentOT.AddFracD,Left_Absent_PaymentOT.IDCardD," _
                & " Left_Absent_PaymentOT.UniformD,Left_Absent_PaymentOT.NoticePayD,Left_Absent_PaymentOT.OthersD,Left_Absent_PaymentOT.DeptName,Left_Absent_PaymentOT.SubDeptName,Company_Information.Name," _
                & " Company_Information.Address,Othadd,cashpay FROM Company_Information INNER JOIN Left_Absent_PaymentOT ON Company_Information.ID = Left_Absent_PaymentOT.ComID WHERE (((Left_Absent_PaymentOT.PayDate)" _
                & " Between '" & strBeginDate & "' And '" & strEndDate & "') AND ((Left_Absent_PaymentOT.DeptName)='" & cboDept.Text & "') AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & ")" _
                & " AND ((Left_Absent_PaymentOT.absent)=" & optEmp & ") );"
        Else
              MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Recruit_Information(JoiningDate,EmpCode,Designation,District,CurrRate,CurrBasic,CurrOthers,ELAmount,OneH,CurrSPAllow," _
                & " CurrMedical,NotPayD,OthersD,Department,[Section],ComName,Address,Othadd,cash) SELECT Left_Absent_PaymentOT.PayDate,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month," _
                & " Left_Absent_PaymentOT.Year,Left_Absent_PaymentOT.Salary,Left_Absent_PaymentOT.OT,Left_Absent_PaymentOT.Bonus,Left_Absent_PaymentOT.ELPay,Left_Absent_PaymentOT.AddFracD,Left_Absent_PaymentOT.IDCardD," _
                & " Left_Absent_PaymentOT.UniformD,Left_Absent_PaymentOT.NoticePayD,Left_Absent_PaymentOT.OthersD,Left_Absent_PaymentOT.DeptName,Left_Absent_PaymentOT.SubDeptName,Company_Information.Name," _
                & " Company_Information.Address,Othadd,cashpay FROM Company_Information INNER JOIN Left_Absent_PaymentOT ON Company_Information.ID = Left_Absent_PaymentOT.ComID WHERE (((Left_Absent_PaymentOT.PayDate)" _
                & " Between '" & strBeginDate & "' And '" & strEndDate & "') AND ((Left_Absent_PaymentOT.DeptName)='" & cboDept.Text & "') AND ((Left_Absent_PaymentOT.SubDeptName)='" & cboSubDept.Text & "')" _
                & " AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & ") AND ((Left_Absent_PaymentOT.absent)=" & optEmp & ") );"
        End If
    End If
    MainComm.Execute

    If boJRMgt = False Then
      MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Recruit_Information WHERE Left(EmpCode,2)='JR';"
      MainComm.Execute
    End If
'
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
    
'    StrRecord = "SELECT Salary_And_WagesOT.FracPayD,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
'              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Salary_And_WagesOT ON (Left_Absent_PaymentOT.Year = Salary_And_WagesOT.Year) AND (Left_Absent_PaymentOT.Month = Salary_And_WagesOT.Month)" _
'              & " AND (Left_Absent_PaymentOT.EmpCode = Salary_And_WagesOT.EmployeeCode) AND (Left_Absent_PaymentOT.ComID = Salary_And_WagesOT.ComID)) ON (Temp_Recruit_Information.District = Salary_And_WagesOT.Year)" _
'              & " AND (Temp_Recruit_Information.Designation = Salary_And_WagesOT.Month) AND (Temp_Recruit_Information.EmpCode = Salary_And_WagesOT.EmployeeCode)" _
'              & " WHERE (((Temp_Recruit_Information.CurrRate)=1) AND ((Temp_Recruit_Information.OneH)=1) AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
'    r.Open StrRecord, MainConn, adOpenStatic
'
    StrRecord = "SELECT Salary_And_WagesOT.FracPayD,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Salary_And_WagesOT ON (Left_Absent_PaymentOT.Year = Salary_And_WagesOT.Year) AND (Left_Absent_PaymentOT.Month = Salary_And_WagesOT.Month)" _
              & " AND (Left_Absent_PaymentOT.EmpCode = Salary_And_WagesOT.EmployeeCode) AND (Left_Absent_PaymentOT.ComID = Salary_And_WagesOT.ComID)) ON (Temp_Recruit_Information.District = Salary_And_WagesOT.Year)" _
              & " AND (Temp_Recruit_Information.Designation = Salary_And_WagesOT.Month) AND (Temp_Recruit_Information.EmpCode = Salary_And_WagesOT.EmployeeCode)" _
              & " WHERE (((Temp_Recruit_Information.OneH)=1) AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    
    
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET AddFracD='" & r![FracPayD] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (Designation='" & r![Month] & "') AND (District='" & r![Year] & "'));"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close

'    StrRecord = "SELECT Salary_And_WagesOT.NetPayTK,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
'              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Salary_And_WagesOT ON (Left_Absent_PaymentOT.Year = Salary_And_WagesOT.Year) AND (Left_Absent_PaymentOT.Month = Salary_And_WagesOT.Month)" _
'              & " AND (Left_Absent_PaymentOT.EmpCode = Salary_And_WagesOT.EmployeeCode) AND (Left_Absent_PaymentOT.ComID = Salary_And_WagesOT.ComID)) ON (Temp_Recruit_Information.District = Salary_And_WagesOT.Year)" _
'              & " AND (Temp_Recruit_Information.Designation = Salary_And_WagesOT.Month) AND (Temp_Recruit_Information.EmpCode = Salary_And_WagesOT.EmployeeCode)" _
'              & " WHERE (((Temp_Recruit_Information.CurrRate)=1) AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
'    r.Open StrRecord, MainConn, adOpenStatic
'
     StrRecord = "SELECT Salary_And_WagesOT.NetPayTK,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Salary_And_WagesOT ON (Left_Absent_PaymentOT.Year = Salary_And_WagesOT.Year) AND (Left_Absent_PaymentOT.Month = Salary_And_WagesOT.Month)" _
              & " AND (Left_Absent_PaymentOT.EmpCode = Salary_And_WagesOT.EmployeeCode) AND (Left_Absent_PaymentOT.ComID = Salary_And_WagesOT.ComID)) ON (Temp_Recruit_Information.District = Salary_And_WagesOT.Year)" _
              & " AND (Temp_Recruit_Information.Designation = Salary_And_WagesOT.Month) AND (Temp_Recruit_Information.EmpCode = Salary_And_WagesOT.EmployeeCode)" _
              & " WHERE ( ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
    r.Open StrRecord, MainConn, adOpenStatic
    
    
    
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrRate='" & r![NetPayTK] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (Designation='" & r![Month] & "') AND (District='" & r![Year] & "'));"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close
    
'    StrRecord = "SELECT Overtime_Entry.FracPayOTD,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
'              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Overtime_Entry ON (Left_Absent_PaymentOT.Year = Overtime_Entry.Year) AND (Left_Absent_PaymentOT.Month = Overtime_Entry.Month)" _
'              & " AND (Left_Absent_PaymentOT.EmpCode = Overtime_Entry.EmployeeCode) AND (Left_Absent_PaymentOT.ComID = Overtime_Entry.ComID)) ON (Temp_Recruit_Information.District = Overtime_Entry.Year)" _
'              & " AND (Temp_Recruit_Information.Designation = Overtime_Entry.Month) AND (Temp_Recruit_Information.EmpCode = Overtime_Entry.EmployeeCode)" _
'              & " WHERE (((Temp_Recruit_Information.CurrBasic)=1) AND ((Temp_Recruit_Information.OneH)=1) AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
'
    
     StrRecord = "SELECT Overtime_Entry.FracPayOTD,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Overtime_Entry ON (Left_Absent_PaymentOT.Year = Overtime_Entry.Year) AND (Left_Absent_PaymentOT.Month = Overtime_Entry.Month)" _
              & " AND (Left_Absent_PaymentOT.EmpCode = Overtime_Entry.EmployeeCode) AND (Left_Absent_PaymentOT.ComID = Overtime_Entry.ComID)) ON (Temp_Recruit_Information.District = Overtime_Entry.Year)" _
              & " AND (Temp_Recruit_Information.Designation = Overtime_Entry.Month) AND (Temp_Recruit_Information.EmpCode = Overtime_Entry.EmployeeCode)" _
              & " WHERE ( ((Temp_Recruit_Information.OneH)=1) AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
    
    
    
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET AddFracD=[AddFracD]+'" & r![FracPayOTD] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (Designation='" & r![Month] & "') AND (District='" & r![Year] & "'));"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close

'    StrRecord = "SELECT Overtime_Entry.NetPayTK,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
'              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Overtime_Entry ON (Left_Absent_PaymentOT.Year = Overtime_Entry.Year) AND (Left_Absent_PaymentOT.Month = Overtime_Entry.Month)" _
'              & " AND (Left_Absent_PaymentOT.EmpCode = Overtime_Entry.EmployeeCode) AND (Left_Absent_PaymentOT.ComID = Overtime_Entry.ComID)) ON (Temp_Recruit_Information.District = Overtime_Entry.Year)" _
'              & " AND (Temp_Recruit_Information.Designation = Overtime_Entry.Month) AND (Temp_Recruit_Information.EmpCode = Overtime_Entry.EmployeeCode)" _
'              & " WHERE (((Temp_Recruit_Information.CurrBasic)=1) AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
'
    
    StrRecord = "SELECT Overtime_Entry.NetPayTK,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Overtime_Entry ON (Left_Absent_PaymentOT.Year = Overtime_Entry.Year) AND (Left_Absent_PaymentOT.Month = Overtime_Entry.Month)" _
              & " AND (Left_Absent_PaymentOT.EmpCode = Overtime_Entry.EmployeeCode) AND (Left_Absent_PaymentOT.ComID = Overtime_Entry.ComID)) ON (Temp_Recruit_Information.District = Overtime_Entry.Year)" _
              & " AND (Temp_Recruit_Information.Designation = Overtime_Entry.Month) AND (Temp_Recruit_Information.EmpCode = Overtime_Entry.EmployeeCode)" _
              & " WHERE ( ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
    
    
    
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      Do Until r.EOF
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrBasic='" & r![NetPayTK] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (Designation='" & r![Month] & "') AND (District='" & r![Year] & "'));"
        MainComm.Execute
        r.MoveNext
      Loop
    End If
    r.Close
    
    StrRecord = "SELECT Bonus_Entry.Basic,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Bonus_Entry ON (Left_Absent_PaymentOT.Year = Bonus_Entry.Year) AND (Left_Absent_PaymentOT.Month = Bonus_Entry.Month)" _
              & " AND (Left_Absent_PaymentOT.EmpCode = Bonus_Entry.EmployeeCode) AND (Left_Absent_PaymentOT.ComID = Bonus_Entry.ComID)) ON (Temp_Recruit_Information.District = Bonus_Entry.Year)" _
              & " AND (Temp_Recruit_Information.Designation = Bonus_Entry.Month) AND (Temp_Recruit_Information.EmpCode = Bonus_Entry.EmployeeCode)" _
              & " WHERE (((Temp_Recruit_Information.CurrOthers)=1) AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"

'    StrRecord = "SELECT Bonus_Entry.Basic,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
'              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Bonus_Entry ON (Left_Absent_PaymentOT.Year = Bonus_Entry.Year) AND (Left_Absent_PaymentOT.Month = Bonus_Entry.Month)" _
'              & " AND (Left_Absent_PaymentOT.EmpCode = Bonus_Entry.EmployeeCode) AND (Left_Absent_PaymentOT.ComID = Bonus_Entry.ComID)) ON (Temp_Recruit_Information.District = Bonus_Entry.Year)" _
'              & " AND (Temp_Recruit_Information.Designation = Bonus_Entry.Month) AND (Temp_Recruit_Information.EmpCode = Bonus_Entry.EmployeeCode)" _
'              & " WHERE (((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
    
  
    
    
    
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrOthers='" & r![BASIC] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (Designation='" & r![Month] & "') AND (District='" & r![Year] & "'));"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close

'    StrRecord = "SELECT Emp_EL_Payment.NetAmount,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
'              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Emp_EL_Payment ON (Left_Absent_PaymentOT.Year = Emp_EL_Payment.Year) AND (Left_Absent_PaymentOT.EmpCode = Emp_EL_Payment.EmpCode)" _
'              & " AND (Left_Absent_PaymentOT.ComID = Emp_EL_Payment.ComID)) ON (Temp_Recruit_Information.District = Emp_EL_Payment.Year) AND (Temp_Recruit_Information.EmpCode = Emp_EL_Payment.EmpCode)" _
'              & " WHERE (((Temp_Recruit_Information.ELAmount)=1) AND ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
'
    
    StrRecord = "SELECT Emp_EL_Payment.NetAmount,Left_Absent_PaymentOT.EmpCode,Left_Absent_PaymentOT.Month,Left_Absent_PaymentOT.Year FROM Temp_Recruit_Information" _
              & " INNER JOIN (Left_Absent_PaymentOT INNER JOIN Emp_EL_Payment ON (Left_Absent_PaymentOT.Year = Emp_EL_Payment.Year) AND (Left_Absent_PaymentOT.EmpCode = Emp_EL_Payment.EmpCode)" _
              & " AND (Left_Absent_PaymentOT.ComID = Emp_EL_Payment.ComID)) ON (Temp_Recruit_Information.District = Emp_EL_Payment.Year) AND (Temp_Recruit_Information.EmpCode = Emp_EL_Payment.EmpCode)" _
              & " WHERE ( ((Left_Absent_PaymentOT.ComID)=" & CompanyID & "));"
    
    
    
    
    r.Open StrRecord, MainConn, adOpenStatic
    
    
    
    
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET ELAmount='" & r![NetAmount] & "' WHERE ((EmpCode='" & r![empcode] & "') AND (District='" & r![Year] & "'));"
            MainComm.Execute
            r.MoveNext
        Loop
    End If
    r.Close
   
    '    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET ELAmount = (ELAmount + 5) WHERE ELAmount > 499 ;"
    '    MainComm.Execute
    '''''''''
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
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Recruit_Information SET CurrHRent=0;"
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
    '-----------------------
    
    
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
      
           
        
        StrRecord = "SELECT EmpCode,CurrRate,CurrBasic,CurrOthers,ELAmount,CurrSPAllow,NotPayD,CurrMedical,CurrHRent,OthersD,District,Designation,AddFracD,OTHADD,PKTOT,PKTEL,PKTBONUS,PKTWAGES FROM Temp_Recruit_Information;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
              
                 
               dblNetPay = (r![CurrRate] + r![AddFracD] + r![Othadd] + r![PKTWAGES]) - (r![NotPayD] + r![OthersD])
               
                 NoteCounting dblNetPay, V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
                'NoteCountingBonus dblNetPay, V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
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
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
    MainComm.Execute
    
'        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(Year,Month,TotalEmp,TotalWorkDay,TotalOTHours,WEarned,OTAmount,FoodAmount,AttenBonus,OthersE,TransportD,OthersD,FoodAllow,FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One) SELECT District,Designation,Sum(TotalEmp) AS TotalPkts,SUM(OTHADD)AS ADDITION," _
'            & " 0,Sum(pktOT) AS Salary,Sum(pktWages) AS OT,Sum(pktBonus) AS Bonus,Sum(pktEL) AS EL,Sum(CurrSPAllow) AS IDCard,Sum(CurrMedical) AS Uniform,Sum(NotPayD) AS NoticePay,Sum(OthersD) AS OthersD,Sum(AddFracD) AS AddFracD,Sum(OneT) AS TOneT,Sum(FiveH) AS TFiveH," _
'            & " Sum(OneH) AS TOneH,Sum(Fifty) AS TFifty,Sum(Twenty) AS TTwenty,Sum(Ten) AS TTen,Sum(Five) AS TFive,Sum(Two) AS TTwo,Sum(One1) AS TOne From Temp_Recruit_Information WHERE cash='N' GROUP BY District,Designation;"
'
'        MainComm.Execute
'
'
'
'        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(Year,Month,TotalEmp,TotalWorkDay,TotalOTHours, WEarned,OTAmount,FoodAmount,AttenBonus,OthersE,TransportD,OthersD,FoodAllow,FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One) SELECT District,Designation,Sum(TotalEmp) AS TotalPkts,SUM(OTHADD)AS ADDITION," _
'            & " 1,Sum(CurrBasic) AS Salary,Sum(CurrRate) AS OT,Sum(CurrOthers) AS Bonus,Sum(ELAmount) AS EL,Sum(CurrSPAllow) AS IDCard,Sum(CurrMedical) AS Uniform,Sum(NotPayD) AS NoticePay,Sum(OthersD) AS OthersD,Sum(AddFracD) AS AddFracD,Sum(OneT) AS TOneT,Sum(FiveH) AS TFiveH," _
'            & " Sum(OneH) AS TOneH,Sum(Fifty) AS TFifty,Sum(Twenty) AS TTwenty,Sum(Ten) AS TTen,Sum(Five) AS TFive,Sum(Two) AS TTwo,Sum(One1) AS TOne From Temp_Recruit_Information WHERE cash='Y' GROUP BY District,Designation;"
'
'        MainComm.Execute
'



    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(Year,Month,TotalEmp,TotalWorkDay,TotalOTHours,WEarned,OTAmount,FoodAmount,AttenBonus,OthersE,TransportD,OthersD,FoodAllow,FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One) SELECT District,Designation,Sum(TotalEmp) AS TotalPkts,SUM(OTHADD)AS ADDITION," _
            & " 0,Sum(pktOT) AS Salary,Sum(pktWages) AS OT,0 AS Bonus,0 AS EL,Sum(CurrSPAllow) AS IDCard,Sum(CurrMedical) AS Uniform,Sum(NotPayD) AS NoticePay,Sum(OthersD) AS OthersD,Sum(AddFracD) AS AddFracD,Sum(OneT) AS TOneT,Sum(FiveH) AS TFiveH," _
            & " Sum(OneH) AS TOneH,Sum(Fifty) AS TFifty,Sum(Twenty) AS TTwenty,Sum(Ten) AS TTen,Sum(Five) AS TFive,Sum(Two) AS TTwo,Sum(One1) AS TOne From Temp_Recruit_Information WHERE cash='N' GROUP BY District,Designation;"
 
        MainComm.Execute
    
    

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(Year,Month,TotalEmp,TotalWorkDay,TotalOTHours, WEarned,OTAmount,FoodAmount,AttenBonus,OthersE,TransportD,OthersD,FoodAllow,FracPayD,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One) SELECT District,Designation,Sum(TotalEmp) AS TotalPkts,SUM(OTHADD)AS ADDITION," _
            & " 1,Sum(CurrBasic) AS Salary,Sum(CurrRate) AS OT,0 AS Bonus,0 AS EL,Sum(CurrSPAllow) AS IDCard,Sum(CurrMedical) AS Uniform,Sum(NotPayD) AS NoticePay,Sum(OthersD) AS OthersD,Sum(AddFracD) AS AddFracD,Sum(OneT) AS TOneT,Sum(FiveH) AS TFiveH," _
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
    Set Report = Appl.OpenReport(ReportPath & "Extra\left absent fractionOT.rpt")
'        CrystalReport1.ReportFileName = ReportPath + "Extra\left absent fractionOT.rpt"
    ElseIf chkPaySlip.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "Extra\left absent pay slipOT.rpt")
'        CrystalReport1.ReportFileName = ReportPath + "Extra\left absent pay slipOT.rpt"
    Else

        If optleft.Value = True And ChkAck.Value = 0 Then
        Set Report = Appl.OpenReport(ReportPath & "LeftWorkerPaymentOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "LeftWorkerPaymentOT.rpt"
        ElseIf optAbsent.Value = True And ChkAck.Value = 0 Then
        Set Report = Appl.OpenReport(ReportPath & "AbsentWorkerPaymentOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "AbsentWorkerPaymentOT.rpt"
        ElseIf ChkAck.Value = 1 And optAbsent.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "AcknoAbsentWorkerPaymentOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "AcknoAbsentWorkerPaymentOT.rpt"
        ElseIf ChkAck.Value = 1 And optleft.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "AcknoLeftWorkerPaymentOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "AcknoLeftWorkerPaymentOT.rpt"
        ElseIf OptResign.Value = True And ChkAck.Value = 0 Then
        Set Report = Appl.OpenReport(ReportPath & "ResignWorkerPaymentOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "ResignWorkerPaymentOT.rpt"
         ElseIf ChkAck.Value = 1 And OptResign.Value = True Then
         Set Report = Appl.OpenReport(ReportPath & "AcknoResignWorkerPaymentOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "AcknoResignWorkerPaymentOT.rpt"
        End If


    End If
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
'    CrystalReport1.PrintReport
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Left && Absent Payment Sheet-OT"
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
'  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFrom_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtFrom_LostFocus()
  txtFrom.Text = FormatDate(txtFrom)
End Sub
Private Sub txtTo_GotFocus()
'  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTo_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtTo_LostFocus()
  txtTo.Text = FormatDate(txtTo)
End Sub
