VERSION 5.00
Begin VB.Form frmSalaryAndOT 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3120
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   5310
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3120
   ScaleWidth      =   5310
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtYear 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   3390
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Update"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   720
      TabIndex        =   2
      Top             =   2550
      Width           =   1065
   End
   Begin VB.ComboBox cmbMonth 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   750
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1440
      Width           =   2535
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   3720
      TabIndex        =   1
      Top             =   2520
      Width           =   1155
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   8
      Top             =   2160
      Width           =   5415
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Salary and OT"
      BeginProperty Font 
         Name            =   "Book Antiqua"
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
      TabIndex        =   7
      Top             =   240
      Width           =   2145
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   5415
   End
   Begin VB.Label Label2 
      Caption         =   "Year"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   3390
      TabIndex        =   5
      Top             =   1170
      Width           =   795
   End
   Begin VB.Label Label1 
      Caption         =   "Month"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   750
      TabIndex        =   4
      Top             =   1140
      Width           =   975
   End
End
Attribute VB_Name = "frmSalaryAndOT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdUpdate_Click()
    If cmbMonth.Text = "" Then
        MsgBox "Please select the Name of Month", vbCritical
        Exit Sub
        cmbMonth.SetFocus
    End If
    
    Set r = New Recordset
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    MainConn.BeginTrans
'    Mysql = "DELETE From Salary_And_WagesN Where ComID = " & CompanyID & "  And Month = '" & cmbMonth.Text & "' And Year = " & txtYear.Text & ";"
'    MainComm.CommandText = Mysql
'    MainComm.Execute
'
'    Mysql = "Insert Into Salary_And_WagesN (ComID,EmployeeCode,Month,Year,RatePay,AttenDays,MonthRate,OTHours,FoodDays,Basic,HouseRent, " _
'        & " Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,GrossPayD,CasLeaveDay, " _
'        & " MedLeaveDay,EarLeaveDay,Paid,HeldUp,DeptName,SubDeptName,WorkDays,OneT,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs, " _
'        & " Cont,Loan,Interest,AbsentDay,AbsAmount,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus) " _
'        & " Select A.ComID,A.EmployeeCode,A.Month,A.Year,A.RatePay,A.AttenDays,A.MonthRate,A.OTHours ,A.FoodDays,A.Basic ,A.HouseRent, " _
'        & " A.Medical,A.Transport,A.SpAllow,A.WEarned,A.OTPay + B.OTPay,A.FoodPay + B.FoodPay,A.AttenBonus + B.AttenBonus,A.OthersE + B.OthersE,A.TransportD + B.TransportD,A.OthersD + B.OthersD,A.NetPayTK + B.NetPayTK,A.GrossPayD + B.GrossPayD,A.CasLeaveDay + B.CasLeaveDay, " _
'        & " A.MedLeaveDay + B.MedLeaveDay,A.EarLeaveDay + B.EarLeaveDay,A.Paid,A.HeldUp,A.DeptName,A.SubDeptName,A.WorkDays,A.FiveH + B.FiveH,A.OneH + B.OneH,A.Fifty + B.Fifty,A.Twenty + B.Twenty,A.Ten + B.Ten,A.Five + B.Five,A.Two + B.Two,A.One + B.One,A.FoodAllow + B.FoodAllow,A.Subs + B.Subs, " _
'        & " A.Cont + B.Cont,A.Loan + B.Loan,A.Interest + B.Interest,A.AbsentDay + B.AbsentDay,A.AbsAmount + B.AbsAmount,A.FracPay + B.FracPay,A.FracPayD + B.FracPayD,A.TransAllow + B.TransAllow,A.DinnerAllow + B.DinnerAllow,A.Stamp + B.Stamp,A.Wstatus From Salary_And_Wages As A " _
'        & " Inner Join Salary_And_WagesOT As B on A.ComID = B.ComID And A.EmployeeCode = B.EmployeeCode And A.Month = B.Month And A.Year = B.Year " _
'        & " Where A.ComID = " & CompanyID & "  And A.Month = '" & cmbMonth.Text & "' And A.Year = " & txtYear.Text & ";"
'    MainComm.CommandText = Mysql
'    MainComm.Execute
    MainComm.CommandText = "Exec PrcSalaryAndOT " & CompanyID & ",'" & cmbMonth.Text & "'," & txtYear.Text & ";"
    MainComm.Execute
    
    MainConn.CommitTrans
    MsgBox "Transaction Update Successfully", vbInformation
    Call Form_Load
End Sub

Private Sub Form_Load()
    Set r = New Recordset
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    Mysql = "Select SlNo,Month From Month_Name Order By SlNo"
    MainComm.CommandText = Mysql
    Set r = MainComm.Execute
    cmbMonth.Clear
    While Not r.EOF
        cmbMonth.AddItem r.Fields("Month")
        r.MoveNext
    Wend
    Set r = Nothing
    txtYear.Text = PeriodYear
    Call prcMakeCenter(Me)
    '' Call prcConReport(CrystalReport1)
'    cmbMonth.SetFocus
End Sub

