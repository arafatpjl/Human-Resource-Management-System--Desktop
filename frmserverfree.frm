VERSION 5.00
Begin VB.Form frmserverfree 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   1716
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   4212
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1716
   ScaleWidth      =   4212
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Ok"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1440
      TabIndex        =   1
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Processing..........................."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   480
      TabIndex        =   3
      Top             =   1200
      Width           =   2535
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "Server Free"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   960
      TabIndex        =   2
      Top             =   120
      Width           =   2175
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4215
   End
End
Attribute VB_Name = "frmserverfree"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Label3.Visible = True
Set r = New Recordset
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    'MainComm.CommandTimeout = 500
    MainConn.BeginTrans
    
    MainComm.CommandText = "Truncate table Temp_Emp_Daily_Atten;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Job_Card_Sub;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Recruit_Information;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_District_Information;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Incr_Information;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Emp_Detail_Info;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Emp_Information;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Summary;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Salary_And_Wages;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Religion_Information;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Leave_Register;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Pay_Advice;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Summary_Consolidated;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Prox_Data;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Temp_Emp_Attendance_Sum;"
    MainComm.Execute
        
    MainComm.CommandText = "Truncate table TempEmpManpower;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table TempEmpGroupManpower;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Emp_Subs_Main;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Emp_Subs_Sub;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Final_Settlement;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Ledger_Bal_DrCr;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Ledger_Bal_Final;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Ledger_Book_Final;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Ledger_Book_Main;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Ledger_Book_Sub;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Ledger_Multi_DrCr;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Ledger_To_Primary;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Members_Fund;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_mulitDrCrVoucher;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_report;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Vouch_Entry_Main;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_Temp_Voucher_Entry;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Acc_TempPFCode;"
    MainComm.Execute
    
    MainComm.CommandText = "Truncate table Download_Daily_Data;"
    MainComm.Execute
    

'    MainComm.CommandText = "Truncate table Temp_Employee_Information_2;"
'    MainComm.Execute
'
'    MainComm.CommandText = "Truncate table Temp_MaternityLeave_2;"
'    MainComm.Execute
'
'    MainComm.CommandText = "Truncate table Temp_EL_Payment_2;"
'    MainComm.Execute
'
'    MainComm.CommandText = "Truncate table Temp_ResignationSummary_2;"
'    MainComm.Execute
'
'    MainComm.CommandText = "Truncate table Temp_ResignationRequisition_2;"
'    MainComm.Execute
'
'    MainComm.CommandText = "Truncate table Temp_ResignationCash_2;"
'    MainComm.Execute
'
'    MainComm.CommandText = "Truncate table Temp_YearlyAttendanceSummary_2;"
'    MainComm.Execute
'
'    MainComm.CommandText = "Truncate table Temp_Emp_Attendance_Sum_2;"
'    MainComm.Execute
'
'
'    MainComm.CommandText = "Truncate table Temp_Rptabs_6m_2;"
'    MainComm.Execute
'
'    MainComm.CommandText = "Truncate table Temp_Dailyot_2;"
'    MainComm.Execute
       
    
    MainConn.CommitTrans
    
    
    MsgBox "Process completed", vbInformation, "Confirmation"
    Label3.Visible = False
    
Unload Me


End Sub

'Private Sub Command2_Click()
'Unload Me
'End Sub

Private Sub Form_Load()
Label3.Visible = False
End Sub
