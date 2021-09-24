VERSION 5.00
Begin VB.Form frmOpenCompany 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3848
   ClientLeft      =   39
   ClientTop       =   -65
   ClientWidth     =   4134
   ControlBox      =   0   'False
   Icon            =   "frmOpenCompany.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3848
   ScaleWidth      =   4134
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtYear 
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
      ForeColor       =   &H00800080&
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   1920
      MaxLength       =   4
      TabIndex        =   2
      Top             =   2400
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   240
      TabIndex        =   6
      Top             =   1800
      Visible         =   0   'False
      Width           =   3615
      Begin VB.TextBox txtPassword 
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
         ForeColor       =   &H00800080&
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1680
         MaxLength       =   15
         PasswordChar    =   "*"
         TabIndex        =   1
         Top             =   120
         Width           =   1935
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
         Index           =   3
         Left            =   1440
         TabIndex        =   8
         Top             =   120
         Width           =   255
      End
      Begin VB.Label Label6 
         Caption         =   "Password"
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
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   120
         Width           =   975
      End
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
      Left            =   1170
      TabIndex        =   4
      Top             =   3240
      Width           =   1095
   End
   Begin VB.ComboBox cboCompany 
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
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   360
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1440
      Width           =   3495
   End
   Begin VB.CommandButton cmdOpen 
      BackColor       =   &H00C0C000&
      Caption         =   "&Open  Company"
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
      Left            =   2280
      TabIndex        =   3
      Top             =   3240
      Width           =   1605
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   13
      Top             =   2880
      Width           =   4215
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Open Company"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   240
      TabIndex        =   12
      Top             =   240
      Width           =   2325
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   4215
   End
   Begin VB.Label Label6 
      Caption         =   "Data Year"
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
      Index           =   2
      Left            =   360
      TabIndex        =   10
      Top             =   2400
      Width           =   975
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
      Left            =   1680
      TabIndex        =   9
      Top             =   2400
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Name of Company"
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
      Left            =   360
      TabIndex        =   5
      Top             =   1080
      Width           =   1695
   End
End
Attribute VB_Name = "frmOpenCompany"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cboCompany_Click()
    If Len(cboCompany) = 0 Then Exit Sub
    cboCompany.Tag = cboCompany.ItemData(cboCompany.ListIndex)
    Set r = New ADODB.Recordset
        StrRecord = "SELECT Password FROM Company_Information WHERE Name='" & cboCompany.Text & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            If r![Password] <> "" Then Frame1.Visible = True
        Else
            Frame1.Visible = False
        End If
        r.Close
    Set r = Nothing
    StrComName = cboCompany.Text
End Sub

Private Sub cboCompany_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub


Private Sub cmdOpen_Click()
On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    Dim V_Password As String
    If Len(txtYear) = 0 Then
        MsgBox "Type Data Year", vbInformation, cnstMsgInfo
        txtYear.SetFocus
        Exit Sub
    End If
    If Len(cboCompany) = 0 Then
        MsgBox "Select Name of Company", vbInformation, cnstMsgInfo
        cboCompany.SetFocus
        Exit Sub
    End If
    If Frame1.Visible = True And Len(txtPassword) = 0 Then
        MsgBox "Type Password", vbInformation, cnstMsgInfo
        txtPassword.SetFocus
        Exit Sub
    End If
    V_Password = EncryptIt(txtPassword.Text, 11)

    Set r = New ADODB.Recordset
    If Len(txtPassword) <> 0 Then
        StrRecord = "SELECT * FROM Company_Information WHERE Name='" & cboCompany.Text & "'AND Password='" & V_Password & "';"
    Else
        StrRecord = "SELECT * FROM Company_Information WHERE Name='" & cboCompany.Text & "';"
    End If
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MDIfrmMain.lblName.Caption = r![ID]
        MDIfrmMain.lblCompanyName.Caption = r![Name] & " (" & txtYear.Text & ")"
        ImagePath = r("EmpImageLocation").Value
        WSName = r("ServerName").Value
        WDBName = r("DBName").Value
        WDBPrefix = r("DBPrefix").Value
        ReportPath = r("ReportPath").Value
    Else
        MsgBox "Invalid Password", vbInformation, cnstMsgInfo
        Screen.MousePointer = vbDefault
        txtPassword.SetFocus
        Exit Sub
    End If
    r.Close

    V_Password = EncryptIt(MDIfrmMain.lblPassword.Caption, 11)
    PeriodYear = txtYear.Text
        
    boJRMgt = False
    boSRMgt = False
    boRptBuyer = True
    
    MDIfrmMain.mnuEmpExtOTEntry.Visible = False
    MDIfrmMain.mnuEmpExtDayEntry.Visible = False
    
    
    MDIfrmMain.mnuEmpAttendReport.Visible = False
    MDIfrmMain.mnuModifyCompany.Visible = False
    MDIfrmMain.mnuDeleteCom.Visible = False
    MDIfrmMain.mnuNext001.Visible = False
    MDIfrmMain.mnuOptLockDataEditing.Visible = False
    MDIfrmMain.mnuCreateUser.Visible = False
'    MDIfrmMain.mnuoptCompanyPermission.Visible = False
    
StrRecord = "SELECT * FROM User_Log_On WHERE Password='" & V_Password & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        If r![Status] = EncryptIt("System Admin", 11) Then
            MDIfrmMain.mnuDataEntry.Visible = True
            MDIfrmMain.mnuDataEdit.Visible = True
            MDIfrmMain.mnuExtra.Visible = True
            MDIfrmMain.mnuReport.Visible = True
'            MDIfrmMain.mnuJRMgt.Visible = True
            MDIfrmMain.mnuTools.Visible = True
'            MDIfrmMain.mnuCloseCompany.Visible = True
'            MDIfrmMain.mnuNext58.Visible = True
            MDIfrmMain.mnucomInfor.Visible = False
            
            MDIfrmMain.mnuModifyCompany.Visible = True
            MDIfrmMain.mnuDeleteCom.Visible = True
            MDIfrmMain.mnuCreateUser.Visible = True
            MDIfrmMain.mnuNext001.Visible = True
            MDIfrmMain.mnuOptLockDataEditing.Visible = True
'            MDIfrmMain.mnuoptCompanyPermission.Visible = True
            MDIfrmMain.mnuEmpAttendReport.Visible = True
    
            boRptBuyer = False
            boSRMgt = True
            MDIfrmMain.mnuEmpExtOTEntry.Visible = True
            MDIfrmMain.mnuEmpExtDayEntry.Visible = True
                    
            Call ConnectDatabase
            
            Call prcLockDate
          
            Call rateBasic
            Call rateHRent
            Call rateFoodPay
            Call rateProFund
            
            Screen.MousePointer = vbDefault
            Unload Me
        Exit Sub
        End If
  
        MDIfrmMain.mnuDataEntry.Visible = False
        MDIfrmMain.mnuEmpInformation.Visible = False
        MDIfrmMain.mnuNext4.Visible = False
        MDIfrmMain.mnuMonthlyDEntry.Visible = False
        MDIfrmMain.mnuNext36.Visible = False
        MDIfrmMain.mnuPaidEntry.Visible = False
        MDIfrmMain.mnuNext37.Visible = False
        MDIfrmMain.mnuLeftAbsentPay.Visible = False
        MDIfrmMain.mnuIncrEntry.Visible = False

        MDIfrmMain.mnuDataEdit.Visible = False
        
        MDIfrmMain.mnuExtra.Visible = True
        MDIfrmMain.mnuMonthlyProcessOT = True
        MDIfrmMain.mnuMProcessNew.Visible = False
        MDIfrmMain.mnuSalaryAndOT.Visible = False
        
        
        
        MDIfrmMain.mnuWorkForceOT.Visible = False
        MDIfrmMain.mnuEditWorkForceOT.Visible = False
        MDIfrmMain.mnuStaffOT.Visible = False
        MDIfrmMain.mnuEditStaffOT.Visible = False
        MDIfrmMain.mnuOTJobCard.Visible = True
        MDIfrmMain.mnuSalaryRelatedReportEx.Visible = True
        
'        MDIfrmMain.mnuJRMgt.Visible = False
        MDIfrmMain.mnuReport.Visible = False

        If r![NewEntryEmp] = 1 Then
            MDIfrmMain.mnuDataEntry.Visible = True
            MDIfrmMain.mnuCreateSubDept.Visible = True
            MDIfrmMain.mnuEmpInformation.Visible = True
        End If
        
        If r![IncreEntry] = 1 Then
            MDIfrmMain.mnuDataEntry.Visible = True
           
            MDIfrmMain.mnuNext37.Visible = True
            MDIfrmMain.mnuIncrEntry.Visible = True
            MDIfrmMain.mnuWorkForceOT.Visible = True
            MDIfrmMain.mnuEditWorkForceOT.Visible = True
            MDIfrmMain.mnuStaffOT.Visible = True
            MDIfrmMain.mnuEditStaffOT.Visible = True
        End If
        
        If r![MonEntrySal] = 1 Then
            MDIfrmMain.mnuDataEntry.Visible = True
            MDIfrmMain.mnuNext4.Visible = True
            MDIfrmMain.mnuMonthlyDEntry.Visible = True
            MDIfrmMain.mnuLeftAbsentPay.Visible = True
            MDIfrmMain.mnuEditIncrEntry.Visible = True
        End If
        
'        If r![MonEntryOT] = 1 Then
'            MDIfrmMain.mnuOvertime.Visible = True
'            MDIfrmMain.mnuOTEntry.Visible = True
'        End If

        If r![PaidUnpaidSal] = 1 Then
            MDIfrmMain.mnuDataEntry.Visible = True
            MDIfrmMain.mnuNext36.Visible = True
            MDIfrmMain.mnuPaidEntry.Visible = True
        End If
        
'        If r![PaidUnpaidOT] = 1 Then
'            MDIfrmMain.mnuOvertime.Visible = True
'            MDIfrmMain.frmOTPaid.Visible = True
'            MDIfrmMain.mnuNext19.Visible = True
'        End If
        
        If r![DataEditSal] = 1 Then
            MDIfrmMain.mnuDataEdit.Visible = True
        End If
        
'        If r![DataEditOT] = 1 Then
'            MDIfrmMain.mnuOvertime.Visible = True
'            MDIfrmMain.mnuOTEdit.Visible = True
'            MDIfrmMain.mnuNext20.Visible = True
'        End If
        
        If r![ReportSal] = 1 Then
            MDIfrmMain.mnuReport.Visible = True
        End If
        
'        If r![ReportOT] = 1 Then
'            MDIfrmMain.mnuOvertime.Visible = True
'            MDIfrmMain.mnuRptOt.Visible = True
'        End If
        
'        If r![JRmgt] = 1 Then
''            MDIfrmMain.mnuJRMgt.Visible = True
'        End If
        
        If r![Option1] = 1 Then
            MDIfrmMain.mnuTools.Visible = True
'            MDIfrmMain.mnuNext20.Visible = False
            MDIfrmMain.mnuModifyCompany.Visible = True
            MDIfrmMain.mnuDeleteCom.Visible = False
            MDIfrmMain.mnuNext46.Visible = False
            MDIfrmMain.mnuCreateUser.Visible = False
'            MDIfrmMain.mnuNext58.Visible = True
            MDIfrmMain.mnucomInfor.Visible = False
        End If
        If r![Option1] = 1 And r![LockDataEdit] = 1 Then
            MDIfrmMain.mnuNext46.Visible = True
            MDIfrmMain.mnuOptLockDataEditing.Visible = True
        End If
        
        If r![NewStatus] = 1 Then
         '''****************Data Entry******************
            MDIfrmMain.mnuInAndOutTimeEntryC.Visible = False
            MDIfrmMain.mnuMonthlyAttendanceC.Visible = False
            MDIfrmMain.mnuDailyAttendReportC.Visible = False
            MDIfrmMain.mnuRptEmpJobCardC.Visible = False
            MDIfrmMain.mnuStaffC.Visible = False
            MDIfrmMain.mnuWorkForceC.Visible = False
            MDIfrmMain.mnuExtra.Visible = False
            MDIfrmMain.mnuSalaryRelatedReportC.Visible = False
            MDIfrmMain.mnuSalarySheetPaySlipC.Visible = False
            MDIfrmMain.mnuAcknowofFundPayPktsC.Visible = False
            MDIfrmMain.mnuMonthlySalarySummaryC.Visible = False
            MDIfrmMain.mnuMonthlyUnpaidSummaryC.Visible = False
            MDIfrmMain.mnuYearlySalaryUnpaidSummaryC.Visible = False
            MDIfrmMain.mnuCompStatementSalaryC.Visible = False
            MDIfrmMain.mnuCreateBusLine.Visible = False
            MDIfrmMain.mnuUpdateEmployeePicture.Visible = False
            MDIfrmMain.mnuPayAdvice.Visible = False
            MDIfrmMain.mnumgtlateupdate.Visible = False
            MDIfrmMain.mnuSetAttendOff.Visible = False
            MDIfrmMain.mnuEmpLeaveEntry.Visible = False
            MDIfrmMain.mnuEmpOffOnEntry.Visible = False
            MDIfrmMain.mnuEmpTransferShift.Visible = False
            MDIfrmMain.mnuDailyTransEntry.Visible = False
            MDIfrmMain.mnuDailyProssEntry.Visible = False
            MDIfrmMain.mnuDailyDinnerEntry.Visible = False
            MDIfrmMain.mnuIncrementUpdate.Visible = False
            '''****************Report******************
            MDIfrmMain.mnurptEmployeeListARA.Visible = False
            MDIfrmMain.mnuNext12.Visible = False
            MDIfrmMain.mnuRptEmpAbsentList.Visible = False
            MDIfrmMain.mnuRptEmpLeftList.Visible = False
            MDIfrmMain.mnurptEmployee001.Visible = False
            MDIfrmMain.mnuOvertimeReport.Visible = False
            MDIfrmMain.mnurptEmployeeShiftTimeCheck.Visible = False
            MDIfrmMain.mnuAttendanceSummary.Visible = False
            MDIfrmMain.mnuLunchBill.Visible = False
            MDIfrmMain.mnuRptAttenStatus.Visible = False
            MDIfrmMain.mnuDot.Visible = False
            MDIfrmMain.mnubuyerleave.Visible = False
            MDIfrmMain.mnunextforanalysis.Visible = False
            MDIfrmMain.mnuanalysismanpower.Visible = False
            MDIfrmMain.mnuBusStopage.Visible = False
            MDIfrmMain.mnuBusInfo.Visible = False
            MDIfrmMain.mnuNext23.Visible = False
            MDIfrmMain.mnuNext27.Visible = False
            

    End If
End If
    r.Close
    Set r = Nothing

    MDIfrmMain.mnucomInfor.Visible = False
'    MDIfrmMain.mnuCloseCompany.Visible = True
'    MDIfrmMain.mnuNext58.Visible = True

    '=== If for Buyer then Off ==='
        boRptBuyer = False
        If strNewStatus = 0 Then
            MDIfrmMain.mnuEmpExtOTEntry.Visible = True
            MDIfrmMain.mnuEmpExtDayEntry.Visible = True
        Else
            MDIfrmMain.mnuEmpExtOTEntry.Visible = False
            MDIfrmMain.mnuEmpExtDayEntry.Visible = False
        End If
    '================='

    If MDIfrmMain.lblPassword.Caption = "RRH" Then
        MDIfrmMain.mnuCreateSubDept.Visible = False
        MDIfrmMain.mnuEmpInformation.Visible = False
        MDIfrmMain.mnuPayAdvice.Visible = False
        MDIfrmMain.mnuNext9.Visible = False
        MDIfrmMain.mnuSetAttendID.Visible = False
        MDIfrmMain.mnuSetAttendOff.Visible = False
        MDIfrmMain.mnuEmpInOutEntry.Visible = False
        MDIfrmMain.mnuEmpLeaveEntry.Visible = False
        MDIfrmMain.mnuEmpTransferShift.Visible = False
        MDIfrmMain.mnuDailyProssEntry.Visible = False
        MDIfrmMain.mnuEmpExtOTEntry.Visible = False
        MDIfrmMain.mnuEmpExtDayEntry.Visible = False
        MDIfrmMain.mnuNext13.Visible = False
        MDIfrmMain.mnuRptMonthlyPross.Visible = False
        MDIfrmMain.mnuNext10.Visible = False
'        MDIfrmMain.mnuNext31.Visible = False
    End If

    If Not (UCase(MDIfrmMain.lblPassword.Caption) = "J2L" Or UCase(MDIfrmMain.lblPassword.Caption) = "J2LHRD") Then
        If MDIfrmMain.lblPassword.Caption = "HRDSJ10" Then boSRMgt = True
    End If

    Call rateBasic
    Call rateHRent
    Call rateFoodPay
    Call rateProFund
    
    Screen.MousePointer = vbDefault
    
    Call ConnectDatabase
   
    Call prcLockDate
    Unload Me

Exit Sub
ErrorHandler:

MsgBox Err.Description, vbCritical, cnstMsgErDB
Screen.MousePointer = vbDefault
MainConn.RollbackTrans

If r.State = 1 Then r.Close
Set r = Nothing
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler
    MDIfrmMain.lblCaption.Caption = "Open Company"
    
    Set r = New ADODB.Recordset
        'StrRecord = "SELECT ComName,ComID FROM viewUserCompany WHERE UserName = '" & EncryptIt(strUserlogvar, 11) & "';"
        StrRecord = "SELECT ComName,ComID FROM viewUserCompany WHERE UserName = '" & EncryptIt(strUser, 11) & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                cboCompany.AddItem r![ComName]
                cboCompany.ItemData(cboCompany.NewIndex) = r![ComID]
            r.MoveNext
            Loop
        End If
        r.Close
    Set r = Nothing
    '' prcConReport CrystalReport1
Exit Sub
ErrorHandler:
    MsgBox Err.Description, vbCritical, cnstMsgErDB
    If r.State = 1 Then r.Close
    Set r = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmOpenCompany = Nothing
End Sub

Private Sub txtPassword_GotFocus()
    Call fncGotFocus(txtPassword)
End Sub

Private Sub txtPassword_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPassword_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtPassword_LostFocus()
    txtPassword.Text = Trim(txtPassword.Text)
End Sub

Private Sub txtYear_GotFocus()
    Call fncGotFocus(txtYear)
End Sub

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtYear_LostFocus()
    If txtYear.Text = "" Then Exit Sub
    txtYear.Text = Trim(txtYear.Text)
''    If CInt(txtYear.Text) < 2001 Or CInt(txtYear.Text) > 2015 Then
''        MsgBox "Data Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''        txtYear.SetFocus
''    End If
End Sub
