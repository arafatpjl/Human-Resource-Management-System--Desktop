VERSION 5.00
Begin VB.Form frmUserLogin 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4290
   ClientLeft      =   3432
   ClientTop       =   3042
   ClientWidth     =   5837
   ControlBox      =   0   'False
   Icon            =   "frmUserLogIn.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2534.673
   ScaleMode       =   0  'User
   ScaleWidth      =   5478.749
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdModPass 
      BackColor       =   &H00C0C000&
      Caption         =   "&Change Password"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   255
      TabIndex        =   13
      Top             =   3615
      Width           =   1185
   End
   Begin VB.TextBox txtUserName 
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
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   1350
      TabIndex        =   0
      Top             =   1515
      Width           =   3015
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&Login"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   4470
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Click Login to Software"
      Top             =   3630
      Width           =   1185
   End
   Begin VB.CommandButton cmdCancel 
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
      Height          =   525
      Left            =   3150
      TabIndex        =   3
      Top             =   3630
      Width           =   1185
   End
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
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   1350
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   2460
      Width           =   3015
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000D&
      Height          =   855
      Index           =   3
      Left            =   0
      TabIndex        =   11
      Top             =   3465
      Width           =   5835
   End
   Begin VB.Label Label2 
      BorderStyle     =   1  'Fixed Single
      Height          =   60
      Left            =   -150
      TabIndex        =   10
      Top             =   3420
      Width           =   6015
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "User Login"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.27
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   2
      Left            =   120
      TabIndex        =   9
      Top             =   240
      Width           =   1395
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   30
      Index           =   1
      Left            =   0
      TabIndex        =   8
      Top             =   840
      Width           =   5850
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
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
      ForeColor       =   &H8000000D&
      Height          =   255
      Index           =   0
      Left            =   2340
      TabIndex        =   7
      Top             =   1275
      Width           =   255
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "User Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   255
      Left            =   1350
      TabIndex        =   6
      Top             =   1275
      Width           =   1035
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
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
      ForeColor       =   &H8000000D&
      Height          =   255
      Index           =   3
      Left            =   2340
      TabIndex        =   5
      Top             =   2190
      Width           =   255
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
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
      ForeColor       =   &H8000000D&
      Height          =   255
      Index           =   0
      Left            =   1350
      TabIndex        =   4
      Top             =   2190
      Width           =   1035
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000D&
      Height          =   855
      Index           =   1
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   5835
   End
End
Attribute VB_Name = "frmUserLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdModPass_Click()
    frmCreateModifyUser.Show 1
End Sub

Private Sub Form_GotFocus()
    txtUserName.SetFocus
End Sub

Private Sub txtPassword_GotFocus()
    Call txtGotFocus(txtPassword)
End Sub

Private Sub txtPassword_LostFocus()
    txtPassword.Text = Trim(txtPassword.Text)
End Sub

Private Sub txtUserName_GotFocus()
    Call txtGotFocus(txtUserName)
End Sub

Private Sub txtUserName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdCancel_Click()

    End
 
End Sub

Private Sub cmdOK_Click()
    If Len(txtUserName) = 0 Then
        MsgBox "Type User Name", vbInformation, cnstMsgInfo
        txtUserName.SetFocus
    Exit Sub
    End If
    If Len(txtPassword) = 0 Then
        MsgBox "Type Password", vbInformation, cnstMsgInfo
        txtPassword.SetFocus
        Exit Sub
    End If
  
    Call ConnectDatabase
    Set r = New ADODB.Recordset
        StrRecord = "SELECT UserID,UserStatus FROM Sys_User_Name WHERE (UserName='" & txtUserName.Text & "') AND (UserPWord='" & EncryptIt(txtPassword.Text, 11) & "') "
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
        MsgBox "Incorrect User Name or Password", vbInformation, "Login Error"
        txtUserName.SetFocus
        Exit Sub
        
    Else
    strUser = txtUserName.Text                   'Get User Name
    StrPass = txtPassword.Text                   'Get User Password

    MDIfrmMain.lblPassword = txtPassword.Text
    bytUserID = r!Userid
    strUserStatus = UserStatus
'    MDIfrmMain.lblCompanyName.Caption = r![Name] & " (" & txtYear.Text & ")"

        
    boJRMgt = False
    boSRMgt = False
    'boRptBuyer = True
    boRptBuyer = False
    MDIfrmMain.Show
    MDIfrmMain.mnuEmpExtOTEntry.Visible = False
    MDIfrmMain.mnuEmpExtDayEntry.Visible = False
    
    
    MDIfrmMain.mnuEmpAttendReport.Visible = False
    MDIfrmMain.mnuModifyCompany.Visible = False
    MDIfrmMain.mnuDeleteCom.Visible = False
    MDIfrmMain.mnuNext001.Visible = False
    MDIfrmMain.mnuOptLockDataEditing.Visible = False
    MDIfrmMain.mnuCreateUser.Visible = False
'    MDIfrmMain. mnuoptCompanyPermission.Visible = False
    
    Set R1 = New ADODB.Recordset
    StrRecord = "SELECT * FROM Sys_User_Name WHERE UserPWord='" & EncryptIt(txtPassword.Text, 11) & "';"
    R1.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        strUserStatus = R1![UserStatus]
        If R1![UserStatus] = "System Admin" Then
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
            Call ratemedical
            Call rateFoodPay
            Call rateProFund
            
            
            Call rateBasicW
            Call rateHRentW
            Call ratemedicalW
            Screen.MousePointer = vbDefault
            Unload Me
        Exit Sub
        End If

    End If
    R1.Close
    Set R1 = Nothing
    MDIfrmMain.mnucomInfor.Visible = False
    
    '''''
    End If
    r.Close

    If strUserStatus <> "System Admin" Then
        Call prcMenuInvisibleAll
        Call prcMenuVisibleCompany
    End If
    MDIfrmMain.Show
    MDIfrmMain.lblCaption = ""
    MDIfrmMain.lblCaption = strComNameTxt
    ''=======================

'''''''''''''''''''''''''''''''''''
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
    Call ratemedical
    Call rateFoodPay
    Call rateProFund
    
    Call rateBasicW
    Call rateHRentW
    Call ratemedicalW
    
    Screen.MousePointer = vbDefault
    Call ConnectDatabase
    Call prcLockDate
 ''''''''''''''''''''''''''''''
    
    Set r = Nothing
    
    Unload Me
End Sub

Private Sub Form_Load()
    Call prcMakeCenter(Me)
    Me.Refresh
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmUserLogin = Nothing
End Sub

Private Sub txtPassword_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPassword_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtUserName_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtUserName_LostFocus()
    txtUserName.Text = Trim(txtUserName.Text)
End Sub
