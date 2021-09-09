VERSION 5.00
Begin VB.Form frmLogin 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3210
   ClientLeft      =   3435
   ClientTop       =   3045
   ClientWidth     =   5160
   ControlBox      =   0   'False
   Icon            =   "frmLogIn.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1896.574
   ScaleMode       =   0  'User
   ScaleWidth      =   4844.96
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtUserName 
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
      ForeColor       =   &H00800080&
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   1710
      TabIndex        =   0
      Top             =   1125
      Width           =   2295
   End
   Begin VB.CommandButton cmdOK 
      BackColor       =   &H00C0C000&
      Caption         =   "&Ok"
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
      Left            =   2550
      TabIndex        =   2
      ToolTipText     =   "Check Password"
      Top             =   2490
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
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
      Left            =   1350
      TabIndex        =   3
      ToolTipText     =   "Form Close"
      Top             =   2490
      Width           =   1095
   End
   Begin VB.TextBox txtPassword 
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
      ForeColor       =   &H00800080&
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   1710
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   1605
      Width           =   2295
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   1050
      Left            =   0
      TabIndex        =   10
      Top             =   2160
      Width           =   5175
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Logging On"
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
      Height          =   495
      Left            =   240
      TabIndex        =   9
      Top             =   120
      Width           =   2775
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   930
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   5175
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
      Left            =   1470
      TabIndex        =   7
      Top             =   1155
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "User Name"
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
      Left            =   330
      TabIndex        =   6
      Top             =   1155
      Width           =   975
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
      Index           =   3
      Left            =   1470
      TabIndex        =   5
      Top             =   1635
      Width           =   255
   End
   Begin VB.Label Label5 
      Caption         =   "Password"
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
      Left            =   330
      TabIndex        =   4
      Top             =   1635
      Width           =   975
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub txtPassword_GotFocus()
    Call fncGotFocus(txtPassword)
End Sub

Private Sub txtPassword_LostFocus()
    txtPassword.Text = Trim(txtPassword.Text)
End Sub

Private Sub txtUserName_GotFocus()
    Call fncGotFocus(txtUserName)
End Sub

Private Sub txtUserName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()

On Error GoTo x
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
  
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
        StrRecord = "SELECT UserNM, Status,NewStatus FROM User_Log_On WHERE UserNM='" & EncryptIt(txtUserName.Text, 11) & "'AND Password='" & EncryptIt(txtPassword.Text, 11) & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.RecordCount = 0 Then
            MsgBox "Incorrect User Name or Password", vbInformation, "Login Error"
            txtUserName.SetFocus
            Exit Sub
        Else
            strUser = txtUserName.Text                  'Get User Name
            StrPass = txtPassword.Text                  'Get User Password
            Call fncComputerName                        'Get Computer Name
            strNewStatus = r!NewStatus
            MDIfrmMain.mnuLogIn.Visible = False
            MDIfrmMain.mnucomInfor.Visible = True
            MDIfrmMain.lblPassword = txtPassword.Text
            If r![Status] <> EncryptIt("System Admin", 11) Then
                MDIfrmMain.mnuNew.Visible = False
                MDIfrmMain.mnuNext.Visible = False
            End If
        End If
        r.Close
    Set r = Nothing
    Screen.MousePointer = vbDefault
    strUserPJL = UCase(Trim(txtUserName.Text))
    strUserlogvar = UCase(Trim(txtUserName.Text))
    Unload Me
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Logging On"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmLogin = Nothing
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

Public Function fncComputerName() As String
    Dim ComputerName As String, temp As String
    ComputerName = Space(255)
    temp = GetComputerName(ComputerName, 255)
    If temp <> 0 Then
         ComputerName = Mid(Trim(ComputerName), 1, Len(Trim(ComputerName)) - 1)
    Else
        ComputerName = "#Error"
    End If
    
    fncComputerName = ComputerName
    getComName = ComputerName
End Function
