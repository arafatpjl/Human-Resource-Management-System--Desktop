VERSION 5.00
Begin VB.Form frmFoodAttnRate 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5135
   ClientLeft      =   39
   ClientTop       =   -65
   ClientWidth     =   5421
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5135
   ScaleWidth      =   5421
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2775
      Left            =   120
      TabIndex        =   6
      Top             =   1200
      Width           =   5175
      Begin VB.ComboBox cboDept 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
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
         TabIndex        =   12
         Top             =   240
         Width           =   2925
      End
      Begin VB.ComboBox cboSubDept 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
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
         TabIndex        =   11
         Top             =   630
         Width           =   2925
      End
      Begin VB.TextBox txtDailyHrs 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2070
         TabIndex        =   10
         Top             =   1020
         Width           =   2895
      End
      Begin VB.TextBox txtFoodAmt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2070
         TabIndex        =   9
         Top             =   1440
         Width           =   2895
      End
      Begin VB.TextBox txtAttndBonusA 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2070
         TabIndex        =   8
         Top             =   1860
         Width           =   2895
      End
      Begin VB.TextBox txtExtraFood 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2070
         TabIndex        =   7
         Top             =   2280
         Width           =   2895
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
         Left            =   1740
         TabIndex        =   24
         Top             =   240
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblSubDept 
         Caption         =   "Sub Dept."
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
         Left            =   120
         TabIndex        =   22
         Top             =   645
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
         Index           =   0
         Left            =   1740
         TabIndex        =   21
         Top             =   645
         Width           =   255
      End
      Begin VB.Label Label1 
         Caption         =   "Attend Bous [A]"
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
         Left            =   120
         TabIndex        =   20
         Top             =   1890
         Width           =   1365
      End
      Begin VB.Label Label2 
         Caption         =   "Food Amount"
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
         Left            =   120
         TabIndex        =   19
         Top             =   1470
         Width           =   1185
      End
      Begin VB.Label Label3 
         Caption         =   "Duty Hours"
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
         Left            =   120
         TabIndex        =   18
         Top             =   1065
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
         Index           =   2
         Left            =   1740
         TabIndex        =   17
         Top             =   1065
         Width           =   255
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
         Left            =   1740
         TabIndex        =   16
         Top             =   1470
         Width           =   255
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
         Index           =   4
         Left            =   1740
         TabIndex        =   15
         Top             =   1890
         Width           =   255
      End
      Begin VB.Label Label4 
         Caption         =   "Extra Food"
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
         Left            =   120
         TabIndex        =   14
         Top             =   2310
         Width           =   1155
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
         Index           =   5
         Left            =   1740
         TabIndex        =   13
         Top             =   2310
         Width           =   255
      End
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Delete"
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
      Left            =   3000
      TabIndex        =   2
      Top             =   4350
      Width           =   1005
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Save"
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
      Left            =   4020
      TabIndex        =   0
      Top             =   4350
      Width           =   1095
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
      Left            =   270
      TabIndex        =   1
      Top             =   4350
      Width           =   1095
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   5
      Top             =   4200
      Width           =   5535
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Food Attn Rate"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   105
      TabIndex        =   4
      Top             =   240
      Width           =   2325
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   5535
   End
End
Attribute VB_Name = "frmFoodAttnRate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_Click()
    Set r = New ADODB.Recordset
        Mysql = "Select DutyHour,FoodAmt,AttnBonusA,ExtraFoodAmt From FoodAttendRate Where ComID = " & CompanyID & " And Department = '" & cboDept.Text & "' And SubDept = '" & cboSubDept.Text & "'"
        r.Open Mysql, MainConn, adOpenDynamic, adLockPessimistic
        If r.EOF = False And r.BOF = False Then
            txtDailyHrs.Text = r![DutyHour]
            txtFoodAmt.Text = r![FoodAmt]
            txtAttndBonusA.Text = r![AttnBonusA]
            txtExtraFood.Text = r![ExtraFoodAmt]
        Else
            txtDailyHrs.Text = 0
            txtFoodAmt.Text = 0
            txtAttndBonusA.Text = 0
            txtExtraFood.Text = 0
        End If
    Set r = Nothing
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
    If Len(cboDept) = 0 Then
        MsgBox "Select Name of DEPARTMENT", vbCritical, cnstMsgInfo
        cboDept.SetFocus
        Exit Sub
    End If
    If Len(cboSubDept) = 0 Then
        MsgBox "Select the Name of Sub Department", vbCritical, cnstMsgInfo
        cboSubDept.SetFocus
        Exit Sub
    End If
    Set MainComm = New ADODB.Command
     'DeleteRow = 1
     MainComm.ActiveConnection = MainConn
    'MainComm.CommandText = "Insert Into FoodAttendRate_DelEdit Select ComID,Department,SubDept,DutyHour,FoodAmt,AttnBonusA,AttnBonusB,ExtraFoodAmt,WStatus,Sign," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() From FoodAttendRate Where ComID = " & CompanyID & " And Department = '" & cboDept.Text & "' And SubDept = '" & cboSubDept.Text & "'"
    'MainComm.Execute
    
    MainComm.CommandText = "Delete From FoodAttendRate Where ComID = " & CompanyID & " And Department = '" & cboDept.Text & "' And SubDept = '" & cboSubDept.Text & "'"
    MainComm.Execute
    MsgBox "Data Delete Successfully Completed", vbInformation + vbOKOnly
    txtDailyHrs.Text = 0
    txtFoodAmt.Text = 0
    txtAttndBonusA.Text = 0
    txtExtraFood.Text = 0
End Sub

Private Sub cmdSave_Click()
        
    If Len(cboDept) = 0 Then
        MsgBox "Select Name of DEPARTMENT", vbCritical, cnstMsgInfo
        cboDept.SetFocus
        Exit Sub
    End If
    If Len(cboSubDept) = 0 Then
        MsgBox "Select the Name of Sub Department", vbCritical, cnstMsgInfo
        cboSubDept.SetFocus
        Exit Sub
    End If
    If Val(txtFoodAmt.Text) <= 0 Then
        MsgBox "Type Food Amount is Greater Then Zero", vbCritical, cnstMsgInfo
        txtFoodAmt.SetFocus
        Exit Sub
    End If
    If Val(txtAttndBonusA.Text) <= 0 Then
        MsgBox "Type Attendance Bonus Amount is Greater Then Zero", vbCritical, cnstMsgInfo
        txtAttndBonusA.SetFocus
        Exit Sub
    End If
    If Val(txtExtraFood.Text) <= 0 Then
        MsgBox "Type Extra Food Amount is Greater Then Zero", vbCritical, cnstMsgInfo
        txtExtraFood.SetFocus
        Exit Sub
    End If
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainConn.BeginTrans
    MainComm.CommandText = "Delete From FoodAttendRate Where ComID = " & CompanyID & " And Department = '" & cboDept.Text & "' And SubDept = '" & cboSubDept.Text & "'"
    MainComm.Execute
    MainComm.CommandText = "SET NOCOUNT ON Insert Into FoodAttendRate (ComID,Department,SubDept,DutyHour,FoodAmt,AttnBonusA,ExtraFoodAmt) Values(" & CompanyID & ",'" & cboDept.Text & "','" & cboSubDept.Text & "'," & Val(txtDailyHrs.Text) & "," & txtFoodAmt.Text & "," & txtAttndBonusA.Text & "," & txtExtraFood.Text & ")"
    MainComm.Execute
    MainConn.CommitTrans
    MsgBox "Data Save Successfully Completed", vbInformation + vbOKOnly
    txtDailyHrs.Text = 0
    txtFoodAmt.Text = 0
    txtAttndBonusA.Text = 0
    txtExtraFood.Text = 0
End Sub

Private Sub Form_Load()
    'Me.Height = 4245
    Call DeptName(cboDept)
End Sub

Private Sub txtAttndBonusA_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtAttndBonusA_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtAttndBonusA_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtExtraFood_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtExtraFood_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtExtraFood_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtDailyHrs_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtDailyHrs_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDailyHrs_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtFoodAmt_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtFoodAmt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFoodAmt_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub
