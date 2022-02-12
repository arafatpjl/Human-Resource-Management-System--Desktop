VERSION 5.00
Begin VB.Form frmUpdateEmployeePicture 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7200
   ClientLeft      =   45
   ClientTop       =   15
   ClientWidth     =   7860
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   7860
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Preview Image :"
      Height          =   3375
      Left            =   3840
      TabIndex        =   18
      Top             =   1080
      Width           =   3615
      Begin VB.Image picPreviewImage 
         Height          =   3015
         Left            =   240
         Stretch         =   -1  'True
         Top             =   240
         Width           =   3255
      End
      Begin VB.Shape Shape1 
         Height          =   3015
         Left            =   240
         Top             =   240
         Width           =   3255
      End
      Begin VB.Label lblMessage 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   435
         Left            =   300
         TabIndex        =   19
         Top             =   1560
         Width           =   3225
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3375
      Left            =   240
      TabIndex        =   9
      Top             =   1080
      Width           =   3495
      Begin VB.ComboBox cmbDepartment 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   540
         Width           =   3195
      End
      Begin VB.ComboBox cmbSubDepartment 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1260
         Width           =   3195
      End
      Begin VB.ComboBox cmbEmployeeCode 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   2010
         Width           =   3195
      End
      Begin VB.TextBox txtEmpName 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   2790
         Width           =   3195
      End
      Begin VB.Label Label2 
         Caption         =   "Department :"
         Height          =   225
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   2025
      End
      Begin VB.Label Label3 
         Caption         =   "Sub Department :"
         Height          =   225
         Left            =   120
         TabIndex        =   16
         Top             =   990
         Width           =   1635
      End
      Begin VB.Label Label4 
         Caption         =   "Employee Code :"
         Height          =   225
         Left            =   120
         TabIndex        =   15
         Top             =   1740
         Width           =   1515
      End
      Begin VB.Label Label6 
         Caption         =   "Employee Name :"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   2490
         Width           =   1485
      End
   End
   Begin VB.TextBox txtLocalContactAddress 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Height          =   705
      Left            =   180
      MaxLength       =   250
      MultiLine       =   -1  'True
      TabIndex        =   4
      Top             =   5430
      Width           =   6885
   End
   Begin VB.TextBox txtImagePath 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   180
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   4740
      Width           =   6855
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Save"
      Height          =   405
      Left            =   2280
      TabIndex        =   1
      Top             =   6480
      Width           =   1155
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   405
      Left            =   3840
      TabIndex        =   0
      Top             =   6480
      Width           =   1155
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Update Employee Picture"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   150
      TabIndex        =   8
      Top             =   240
      Width           =   3735
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   2
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   8055
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   6
      Top             =   6240
      Width           =   8055
   End
   Begin VB.Label Label9 
      Caption         =   "Local Contact Address :"
      Height          =   225
      Left            =   180
      TabIndex        =   5
      Top             =   5190
      Width           =   2025
   End
   Begin VB.Label Label5 
      Caption         =   "Image Path :"
      Height          =   225
      Left            =   180
      TabIndex        =   3
      Top             =   4470
      Width           =   1155
   End
End
Attribute VB_Name = "frmUpdateEmployeePicture"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmbDepartment_Click()
    cmbSubDepartment.Clear
    cmbEmployeeCode.Clear
    
    If Len(cmbDepartment) = 0 Then Exit Sub
    Call SubDeptName(cmbSubDepartment, cmbDepartment)
    picPreviewImage.Picture = LoadPicture("")
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbEmployeeCode_Click()
On Error GoTo x
    Dim strImagePath As String
    
    lblMessage.Caption = ""
    txtEmpName.Text = ""
    txtImagePath.Text = ""
    txtLocalContactAddress.Text = ""
    picPreviewImage.Picture = stdole.LoadPicture("")
    
    Set r = New ADODB.Recordset
        Mysql = "Select Name, Imagepath, LocalAddress From Employee_Information Where ComID = " & CompanyID & " And EmployeeCode= '" & cmbEmployeeCode.Text & "'"
        r.Open Mysql, MainConn, adOpenForwardOnly
        If r.EOF = False And r.BOF = False Then
            txtEmpName.Text = r("Name").Value
            txtImagePath.Text = r("ImagePath").Value & ""
            txtLocalContactAddress.Text = r("LocalAddress").Value & ""
            If Len(txtImagePath.Text) > 0 Then
                picPreviewImage.Picture = stdole.LoadPicture(ImagePath + txtImagePath.Text, 3255, 3135)
            End If
        End If
        r.Close
    Set r = Nothing
Exit Sub
x:
If Err.Number = 53 Then
    lblMessage.Caption = "Picture Not Found."
Exit Sub
End If

Set r = Nothing
MsgBox Err.Description, vbCritical, cnstMsgErDB
End Sub

Private Sub cboSubDept_Click()
    cmbEmployeeCode.Clear
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_LostFocus()
    If cmbDepartment.Text <> "" And cboSubDept.Text <> "" Then
        If boJRMgt = True And boSRMgt = True Then
            ActiveEmpCode cmbEmployeeCode, cmbDepartment.Text, cboSubDept.Text, ""
        ElseIf boJRMgt = True Then
            ActiveEmpCode cmbEmployeeCode, cmbDepartment.Text, cboSubDept.Text, "J"
        Else
            ActiveEmpCode cmbEmployeeCode, cmbDepartment.Text, cboSubDept.Text, "W"
        End If
    End If
End Sub

Private Sub cmbSubDepartment_Click()
    Call empcode(cmbEmployeeCode, cmbDepartment.Text, cmbSubDepartment.Text, "P")
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub


Private Sub cmdUpdate_Click()
    Call prcUpdateImagePath(1, cmbEmployeeCode.Text, txtImagePath.Text)
End Sub

Private Sub prcUpdateImagePath(intStatus As Integer, strEmployeeCode As String, strImagePath As String)
On Error GoTo x
    If Len(txtLocalContactAddress.Text) = 0 Then
        MsgBox "You should provide employee local contact address.", vbCritical, App.Title
        txtLocalContactAddress.SetFocus
    Exit Sub
    End If
    
    If MsgBox("Do you want to save picture of the employee " & cmbEmployeeCode.Text & "", vbQuestion + vbYesNo, App.Title) = vbNo Then Exit Sub
'        FileCopy txtImagePath, strImagePath
        Mysql = "Update Employee_Information Set LocalAddress = '" & txtLocalContactAddress.Text & "' Where ComID = " & CompanyID & " And EmployeeCode = '" & cmbEmployeeCode.Text & "'"
        MainComm.CommandText = Mysql
        MainComm.Execute
    MsgBox "Data Update Successfully.", vbInformation, App.Title
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
    Call prcMakeCenter(Me)
    Call DeptName(cmbDepartment)
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
End Sub

Private Sub txtLocalContactAddress_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtLocalContactAddress_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtLocalContactAddress_LostFocus()
    txtLocalContactAddress.Text = Trim(txtLocalContactAddress.Text)
End Sub
