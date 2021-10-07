VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmPreviewEmployeeImage 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Preview Employee Picture"
   ClientHeight    =   7350
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   9675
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
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7350
   ScaleWidth      =   9675
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtNewEmployeeCode 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   180
      TabIndex        =   15
      Top             =   4230
      Width           =   1935
   End
   Begin VB.TextBox txtEmpName 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Height          =   315
      Left            =   180
      Locked          =   -1  'True
      TabIndex        =   13
      Top             =   3000
      Width           =   3195
   End
   Begin VB.TextBox txtImagePath 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Height          =   315
      Left            =   180
      Locked          =   -1  'True
      TabIndex        =   11
      Top             =   6270
      Width           =   9345
   End
   Begin MSComDlg.CommonDialog dlgCommonDialog 
      Left            =   4140
      Top             =   6690
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Save"
      Height          =   345
      Left            =   180
      TabIndex        =   10
      Top             =   6810
      Width           =   1155
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "&Edit"
      Height          =   315
      Left            =   2160
      TabIndex        =   9
      Top             =   4230
      Width           =   765
   End
   Begin VB.ComboBox cboEmpCode 
      Height          =   315
      Left            =   180
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2220
      Width           =   3195
   End
   Begin VB.ComboBox cboSubDept 
      Height          =   315
      Left            =   180
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1470
      Width           =   3195
   End
   Begin VB.ComboBox cboDept 
      Height          =   315
      Left            =   180
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   720
      Width           =   3195
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   8370
      TabIndex        =   1
      Top             =   6780
      Width           =   1155
   End
   Begin VB.PictureBox picPreviewImage 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5655
      Left            =   3510
      ScaleHeight     =   5595
      ScaleWidth      =   5925
      TabIndex        =   0
      Top             =   450
      Width           =   5985
   End
   Begin VB.Label Label7 
      Caption         =   "New Employee Code"
      Height          =   255
      Left            =   210
      TabIndex        =   16
      Top             =   3930
      Width           =   1815
   End
   Begin VB.Label Label6 
      Caption         =   "Employee Name"
      Height          =   255
      Left            =   180
      TabIndex        =   14
      Top             =   2700
      Width           =   1485
   End
   Begin VB.Label Label5 
      Caption         =   "Image Path"
      Height          =   255
      Left            =   180
      TabIndex        =   12
      Top             =   5970
      Width           =   1095
   End
   Begin VB.Label Label4 
      Caption         =   "Employee Code"
      Height          =   225
      Left            =   180
      TabIndex        =   8
      Top             =   1950
      Width           =   1515
   End
   Begin VB.Label Label3 
      Caption         =   "Sub Department"
      Height          =   225
      Left            =   180
      TabIndex        =   7
      Top             =   1200
      Width           =   1635
   End
   Begin VB.Label Label2 
      Caption         =   "Department"
      Height          =   225
      Left            =   180
      TabIndex        =   6
      Top             =   420
      Width           =   2025
   End
   Begin VB.Label Label1 
      Caption         =   "Preview Image"
      Height          =   255
      Left            =   3510
      TabIndex        =   5
      Top             =   150
      Width           =   1605
   End
End
Attribute VB_Name = "frmPreviewEmployeeImage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    SubDeptName cboSubDept, cboDept
    picPreviewImage.Picture = LoadPicture("")
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cboSubDept.SetFocus
End Sub

Private Sub cboEmpCode_Click()
Dim strImagePath As String
On Error GoTo x
    Set r = New ADODB.Recordset
        Mysql = "Select ComID, EmployeeCode, EmployeeName, IfImage, ImagePath From viewEmployee_Image_Information Where ComID = " & CompanyID & " And EmployeeCode= '" & cboEmpCode.Text & "'"
        r.Open Mysql, MainConn, adOpenDynamic
        If r.EOF = False And r.BOF = False Then
            txtEmpName.Text = r.Fields(2)
            strImagePath = r.Fields(4)
        Else
            txtEmpName.Text = ""
            strImagePath = ""
        End If
    Set r = Nothing
    txtImagePath.Text = strImagePath
    picPreviewImage.Picture = LoadPicture(strImagePath)
    Exit Sub
x:
    MsgBox Err.Description, vbCritical, cnstMsgErDB
    Exit Sub
End Sub

Private Sub cboSubDept_Click()
    cboEmpCode.Clear
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        cboEmpCode.SetFocus
    End If
End Sub

Private Sub cboSubDept_LostFocus()
    If cboDept.Text <> "" And cboSubDept.Text <> "" Then
        If boJRMgt = True And boSRMgt = True Then
            ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, ""
        ElseIf boJRMgt = True Then
            ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "J"
        Else
            ActiveEmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "W"
        End If
    End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdEdit_Click()
Dim sFile1 As String
Dim sFile2 As Integer
Dim intEmpCode As Integer
Dim strImagePath As String
On Error GoTo x
    If txtNewEmployeeCode.Text = "" Then
    
    Else
        MainConn.BeginTrans
        intEmpCode = Len(cboEmpCode.Text) + 4
        sFile1 = txtImagePath.Text
        sFile2 = Len(sFile1)
        strImagePath = Mid(sFile1, 1, (sFile2 - intEmpCode)) & txtNewEmployeeCode.Text & ".jpg"
        
        Call prcUpdateImagePath(2, txtNewEmployeeCode.Text, strImagePath)
    End If
    MainConn.CommitTrans
'    FileCopy txtImagePath, strImagePath
    Exit Sub
x:
    MsgBox Err.Description, vbCritical + vbDefaultButton1
    MainConn.RollbackTrans
    Exit Sub
  
End Sub

Private Sub cmdUpdate_Click()
Dim sFile As String
    
    With dlgCommonDialog
        .DialogTitle = "Open"
        .CancelError = False
        'ToDo: set the flags and attributes of the common dialog control
        .Filter = "All Image (*.JPG;*.BMP)|*.JPG;*.BMP"
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        sFile = .FileName
    End With
    txtImagePath.Text = sFile
    Call prcUpdateImagePath(1, cboEmpCode.Text, sFile)
End Sub

Private Sub prcUpdateImagePath(intStatus As Integer, strEmployeeCode As String, strImagePath As String)
    Set r = New ADODB.Recordset
    
        Mysql = "Select * From Employee_Image_Information Where ComID = " & CompanyID & " And EmployeeCode='" & strEmployeeCode & "'"
        r.Open Mysql, MainConn, adOpenStatic
        
        If r.EOF = False And r.BOF = False Then
            MsgBox "This Employee Picture alrady set.", vbCritical + vbDefaultButton1
            Set r = Nothing
            Exit Sub
        End If
        r.Close
        If intStatus = 1 Then
            Mysql = "Insert Into Employee_Image_Information (ComID, EmployeeCode,IfImage,ImagePath) Values (" & CompanyID & ", '" & strEmployeeCode & "', 1 , '" & strImagePath & "')"
            r.Open Mysql, MainConn, adOpenDynamic
        ElseIf intStatus = 2 Then
            FileCopy txtImagePath, strImagePath
            Mysql = "Update Employee_Image_Information Set EmployeeCode = '" & strEmployeeCode & "',ImagePath='" & strImagePath & "' Where ComID = " & CompanyID & " And EmployeeCode = '" & cboEmpCode.Text & "'"
            r.Open Mysql, MainConn, adOpenDynamic
        End If
        MsgBox "Update Successfully", vbInformation + vbDefaultButton1
    Set r = Nothing
End Sub

Private Sub Form_Load()
    DeptName cboDept
End Sub
