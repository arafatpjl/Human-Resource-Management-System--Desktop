VERSION 5.00
Begin VB.Form frmLoginInformation 
   BackColor       =   &H00EAF5F5&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7800
   ClientLeft      =   45
   ClientTop       =   -60
   ClientWidth     =   7320
   ControlBox      =   0   'False
   Icon            =   "frmLoginInformation.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   7320
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox lstCompany 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4110
      Left            =   150
      Style           =   1  'Checkbox
      TabIndex        =   3
      Top             =   2520
      Width           =   7035
   End
   Begin VB.ComboBox cmbUserName 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1920
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1920
      Width           =   4545
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Close"
      DisabledPicture =   "frmLoginInformation.frx":12FA
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   120
      Picture         =   "frmLoginInformation.frx":1BC1
      TabIndex        =   2
      Top             =   7110
      Width           =   1575
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Update"
      DisabledPicture =   "frmLoginInformation.frx":4155
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   5610
      Picture         =   "frmLoginInformation.frx":4A3C
      TabIndex        =   1
      Top             =   7080
      Width           =   1575
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   12
      Top             =   6840
      Width           =   7335
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Company Permission"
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
      Left            =   240
      TabIndex        =   11
      Top             =   240
      Width           =   3135
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   7335
   End
   Begin VB.Label Label9 
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   0
      TabIndex        =   9
      Top             =   1770
      Width           =   7995
   End
   Begin VB.Label Label8 
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   0
      TabIndex        =   8
      Top             =   6750
      Width           =   7995
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Select User :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   360
      TabIndex        =   7
      Top             =   1980
      Width           =   1605
   End
   Begin VB.Label Label4 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   $"frmLoginInformation.frx":70D1
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   645
      Left            =   660
      TabIndex        =   6
      Top             =   1050
      Width           =   6165
   End
   Begin VB.Label Label3 
      BackColor       =   &H80000009&
      BackStyle       =   0  'Transparent
      Caption         =   "Company List :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   150
      TabIndex        =   5
      Top             =   2280
      Width           =   1605
   End
   Begin VB.Label Label2 
      BackColor       =   &H007B571C&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   825
      Left            =   -120
      TabIndex        =   4
      Top             =   960
      Width           =   7935
   End
End
Attribute VB_Name = "frmLoginInformation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim flag As Integer
Dim strCompany

Private Sub cmbUserName_Click()
    cmbUserName.Tag = 0
    If cmbUserName.ListIndex >= 0 Then
        cmbUserName.Tag = cmbUserName.ItemData(cmbUserName.ListIndex)
        Call prcCheckCompanyPermission
    End If
End Sub

Private Sub cmbUserName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub Form_Load()
On Error GoTo x
    Call prcMakeCenter(Me)
    
    Call prcAddUserName(cmbUserName)
    Call prcFillList
    Call prcSettingForm
Exit Sub
x:
MsgBox Err.Description, vbCritical, AppTitle
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
On Error GoTo x
    If fncBlank = True Then Exit Sub
    Call fncSaveCompanyPermission
        
    MsgBox "Update successfully.", vbInformation, App.Title
Exit Sub
x:
Con.RollbackTrans
MsgBox Err.Description, vbCritical, AppTitle
End Sub

Private Sub prcFillList()
On Error GoTo x
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    Mysql = "Select ID, Name from Company_Information Order By ID;"
    MainComm.CommandText = Mysql
    Set rs = MainComm.Execute
    
    lstCompany.Clear
    If rs.EOF = False And rs.BOF = False Then
        Do While Not rs.EOF
            lstCompany.AddItem rs("Name").Value
            lstCompany.ItemData(lstCompany.NewIndex) = rs("ID").Value
        rs.MoveNext
        Loop
    End If
    
    Set MainComm = Nothing
Exit Sub
x:
MsgBox Err.Description, vbCritical, AppTitle
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmLoginInformation = Nothing
End Sub

Private Sub lstCompany_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub prcSettingForm()
    cmbUserName.ListIndex = -1
    lstCompany.Enabled = True
    cmbUserName.Enabled = True
    
''    Dim i As Integer
''    For i = 0 To lstCompany.ListCount - 1
''        lstCompany.Selected(i) = False
''    Next
End Sub

Private Function fncBlank() As Boolean
    fncBlank = True
        Dim blnCompany As Boolean
        For i = 0 To lstCompany.ListCount - 1
            If lstCompany.Selected(i) = True Then
                blnCompany = True
            End If
        Next
        If blnCompany = False Then
            MsgBox "You should provide check mark for company.", vbExclamation, AppTitle
            lstCompany.SetFocus
        Exit Function
        End If
    fncBlank = False
End Function

Private Function fncSaveCompanyPermission()
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn

    Mysql = " Delete From User_Company Where UserID = " & cmbUserName.Tag & ";"
    MainComm.CommandText = Mysql
    MainComm.Execute
    
    Mysql = ""
    For i = 0 To lstCompany.ListCount - 1
        lstCompany.Tag = 0
        lstCompany.Tag = lstCompany.ItemData(i)
        
        
        If lstCompany.Selected(i) = True Then
            Mysql = " Insert Into User_Company (UserID, Comid, Status) Values (" & cmbUserName.Tag & ", " & lstCompany.Tag & ", 0) ;"
            MainComm.CommandText = Mysql
            MainComm.Execute
        End If
    Next
    Set MainComm = Nothing
End Function

Private Sub prcCheckCompanyPermission()
    Dim i As Integer
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    For i = 0 To lstCompany.ListCount - 1
        lstCompany.Selected(i) = False
    Next
    
    Mysql = "Select Comid, ComName from viewUserCompany Where UserID = " & cmbUserName.Tag & ";"
    MainComm.CommandText = Mysql
    Set rs = MainComm.Execute
    If rs.EOF = False And rs.BOF = False Then
        Do While Not rs.EOF
            lstCompany.Tag = 0
            
            For i = 0 To lstCompany.ListCount - 1
                lstCompany.Tag = lstCompany.ItemData(i)
                If rs("Comid") = lstCompany.Tag Then lstCompany.Selected(i) = True
            Next
        rs.MoveNext
        Loop
    End If
    Set MainComm = Nothing
End Sub

