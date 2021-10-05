VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmPermissiondept 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7545
   ClientLeft      =   45
   ClientTop       =   -60
   ClientWidth     =   7620
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmPermissiondept.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7545
   ScaleWidth      =   7620
   ShowInTaskbar   =   0   'False
   Begin VB.ComboBox cmbUserName 
      BackColor       =   &H00FFFFFF&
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
      Left            =   1710
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   990
      Width           =   3945
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Close"
      DisabledPicture =   "frmPermissiondept.frx":12FA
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
      Left            =   6120
      Picture         =   "frmPermissiondept.frx":1BC1
      TabIndex        =   1
      Top             =   1020
      Width           =   1425
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6015
      Left            =   120
      TabIndex        =   6
      Top             =   1440
      Width           =   7485
      _ExtentX        =   13203
      _ExtentY        =   10610
      _Version        =   393216
      Tab             =   1
      TabHeight       =   520
      TabCaption(0)   =   "Department"
      TabPicture(0)   =   "frmPermissiondept.frx":4155
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Label3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "lstUserMM"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "cmdSaveMM"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Check1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Section"
      TabPicture(1)   =   "frmPermissiondept.frx":4171
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Label1"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Label7"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "cmbMS_MM"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "lstUserMS"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "cmdSaveMS"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "Check2"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).ControlCount=   6
      TabCaption(2)   =   "Tab 2"
      TabPicture(2)   =   "frmPermissiondept.frx":418D
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "cmdSaveMSS"
      Tab(2).ControlCount=   1
      Begin VB.CheckBox Check2 
         Caption         =   "All"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   17
         Top             =   720
         Width           =   615
      End
      Begin VB.CheckBox Check1 
         Caption         =   "All"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -74760
         TabIndex        =   16
         Top             =   360
         Width           =   615
      End
      Begin VB.CommandButton cmdSaveMSS 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Save"
         DisabledPicture =   "frmPermissiondept.frx":41A9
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
         Left            =   -69360
         Picture         =   "frmPermissiondept.frx":4A70
         TabIndex        =   12
         Top             =   5520
         Width           =   1575
      End
      Begin VB.CommandButton cmdSaveMS 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Save"
         DisabledPicture =   "frmPermissiondept.frx":7004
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
         Left            =   5640
         Picture         =   "frmPermissiondept.frx":78CB
         TabIndex        =   11
         Top             =   5520
         Width           =   1575
      End
      Begin VB.ListBox lstUserMS 
         Columns         =   2
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4335
         ItemData        =   "frmPermissiondept.frx":9E5F
         Left            =   180
         List            =   "frmPermissiondept.frx":9E61
         Style           =   1  'Checkbox
         TabIndex        =   10
         Top             =   1020
         Width           =   7035
      End
      Begin VB.CommandButton cmdSaveMM 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Save"
         DisabledPicture =   "frmPermissiondept.frx":9E63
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
         Left            =   -69360
         Picture         =   "frmPermissiondept.frx":A72A
         TabIndex        =   9
         Top             =   5520
         Width           =   1575
      End
      Begin VB.ListBox lstUserMM 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4785
         ItemData        =   "frmPermissiondept.frx":CCBE
         Left            =   -74820
         List            =   "frmPermissiondept.frx":CCC0
         Style           =   1  'Checkbox
         TabIndex        =   8
         Top             =   690
         Width           =   7035
      End
      Begin VB.ComboBox cmbMS_MM 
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
         Left            =   2070
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   420
         Width           =   5145
      End
      Begin VB.Label Label7 
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Menu List :"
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
         Left            =   1140
         TabIndex        =   15
         Top             =   840
         Width           =   1605
      End
      Begin VB.Label Label3 
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "Main Menu List :"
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
         Left            =   -73920
         TabIndex        =   14
         Top             =   450
         Width           =   1605
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select Main Menu :"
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
         Left            =   210
         TabIndex        =   13
         Top             =   450
         Width           =   1800
      End
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Department Permission"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   645
      Left            =   120
      TabIndex        =   5
      Top             =   90
      Width           =   1230
   End
   Begin VB.Label Label9 
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   0
      TabIndex        =   4
      Top             =   810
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
      TabIndex        =   3
      Top             =   1020
      Width           =   1605
   End
   Begin VB.Label Label2 
      BackColor       =   &H00E26101&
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
      TabIndex        =   2
      Top             =   0
      Width           =   7935
   End
End
Attribute VB_Name = "frmPermissiondept"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim flag As Integer
Dim strCompany

Private Sub Check1_Click()
If Check1.Value = 1 Then
For i = 0 To lstUserMM.ListCount - 1
lstUserMM.Selected(i) = True
Next i
ElseIf Check1.Value = 0 Then
For i = 0 To lstUserMM.ListCount - 1
lstUserMM.Selected(i) = False
Next i
End If

End Sub

Private Sub Check2_Click()

If Check2.Value = 1 Then
For i = 0 To lstUserMS.ListCount - 1
lstUserMS.Selected(i) = True
Next i
ElseIf Check2.Value = 0 Then
For i = 0 To lstUserMS.ListCount - 1
lstUserMS.Selected(i) = False
Next i
End If

End Sub

Private Sub cmbMS_MM_Click()
    cmbMS_MM.Tag = 0
    If cmbMS_MM.ListIndex >= 0 Then
        cmbMS_MM.Tag = cmbMS_MM.ItemData(cmbMS_MM.ListIndex)
        
        Call prcFillListSubDept(lstUserMS, cmbMS_MM.Tag)
        Call prcCheckPermSubDept(lstUserMS, cmbUserName.Tag, cmbMS_MM.Tag)
    End If
End Sub

Private Sub cmbUserName_Click()
    lstUserMS.Clear
        
    cmbUserName.Tag = 0
    If cmbUserName.ListIndex >= 0 Then
        cmbUserName.Tag = cmbUserName.ItemData(cmbUserName.ListIndex)
        
        Call prcAddDept(cmbMS_MM, cmbUserName.Tag)
        Call prcCheckPermDept(lstUserMM, cmbUserName.Tag)
    End If
End Sub

Private Sub cmbUserName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdSaveMM_Click()
On Error GoTo x
    Dim MenuSel As Integer
    
    If Len(cmbUserName.Text) = 0 Then
        MsgBox "Select User Name.", vbCritical
        cmbUserName.SetFocus
    Exit Sub
    End If

    MenuSel = 0
    For i = 0 To lstUserMM.ListCount - 1
        If lstUserMM.Selected(i) = True Then MenuSel = MenuSel + 1
    Next
    
    If MsgBox("Do you want to save Department permission.", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
   
    Mysql = " Delete From Sys_User_Dept Where UserId = " & cmbUserName.Tag & ";"
    MainComm.CommandText = Mysql
    MainComm.Execute
    
    Mysql = ""
    For i = 0 To lstUserMM.ListCount - 1
        lstUserMM.Tag = 0
        lstUserMM.Tag = lstUserMM.ItemData(i)
        
        If lstUserMM.Selected(i) = True Then
            Mysql = " Insert Into Sys_User_Dept (UserId, Menu_Dept_Id) Values (" & cmbUserName.Tag & ", " & lstUserMM.Tag & ") ;"
            MainComm.CommandText = Mysql
            MainComm.Execute
        End If
    Next
    Set MainComm = Nothing
    MsgBox "Sucessfully Save Department Permission.", vbInformation
    
Exit Sub
x:
MsgBox Err.Description, vbCritical
End Sub


Private Sub cmdSaveMS_Click()
On Error GoTo x
    Dim MenuSel As Integer
    
    If Len(cmbUserName.Text) = 0 Then
        MsgBox "Select User Name.", vbCritical
        cmbUserName.SetFocus
    Exit Sub
    End If
    If Len(cmbMS_MM.Text) = 0 Then
        MsgBox "Select Main Menu.", vbCritical
        cmbMS_MM.SetFocus
    Exit Sub
    End If

    MenuSel = 0
    For i = 0 To lstUserMS.ListCount - 1
        If lstUserMS.Selected(i) = True Then MenuSel = MenuSel + 1
    Next

    
    If MsgBox("Do you want to save Sub-Department permission.", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn

    Mysql = "SET NOCOUNT ON Delete From Sys_SubDept_MS Where UserId = " & cmbUserName.Tag & " And Menu_Dept_Id = " & cmbMS_MM.Tag & ";"
    MainComm.CommandText = Mysql
    MainComm.Execute
    
    Mysql = ""
    For i = 0 To lstUserMS.ListCount - 1
        lstUserMS.Tag = 0
        lstUserMS.Tag = lstUserMS.ItemData(i)
        
        If lstUserMS.Selected(i) = True Then
            Mysql = " Insert Into Sys_SubDept_MS (UserId, Menu_SubDept_Id, Menu_Dept_Id) Values (" & cmbUserName.Tag & ", " & lstUserMS.Tag & ", " & cmbMS_MM.Tag & ") ;"
            MainComm.CommandText = Mysql
            MainComm.Execute
        End If
    Next
    Set MainComm = Nothing
    MsgBox "Sucessfully Save Sub-Department Permission.", vbInformation
Exit Sub
x:
MsgBox Err.Description, vbCritical
End Sub

Private Sub Form_Load()
On Error GoTo x
    Call prcMakeCenter(Me)
    
    Call prcAddUserName(cmbUserName)
    Call prcFillListDept(lstUserMM)
    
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



Private Sub Form_Unload(Cancel As Integer)
    Set frmPermissionCom = Nothing
End Sub

Private Sub Label10_Click()
End Sub

Private Sub lstUserMM_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub prcSettingForm()
    cmbUserName.ListIndex = -1
    lstUserMM.Enabled = True
    cmbUserName.Enabled = True

End Sub

Private Function fncBlank() As Boolean
    fncBlank = True
        Dim blnCompany As Boolean
        For i = 0 To lstUserMM.ListCount - 1
            If lstUserMM.Selected(i) = True Then
                blnCompany = True
            End If
        Next
        If blnCompany = False Then
            MsgBox "You should provide check mark for company.", vbExclamation, AppTitle
            lstUserMM.SetFocus
        Exit Function
        End If
    fncBlank = False
End Function

Private Function fncSaveCompanyPermission()
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn

    Mysql = " Delete From Sys_User_Company Where UserID = " & cmbUserName.Tag & ";"
    MainComm.CommandText = Mysql
    MainComm.Execute
    
    Mysql = ""
    For i = 0 To lstUserMM.ListCount - 1
        lstUserMM.Tag = 0
        lstUserMM.Tag = lstUserMM.ItemData(i)
        
        If lstUserMM.Selected(i) = True Then
            Mysql = " Insert Into Sys_User_Company (UserID, Comid) Values (" & cmbUserName.Tag & ", " & lstUserMM.Tag & ") ;"
            MainComm.CommandText = Mysql
            MainComm.Execute
        End If
    Next
    Set MainComm = Nothing
End Function



