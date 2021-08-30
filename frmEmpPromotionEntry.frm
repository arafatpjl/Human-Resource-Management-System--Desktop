VERSION 5.00
Begin VB.Form frmEmpPromotionEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6123
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   8164
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6123
   ScaleWidth      =   8164
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Edit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1200
      TabIndex        =   21
      Top             =   5400
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Frame FrameCategory 
      Caption         =   " Employee Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   360
      TabIndex        =   16
      Tag             =   "W"
      Top             =   1080
      Width           =   7455
      Begin VB.OptionButton optWorker 
         Caption         =   "Workers"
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
         Height          =   255
         Left            =   360
         TabIndex        =   20
         Tag             =   "W"
         Top             =   240
         Value           =   -1  'True
         Width           =   1125
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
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
         Height          =   255
         Left            =   3930
         TabIndex        =   19
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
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
         Height          =   255
         Left            =   5760
         TabIndex        =   18
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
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
         Height          =   255
         Left            =   2160
         TabIndex        =   17
         Top             =   240
         Width           =   1035
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6720
      TabIndex        =   10
      Top             =   5400
      Width           =   1095
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save / Update"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12.23
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3480
      TabIndex        =   4
      Top             =   5400
      Width           =   3015
   End
   Begin VB.Frame Frame2 
      Caption         =   "Present Status"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   12.23
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF00FF&
      Height          =   3255
      Left            =   360
      TabIndex        =   8
      Top             =   1800
      Width           =   7455
      Begin VB.TextBox txtjoindate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   3840
         TabIndex        =   5
         Top             =   1080
         Width           =   3375
      End
      Begin VB.TextBox txtdesig 
         Height          =   285
         Left            =   4800
         TabIndex        =   23
         Text            =   "Text1"
         Top             =   2880
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.CommandButton cmdshow 
         Caption         =   "Show"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   600
         TabIndex        =   1
         Top             =   2280
         Width           =   855
      End
      Begin VB.TextBox txtEmpcode 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   480
         TabIndex        =   0
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox txtdate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   350
         Left            =   5280
         TabIndex        =   2
         Top             =   480
         Width           =   1935
      End
      Begin VB.ComboBox cboPresDesig 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3840
         TabIndex        =   3
         Top             =   2520
         Width           =   3375
      End
      Begin VB.ComboBox cboPresSubDept 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   273
         Left            =   3840
         Style           =   1  'Simple Combo
         TabIndex        =   7
         Top             =   2040
         Width           =   3375
      End
      Begin VB.ComboBox cboPresDept 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   273
         Left            =   3840
         Style           =   1  'Simple Combo
         TabIndex        =   6
         Top             =   1560
         Width           =   3375
      End
      Begin VB.Shape Shape2 
         Height          =   2055
         Left            =   2040
         Top             =   960
         Width           =   5295
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Employee Code"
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
         Left            =   360
         TabIndex        =   25
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00808080&
         FillColor       =   &H00C0C0C0&
         FillStyle       =   0  'Solid
         Height          =   2055
         Left            =   240
         Top             =   960
         Width           =   1695
      End
      Begin VB.Label Label2 
         Caption         =   "Joining date :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2280
         TabIndex        =   24
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label10 
         Caption         =   "Promotion Date"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5400
         TabIndex        =   22
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label Label8 
         Caption         =   "Designation :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   2280
         TabIndex        =   12
         Top             =   2520
         Width           =   1455
      End
      Begin VB.Label Label6 
         Caption         =   "Section :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2280
         TabIndex        =   11
         Top             =   2040
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "Department :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2280
         TabIndex        =   9
         Top             =   1560
         Width           =   1455
      End
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Employee Promotion Entry"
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
      Height          =   495
      Left            =   2040
      TabIndex        =   15
      Top             =   240
      Width           =   3960
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   2
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   8175
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   13
      Top             =   5160
      Width           =   8175
   End
End
Attribute VB_Name = "frmEmpPromotionEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboPresDept_Click()
'If Len(cboPresDept) = 0 Then Exit Sub
    'Call SubDeptName(cboPresSubDept, cboPresDept)
End Sub

Private Sub cboPresDept_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub cboPresDesig_GotFocus()
Designation cboPresDesig
End Sub

Private Sub cboPresDesig_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub cboPresEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub cboPresSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub


Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdDelete_Click()
'Set MainComm = New ADODB.Command
'MainComm.ActiveConnection = MainConn
'On Error GoTo Er
'If cmdDelete.Caption = "Delete" Then
'If Len(cboPresEmpCode) = 0 Then
'MsgBox "Select Employeecode", vbCritical, "Alert"
'cboPresEmpCode.SetFocus
'Exit Sub
'End If
'If Len(txtdate) = 0 Then
'MsgBox "You should provide promotion date", vbCritical, "Alert"
'txtdate.SetFocus
'Exit Sub
'End If
'If Len(cboPresDesig) = 0 Then
'MsgBox "No Designation", vbCritical
'cboPresDesig.SetFocus
'Exit Sub
'End If
'If MsgBox("Are you sure to dalete ?", vbYesNo, "Confirmation") = vbNo Then Exit Sub
'MainConn.BeginTrans
'MainComm.CommandText = "delete from Emp_Promotion_History where ComId=" & CompanyID & " and PresEmpcode='" & cboPresEmpCode & "' and PresDept='" & cboPresDept & "' and PresSubDept='" & cboPresSubDept & "' and PresDesig='" & cboPresDesig & "' and Promdate='" & txtdate & "';"
'MainComm.Execute
'MainConn.CommitTrans
'MsgBox "Deleted Successfully", vbInformation, "Deleted..."
'cboPresEmpCode.SetFocus
'cboPresDesig.Clear
'cmdDelete.Caption = "Edit"
'cmdSave.Caption = "Save"
'ElseIf cmdDelete.Caption = "Edit" Then
'cmdDelete.Caption = "Delete"
'cmdSave.Caption = "Update"
'End If
'Er:
'If Err.Number > 0 Then
'MsgBox Err.Description
'MainConn.RollbackTrans
'Exit Sub
'End If
End Sub

Private Sub cmdSave_Click()
Dim Maxsl As Double
Set MainComm = New ADODB.Command
Set r = New ADODB.Recordset
On Error GoTo ErrorHandler
MainComm.ActiveConnection = MainConn

If Len(txtEmpCode) = 0 Then
MsgBox "Select Employeecode", vbInformation, "Alert"
txtEmpCode.SetFocus
Exit Sub
End If
If Len(cboPresDesig) = 0 Then
MsgBox "Empty Designation !", vbInformation, "Alert"
cboPresDesig.SetFocus
Exit Sub
End If

If Len(txtDate) = 0 Then
MsgBox "You should provide promotion date", vbInformation, "Alert"
txtDate.SetFocus
Exit Sub
End If
If Len(cboPresDept) = 0 Then
MsgBox "Empty Department !", vbInformation, "Alert"
cboPresDept.SetFocus
Exit Sub
End If
If Len(cboPresSubDept) = 0 Then
MsgBox "Empty Section !", vbInformation, "Alert"
cboPresSubDept.SetFocus
Exit Sub
End If


StrRecord = "Select Max(sl)as Maxsl from Emp_Promotion_History"
r.Open StrRecord, MainConn, adOpenStatic
If Not IsNull(r![Maxsl]) Then
Maxsl = r![Maxsl] + 1
Else
Maxsl = 1
End If

    MainConn.BeginTrans
    MainComm.CommandText = "Insert into Emp_Promotion_History(SL,ComId,Empcode, Dept,SubDept,Desig,Joindate,Wstatus,PromDate,UserName,Entrydate,Entrytime)values(" & Maxsl & "," & CompanyID & ",'" & txtEmpCode & "','" & cboPresDept & "','" & cboPresSubDept & "','" & cboPresDesig & "','" & txtJoinDate & "','" & FrameCategory.Tag & "','" & txtDate & "','" & strUser & "','" & Date & "',GETDATE());"
    MainComm.Execute

    If txtdesig.Text <> cboPresDesig.Text Then

        MainComm.CommandText = "Exec PRCDESIGINFO " & CompanyID & ",'" & cboPresDept.Text & "','" & cboPresSubDept & "','" & FrameCategory.Tag & "','" & txtEmpCode.Text & "','" & cboPresDesig & "' "
        MainComm.Execute
        
    
    End If
    
    
    MainConn.CommitTrans
     
     
ErrorHandler:
   If Err.Number <> 0 Then
      MsgBox Err.Description, vbCritical, cnstMsgErDB
     Screen.MousePointer = vbDefault
    MainConn.RollbackTrans

     Err.Number = 0
     Exit Sub
    End If
    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo
    cboPresDept.Clear
    cboPresSubDept.Clear
    cboPresDesig.Clear
    txtJoinDate.Text = ""
    txtEmpCode.SetFocus

End Sub

Private Sub cmdShow_Click()
Set r = New ADODB.Recordset
StrRecord = "SELECT * FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & txtEmpCode.Text & "') AND (MLEFT=0));"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
        MsgBox "Record not found", vbInformation, cnstMsgInfo
        txtEmpCode.SetFocus
    Exit Sub
    End If
    txtJoinDate.Text = r![JoiningDate]
cboPresDesig.Text = r![Designation]
cboPresDept.Text = r![Department]
cboPresSubDept.Text = r![Section]
txtdesig.Text = r![Designation]
End Sub

Private Sub cmdshow_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub optJrMgt_Click()
FrameCategory.Tag = "J"
End Sub

Private Sub optSrMgt_Click()
 FrameCategory.Tag = "S"
End Sub

Private Sub optStaff_Click()
FrameCategory.Tag = "F"
End Sub

Private Sub optWorker_Click()
FrameCategory.Tag = "W"
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_LostFocus()
If Len(txtDate) = 0 Then Exit Sub
  txtDate.Text = FormatDate(txtDate)
End Sub

Private Sub txtEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub
