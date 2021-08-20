VERSION 5.00
Begin VB.Form frmEmpBudgetEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5642
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   5993
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5642
   ScaleWidth      =   5993
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Left            =   240
      TabIndex        =   9
      Tag             =   "W"
      Top             =   1080
      Width           =   5535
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
         TabIndex        =   13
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
         Left            =   2760
         TabIndex        =   12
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
         Left            =   3960
         TabIndex        =   11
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
         Left            =   1680
         TabIndex        =   10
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
      Left            =   4680
      TabIndex        =   4
      Top             =   4920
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
      Left            =   1920
      TabIndex        =   1
      Top             =   4920
      Width           =   2415
   End
   Begin VB.Frame Frame2 
      Caption         =   "Budget Manpower"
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
      Height          =   2655
      Left            =   240
      TabIndex        =   2
      Top             =   1800
      Width           =   5535
      Begin VB.TextBox txtBudget 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1800
         TabIndex        =   18
         Top             =   1800
         Width           =   3375
      End
      Begin VB.ComboBox CmbSubDept 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   840
         Width           =   3375
      End
      Begin VB.ComboBox CmbDept 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   360
         Width           =   3375
      End
      Begin VB.ComboBox cboDesig 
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
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   1320
         Width           =   3375
      End
      Begin VB.Label Label2 
         Caption         =   "Budget :"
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
         Left            =   240
         TabIndex        =   17
         Top             =   1800
         Width           =   1455
      End
      Begin VB.Label Label1 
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
         Left            =   240
         TabIndex        =   16
         Top             =   1320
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
         Left            =   240
         TabIndex        =   5
         Top             =   840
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
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Employee Budget Entry"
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
      Left            =   960
      TabIndex        =   8
      Top             =   240
      Width           =   3465
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   2
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   6015
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   6
      Top             =   4680
      Width           =   6015
   End
End
Attribute VB_Name = "frmEmpBudgetEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmbDept_CLICK()
    If Len(CmbDept) = 0 Then Exit Sub
    Call SubDeptName(CmbSubDept, CmbDept)
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdSave_Click()

Set MainComm = New ADODB.Command
Set r = New ADODB.Recordset
On Error GoTo ErrorHandler
MainComm.ActiveConnection = MainConn

If Len(CmbDept) = 0 Then
MsgBox "Select Department", vbInformation, "Alert"
CmbDept.SetFocus
Exit Sub
End If
If Len(CmbSubDept) = 0 Then
MsgBox "Select Section", vbInformation, "Alert"
CmbSubDept.SetFocus
Exit Sub
End If

If Len(cboDesig) = 0 Then
MsgBox "You should provide Designation", vbInformation, "Alert"
cboDesig.SetFocus
Exit Sub
End If

If Len(txtBudget) = 0 Or Val(txtBudget) = 0 Then
MsgBox "You should provide Authorised Manpower", vbInformation, "Alert"
cboDesig.SetFocus
Exit Sub
End If


    MainConn.BeginTrans
    
        MainComm.CommandText = "DELETE FROM Authorised_Manpower WHERE comid=" & CompanyID & " AND DEPARTMENT='" & CmbDept.Text & "' AND SECTION='" & CmbSubDept.Text & "' AND WSTATUS='" & FrameCategory.Tag & "' AND DESIGADDI='" & cboDesig.Text & "';"
        MainComm.Execute
    
        MainComm.CommandText = "Insert into Authorised_Manpower(ComId,WSTATUS,DepARtMENT,SECTION,DesigADDI,AUTH_MANPOWER,UserName,UserPass,ComputerName,EntryDate,EntryTime)values(" & CompanyID & ",'" & FrameCategory.Tag & "','" & CmbDept.Text & "','" & CmbSubDept.Text & "','" & cboDesig.Text & "','" & txtBudget.Text & "','" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
        MainComm.Execute


    
    MainConn.CommitTrans
     
     
ErrorHandler:
   If Err.Number <> 0 Then
      MsgBox Err.Description, vbCritical, cnstMsgErDB
     Screen.MousePointer = vbDefault
    MainConn.RollbackTrans

     Err.Number = 0
     Exit Sub
    End If
    MsgBox "Successfully SAVED/Updated", vbInformation, cnstMsgInfo
    
End Sub

Private Sub Form_Load()
    Call DeptName(CmbDept)
    optWorker_Click
End Sub

Private Sub optJrMgt_Click()
FrameCategory.Tag = "J"
DESIG
End Sub

Private Sub optSrMgt_Click()
 FrameCategory.Tag = "S"
 DESIG
End Sub

Private Sub optStaff_Click()
FrameCategory.Tag = "F"
DESIG
End Sub

Private Sub optWorker_Click()
FrameCategory.Tag = "W"
DESIG
End Sub
Private Sub txtBudget_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub DESIG()
       
       cboDesig.Clear
       
        Set R1 = New ADODB.Recordset
        StrRecord = "SELECT B.DESIGADDI FROM (Select CASE WHEN WStatus='S' THEN 'SR. MGT' WHEN WStatus='J' THEN 'JR. MGT' WHEN WStatus='F' THEN 'STAFF' WHEN WStatus='W' THEN DESIGADDI END AS DESIGADDI from  Employee_Information As A " _
                      & "WHERE  A.ComID=" & CompanyID & " And A.Mleft=0 And A.WSTATUS='" & FrameCategory.Tag & "' And A.Mleave=0 And A.AttOff='N' AND Designation NOT IN ('MARKER','IRONER','SUPERVISOR','LEADER')" _
                      & "Group By A.DesigAddi,A.WSTATUS Union All " _
                      & "Select A.Designation from  Employee_Information As A " _
                      & "WHERE  A.ComID=" & CompanyID & " And A.WSTATUS='" & FrameCategory.Tag & "' AND A.Mleft=0 And A.Mleave=0 And A.AttOff='N' AND ( (A.WSTATUS='W' And Designation IN ('MARKER','IRONER')) OR (A.WSTATUS='F' And Designation IN ('SUPERVISOR','LEADER')))" _
                      & "Group By A.Designation,A.WSTATUS) AS B " _
                      & "GROUP BY B.DESIGADDI " _
                      & "ORDER BY B.DESIGADDI;"
        R1.Open StrRecord, MainConn, adOpenStatic
        If R1.EOF = False And R1.BOF = False Then
            Do Until R1.EOF
                cboDesig.AddItem R1![DesigAddi]
            R1.MoveNext
            Loop
        End If
    End Sub

