VERSION 5.00
Begin VB.Form frmVoot 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8040
   ClientLeft      =   3555
   ClientTop       =   2565
   ClientWidth     =   9525
   ControlBox      =   0   'False
   Icon            =   "frmVoot.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8040
   ScaleWidth      =   9525
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox List1 
      Columns         =   3
      Height          =   4335
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   8
      Top             =   2010
      Width           =   5355
   End
   Begin VB.ComboBox cboSubDept 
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
      Height          =   315
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1590
      Width           =   3885
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Generate &Report"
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
      Left            =   3630
      TabIndex        =   2
      Top             =   6570
      Width           =   1695
   End
   Begin VB.CommandButton cmdClose 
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
      Left            =   2430
      TabIndex        =   3
      Top             =   6570
      Width           =   1095
   End
   Begin VB.ComboBox cboDept 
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
      Height          =   315
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1140
      Width           =   3885
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   11
      Top             =   7080
      Width           =   9495
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Employee Voot List"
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
      Height          =   375
      Left            =   240
      TabIndex        =   10
      Top             =   240
      Width           =   4455
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   9615
   End
   Begin VB.Image Image1 
      Height          =   3045
      Left            =   5670
      Stretch         =   -1  'True
      Top             =   2010
      Width           =   3105
   End
   Begin VB.Label Label13 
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
      Index           =   1
      Left            =   1350
      TabIndex        =   7
      Top             =   1590
      Width           =   255
   End
   Begin VB.Label Label13 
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
      Left            =   1350
      TabIndex        =   6
      Top             =   1140
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Sub Dept."
      BeginProperty Font 
         Name            =   "Tahoma"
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
      Top             =   1590
      Width           =   1095
   End
   Begin VB.Label lblDept 
      Caption         =   "Department"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   150
      TabIndex        =   4
      Top             =   1140
      Width           =   1095
   End
End
Attribute VB_Name = "frmVoot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cboDept_LostFocus()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
    List1.Clear
End Sub

Private Sub cboSubDept_Click()
    List1.Clear
    Call prcAddEmployeeVoot
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()

    If Len(cboDept.Text) = 0 Then
        MsgBox "Select a Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If

    If Len(cboSubDept.Text) = 0 Then
        MsgBox "Select a Sub-Department", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        For i = 0 To List1.ListCount - 1
            If List1.Selected(i) = True Then
                MainComm.CommandText = "Select * From viewEmployee_Voot Where Comid = " & CompanyID & " and EmployeeCode = '" & List1.List(i) & "'"
                Set r = MainComm.Execute
                If r.EOF = False And r.BOF = False Then
                    Image1.Picture = LoadPicture(r("ImagePath").Value)
                    
                    MainComm.CommandText = "Update Voot Set SaveImage = '" & Image1.Picture & "' Where Comid = " & CompanyID & " and EmployeeCode = '" & List1.List(i) & "'"
                    MainComm.Execute
                End If
            End If
        Next
    MainConn.CommitTrans
    Screen.MousePointer = vbDefault
Exit Sub
ErrorHandler:
    MsgBox Err.Description, vbCritical, cnstMsgErDB
    MainConn.RollbackTrans
    Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Employee List With Picture"
    Call DeptName(cboDept)
    ' Call prcConReport(CrystalReport1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmVoot = Nothing
End Sub

Private Sub prcAddEmployeeVoot()
    List1.Clear
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    
    StrRecord = "SELECT EmployeeCode FROM viewEmployee_Voot WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept & "')" _
        & " AND ([Section]='" & cboSubDept & "') AND (WStatus<>'S') AND (MLeft=0)) Order By EmployeeCode;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            List1.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
    End If
    r.Close
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub
