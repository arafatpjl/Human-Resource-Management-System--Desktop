VERSION 5.00
Begin VB.Form frmSetEmpAttendID 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6695
   ClientLeft      =   2964
   ClientTop       =   2509
   ClientWidth     =   5434
   ControlBox      =   0   'False
   Icon            =   "frmSetEmpAttendID.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6695
   ScaleWidth      =   5434
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtdate 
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
      Height          =   285
      Left            =   1620
      TabIndex        =   4
      Top             =   1800
      Width           =   1815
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
      Height          =   645
      Left            =   240
      TabIndex        =   35
      Tag             =   "W"
      Top             =   960
      Width           =   4965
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
         Left            =   1410
         TabIndex        =   1
         Top             =   270
         Width           =   945
      End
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
         Left            =   120
         TabIndex        =   0
         Top             =   270
         Value           =   -1  'True
         Width           =   1065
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
         Left            =   2430
         TabIndex        =   2
         Top             =   270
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
         Left            =   3630
         TabIndex        =   3
         Top             =   270
         Width           =   1035
      End
   End
   Begin VB.TextBox txtBID 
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
      Height          =   315
      Left            =   1620
      MaxLength       =   30
      TabIndex        =   9
      Top             =   5100
      Width           =   3525
   End
   Begin VB.TextBox txtAttID 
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
      Height          =   315
      Left            =   1620
      MaxLength       =   14
      TabIndex        =   8
      Top             =   4680
      Width           =   3525
   End
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
      Caption         =   "&Preview"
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
      Left            =   2760
      TabIndex        =   12
      Top             =   6000
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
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
      Left            =   1560
      TabIndex        =   11
      Top             =   6000
      Width           =   1095
   End
   Begin VB.TextBox txtJoinDate 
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
      Height          =   315
      Left            =   1620
      Locked          =   -1  'True
      TabIndex        =   16
      Top             =   4260
      Width           =   3525
   End
   Begin VB.TextBox txtDesig 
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
      Height          =   315
      Left            =   1620
      Locked          =   -1  'True
      TabIndex        =   15
      Top             =   3840
      Width           =   3525
   End
   Begin VB.TextBox txtEmpName 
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
      Height          =   315
      Left            =   1620
      Locked          =   -1  'True
      TabIndex        =   14
      Top             =   3420
      Width           =   3525
   End
   Begin VB.ComboBox cboEmpCode 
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
      Left            =   1620
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   3000
      Width           =   3525
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00C0C000&
      Caption         =   "&Update"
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
      Left            =   240
      TabIndex        =   10
      Top             =   6000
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
      Left            =   3960
      TabIndex        =   13
      Top             =   6000
      Width           =   1095
   End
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
      Left            =   1620
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2160
      Width           =   3525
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
      Left            =   1620
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2580
      Width           =   3525
   End
   Begin VB.TextBox txtBIDE 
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
      Height          =   315
      Left            =   1620
      MaxLength       =   30
      TabIndex        =   34
      Top             =   5310
      Visible         =   0   'False
      Width           =   3525
   End
   Begin VB.TextBox txtAttIDE 
      Alignment       =   2  'Center
      BackColor       =   &H80000016&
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
      Left            =   1620
      MaxLength       =   14
      TabIndex        =   33
      Top             =   4890
      Visible         =   0   'False
      Width           =   2265
   End
   Begin VB.Label Label9 
      Caption         =   "Date             :"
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
      Left            =   270
      TabIndex        =   39
      Top             =   1800
      Width           =   1365
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Set Attendence ID"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   120
      TabIndex        =   38
      Top             =   240
      Width           =   2670
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   2
      Left            =   0
      TabIndex        =   37
      Top             =   5760
      Width           =   6975
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   36
      Top             =   -120
      Width           =   6975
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
      Left            =   1380
      TabIndex        =   32
      Top             =   5100
      Width           =   255
   End
   Begin VB.Label Label3 
      Caption         =   "BEPZA ID No."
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
      Left            =   270
      TabIndex        =   31
      Top             =   5100
      Width           =   1065
   End
   Begin VB.Label Label2 
      Caption         =   "Attend. ID"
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
      Left            =   270
      TabIndex        =   30
      Top             =   4680
      Width           =   1065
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
      Left            =   1380
      TabIndex        =   29
      Top             =   4680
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
      Index           =   8
      Left            =   1380
      TabIndex        =   28
      Top             =   4260
      Width           =   255
   End
   Begin VB.Label Label8 
      Caption         =   "Joining Date"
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
      Left            =   270
      TabIndex        =   27
      Top             =   4260
      Width           =   1065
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
      Index           =   7
      Left            =   1380
      TabIndex        =   26
      Top             =   3840
      Width           =   255
   End
   Begin VB.Label Label7 
      Caption         =   "Designation"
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
      Left            =   270
      TabIndex        =   25
      Top             =   3840
      Width           =   1035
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
      Index           =   6
      Left            =   1380
      TabIndex        =   24
      Top             =   3420
      Width           =   255
   End
   Begin VB.Label Label5 
      Caption         =   "Emp Name"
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
      Left            =   270
      TabIndex        =   23
      Top             =   3420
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
      Index           =   3
      Left            =   1380
      TabIndex        =   22
      Top             =   3000
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Emp Code"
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
      Left            =   270
      TabIndex        =   21
      Top             =   3000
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
      Index           =   1
      Left            =   1380
      TabIndex        =   20
      Top             =   2160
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
      Left            =   270
      TabIndex        =   19
      Top             =   2160
      Width           =   1065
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
      Left            =   270
      TabIndex        =   18
      Top             =   2580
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
      Left            =   1380
      TabIndex        =   17
      Top             =   2580
      Width           =   255
   End
End
Attribute VB_Name = "frmSetEmpAttendID"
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

Private Sub cboEmpCode_Click()
    If Len(cboEmpCode) = 0 Then Exit Sub
    
    txtAttID.Text = ""
    txtAttIDE.Text = ""
    txtBID.Text = ""
    txtBIDE.Text = ""
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Name,JoiningDate,Designation,EmpAttID,BepzaID FROM Employee_Information" _
        & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        txtEmpName.Text = r![Name]
        txtdesig.Text = r![Designation]
        txtJoinDate.Text = Format(r![JoiningDate], cnstDtFrmtD)
        
        If Not IsNull(r![EmpAttID]) Then
            txtAttID.Text = r![EmpAttID]
            txtAttIDE.Text = r![EmpAttID]
        End If
        If Not IsNull(r![BepzaID]) Then
            txtBID.Text = r![BepzaID]
            txtBIDE.Text = r![BepzaID]
        End If
    End If
    r.Close
    Set r = Nothing
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_Click()
    cboEmpCode.Clear
  
    txtEmpName.Text = ""
    txtdesig.Text = ""
    txtJoinDate.Text = ""
    txtAttID.Text = ""
    txtAttIDE.Text = ""
    txtBID.Text = ""
    txtBIDE.Text = ""
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_LostFocus()
    If Len(cboSubDept) = 0 Then Exit Sub
    cboEmpCode.Clear
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
  
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboEmpCode.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
    End If
    r.Close
    Set r = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
    If Len(txtDate) = 0 Then
    MsgBox "Insert Date", vbInformation, "Message"
    txtDate.SetFocus
    Exit Sub
    End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If

        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
    Call Validity(txtDate, True)
    If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    DeleteRow = 1
    MainConn.BeginTrans
    
    MainComm.CommandText = "SET NOCOUNT ON Insert Into Employee_Information_DelEdit Select RegId,ComID,EmployeeCode,Name,FathersName,Age,BirthDate,Religion,PreAddress,PerAddress,NID,Phone,District,JoiningDate,Department,[Section],Designation,DesigAddi,OpenRate,CurrRate,MothersName,HusbandName,Sex,Remarks,MLeave,MLeft,Reason,BusStop,BusLine,WStatus,BloodGroup,EmpAttID,BepzaID,BusAvail,AttOff,ShiftID,BusAvailDate,AppDate,EmpLVID,FracPay,FracPayOT,LeftDate,LocalAddress,Experience,CompName,Process,ProcessCat," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE(),MLDATE,DiscDate from Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
    MainComm.Execute
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET EmpAttID='',BepzaID='',DeleteRow=" & DeleteRow & ",EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
    MainComm.Execute
    
    MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If

    txtAttID.Text = ""
    txtAttIDE.Text = ""
    txtBID.Text = ""
    txtBIDE.Text = ""

    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdShow_Click()
    If Len(cboDept) = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If

    If Len(cboSubDept) = 0 Then
        MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If

    On Error GoTo ErrorHandler
'    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,JoiningDate,Department,[Section],Designation,BloodGroup,Institution,ComName,Address)" _
            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department," _
            & " Employee_Information.Section,Employee_Information.Designation,Employee_Information.EmpAttID,Employee_Information.BepzaID,Company_Information.Name," _
            & " Company_Information.Address FROM Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID" _
            & " WHERE (((Employee_Information.Department)='" & cboDept.Text & "') AND ((Employee_Information.Section)='" & cboSubDept.Text & "')" _
            & " AND ((Employee_Information.ComID)=" & CompanyID & ") AND ((Employee_Information.MLeft)=0));"
        MainComm.Execute
    MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If

    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
     Set Report = Appl.OpenReport(ReportPath & "\emp attend id.rpt")
'    CrystalReport1.ReportFileName = ReportPath + "emp attend id.rpt"
'    CrystalReport1.PrintReport

    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1


    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
    MainComm.Execute

    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdUpdate_Click()
    If Len(txtDate) = 0 Then
    MsgBox "Insert Date", vbInformation, "Message"
    txtDate.SetFocus
    Exit Sub
    End If
    
    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If

    If Len(txtAttID) = 0 Then
        MsgBox "Enter Attendance ID", vbInformation, cnstMsgInfo
        txtAttID.SetFocus
    Exit Sub
    End If
    Call Validity(txtDate, True)
    If VAREXIT = 1 Then Exit Sub
    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    DeleteRow = 2
    MainConn.BeginTrans
    
    MainComm.CommandText = "SET NOCOUNT ON Insert Into Employee_Information_DelEdit Select Regid,ComID,EmployeeCode,Name,FathersName,Age,BirthDate,Religion,PreAddress,PerAddress,NID,Phone,District,JoiningDate,Department,[Section],Designation,DesigAddi,OpenRate,CurrRate,MothersName,HusbandName,Sex,Remarks,MLeave,MLeft,Reason,BusStop,BusLine,WStatus,BloodGroup,EmpAttID,BepzaID,BusAvail,AttOff,ShiftID,BusAvailDate,AppDate,EmpLVID,FracPay,FracPayOT,LeftDate,LocalAddress,Experience,CompName,Process,ProcessCat," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE(),MLDATE,DiscDate from Employee_Information" _
          & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
    MainComm.Execute
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET EmpAttID='" & txtAttID.Text & "',BepzaID='" & txtBID.Text & "',DeleteRow=" & DeleteRow & ",EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
    MainComm.Execute
    
    MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If

    txtAttID.Text = ""
    txtAttIDE.Text = ""
    txtBID.Text = ""
    txtBIDE.Text = ""
    cboEmpCode.SetFocus

    Screen.MousePointer = vbDefault
End Sub

Private Sub Command1_Click()
'frmserverfree.Show 1
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Setting Employee Attendance ID"
    
'    '''-----
'    Set r = New ADODB.Recordset
'StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
'r.Open StrRecord, MainConn, adOpenStatic
'If r![Editstatus] = 1 Then
'  cmdUpdate.Enabled = True
'  Else
'   cmdUpdate.Enabled = False
'End If
'If r![DelStatus] = 1 Then
'  cmdDelete.Enabled = True
'  Else
'   cmdDelete.Enabled = False
'End If
'   r.Close
'
'   '''''''
   
   
    Call DeptName(cboDept)
'    ' Call prcConReport(CrystalReport1)
    
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJrMgt.Enabled = True
    Else
    optJrMgt.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSrMgt.Enabled = True
    Else
    optSrMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close

'    If boSRMgt = False And CompanyID = 1 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'        ElseIf boSRMgt = False And CompanyID = 3 Then
'    optJrMgt.Enabled = False
'    optSrMgt.Enabled = False
'
'    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmSetEmpAttendID = Nothing
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
End Sub

Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtAttID_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtAttID_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub txtAttID_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtAttID_LostFocus()
    txtAttID.Text = Trim(UCase(txtAttID.Text))
    If Len(txtAttID) = 0 Then Exit Sub
    If txtAttIDE.Text = txtAttID.Text Then Exit Sub
  
    Set r = New ADODB.Recordset
        StrRecord = "Select dbo.fncAttId('" & Trim(txtAttID.Text) & "')"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.Fields(0).Value > 0 Then
            MsgBox "Duplicate Attendance ID", vbInformation, cnstMsgInfo
            txtAttID.SetFocus
        End If
    r.Close
End Sub

Private Sub txtBID_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtBID_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub txtBID_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtBID_LostFocus()
  txtBID.Text = Trim(UCase(txtBID.Text))
  If Len(txtBID) = 0 Then Exit Sub
  If txtBIDE.Text = txtBID.Text Then Exit Sub
  Set r = New ADODB.Recordset
  StrRecord = "SELECT BepzaID FROM Employee_Information WHERE (BepzaID='" & txtBID.Text & "') AND (ComID=" & CompanyID & ");"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    MsgBox "Duplicate BEPZA ID", vbInformation, cnstMsgInfo
    txtBID.SetFocus
  End If
  r.Close
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_LostFocus()
If Len(txtDate) = 0 Then Exit Sub
    txtDate.Text = FormatDate(txtDate)
End Sub

Private Sub txtDesig_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtEmpName_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtJoinDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
