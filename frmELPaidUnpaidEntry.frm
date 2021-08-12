VERSION 5.00
Begin VB.Form frmELPaidUnpaidEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8398
   ClientLeft      =   2041
   ClientTop       =   2431
   ClientWidth     =   11726
   ControlBox      =   0   'False
   Icon            =   "frmELPaidUnpaidEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8398
   ScaleWidth      =   11726
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame4 
      Height          =   850
      Left            =   600
      TabIndex        =   37
      Top             =   6580
      Width           =   4245
      Begin VB.CommandButton cmdAddPresent 
         Caption         =   "Add Present Emp."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   2280
         TabIndex        =   39
         Top             =   300
         Width           =   1815
      End
      Begin VB.TextBox txtDate 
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
         Left            =   180
         TabIndex        =   38
         Top             =   400
         Width           =   1815
      End
      Begin VB.Label Label4 
         Caption         =   "Present Date  : "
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
         Left            =   180
         TabIndex        =   40
         Top             =   140
         Width           =   1815
      End
   End
   Begin VB.CheckBox Chksection 
      Caption         =   "Section Wise"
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
      Height          =   260
      Left            =   240
      TabIndex        =   36
      Top             =   5252
      Width           =   1443
   End
   Begin VB.CheckBox ChKALL 
      Caption         =   "ALL EMPLOYEE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   234
      Left            =   240
      TabIndex        =   35
      Top             =   4862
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
      Height          =   585
      Left            =   1320
      TabIndex        =   32
      Tag             =   "W"
      Top             =   960
      Width           =   2655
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
         Left            =   1560
         TabIndex        =   34
         Top             =   270
         Width           =   885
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
         Left            =   210
         TabIndex        =   33
         Tag             =   "W"
         Top             =   270
         Value           =   -1  'True
         Width           =   1125
      End
   End
   Begin VB.Frame Frame3 
      Height          =   2295
      Left            =   120
      TabIndex        =   16
      Top             =   1440
      Width           =   4815
      Begin VB.ComboBox cmbYear 
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   21
         ToolTipText     =   "Select Name of Month"
         Top             =   240
         Width           =   2415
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
         Left            =   2160
         Sorted          =   -1  'True
         TabIndex        =   20
         ToolTipText     =   "Select Employee Code No."
         Top             =   1920
         Width           =   2415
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
         Height          =   286
         Left            =   2158
         Sorted          =   -1  'True
         TabIndex        =   19
         ToolTipText     =   "Select Name of Department"
         Top             =   663
         Width           =   2418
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
         Height          =   286
         Left            =   2158
         Sorted          =   -1  'True
         TabIndex        =   18
         ToolTipText     =   "Select Sub Department"
         Top             =   1079
         Width           =   2418
      End
      Begin VB.ComboBox cboFromCode 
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
         Left            =   2160
         Sorted          =   -1  'True
         TabIndex        =   17
         ToolTipText     =   "Select Employee Code No."
         Top             =   1500
         Width           =   2415
      End
      Begin VB.Label Label13 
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
         Left            =   1920
         TabIndex        =   31
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label29 
         Caption         =   "E/L Year"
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
         TabIndex        =   30
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label11 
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
         Height          =   255
         Left            =   1920
         TabIndex        =   29
         Top             =   1920
         Width           =   255
      End
      Begin VB.Label Label9 
         Caption         =   "To Emp Code"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   28
         Top             =   1920
         Width           =   1335
      End
      Begin VB.Label Label58 
         Caption         =   "Name of Department"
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
         TabIndex        =   27
         Top             =   660
         Width           =   1815
      End
      Begin VB.Label Label13 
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
         Left            =   1920
         TabIndex        =   26
         Top             =   660
         Width           =   255
      End
      Begin VB.Label Label60 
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
         Left            =   1920
         TabIndex        =   25
         Top             =   1080
         Width           =   255
      End
      Begin VB.Label Label59 
         Caption         =   "Sub Department"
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
         TabIndex        =   24
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label lblFrom 
         Caption         =   "From Emp Code"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   1500
         Width           =   1335
      End
      Begin VB.Label lblFrom1 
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
         Left            =   1920
         TabIndex        =   22
         Top             =   1500
         Width           =   255
      End
   End
   Begin VB.CheckBox chkShow 
      Caption         =   "Department Wise"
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
      Height          =   299
      Left            =   240
      TabIndex        =   12
      Top             =   4380
      Width           =   1965
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "&Paid"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   380
      Left            =   2760
      TabIndex        =   3
      Top             =   5320
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Unpaid"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   380
      Left            =   2760
      TabIndex        =   4
      Top             =   5750
      Width           =   1695
   End
   Begin VB.CommandButton cmdClose 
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
      Height          =   380
      Left            =   2760
      TabIndex        =   5
      Top             =   6160
      Width           =   1695
   End
   Begin VB.CommandButton cmdRemoveAll 
      BackColor       =   &H00C0C000&
      Caption         =   "Remove &All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   350
      Left            =   2760
      TabIndex        =   2
      Top             =   4720
      Width           =   1695
   End
   Begin VB.CommandButton cmdRemove 
      BackColor       =   &H00C0C000&
      Caption         =   "&Remove"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   350
      Left            =   2760
      TabIndex        =   1
      Top             =   4320
      Width           =   1695
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add to List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   350
      Left            =   2760
      TabIndex        =   0
      Top             =   3920
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Height          =   1395
      Left            =   2400
      TabIndex        =   10
      Top             =   3740
      Width           =   2415
   End
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   2400
      TabIndex        =   11
      Top             =   5140
      Width           =   2415
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   315
      Left            =   9600
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   7
      Top             =   7080
      Width           =   1935
   End
   Begin VB.ListBox CodeList 
      BackColor       =   &H8000000E&
      Columns         =   5
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   5668
      ItemData        =   "frmELPaidUnpaidEntry.frx":0442
      Left            =   5040
      List            =   "frmELPaidUnpaidEntry.frx":0444
      Sorted          =   -1  'True
      TabIndex        =   6
      Top             =   1200
      Width           =   6495
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Earned Leave"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Index           =   1
      Left            =   240
      TabIndex        =   15
      Top             =   240
      Width           =   2415
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   14
      Top             =   7440
      Width           =   11775
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   11775
   End
   Begin VB.Label Label1 
      Caption         =   "Total"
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
      Left            =   8520
      TabIndex        =   9
      Top             =   7080
      Width           =   495
   End
   Begin VB.Label lblFrom1 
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
      Left            =   9360
      TabIndex        =   8
      Top             =   7080
      Width           =   255
   End
End
Attribute VB_Name = "frmELPaidUnpaidEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    Call SubDeptName(cboSubDept, cboDept)
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboEmpCode_KeyPress(KeyAscii As Integer)
    SingleCodeFunc KeyAscii
End Sub
Private Sub cboFromCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboFromCode_KeyPress(KeyAscii As Integer)
    SingleCodeFunc KeyAscii
End Sub
Private Sub cboFromCode_LostFocus()
    cboEmpCode.Text = cboFromCode.Text
End Sub
Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_Click()
    cboFromCode.Clear
    cboEmpCode.Clear
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_LostFocus()
    If cmbYear.Text <> "" And cboDept.Text <> "" And cboSubDept.Text <> "" Then
        Call prcAddELEmpCode(cboFromCode, cboDept.Text, cboSubDept.Text)
        Call prcAddELEmpCode(cboEmpCode, cboDept.Text, cboSubDept.Text)
    End If
End Sub

Private Sub cmbYear_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmdAdd_Click()
On Error GoTo x
    Screen.MousePointer = vbHourglass
If Chksection.Value = 1 And optStaff.Value = True Then
    
    If ChKALL.Value = 1 Then
    Set r = New ADODB.Recordset
    StrRecord = " Select distinct EmpCode from Emp_EL_Payment "
        StrRecord = StrRecord + " Where ComID = " & CompanyID & " and Year = " & Val(cmbYear.Text) & " "
        StrRecord = StrRecord + " and WSTATUS='" & FrameCategory.Tag & "' "
    End If
Else
    Set r = New ADODB.Recordset
    
    If chkShow.Value = 0 Then
        StrRecord = " Select distinct EmpCode from Emp_EL_Payment "
        StrRecord = StrRecord + " Where ComID = " & CompanyID & " and Year = " & Val(cmbYear.Text) & " and SubDept = '" & Trim(cboSubDept.Text) & "' and Dept = '" & Trim(cboDept.Text) & "' "
        StrRecord = StrRecord + " and  EmpCode Between '" & Trim(cboFromCode.Text) & "' and '" & Trim(cboEmpCode.Text) & "'"
    Else
        StrRecord = " Select distinct EmpCode from Emp_EL_Payment "
        StrRecord = StrRecord + " Where ComID = " & CompanyID & " and Year = " & Val(cmbYear.Text) & " and Dept = '" & Trim(cboDept.Text) & "' "
    End If
 End If
    MainComm.CommandText = StrRecord
    Set r = MainComm.Execute
 
    If r.EOF = False And r.BOF = False Then
      Do Until r.EOF
        Call prcRemoveMatchDate(r![empcode])
        
        CodeList.AddItem r![empcode]
        txtTotal.Text = CStr(CodeList.ListCount)
        r.MoveNext
      Loop
    End If
    r.Close
    Screen.MousePointer = vbDefault
    Set r = Nothing
Exit Sub

x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmdAddPresent_Click()
    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If

    CodeList.Clear
    txtTotal.Text = ""
    
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    If Len(cboDept) = 0 And Len(cboSubDept) = 0 Then
      If boJRMgt = True Then
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                  & " AND (Employee_Information.WStatus = 'J') AND (Employee_Information.MLeave = 0) AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
      Else
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                  & " AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "') AND (Employee_Information.MLeave = 0) AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
      End If
    ElseIf Len(cboDept) > 0 And Len(cboSubDept) = 0 Then
      If boJRMgt = True Then
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                  & " AND (Employee_Information.WStatus = 'J') AND (Employee_Information.MLeave = 0) AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
      Else
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                  & " AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "') AND (Employee_Information.MLeave = 0) AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
      End If
    Else
      If boJRMgt = True Then
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                  & " AND (Employee_Information.WStatus = 'J') AND (Employee_Information.MLeave = 0) AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
      Else
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                  & " AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "') AND (Employee_Information.MLeave = 0) AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
      End If
    End If
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            CodeList.AddItem r![empcode]
            txtTotal.Text = CStr(CodeList.ListCount)
        r.MoveNext
        Loop
    Else
        MsgBox "No record found", vbInformation, cnstMsgInfo
    End If
    r.Close
    Set r = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdRemove_Click()
    If CodeList.ListIndex >= 0 Then
      CodeList.RemoveItem (CodeList.ListIndex)
      txtTotal.Text = CStr(CodeList.ListCount)
    End If
End Sub
Private Sub cmdRemoveAll_Click()
    CodeList.Clear
    txtTotal.Text = ""
End Sub
Private Sub cmdSave_Click()
        DeleteRow = 2
        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
        MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
        Exit Sub
        End If
    If CodeList.ListCount = 0 Then
      MsgBox "Record not found to Paid", vbInformation, cnstMsgInfo
      cboEmpCode.SetFocus
      Exit Sub
    End If

    If MsgBox("Are you sure to Paid the salary of existing employee", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then
      Exit Sub
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    
    MainConn.BeginTrans
        For intI = 0 To CodeList.ListCount - 1
          CodeList.Selected(intI) = True
          
           MainComm.CommandText = "SET NOCOUNT ON INSERT INTO  Emp_EL_Payment_DelEdit " _
                            & " Select ComID,[Year],[Month],EmpCode,Dept,SubDept,EmpName,Designation,DateOfJoining,GrossSalary,ELDay,ELAmount,OtherAdd,OtherDeduct,NetAmount,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,Paid,HeldUp,Status,EmpType,FracPayEL,Wstatus,Stamp," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() From Emp_EL_Payment " _
                            & " WHERE ComID=" & CompanyID & " AND EmpCode='" & CodeList.Text & "' AND Year =" & Val(cmbYear.Text) & " AND Paid = 0"
          MainComm.Execute
          
          MainComm.CommandText = "UPDATE Emp_EL_Payment SET Paid = 1,DeleteRow=" & DeleteRow & ",UserID= " & bytUserID & " , IDNo= " & getComVolID & " , EntryDate='" & Date & "' , EntryTime=GETDATE() WHERE ComID=" & CompanyID & "" _
                & " AND EmpCode='" & CodeList.Text & "'AND Year =" & Val(cmbYear.Text) & " AND Paid = 0 ;"
          MainComm.Execute
        Next
    MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
      MsgBox Err.Description, vbCritical, cnstMsgErDB
      MainConn.RollbackTrans
      Screen.MousePointer = vbDefault
      Err.Number = 0
      Exit Sub
    End If
    
    CodeList.Clear
    txtTotal.Text = ""
    Screen.MousePointer = vbDefault
End Sub

Private Sub Command1_Click()
    
    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
    If CodeList.ListCount = 0 Then
      MsgBox "Record not found to Unpaid", vbInformation, cnstMsgInfo
      cboEmpCode.SetFocus
      Exit Sub
    End If
    
    If MsgBox("Are you sure to Unpaid the salary of existing employee", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then
      Exit Sub
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    DeleteRow = 2
    MainConn.BeginTrans
        For intI = 0 To CodeList.ListCount - 1
            CodeList.Selected(intI) = True
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO  Emp_EL_Payment_DelEdit " _
                            & " Select ComID,[Year],[Month],EmpCode,Dept,SubDept,EmpName,Designation,DateOfJoining,GrossSalary,ELDay,ELAmount,OtherAdd,OtherDeduct,NetAmount,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,Paid,HeldUp,Status,EmpType,FracPayEL,Wstatus,Stamp," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() From Emp_EL_Payment " _
                            & " WHERE ComID=" & CompanyID & " AND EmpCode='" & CodeList.Text & "' AND Year =" & Val(cmbYear.Text) & " AND Paid = 1"
          MainComm.Execute
            
            MainComm.CommandText = "UPDATE Emp_EL_Payment SET Paid = 0,DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ComID=" & CompanyID & "" _
                  & " AND empCode = '" & CodeList.Text & "' AND Year = " & Val(cmbYear.Text) & " AND Paid = 1 ;"
            MainComm.Execute
        Next
    MainConn.CommitTrans
    
ErrorHandler:
    If Err.Number <> 0 Then
      MsgBox Err.Description, vbCritical, cnstMsgErDB
      MainConn.RollbackTrans
      Screen.MousePointer = vbDefault
      Err.Number = 0
      Exit Sub
    End If
    
    CodeList.Clear
    txtTotal.Text = ""
    
    Screen.MousePointer = vbDefault

End Sub
Private Sub Form_Load()
'Me.Height = 7020: Me.width = 11940
'Me.Left = 0: Me.Top = 0
Top = (frmELPaidUnpaidEntry.Height - Height) / 2
  Left = (frmELPaidUnpaidEntry.width - width) / 2 + 1600
  
Set MainComm = New Command
MainComm.ActiveConnection = MainConn

MDIfrmMain.lblCaption.Caption = " EL Paid && Unpaid Entry"
Call prcAddELYear

Call DeptName(cboDept)

End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmELPaidUnpaidEntry = Nothing
End Sub

Public Sub prcAddELYear()
    Dim tmprst As New Recordset
    Mysql = "Select distinct Year from Emp_EL_Payment where ComID = " & CompanyID
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    If tmprst.EOF = False And tmprst.BOF = False Then
        cmbYear.Clear
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmbYear.AddItem tmprst("Year")
        tmprst.MoveNext
        Loop
    Else
        cmbYear.Clear
    End If
    Set tmprst = Nothing
End Sub

Public Sub prcRemoveMatchDate(str As String)
    If CodeList.ListCount = 0 Then Exit Sub
    For i = CodeList.ListCount - 1 To 0 Step -1
        CodeList.Selected(i) = True
        If CodeList.Text = str Then
            CodeList.RemoveItem i
        End If
    Next
End Sub

Public Sub prcAddELEmpCode(cmb As ComboBox, dept As String, subdept As String)
    Dim tmprst As New Recordset
    Mysql = "Select distinct EmpCode from Emp_EL_Payment where ComID = " & CompanyID & " and Dept = '" & Trim(dept) & "' and SubDept='" & Trim(subdept) & "' and Year = " & Val(cmbYear.Text) & " And WSTATUS = '" & FrameCategory.Tag & "'"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmb.Clear
    If tmprst.EOF = False And tmprst.BOF = False Then
        tmprst.MoveFirst
        Do While Not tmprst.EOF
            cmb.AddItem tmprst("EmpCode")
        tmprst.MoveNext
        Loop
    End If
    Set tmprst = Nothing
End Sub

Private Sub optStaff_Click()
FrameCategory.Tag = "F"
End Sub

Private Sub optWorker_Click()
FrameCategory.Tag = "W"
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub
Private Sub txtDate_GotFocus()
    SendKeys "{Home}+{End}"
End Sub
Private Sub txtDate_LostFocus()
    If Len(txtDate) = 0 Then Exit Sub
    txtDate.Text = FormatDate(txtDate)
End Sub

