VERSION 5.00
Begin VB.Form frmWagesPaidEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7787
   ClientLeft      =   2041
   ClientTop       =   2431
   ClientWidth     =   11674
   ControlBox      =   0   'False
   Icon            =   "frmWagedPaidEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7787
   ScaleWidth      =   11674
   ShowInTaskbar   =   0   'False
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
      Height          =   255
      Left            =   360
      TabIndex        =   39
      Top             =   930
      Width           =   1664
   End
   Begin VB.CheckBox Chksection 
      Caption         =   "Section Wise"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   210
      Left            =   360
      TabIndex        =   35
      Top             =   4170
      Width           =   1335
   End
   Begin VB.Frame Frame3 
      Height          =   885
      Left            =   540
      TabIndex        =   31
      Top             =   6300
      Width           =   4245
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
         TabIndex        =   33
         Top             =   480
         Width           =   1815
      End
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
         TabIndex        =   32
         Top             =   330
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
         TabIndex        =   34
         Top             =   180
         Width           =   1815
      End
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
      Left            =   2190
      TabIndex        =   24
      Tag             =   "W"
      Top             =   930
      Width           =   2655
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
         TabIndex        =   0
         Tag             =   "W"
         Top             =   270
         Value           =   -1  'True
         Width           =   1125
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
         Left            =   1560
         TabIndex        =   1
         Top             =   270
         Width           =   885
      End
   End
   Begin VB.CheckBox chkShow 
      Caption         =   "Show Emp Code Department wise"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   405
      Left            =   2400
      TabIndex        =   23
      Top             =   4080
      Width           =   2295
   End
   Begin VB.Frame Frame1 
      Height          =   1635
      Left            =   2730
      TabIndex        =   21
      Top             =   4650
      Width           =   2055
      Begin VB.CommandButton cmdAdd 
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
         Height          =   415
         Left            =   150
         TabIndex        =   27
         Top             =   150
         Width           =   1695
      End
      Begin VB.CommandButton cmdRemove 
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
         Height          =   415
         Left            =   150
         TabIndex        =   26
         Top             =   630
         Width           =   1695
      End
      Begin VB.CommandButton cmdRemoveAll 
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
         Height          =   415
         Left            =   150
         TabIndex        =   25
         Top             =   1110
         Width           =   1695
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1635
      Left            =   630
      TabIndex        =   22
      Top             =   4650
      Width           =   2055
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
         Height          =   415
         Left            =   180
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   1050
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
         Height          =   415
         Left            =   180
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   600
         Width           =   1695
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
         Height          =   415
         Left            =   180
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   150
         Width           =   1695
      End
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
      Left            =   2400
      Sorted          =   -1  'True
      TabIndex        =   5
      ToolTipText     =   "Select Employee Code No."
      Top             =   3090
      Width           =   2415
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
      Left            =   2400
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      ToolTipText     =   "Select Sub Department"
      Top             =   2610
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
      Height          =   315
      Left            =   2400
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      ToolTipText     =   "Select Name of Department"
      Top             =   2130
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
      TabIndex        =   12
      Top             =   6810
      Width           =   1935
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
      Left            =   2400
      Sorted          =   -1  'True
      TabIndex        =   6
      ToolTipText     =   "Select Employee Code No."
      Top             =   3570
      Width           =   2415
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
      ItemData        =   "frmWagedPaidEntry.frx":0442
      Left            =   5040
      List            =   "frmWagedPaidEntry.frx":0444
      Sorted          =   -1  'True
      TabIndex        =   9
      Top             =   930
      Width           =   6495
   End
   Begin VB.ComboBox cboMonthName 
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
      Left            =   2400
      Style           =   2  'Dropdown List
      TabIndex        =   2
      ToolTipText     =   "Select Name of Month"
      Top             =   1650
      Width           =   2415
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Salary Paid / Unpaid"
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
      TabIndex        =   38
      Top             =   150
      Width           =   6615
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   525
      Index           =   1
      Left            =   0
      TabIndex        =   37
      Top             =   7290
      Width           =   11775
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   765
      Index           =   0
      Left            =   0
      TabIndex        =   36
      Top             =   0
      Width           =   11775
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
      Left            =   2160
      TabIndex        =   20
      Top             =   3090
      Width           =   255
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
      Left            =   360
      TabIndex        =   19
      Top             =   3090
      Width           =   1335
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
      Left            =   360
      TabIndex        =   18
      Top             =   2610
      Width           =   1455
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
      Left            =   2160
      TabIndex        =   17
      Top             =   2610
      Width           =   255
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
      Left            =   2160
      TabIndex        =   16
      Top             =   2130
      Width           =   255
   End
   Begin VB.Label Label58 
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
      Left            =   360
      TabIndex        =   15
      Top             =   2130
      Width           =   1305
   End
   Begin VB.Label Label1 
      Caption         =   "Total"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8520
      TabIndex        =   14
      Top             =   6810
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
      TabIndex        =   13
      Top             =   6810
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
      Left            =   360
      TabIndex        =   11
      Top             =   3570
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
      Left            =   2160
      TabIndex        =   10
      Top             =   3570
      Width           =   255
   End
   Begin VB.Label Label29 
      Caption         =   "Name of Month"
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
      Left            =   360
      TabIndex        =   8
      Top             =   1650
      Width           =   1335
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
      Left            =   2160
      TabIndex        =   7
      Top             =   1650
      Width           =   255
   End
End
Attribute VB_Name = "frmWagesPaidEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    
    Call SubDeptName(cboSubDept, cboDept)
    chkShow.Enabled = True
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub cboFromCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboFromCode_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub cboFromCode_LostFocus()
    cboEmpCode.Text = cboFromCode.Text
End Sub

Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_Click()
    cboFromCode.Clear
    cboEmpCode.Clear
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_LostFocus()
    If cboMonthName.Text <> "" And cboDept.Text <> "" And cboSubDept.Text <> "" Then
        If boJRMgt = True And boSRMgt = True Then
            EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
            EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
''        ElseIf boJRMgt = True Then
''            EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
''            EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
        Else
            EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, FrameCategory.Tag
            EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, FrameCategory.Tag
        End If
    End If
End Sub

Private Sub chkShow_Click()
    If chkShow.Value = 0 Then Exit Sub
    
    cboFromCode.Clear
    cboEmpCode.Clear
  
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    If boJRMgt = True Then
        StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
              & " AND (Employee_Information.ComID = Salary_And_Wages.ComID) WHERE (((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
              & " AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Employee_Information.WStatus)='J')) GROUP BY Salary_And_Wages.EmployeeCode;"
    Else
        StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
              & " AND (Employee_Information.ComID = Salary_And_Wages.ComID) WHERE (((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
              & " AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Employee_Information.WStatus)='" & FrameCategory.Tag & "')) GROUP BY Salary_And_Wages.EmployeeCode;"
    End If

''  StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
            & " AND (Employee_Information.ComID = Salary_And_Wages.ComID) WHERE (((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
            & " AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "') AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Employee_Information.WStatus)='W')) GROUP BY Salary_And_Wages.EmployeeCode;"

    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
        '   CodeList.AddItem R![EmployeeCode]
            cboFromCode.AddItem r![EmployeeCode]
            cboEmpCode.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
    End If
    r.Close
  
    'txtTotal.Text = CStr(CodeList.ListCount)
    Screen.MousePointer = vbDefault
    Set r = Nothing
    chkShow.Value = 0
End Sub

Private Sub cmdAdd_Click()
Screen.MousePointer = vbHourglass
Set r = New ADODB.Recordset

If Chksection.Value = 1 Then
  If ChKALL.Value = 1 Then
    StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Salary_And_Wages INNER JOIN Employee_Information ON (Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode)" _
        & " AND (Salary_And_Wages.ComID = Employee_Information.ComID) WHERE (((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
        & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp)=0) AND((Employee_Information.WStatus)='" & FrameCategory.Tag & "'))" _
        & " GROUP BY Salary_And_Wages.EmployeeCode;"
  Else
    StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Salary_And_Wages INNER JOIN Employee_Information ON (Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode)" _
        & " AND (Salary_And_Wages.ComID = Employee_Information.ComID) WHERE (((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
        & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp)=0) AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "') AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "')" _
        & " AND ((Employee_Information.WStatus)='" & FrameCategory.Tag & "')) GROUP BY Salary_And_Wages.EmployeeCode HAVING (((Salary_And_Wages.EmployeeCode) Between '" & cboFromCode.Text & "' And '" & cboEmpCode.Text & "'));"
  End If
    
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      CodeList.AddItem r![EmployeeCode]
      txtTotal.Text = CStr(CodeList.ListCount)
      r.MoveNext
    Loop
  End If
  r.Close

Else
  StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Salary_And_Wages INNER JOIN Employee_Information ON (Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode)" _
        & " AND (Salary_And_Wages.ComID = Employee_Information.ComID) WHERE (((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
        & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp)=0) AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "')" _
        & " AND ((Employee_Information.WStatus)='" & FrameCategory.Tag & "')) GROUP BY Salary_And_Wages.EmployeeCode HAVING (((Salary_And_Wages.EmployeeCode) Between '" & cboFromCode.Text & "' And '" & cboEmpCode.Text & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      CodeList.AddItem r![EmployeeCode]
      txtTotal.Text = CStr(CodeList.ListCount)
      r.MoveNext
    Loop
  End If
  r.Close
End If

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub

Private Sub cmdAddPresent_Click()
    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If
'    If Len(cboSubDept) = 0 Then
'        MsgBox "Select Sub Dept.", vbInformation, cnstMsgInfo
'        cboSubDept.SetFocus
'    Exit Sub
'    End If

    CodeList.Clear
    txtTotal.Text = ""
    
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    If boJRMgt = True Then
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
            & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
            & " AND (Employee_Information.WStatus = 'J') AND (Employee_Information.MLeave = 0) AND (Employee_Information.Department = '" & cboDept.Text & "')" _
            & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
    Else
    
    If Len(cboSubDept) = 0 Then
     
         StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
            & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
            & " AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "') AND (Employee_Information.MLeave = 0) " _
            & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
            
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
        MainComm.CommandTimeout = 500
        DeleteRow = 2
        MainConn.BeginTrans
            CodeList.ListIndex = -1
            For intI = 1 To CodeList.ListCount
                CodeList.ListIndex = CodeList.ListIndex + 1
                
                MainComm.CommandText = "SET NOCOUNT ON Insert Into Salary_And_Wages_DelEdit Select ComID,EmployeeCode,[Month],[Year],RatePay,AttenDays,MonthRate,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,Paid,HeldUp,DeptName,SubDeptName,WorkDays,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,PIB_Days,PIB,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,Signot," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE(),EntryStatus,TransDay,TransPay from Salary_And_Wages WHERE ComID=" & CompanyID & "" _
                      & " AND EmployeeCode='" & CodeList.Text & "' AND Month ='" & cboMonthName.Text & "' AND Year='" & PeriodYear & "' AND Paid=0 ;"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET Paid = 1,DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ComID=" & CompanyID & "" _
                      & " AND EmployeeCode='" & CodeList.Text & "' AND Month ='" & cboMonthName.Text & "' AND Year='" & PeriodYear & "' AND Paid=0 ;"
                MainComm.Execute
            Next intI
        MainConn.CommitTrans
    Screen.MousePointer = vbDefault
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

    If MsgBox("Are you sure to unpaid salary for existing employee", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then
        Exit Sub
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500
        DeleteRow = 2
        MainConn.BeginTrans
            CodeList.ListIndex = -1
            For intI = 1 To CodeList.ListCount
                CodeList.ListIndex = CodeList.ListIndex + 1
                
                MainComm.CommandText = "SET NOCOUNT ON Insert Into Salary_And_Wages_DelEdit Select ComID,EmployeeCode,[Month],[Year],RatePay,AttenDays,MonthRate,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,AttenBonus,OthersE,TransportD,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,Paid,HeldUp,DeptName,SubDeptName,WorkDays,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FoodAllow,Subs,Cont,Loan,Interest,AbsentDay,AbsAmount,PIB_Days,PIB,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,Signot," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE(),EntryStatus,TransDay,TransPay from Salary_And_Wages WHERE ComID=" & CompanyID & "" _
                    & " AND EmployeeCode='" & CodeList.Text & "' AND Month ='" & cboMonthName.Text & "' AND Year='" & PeriodYear & "' AND Paid=1;"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET Paid = 0,DeleteRow=" & DeleteRow & ",UserId=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ComID=" & CompanyID & "" _
                    & " AND EmployeeCode='" & CodeList.Text & "'AND Month ='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND Paid = 1 ;"
                MainComm.Execute
            Next intI
        MainConn.CommitTrans

    Screen.MousePointer = vbDefault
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
'    Call prcMakeCenter(Me)
    
    'Me.Height = 7020
    'Me.width = 11940
    'Me.Left = 0
    'Me.Top = 0
    Top = (frmWagesPaidEntry.Height - Height) / 2
    Left = (frmWagesPaidEntry.width - width) / 2 + 1600
  
    MDIfrmMain.lblCaption.Caption = "Salary Paid / Unpaid Entry"
    Call prcMonthName(cboMonthName)
    cboMonthName.Text = UCase(Format(Date, "MMMM"))
    Call DeptName(cboDept)

Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmWagesPaidEntry = Nothing
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub txtDate_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtDate_LostFocus()
    If Len(txtDate) = 0 Then Exit Sub
    txtDate.Text = FormatDate(txtDate)
End Sub
