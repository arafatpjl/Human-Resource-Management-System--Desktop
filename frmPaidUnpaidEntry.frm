VERSION 5.00
Begin VB.Form frmPaidUnpaidEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8340
   ClientLeft      =   2040
   ClientTop       =   2430
   ClientWidth     =   11730
   ControlBox      =   0   'False
   Icon            =   "frmPaidUnpaidEntry.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8340
   ScaleWidth      =   11730
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      Height          =   3735
      Left            =   120
      TabIndex        =   15
      Top             =   1200
      Width           =   4815
      Begin VB.ComboBox cboMonthName 
         BackColor       =   &H8000000E&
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
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   24
         ToolTipText     =   "Select Name of Month"
         Top             =   750
         Width           =   2415
      End
      Begin VB.ComboBox cboEmpCode 
         BackColor       =   &H8000000E&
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
         Left            =   2160
         Sorted          =   -1  'True
         TabIndex        =   23
         ToolTipText     =   "Select Employee Code No."
         Top             =   2430
         Width           =   2415
      End
      Begin VB.ComboBox cboDept 
         BackColor       =   &H8000000E&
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
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   22
         ToolTipText     =   "Select Name of Department"
         Top             =   1170
         Width           =   2415
      End
      Begin VB.ComboBox cboSubDept 
         BackColor       =   &H8000000E&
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
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   21
         ToolTipText     =   "Select Sub Department"
         Top             =   1590
         Width           =   2415
      End
      Begin VB.ComboBox cboFromCode 
         BackColor       =   &H8000000E&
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
         Left            =   2160
         Sorted          =   -1  'True
         TabIndex        =   20
         ToolTipText     =   "Select Employee Code No."
         Top             =   2010
         Width           =   2415
      End
      Begin VB.Frame Frame4 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   2160
         TabIndex        =   17
         Top             =   120
         Width           =   2415
         Begin VB.OptionButton optSalary 
            Caption         =   "Salary"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800080&
            Height          =   315
            Left            =   120
            TabIndex        =   19
            Top             =   150
            Value           =   -1  'True
            Width           =   1005
         End
         Begin VB.OptionButton optBonus 
            Caption         =   "Bonus"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800080&
            Height          =   315
            Left            =   1200
            TabIndex        =   18
            Top             =   150
            Width           =   1005
         End
      End
      Begin VB.CheckBox chkShow 
         Caption         =   "Show Emp Code Department wise"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   405
         Left            =   2250
         TabIndex        =   16
         Top             =   3090
         Width           =   2145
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
         Left            =   1920
         TabIndex        =   34
         Top             =   750
         Width           =   255
      End
      Begin VB.Label Label29 
         Caption         =   "Name of Month"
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
         Left            =   120
         TabIndex        =   33
         Top             =   750
         Width           =   1335
      End
      Begin VB.Label Label11 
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
         Height          =   255
         Left            =   1920
         TabIndex        =   32
         Top             =   2430
         Width           =   255
      End
      Begin VB.Label Label9 
         Caption         =   "To Emp Code"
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
         Left            =   120
         TabIndex        =   31
         Top             =   2430
         Width           =   1335
      End
      Begin VB.Label Label58 
         Caption         =   "Name of Department"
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
         Left            =   120
         TabIndex        =   30
         Top             =   1170
         Width           =   1815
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
         Index           =   2
         Left            =   1920
         TabIndex        =   29
         Top             =   1170
         Width           =   255
      End
      Begin VB.Label Label60 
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
         Left            =   1920
         TabIndex        =   28
         Top             =   1590
         Width           =   255
      End
      Begin VB.Label Label59 
         Caption         =   "Sub Department"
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
         Left            =   120
         TabIndex        =   27
         Top             =   1590
         Width           =   1455
      End
      Begin VB.Label lblFrom 
         Caption         =   "From Emp Code"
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
         Left            =   120
         TabIndex        =   26
         Top             =   2010
         Width           =   1335
      End
      Begin VB.Label lblFrom1 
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
         Left            =   1920
         TabIndex        =   25
         Top             =   2010
         Width           =   255
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   2550
      TabIndex        =   4
      Top             =   5100
      Width           =   2415
      Begin VB.CommandButton cmdAdd 
         BackColor       =   &H80000013&
         Caption         =   "&Add to List"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   415
         Left            =   330
         TabIndex        =   11
         Top             =   180
         Width           =   1695
      End
      Begin VB.CommandButton cmdRemove 
         BackColor       =   &H00C0C000&
         Caption         =   "&Remove"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   415
         Left            =   330
         TabIndex        =   10
         Top             =   630
         Width           =   1695
      End
      Begin VB.CommandButton cmdRemoveAll 
         BackColor       =   &H00C0C000&
         Caption         =   "Remove &All"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   415
         Left            =   330
         TabIndex        =   9
         Top             =   1080
         Width           =   1695
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1695
      Left            =   120
      TabIndex        =   5
      Top             =   5100
      Width           =   2415
      Begin VB.CommandButton cmdClose 
         BackColor       =   &H80000013&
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
         Height          =   415
         Left            =   420
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1140
         Width           =   1695
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H80000013&
         Caption         =   "&Unpaid"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   415
         Left            =   420
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   690
         Width           =   1695
      End
      Begin VB.CommandButton cmdSave 
         BackColor       =   &H80000013&
         Caption         =   "&Paid"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   415
         Left            =   420
         MaskColor       =   &H00FFFFFF&
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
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
      TabIndex        =   1
      Top             =   6960
      Width           =   1935
   End
   Begin VB.ListBox CodeList 
      BackColor       =   &H8000000E&
      Columns         =   5
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   5730
      ItemData        =   "frmPaidUnpaidEntry.frx":0442
      Left            =   5040
      List            =   "frmPaidUnpaidEntry.frx":0444
      Sorted          =   -1  'True
      TabIndex        =   0
      Top             =   1080
      Width           =   6495
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   14
      Top             =   7440
      Width           =   11775
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Paid \ Unpaid Entry"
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
      Left            =   120
      TabIndex        =   13
      Top             =   240
      Width           =   3345
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   11775
   End
   Begin VB.Label Label1 
      Caption         =   "Total"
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
      Left            =   8520
      TabIndex        =   3
      Top             =   6960
      Width           =   495
   End
   Begin VB.Label lblFrom1 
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
      Left            =   9360
      TabIndex        =   2
      Top             =   6960
      Width           =   255
   End
End
Attribute VB_Name = "frmPaidUnpaidEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  SubDeptName cboSubDept, cboDept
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
If cboMonthName.Text <> "" And cboDept.Text <> "" And cboSubDept.Text <> "" Then
  If optSalary.Value = True Then
    If boJRMgt = True And boSRMgt = True Then
      EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
      EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, ""
    ElseIf boJRMgt = True Then
      EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
      EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
    Else
      EmpCodeMonthlySalary cboFromCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
      EmpCodeMonthlySalary cboEmpCode, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
    End If
  Else
    If boJRMgt = True And boSRMgt = True Then
      EmpCode cboFromCode, cboDept.Text, cboSubDept.Text, ""
      EmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, ""
    ElseIf boJRMgt = True Then
      EmpCode cboFromCode, cboDept.Text, cboSubDept.Text, "J"
      EmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "J"
    Else
      EmpCode cboFromCode, cboDept.Text, cboSubDept.Text, "W"
      EmpCode cboEmpCode, cboDept.Text, cboSubDept.Text, "W"
    End If
  End If
End If
End Sub
Private Sub cmdAdd_Click()
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset

    If chkShow.Value = 0 Then
        If optSalary.Value = True Then
            StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Salary_And_Wages INNER JOIN Employee_Information ON (Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode)" _
                & " AND (Salary_And_Wages.ComID = Employee_Information.ComID) WHERE (((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
                & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp)=0) AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "')" _
                & " AND ((Salary_And_Wages.SubDeptName)='" & cboSubDept.Text & "') AND ((Employee_Information.WStatus)='J')) GROUP BY Salary_And_Wages.EmployeeCode" _
                & " HAVING (((Salary_And_Wages.EmployeeCode) Between '" & cboFromCode.Text & "' And '" & cboEmpCode.Text & "'));"
        Else
            StrRecord = "SELECT Bonus_Entry.EmployeeCode FROM Bonus_Entry INNER JOIN Employee_Information ON (Bonus_Entry.EmployeeCode = Employee_Information.EmployeeCode)" _
                & " AND (Bonus_Entry.ComID = Employee_Information.ComID) WHERE (((Bonus_Entry.ComID)=" & CompanyID & ") AND ((Bonus_Entry.Month)='" & cboMonthName.Text & "')" _
                & " AND ((Bonus_Entry.Year)='" & PeriodYear & "') AND ((Bonus_Entry.HeldUp)=0) AND ((Bonus_Entry.DeptName)='" & cboDept.Text & "')" _
                & " AND ((Bonus_Entry.SubDeptName)='" & cboSubDept.Text & "') AND ((Employee_Information.WStatus)='J')) GROUP BY Bonus_Entry.EmployeeCode" _
                & " HAVING (((Bonus_Entry.EmployeeCode) Between '" & cboFromCode.Text & "' And '" & cboEmpCode.Text & "'));"
        End If
    Else
        If optSalary.Value = True Then
            StrRecord = "SELECT Salary_And_Wages.EmployeeCode FROM Salary_And_Wages INNER JOIN Employee_Information ON (Salary_And_Wages.EmployeeCode = Employee_Information.EmployeeCode)" _
                & " AND (Salary_And_Wages.ComID = Employee_Information.ComID) WHERE (((Salary_And_Wages.ComID)=" & CompanyID & ") AND ((Salary_And_Wages.Month)='" & cboMonthName.Text & "')" _
                & " AND ((Salary_And_Wages.Year)='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp)=0) AND ((Salary_And_Wages.DeptName)='" & cboDept.Text & "')" _
                & " AND ((Employee_Information.WStatus)='J'));"
        Else
            StrRecord = "SELECT Bonus_Entry.EmployeeCode FROM Bonus_Entry INNER JOIN Employee_Information ON (Bonus_Entry.EmployeeCode = Employee_Information.EmployeeCode)" _
                & " AND (Bonus_Entry.ComID = Employee_Information.ComID) WHERE (((Bonus_Entry.ComID)=" & CompanyID & ") AND ((Bonus_Entry.Month)='" & cboMonthName.Text & "')" _
                & " AND ((Bonus_Entry.Year)='" & PeriodYear & "') AND ((Bonus_Entry.HeldUp)=0) AND ((Bonus_Entry.DeptName)='" & cboDept.Text & "')" _
                & " AND ((Employee_Information.WStatus)='J'));"
        End If
    End If
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            CodeList.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
        txtTotal.Text = CStr(CodeList.ListCount)
    End If
    r.Close
    Screen.MousePointer = vbDefault
    Set r = Nothing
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

    MainConn.BeginTrans
        If optSalary.Value = True Then
            For intI = 1 To CodeList.ListCount
                CodeList.ListIndex = CodeList.ListIndex + 1
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET Paid = 1 WHERE ComID=" & CompanyID & "" _
                    & " AND EmployeeCode='" & CodeList.Text & "'AND Month ='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND Paid = 0 ;"
                MainComm.Execute
            Next intI
        Else
            For intI = 1 To CodeList.ListCount
                CodeList.ListIndex = CodeList.ListIndex + 1
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET Paid = 1 WHERE ComID=" & CompanyID & "" _
                    & " AND EmployeeCode='" & CodeList.Text & "'AND Month ='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND Paid = 0 ;"
                MainComm.Execute
            Next intI
        End If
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
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        If optSalary.Value = True Then
            For intI = 1 To CodeList.ListCount
                CodeList.ListIndex = CodeList.ListIndex + 1
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET Paid = 0 WHERE ComID=" & CompanyID & "" _
                    & " AND EmployeeCode='" & CodeList.Text & "'AND Month ='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND Paid = 1 ;"
                MainComm.Execute
            Next intI
        Else
            For intI = 1 To CodeList.ListCount
                CodeList.ListIndex = CodeList.ListIndex + 1
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET Paid = 0 WHERE ComID=" & CompanyID & "" _
                    & " AND EmployeeCode='" & CodeList.Text & "'AND Month ='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND Paid = 1 ;"
                MainComm.Execute
            Next intI
        End If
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
    'Me.Height = 7020
    'Me.width = 11940
    'Me.Left = 0
    'Me.Top = 0
    Top = (frmPaidUnpaidEntry.Height - Height) / 2
  Left = (frmPaidUnpaidEntry.width - width) / 2 + 1600

    MDIfrmMain.lblCaption.Caption = "Paid && Unpaid Entry"
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"

    Call prcMonthName(cboMonthName)
    cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
    
    Call DeptName(cboDept)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmPaidUnpaidEntry = Nothing
End Sub

Private Sub optBonus_Click()
    CodeList.Clear
End Sub

Private Sub optSalary_Click()
    CodeList.Clear
End Sub
