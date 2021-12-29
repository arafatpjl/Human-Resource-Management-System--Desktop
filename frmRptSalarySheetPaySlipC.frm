VERSION 5.00
Begin VB.Form frmRptSalarySheetPaySlipC 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6615
   ClientLeft      =   2295
   ClientTop       =   2085
   ClientWidth     =   6480
   ControlBox      =   0   'False
   Icon            =   "frmRptSalarySheetPaySlipC.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6615
   ScaleWidth      =   6480
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox E 
      Caption         =   "E"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   5280
      TabIndex        =   36
      Top             =   4680
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CheckBox B 
      Caption         =   "B"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   4440
      TabIndex        =   35
      Top             =   4680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox chkAcknowledgement 
      Caption         =   "Acknowledgment Sheet"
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
      Height          =   255
      Left            =   120
      TabIndex        =   34
      Top             =   5280
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CheckBox chkPrev 
      Caption         =   "Show Previous Data"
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
      Height          =   225
      Left            =   2250
      TabIndex        =   33
      Top             =   4710
      Visible         =   0   'False
      Width           =   1785
   End
   Begin VB.CheckBox chkBenCopy 
      Caption         =   "Beneficiary Copy"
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
      Height          =   225
      Left            =   120
      TabIndex        =   32
      Top             =   5010
      Visible         =   0   'False
      Width           =   1545
   End
   Begin VB.CheckBox chkMultiSlip 
      Caption         =   "Show multiple Pay Slip"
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
      Height          =   225
      Left            =   120
      TabIndex        =   31
      Top             =   4710
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   1320
      Left            =   3945
      TabIndex        =   26
      Top             =   1170
      Width           =   2070
      Begin VB.OptionButton optPaid 
         Caption         =   "Paid"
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
         Height          =   255
         Left            =   1275
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   960
         Width           =   735
      End
      Begin VB.OptionButton optAll 
         Caption         =   "Without Held Up"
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
         Height          =   255
         Left            =   240
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.OptionButton optHeldUp 
         Caption         =   "Only Held Up"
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
         Height          =   255
         Left            =   240
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   600
         Width           =   1455
      End
      Begin VB.OptionButton optUnPaid 
         Caption         =   "Un Paid"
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
         Height          =   255
         Left            =   240
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   960
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Show Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   735
      Left            =   120
      TabIndex        =   19
      Tag             =   "W"
      Top             =   1170
      Width           =   3855
      Begin VB.OptionButton optJRMgt 
         Caption         =   "JR Mgt."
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
         Height          =   255
         Left            =   240
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   360
         Width           =   1035
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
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
         Height          =   255
         Left            =   1470
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   360
         Width           =   825
      End
      Begin VB.OptionButton optWorkForce 
         Caption         =   "Work Force"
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
         Height          =   255
         Left            =   2430
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   720
      Left            =   120
      TabIndex        =   22
      Top             =   1770
      Width           =   3855
      Begin VB.OptionButton optList 
         Caption         =   "List"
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
         Height          =   255
         Left            =   2880
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   280
         Width           =   735
      End
      Begin VB.OptionButton optPaySlip 
         Caption         =   "Pay Slip"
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
         Height          =   255
         Left            =   1800
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   280
         Width           =   975
      End
      Begin VB.OptionButton optSheet 
         Caption         =   "Salary Sheet"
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
         Height          =   255
         Left            =   240
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   280
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.Frame FrameDetails 
      Height          =   2295
      Left            =   120
      TabIndex        =   8
      Top             =   2370
      Width           =   5895
      Begin VB.ComboBox txtFrom 
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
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
         TabIndex        =   3
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.ComboBox txtTo 
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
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
         Left            =   4200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.CheckBox chkFromTo 
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   1800
         Width           =   255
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
         TabIndex        =   2
         Top             =   1320
         Width           =   3495
      End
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
         TabIndex        =   0
         ToolTipText     =   "Select Name of Month"
         Top             =   360
         Width           =   3495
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
         TabIndex        =   1
         Top             =   840
         Width           =   3495
      End
      Begin VB.Label lblTo 
         Alignment       =   2  'Center
         Caption         =   "To"
         Enabled         =   0   'False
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
         Left            =   3600
         TabIndex        =   18
         Top             =   1800
         Width           =   615
      End
      Begin VB.Label lblFrom 
         Caption         =   "From Emp Code  "
         Enabled         =   0   'False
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
         Height          =   255
         Left            =   600
         TabIndex        =   17
         Top             =   1800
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
         TabIndex        =   16
         Top             =   1800
         Width           =   255
      End
      Begin VB.Label Label6 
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
         TabIndex        =   15
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label lblSubDept 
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
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   1320
         Width           =   1575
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
         Left            =   240
         TabIndex        =   13
         Top             =   360
         Width           =   1335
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
         TabIndex        =   12
         Top             =   360
         Width           =   255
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
         Left            =   240
         TabIndex        =   11
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label6 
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
         Left            =   1920
         TabIndex        =   10
         Top             =   840
         Width           =   255
      End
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
      Height          =   415
      Left            =   4080
      TabIndex        =   5
      Top             =   5910
      Width           =   1935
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
      Height          =   415
      Left            =   2280
      TabIndex        =   6
      Top             =   5910
      Width           =   1695
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   39
      Top             =   5640
      Width           =   6495
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Salary Sheet Pay Slip (C)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   150
      TabIndex        =   38
      Top             =   240
      Width           =   3645
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   37
      Top             =   0
      Width           =   6495
   End
End
Attribute VB_Name = "frmRptSalarySheetPaySlipC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboSubDept_Click()
    chkFromTo.Value = 0
End Sub

Private Sub chkFromTo_Click()
    If chkFromTo.Value = vbChecked Then
        If boJRMgt = True Then
            Call empcode(txtFrom, cboDept.Text, cboSubDept.Text, "J")
            Call empcode(txtTo, cboDept.Text, cboSubDept.Text, "J")
        ElseIf optStaff = True Then
            Call empcode(txtFrom, cboDept.Text, cboSubDept.Text, "F")
            Call empcode(txtTo, cboDept.Text, cboSubDept.Text, "F")
        Else
            Call empcode(txtFrom, cboDept.Text, cboSubDept.Text, "W")
            Call empcode(txtTo, cboDept.Text, cboSubDept.Text, "W")
        End If
        lblFrom.Enabled = True
        txtFrom.Enabled = True
        txtFrom.ListIndex = -1
        lblTo.Enabled = True
        txtTo.Enabled = True
        txtTo.ListIndex = -1
        txtFrom.SetFocus
    Else
        lblFrom.Enabled = False
        txtFrom.ListIndex = -1
        txtFrom.Enabled = False
        lblTo.Enabled = False
        txtTo.ListIndex = -1
        txtTo.Enabled = False
    End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    Dim V_Status As String
    Dim V_TotalPaid As Integer
    Dim V_TotalUnPaid As Integer

    If Len(cboMonthName) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonthName.SetFocus
        Exit Sub
    End If
'    If Len(cboDept) = 0 Then
'        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
'        cboDept.SetFocus
'        Exit Sub
'    End If
    If (Len(txtFrom) <> 0 And Len(txtTo) = 0) Or (Len(txtTo) <> 0 And Len(txtFrom) = 0) Then
        MsgBox "'From Emp Code' or 'To Emp Code' is Empty", vbInformation, cnstMsgInfo
        Exit Sub
    End If

    If optHeldUp.Value = True Then
        V_Status = "EMPLOYEE LIST (HELD UP - SALARY) FOR THE MONTH OF"
    ElseIf OptAll.Value = True Then
        V_Status = "EMPLOYEE LIST FOR THE MONTH OF"
    ElseIf optPaid.Value = True Then
        V_Status = "EMPLOYEE LIST (PAID - SALARY) FOR THE MONTH OF"
    ElseIf optUnPaid.Value = True Then
        V_Status = "EMPLOYEE LIST (UN PAID - SALARY) FOR THE MONTH OF"
    End If
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

        Set MainComm = New ADODB.Command
        Set r = New ADODB.Recordset
        Set R1 = New ADODB.Recordset
    
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
            Screen.MousePointer = vbDefault
        Exit Sub
        End If
        r.Close

'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'-------------------------------------- Employee List ----------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'

        If optList.Value = True Then
            If OptAll.Value = True Then   '--- without Held Up ---'
                If cboDept.Text = "" And cboSubDept.Text = "" Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK, Stamp)" _
                        & " SELECT Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN Salary_And_WagesN ON (Employee_Information.ComID = Salary_And_WagesN.ComID)" _
                        & " AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode) WHERE Salary_And_WagesN.ComID=" & CompanyID & "" _
                        & " AND Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'" _
                        & " AND Salary_And_WagesN.HeldUp=0 ORDER BY Salary_And_WagesN.EmployeeCode;"

                ElseIf cboDept.Text <> "" And cboSubDept.Text = "" Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK, Stamp)" _
                        & " SELECT Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN Salary_And_WagesN ON (Employee_Information.ComID = Salary_And_WagesN.ComID)" _
                        & " AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode) WHERE Salary_And_WagesN.ComID=" & CompanyID & "" _
                        & " AND Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'" _
                        & " AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'AND Salary_And_WagesN.HeldUp=0 ORDER BY Salary_And_WagesN.EmployeeCode;"
                
                ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbUnchecked Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_WagesN(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK, Stamp)" _
                        & " SELECT Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN Salary_And_WagesN ON (Employee_Information.ComID = Salary_And_WagesN.ComID)" _
                        & " AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode) WHERE Salary_And_WagesN.ComID=" & CompanyID & "" _
                        & " AND Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'" _
                        & " AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'AND Salary_And_WagesN.HeldUp=0 ORDER BY Salary_And_WagesN.EmployeeCode;"

                ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbChecked Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK, Stamp)" _
                        & " SELECT Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN Salary_And_WagesN ON (Employee_Information.ComID = Salary_And_WagesN.ComID)" _
                        & " AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode) WHERE Salary_And_WagesN.ComID=" & CompanyID & "" _
                        & " AND Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'" _
                        & " AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'AND Salary_And_WagesN.EmployeeCode" _
                        & " BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND Salary_And_WagesN.HeldUp=0 ORDER BY Salary_And_WagesN.EmployeeCode;"
                End If
            ElseIf optHeldUp.Value = True Then   '--- Only Held Up ---'
            
                If cboDept.Text = "" And cboSubDept.Text = "" Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK, Stamp)" _
                        & " SELECT Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                        & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                        & " WHERE Salary_And_WagesN.ComID=" & CompanyID & " AND Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'" _
                        & " AND Salary_And_WagesN.HeldUp=1 ORDER BY Salary_And_WagesN.EmployeeCode;"

                ElseIf cboDept.Text <> "" And cboSubDept.Text = "" Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK, Stamp)" _
                        & " SELECT Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                        & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                        & " WHERE Salary_And_WagesN.ComID=" & CompanyID & " AND Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'" _
                        & " AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'AND Salary_And_WagesN.HeldUp=1 ORDER BY Salary_And_WagesN.EmployeeCode;"
                    
                ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbUnchecked Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK,Stamp)" _
                        & " SELECT Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                        & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                        & " WHERE Salary_And_WagesN.ComID=" & CompanyID & " AND Salary_And_WagesN.Year='" & PeriodYear & "' AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'" _
                        & " AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'AND Salary_And_WagesN.HeldUp=1 ORDER BY Salary_And_WagesN.EmployeeCode;"
                    
                ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbChecked Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,EmpName,Designation,DeptName,SubDeptName,Month,Year,NetPayTK,Stamp)" _
                        & " SELECT Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Salary_And_WagesN.Month,Salary_And_WagesN.Year,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                        & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                        & " WHERE Salary_And_WagesN.ComID=" & CompanyID & " AND Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'" _
                        & " AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'AND Salary_And_WagesN.EmployeeCode" _
                        & " BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND Salary_And_WagesN.HeldUp=1 ORDER BY Salary_And_WagesN.EmployeeCode;"
                End If
            ElseIf optPaid.Value = True Then    '--- Only Paid ---'
            
                If cboDept.Text = "" And cboSubDept.Text = "" Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,NetPayTK,DeptName,SubDeptName,ComName,Address, Stamp)" _
                        & " SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.NetPayTK,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                        & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                        & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'" _
                        & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=1 AND Salary_And_WagesN.ComID=" & CompanyID & ";"

                ElseIf cboDept.Text <> "" And cboSubDept.Text = "" Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,NetPayTK,DeptName,SubDeptName,ComName,Address, Stamp)" _
                        & " SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.NetPayTK,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                        & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                        & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'" _
                        & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=1 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                    
                ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbUnchecked Then
                    If chkPrev.Value = 1 Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,NetPayTK,DeptName,SubDeptName,ComName,Address,Stamp)" _
                            & " SELECT Back_Salary_And_Wages.Year,Back_Salary_And_Wages.Month,Back_Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                            & " Back_Salary_And_Wages.NetPayTK,Back_Salary_And_Wages.DeptName,Back_Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Stamp" _
                            & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Back_Salary_And_Wages ON Company_Information.ID = Back_Salary_And_Wages.ComID)" _
                            & " ON (Employee_Information.ComID = Back_Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Back_Salary_And_Wages.EmployeeCode)" _
                            & " WHERE Back_Salary_And_Wages.Year='" & PeriodYear & "'AND Back_Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Back_Salary_And_Wages.DeptName='" & cboDept.Text & "'" _
                            & " AND Back_Salary_And_Wages.SubDeptName='" & cboSubDept.Text & "'AND Back_Salary_And_Wages.HeldUp=0 AND Back_Salary_And_Wages.Paid=1 AND Back_Salary_And_Wages.ComID=" & CompanyID & ";"
                    Else
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,NetPayTK,DeptName,SubDeptName,ComName,Address, Stamp)" _
                            & " SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                            & " Salary_And_WagesN.NetPayTK,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.Stamp" _
                            & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                            & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                            & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'" _
                            & " AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=1 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                    End If
                ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbChecked Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,NetPayTK,DeptName,SubDeptName,ComName,Address,Stamp)" _
                        & " SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.NetPayTK,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                        & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                        & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.EmployeeCode" _
                        & " BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'" _
                        & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=1 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                End If
            ElseIf optUnPaid.Value = True Then    '--- Only Un Paid ---'
            
                If cboDept.Text = "" And cboSubDept.Text = "" Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,NetPayTK,DeptName,SubDeptName,ComName,Address, Stamp)" _
                        & " SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.NetPayTK,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                        & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                        & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'" _
                        & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=0 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
       
                ElseIf cboDept.Text <> "" And cboSubDept.Text = "" Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,NetPayTK,DeptName,SubDeptName,ComName,Address, Stamp)" _
                        & " SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.NetPayTK,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                        & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                        & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'" _
                        & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=0 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbUnchecked Then
                    If chkPrev.Value = 1 Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,NetPayTK,DeptName,SubDeptName,ComName,Address, Stamp)" _
                            & " SELECT Back_Salary_And_Wages.Year,Back_Salary_And_Wages.Month,Back_Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                            & " Back_Salary_And_Wages.NetPayTK,Back_Salary_And_Wages.DeptName,Back_Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_Wages.Stamp" _
                            & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Back_Salary_And_Wages ON Company_Information.ID = Back_Salary_And_Wages.ComID)" _
                            & " ON (Employee_Information.ComID = Back_Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Back_Salary_And_Wages.EmployeeCode)" _
                            & " WHERE Back_Salary_And_Wages.Year='" & PeriodYear & "'AND Back_Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Back_Salary_And_Wages.DeptName='" & cboDept.Text & "'" _
                            & " AND Back_Salary_And_Wages.SubDeptName='" & cboSubDept.Text & "'AND Back_Salary_And_Wages.HeldUp=0 AND Back_Salary_And_Wages.Paid=0 AND Back_Salary_And_Wages.ComID=" & CompanyID & ";"
                    Else
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,NetPayTK,DeptName,SubDeptName,ComName,Address,Stamp)" _
                            & " SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                            & " Salary_And_WagesN.NetPayTK,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.Stamp" _
                            & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                            & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                            & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'" _
                            & " AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=0 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                    End If
                ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbChecked Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,NetPayTK,DeptName,SubDeptName,ComName,Address, Stamp)" _
                        & " SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation," _
                        & " Salary_And_WagesN.NetPayTK,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.Stamp" _
                        & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID)" _
                        & " ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                        & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.EmployeeCode" _
                        & " BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'" _
                        & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=0 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                End If
            End If
            MainComm.Execute
    
            StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.RecordCount = 0 Then
                MsgBox "Record not found", vbCritical, cnstMsgInfo
                Screen.MousePointer = vbDefault
            Exit Sub
            End If
            r.Close

  '---------------- Total Paid Employee and Total UnPaid Employee ---------------------'
            If cboDept.Text = "" And cboSubDept.Text = "" Then
                StrRecord = "SELECT Count(Salary_And_WagesN.EmployeeCode) AS TotalPaid FROM Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID" _
                    & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'" _
                    & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=1 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    V_TotalPaid = r![TotalPaid]
                End If
                r.Close
    
                StrRecord = "SELECT Count(Salary_And_WagesN.EmployeeCode) AS TotalUnPaid FROM Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID" _
                    & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'" _
                    & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=0 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    V_TotalUnPaid = r![TotalUnPaid]
                End If
                r.Close
            ElseIf cboDept.Text <> "" And cboSubDept.Text = "" Then
                StrRecord = "SELECT Count(Salary_And_WagesN.EmployeeCode) AS TotalPaid FROM Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID" _
                    & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'" _
                    & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=1 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    V_TotalPaid = r![TotalPaid]
                End If
                r.Close
    
                StrRecord = "SELECT Count(Salary_And_WagesN.EmployeeCode) AS TotalUnPaid FROM Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID" _
                    & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'" _
                    & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=0 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    V_TotalUnPaid = r![TotalUnPaid]
                End If
                r.Close
            ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbUnchecked Then
                If chkPrev.Value = 1 Then
                    StrRecord = "SELECT Count(Back_Salary_And_Wages.EmployeeCode) AS TotalPaid FROM Company_Information INNER JOIN Back_Salary_And_Wages ON Company_Information.ID = Back_Salary_And_Wages.ComID" _
                        & " WHERE Back_Salary_And_Wages.Year='" & PeriodYear & "'AND Back_Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Back_Salary_And_Wages.DeptName='" & cboDept.Text & "'" _
                        & " AND Back_Salary_And_Wages.SubDeptName='" & cboSubDept.Text & "'AND Back_Salary_And_Wages.HeldUp=0 AND Back_Salary_And_Wages.Paid=1 AND Back_Salary_And_Wages.ComID=" & CompanyID & ";"
                Else
                    StrRecord = "SELECT Count(Salary_And_WagesN.EmployeeCode) AS TotalPaid FROM Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID" _
                        & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'" _
                        & " AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=1 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                End If
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    V_TotalPaid = r![TotalPaid]
                End If
                r.Close
    
                If chkPrev.Value = 1 Then
                    StrRecord = "SELECT Count(Back_Salary_And_Wages.EmployeeCode) AS TotalUnPaid FROM Company_Information INNER JOIN Back_Salary_And_Wages ON Company_Information.ID = Back_Salary_And_Wages.ComID" _
                        & " WHERE Back_Salary_And_Wages.Year='" & PeriodYear & "'AND Back_Salary_And_Wages.Month='" & cboMonthName.Text & "'AND Back_Salary_And_Wages.DeptName='" & cboDept.Text & "'" _
                        & " AND Back_Salary_And_Wages.SubDeptName='" & cboSubDept.Text & "'AND Back_Salary_And_Wages.HeldUp=0 AND Back_Salary_And_Wages.Paid=0 AND Back_Salary_And_Wages.ComID=" & CompanyID & ";"
                Else
                    StrRecord = "SELECT Count(Salary_And_WagesN.EmployeeCode) AS TotalUnPaid FROM Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID" _
                        & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'" _
                        & " AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=0 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                End If
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    V_TotalUnPaid = r![TotalUnPaid]
                End If
                r.Close
            ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo = vbChecked Then
                StrRecord = "SELECT Count(Salary_And_WagesN.EmployeeCode) AS TotalPaid FROM Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID" _
                    & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.EmployeeCode" _
                    & " BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'" _
                    & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=1 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    V_TotalPaid = r![TotalPaid]
                End If
                r.Close
    
                StrRecord = "SELECT Count(Salary_And_WagesN.EmployeeCode) AS TotalUnPaid FROM Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID" _
                    & " WHERE Salary_And_WagesN.Year='" & PeriodYear & "'AND Salary_And_WagesN.Month='" & cboMonthName.Text & "'AND Salary_And_WagesN.EmployeeCode" _
                    & " BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'AND Salary_And_WagesN.DeptName='" & cboDept.Text & "'AND Salary_And_WagesN.SubDeptName='" & cboSubDept.Text & "'" _
                    & " AND Salary_And_WagesN.HeldUp=0 AND Salary_And_WagesN.Paid=0 AND Salary_And_WagesN.ComID=" & CompanyID & ";"
                
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    V_TotalUnPaid = r![TotalUnPaid]
                End If
                r.Close
            End If
  
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Basic=" & V_TotalPaid & ",WEarned=" & V_TotalUnPaid & ";"
            MainComm.Execute
  
  '--------------------------------------------------------------------------------------'
            If boJRMgt = False Then
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE Left(EmployeeCode,2)='JR';"
                MainComm.Execute
            End If

            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET GradeNo='ST';"  'NetPayTK with Stamp
            MainComm.Execute
    
            StrRecord = "SELECT Name,Address FROM Company_Information WHERE ID=" & CompanyID & ";"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET ComName='" & r![Name] & "',Address='" & r![Address] & "',Status='" & V_Status & "';"
                MainComm.Execute
            End If
            r.Close
  
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
            If optPaid.Value = True Or optUnPaid.Value = True Then
            Set Report = Appl.OpenReport(ReportPath & "list of un paid.rpt")
'                CrystalReport1.ReportFileName = ReportPath + "list of un paid.rpt"
            Else
            Set Report = Appl.OpenReport(ReportPath & "employee list.rpt")
'                CrystalReport1.ReportFileName = ReportPath + "employee list.rpt"
            End If
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
            
'            CrystalReport1.PrintReport
'        Screen.MousePointer = vbDefault

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
        MainComm.Execute
    Exit Sub
    End If

'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'------------------------------- Salary Sheet / Pay Slip -------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'

    If cboDept.Text = "" And cboSubDept.Text = "" And chkFromTo.Value = vbUnchecked Then
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,WorkDays,AttenDays,AbsentDay,OTHours,FoodDays,Basic,HouseRent,Medical," _
            & " Transport,SpAllow,WEarned,OTPay,FoodPay,FoodAllow,AttenBonus,OthersE,AbsAmount,PIB_Days,PIB,TransportD,Subs,Loan,Interest,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,DeptName,SubDeptName," _
            & " ComName,Address,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,TransDay,TransPay) SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name," _
            & " Employee_Information.Designation,Salary_And_WagesN.RatePay,Salary_And_WagesN.WorkDays,Salary_And_WagesN.AttenDays,Salary_And_WagesN.AbsentDay,Salary_And_WagesN.OTHours,Salary_And_WagesN.FoodDays," _
            & " Salary_And_WagesN.Basic,Salary_And_WagesN.HouseRent,Salary_And_WagesN.Medical,Salary_And_WagesN.Transport,Salary_And_WagesN.SpAllow,Salary_And_WagesN.WEarned,Salary_And_WagesN.OTPay,Salary_And_WagesN.FoodPay," _
            & " Salary_And_WagesN.FoodAllow,Salary_And_WagesN.AttenBonus,Salary_And_WagesN.OthersE,Salary_And_WagesN.AbsAmount,Salary_And_WagesN.PIB_Days,Salary_And_WagesN.PIB,Salary_And_WagesN.TransportD,Salary_And_WagesN.Subs,Salary_And_WagesN.Loan," _
            & " Salary_And_WagesN.Interest,Salary_And_WagesN.OthersD,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.GrossPayD,Salary_And_WagesN.CasLeaveDay,Salary_And_WagesN.MedLeaveDay,Salary_And_WagesN.EarLeaveDay," _
            & " Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.OneT,Salary_And_WagesN.FiveH,Salary_And_WagesN.OneH,Salary_And_WagesN.Fifty,Salary_And_WagesN.Twenty," _
            & " Salary_And_WagesN.Ten,Salary_And_WagesN.Five,Salary_And_WagesN.Two,Salary_And_WagesN.One,Salary_And_WagesN.FracPay,Salary_And_WagesN.FracPayD,Salary_And_WagesN.TransAllow,Salary_And_WagesN.DinnerAllow,Salary_And_WagesN.Stamp,Salary_And_WagesN.Wstatus,Salary_And_WagesN.TransDay,Salary_And_WagesN.TransPay " _
            & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID) ON (Employee_Information.ComID = Salary_And_WagesN.ComID)" _
            & " AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode) WHERE (((Salary_And_WagesN.Year) = '" & PeriodYear & "') AND ((Salary_And_WagesN.Month) ='" & cboMonthName.Text & "') And ((Salary_And_WagesN.Wstatus)='" & Frame3.Tag & "')" _
            & " AND ((Salary_And_WagesN.HeldUp) = 0) AND ((Salary_And_WagesN.ComID) = " & CompanyID & ")) ORDER BY Salary_And_WagesN.EmployeeCode;"

    ElseIf cboDept.Text <> "" And cboSubDept.Text = "" And chkFromTo.Value = vbUnchecked Then
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,WorkDays,AttenDays,AbsentDay,OTHours,FoodDays,Basic,HouseRent,Medical," _
            & " Transport,SpAllow,WEarned,OTPay,FoodPay,FoodAllow,AttenBonus,OthersE,AbsAmount,PIB_Days,PIB,TransportD,Subs,Loan,Interest,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,DeptName,SubDeptName," _
            & " ComName,Address,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,TransDay,TransPay) SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name," _
            & " Employee_Information.Designation,Salary_And_WagesN.RatePay,Salary_And_WagesN.WorkDays,Salary_And_WagesN.AttenDays,Salary_And_WagesN.AbsentDay,Salary_And_WagesN.OTHours,Salary_And_WagesN.FoodDays," _
            & " Salary_And_WagesN.Basic,Salary_And_WagesN.HouseRent,Salary_And_WagesN.Medical,Salary_And_WagesN.Transport,Salary_And_WagesN.SpAllow,Salary_And_WagesN.WEarned,Salary_And_WagesN.OTPay,Salary_And_WagesN.FoodPay," _
            & " Salary_And_WagesN.FoodAllow,Salary_And_WagesN.AttenBonus,Salary_And_WagesN.OthersE,Salary_And_WagesN.AbsAmount,Salary_And_WagesN.PIB_Days,Salary_And_WagesN.PIB,Salary_And_WagesN.TransportD,Salary_And_WagesN.Subs,Salary_And_WagesN.Loan," _
            & " Salary_And_WagesN.Interest,Salary_And_WagesN.OthersD,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.GrossPayD,Salary_And_WagesN.CasLeaveDay,Salary_And_WagesN.MedLeaveDay,Salary_And_WagesN.EarLeaveDay," _
            & " Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.OneT,Salary_And_WagesN.FiveH,Salary_And_WagesN.OneH,Salary_And_WagesN.Fifty,Salary_And_WagesN.Twenty," _
            & " Salary_And_WagesN.Ten,Salary_And_WagesN.Five,Salary_And_WagesN.Two,Salary_And_WagesN.One,Salary_And_WagesN.FracPay,Salary_And_WagesN.FracPayD,Salary_And_WagesN.TransAllow,Salary_And_WagesN.DinnerAllow,Salary_And_WagesN.Stamp,Salary_And_WagesN.Wstatus,Salary_And_WagesN.TransDay,Salary_And_WagesN.TransPay " _
            & " FROM Employee_Information INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID) ON (Employee_Information.ComID = Salary_And_WagesN.ComID)" _
            & " AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode) WHERE (((Salary_And_WagesN.Year) = '" & PeriodYear & "') AND ((Salary_And_WagesN.Month) ='" & cboMonthName.Text & "') And ((Salary_And_WagesN.Wstatus)='" & Frame3.Tag & "')" _
            & " AND ((Salary_And_WagesN.DeptName) ='" & cboDept.Text & "') AND ((Salary_And_WagesN.HeldUp) = 0) AND ((Salary_And_WagesN.ComID) = " & CompanyID & ")) ORDER BY Salary_And_WagesN.EmployeeCode;"
    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo.Value = vbUnchecked Then
        If chkPrev.Value = 1 Then
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,WorkDays,AttenDays,AbsentDay,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned,OTPay,FoodPay,FoodAllow," _
                & " AttenBonus,OthersE,AbsAmount,PIB_Days,PIB,TransportD,Subs,Loan,Interest,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,DeptName,SubDeptName,ComName,Address,OneT,FiveH,OneH,Fifty,Twenty,Ten,Five,Two,One,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,TransDay,TransPay)" _
                & " SELECT Back_Salary_And_Wages.Year,Back_Salary_And_Wages.Month,Back_Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Back_Salary_And_Wages.RatePay,Back_Salary_And_Wages.WorkDays,Back_Salary_And_Wages.AttenDays," _
                & " Back_Salary_And_Wages.AbsentDay,Back_Salary_And_Wages.OTHours,Back_Salary_And_Wages.FoodDays,Back_Salary_And_Wages.Basic,Back_Salary_And_Wages.HouseRent,Back_Salary_And_Wages.Medical,Back_Salary_And_Wages.Transport,Back_Salary_And_Wages.SpAllow," _
                & " Back_Salary_And_Wages.WEarned,Back_Salary_And_Wages.OTPay,Back_Salary_And_Wages.FoodPay,Back_Salary_And_Wages.FoodAllow,Back_Salary_And_Wages.AttenBonus,Back_Salary_And_Wages.OthersE,Back_Salary_And_Wages.AbsAmount,Back_Salary_And_Wages.PIB_Days,Back_Salary_And_Wages.PIB,Back_Salary_And_Wages.TransportD," _
                & " Back_Salary_And_Wages.Subs,Back_Salary_And_Wages.Loan,Back_Salary_And_Wages.Interest,Back_Salary_And_Wages.OthersD,Back_Salary_And_Wages.NetPayTK,Back_Salary_And_Wages.GrossPayD,Back_Salary_And_Wages.CasLeaveDay,Back_Salary_And_Wages.MedLeaveDay," _
                & " Back_Salary_And_Wages.EarLeaveDay,Back_Salary_And_Wages.DeptName,Back_Salary_And_Wages.SubDeptName,Company_Information.Name,Company_Information.Address,Back_Salary_And_Wages.FiveH,Back_Salary_And_Wages.OneH,Back_Salary_And_Wages.Fifty,Back_Salary_And_Wages.Twenty," _
                & " Back_Salary_And_Wages.Ten,Back_Salary_And_Wages.Five,Back_Salary_And_Wages.Two,Back_Salary_And_Wages.One,Back_Salary_And_Wages.FracPay,Back_Salary_And_Wages.FracPayD,Back_Salary_And_Wages.TransAllow,Back_Salary_And_Wages.DinnerAllow,Back_Salary_And_Wages.Stamp,Back_Salary_And_Wages.Wstatus,Back_Salary_And_Wages.TransDay,Back_Salary_And_Wages.TransPay FROM Employee_Information" _
                & " INNER JOIN (Company_Information INNER JOIN Back_Salary_And_Wages ON Company_Information.ID = Back_Salary_And_Wages.ComID) ON (Employee_Information.ComID = Back_Salary_And_Wages.ComID) AND (Employee_Information.EmployeeCode = Back_Salary_And_Wages.EmployeeCode)" _
                & " WHERE (((Back_Salary_And_Wages.Year) = '" & PeriodYear & "') AND ((Back_Salary_And_Wages.Month) ='" & cboMonthName.Text & "') AND ((Back_Salary_And_Wages.DeptName) ='" & cboDept.Text & "') AND ((Back_Salary_And_Wages.SubDeptName) = '" & cboSubDept.Text & "') And ((Back_Salary_And_Wages.Wstatus)='" & Frame3.Tag & "')" _
                & " AND ((Back_Salary_And_Wages.HeldUp) = 0) AND ((Back_Salary_And_Wages.ComID) = " & CompanyID & ")) ORDER BY Back_Salary_And_Wages.EmployeeCode;"
        Else
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,WorkDays,AttenDays,AbsentDay,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned," _
                & " OTPay,FoodPay,FoodAllow,AttenBonus,OthersE,AbsAmount,PIB_Days,PIB,TransportD,Subs,Loan,Interest,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,DeptName,SubDeptName,ComName,Address,OneT,FiveH,OneH,Fifty,Twenty,Ten," _
                & " Five,Two,One,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,TransDay,TransPay) SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_WagesN.RatePay," _
                & " Salary_And_WagesN.WorkDays,Salary_And_WagesN.AttenDays,Salary_And_WagesN.AbsentDay,Salary_And_WagesN.OTHours,Salary_And_WagesN.FoodDays,Salary_And_WagesN.Basic,Salary_And_WagesN.HouseRent,Salary_And_WagesN.Medical," _
                & " Salary_And_WagesN.Transport,Salary_And_WagesN.SpAllow,Salary_And_WagesN.WEarned,Salary_And_WagesN.OTPay,Salary_And_WagesN.FoodPay,Salary_And_WagesN.FoodAllow,Salary_And_WagesN.AttenBonus,Salary_And_WagesN.OthersE," _
                & " Salary_And_WagesN.AbsAmount,Salary_And_WagesN.PIB_Days,Salary_And_WagesN.PIB,Salary_And_WagesN.TransportD,Salary_And_WagesN.Subs,Salary_And_WagesN.Loan,Salary_And_WagesN.Interest,Salary_And_WagesN.OthersD,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.GrossPayD,Salary_And_WagesN.CasLeaveDay," _
                & " Salary_And_WagesN.MedLeaveDay,Salary_And_WagesN.EarLeaveDay,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.OneT,Salary_And_WagesN.FiveH,Salary_And_WagesN.OneH,Salary_And_WagesN.Fifty," _
                & " Salary_And_WagesN.Twenty,Salary_And_WagesN.Ten,Salary_And_WagesN.Five,Salary_And_WagesN.Two,Salary_And_WagesN.One,Salary_And_WagesN.FracPay,Salary_And_WagesN.FracPayD,Salary_And_WagesN.TransAllow,Salary_And_WagesN.DinnerAllow,Salary_And_WagesN.Stamp,Salary_And_WagesN.Wstatus,Salary_And_WagesN.TransDay,Salary_And_WagesN.TransPay FROM Employee_Information" _
                & " INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID) ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
                & " WHERE (((Salary_And_WagesN.Year) = '" & PeriodYear & "') AND ((Salary_And_WagesN.Month) ='" & cboMonthName.Text & "') AND ((Salary_And_WagesN.DeptName) ='" & cboDept.Text & "') AND ((Salary_And_WagesN.SubDeptName) = '" & cboSubDept.Text & "') And ((Salary_And_WagesN.Wstatus)='" & Frame3.Tag & "')" _
                & " AND ((Salary_And_WagesN.HeldUp) = 0) AND ((Salary_And_WagesN.ComID) = " & CompanyID & ")) ORDER BY Salary_And_WagesN.EmployeeCode;"
        End If
    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" And chkFromTo.Value = vbChecked Then
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(Year,Month,EmployeeCode,EmpName,Designation,RatePay,WorkDays,AttenDays,AbsentDay,OTHours,FoodDays,Basic,HouseRent,Medical,Transport,SpAllow,WEarned," _
            & " OTPay,FoodPay,FoodAllow,AttenBonus,OthersE,AbsAmount,PIB_Days,PIB,TransportD,Subs,Loan,Interest,OthersD,NetPayTK,GrossPayD,CasLeaveDay,MedLeaveDay,EarLeaveDay,DeptName,SubDeptName,ComName,Address,OneT,FiveH,OneH,Fifty,Twenty,Ten," _
            & " Five,Two,One,FracPay,FracPayD,TransAllow,DinnerAllow,Stamp,Wstatus,TransDay,TransPay)SELECT Salary_And_WagesN.Year,Salary_And_WagesN.Month,Salary_And_WagesN.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Salary_And_WagesN.RatePay," _
            & " Salary_And_WagesN.WorkDays,Salary_And_WagesN.AttenDays,Salary_And_WagesN.AbsentDay,Salary_And_WagesN.OTHours,Salary_And_WagesN.FoodDays,Salary_And_WagesN.Basic,Salary_And_WagesN.HouseRent,Salary_And_WagesN.Medical," _
            & " Salary_And_WagesN.Transport,Salary_And_WagesN.SpAllow,Salary_And_WagesN.WEarned,Salary_And_WagesN.OTPay,Salary_And_WagesN.FoodPay,Salary_And_WagesN.FoodAllow,Salary_And_WagesN.AttenBonus,Salary_And_WagesN.OthersE," _
            & " Salary_And_WagesN.AbsAmount,Salary_And_WagesN.PIB_Days,Salary_And_WagesN.PIB,Salary_And_WagesN.TransportD,Salary_And_WagesN.Subs,Salary_And_WagesN.Loan,Salary_And_WagesN.Interest,Salary_And_WagesN.OthersD,Salary_And_WagesN.NetPayTK,Salary_And_WagesN.GrossPayD,Salary_And_WagesN.CasLeaveDay," _
            & " Salary_And_WagesN.MedLeaveDay,Salary_And_WagesN.EarLeaveDay,Salary_And_WagesN.DeptName,Salary_And_WagesN.SubDeptName,Company_Information.Name,Company_Information.Address,Salary_And_WagesN.OneT,Salary_And_WagesN.FiveH,Salary_And_WagesN.OneH,Salary_And_WagesN.Fifty," _
            & " Salary_And_WagesN.Twenty,Salary_And_WagesN.Ten,Salary_And_WagesN.Five,Salary_And_WagesN.Two,Salary_And_WagesN.One,Salary_And_WagesN.FracPay,Salary_And_WagesN.FracPayD,Salary_And_WagesN.TransAllow,Salary_And_WagesN.DinnerAllow,Salary_And_WagesN.Stamp,Salary_And_WagesN.Wstatus,Salary_And_WagesN.TransDay,Salary_And_WagesN.TransPay FROM Employee_Information" _
            & " INNER JOIN (Company_Information INNER JOIN Salary_And_WagesN ON Company_Information.ID = Salary_And_WagesN.ComID) ON (Employee_Information.ComID = Salary_And_WagesN.ComID) AND (Employee_Information.EmployeeCode = Salary_And_WagesN.EmployeeCode)" _
            & " WHERE (((Salary_And_WagesN.Year) = '" & PeriodYear & "') AND ((Salary_And_WagesN.Month) ='" & cboMonthName.Text & "') AND ((Salary_And_WagesN.EmployeeCode) BETWEEN '" & txtFrom.Text & "' AND '" & txtTo.Text & "') And ((Salary_And_WagesN.Wstatus)='" & Frame3.Tag & "' )" _
            & " AND ((Salary_And_WagesN.DeptName) ='" & cboDept.Text & "') AND ((Salary_And_WagesN.SubDeptName) = '" & cboSubDept.Text & "') AND ((Salary_And_WagesN.HeldUp) = 0) AND ((Salary_And_WagesN.ComID) = " & CompanyID & ")) ORDER BY Salary_And_WagesN.EmployeeCode;"
    End If

    MainConn.BeginTrans
    
    MainComm.Execute
            
        StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.RecordCount = 0 Then
            MsgBox "Select Proper Category/Record  not found", vbCritical, cnstMsgInfo
            MainConn.RollbackTrans
            
'            Screen.MousePointer = vbDefault
        Exit Sub
        End If
        r.Close

        If boJRMgt = False Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE Left(EmployeeCode,2)='JR';"
            MainComm.Execute
        End If

        StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND ComID=" & CompanyID & ";"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET DollarRate=" & r![Rate] & ";"
            MainComm.Execute
        End If
        r.Close

        If optPaySlip.Value = True And optWorkForce.Value = False Then
            StrRecord = "SELECT EmployeeCode,NetPayTK FROM Temp_Salary_And_Wages GROUP BY EmployeeCode,NetPayTK;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET Status='" & ConvertToWords(r![NetPayTK]) & "' WHERE EmployeeCode='" & r![EmployeeCode] & "';"
                    MainComm.Execute
                r.MoveNext
                Loop
            End If
            r.Close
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

''-----Dim Appl As New CRAXDRT.Application
'    '-----Dim Report As New CRAXDRT.Report
    
    If optSheet.Value = True Then
        If optStaff.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "ORGIN\salary sheet staff.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "ORGIN\salary sheet staff.rpt"
        Else
        Set Report = Appl.OpenReport(ReportPath & "ORGIN\salary sheet.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "ORGIN\salary sheet.rpt"
        End If
    ElseIf optWorkForce.Value = True And optPaySlip.Value = True Then
        If chkAcknowledgement.Value = 0 Then
            
             If E.Value = 1 Then
             Set Report = Appl.OpenReport(ReportPath & "ORGIN\Pay Slip.rpt")
'             CrystalReport1.ReportFileName = ReportPath + "ORGIN\Pay Slip.rpt"
             ElseIf B.Value = 1 Then
             Set Report = Appl.OpenReport(ReportPath & "ORGIN\pay slip Bangla.rpt")
'             CrystalReport1.ReportFileName = ReportPath + "ORGIN\pay slip Bangla.rpt"
             End If
        
        Else
        Set Report = Appl.OpenReport(ReportPath & "ORGIN\rptSalaryAcknow.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "ORGIN\rptSalaryAcknow.rpt"
        End If
    ElseIf optStaff.Value = True And optPaySlip.Value = True And chkMultiSlip.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "ORGIN\pay slip for staff multiP.rpt")
        
'        CrystalReport1.ReportFileName = ReportPath + "ORGIN\pay slip for staff multiP.rpt"
    
    ElseIf optStaff.Value = True And optPaySlip.Value = True Then
        
        If chkBenCopy.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "ORGIN\beneficiary copy.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "ORGIN\beneficiary copy.rpt"
        
        ElseIf chkAcknowledgement.Value = 1 Then

             If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
             Set Report = Appl.OpenReport(ReportPath & "ORGIN\rptSalaryAcknowF.rpt")
'             CrystalReport1.ReportFileName = ReportPath + "ORGIN\rptSalaryAcknowF.rpt"
             Else
             Set Report = Appl.OpenReport(ReportPath & "ORGIN\rptSalaryAcknowFSINGLE.rpt")
'             CrystalReport1.ReportFileName = ReportPath + "ORGIN\rptSalaryAcknowFSINGLE.rpt"
             End If

        Else
        Set Report = Appl.OpenReport(ReportPath & "ORGIN\pay slip for staff.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "ORGIN\pay slip for staff.rpt"
        End If
    ElseIf optJrMgt.Value = True And optPaySlip.Value = True Then
        If chkBenCopy.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "ORGIN\beneficiary copy JR.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "ORGIN\beneficiary copy JR.rpt"
        Else
        Set Report = Appl.OpenReport(ReportPath & "ORGIN\pay slip for jr.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "ORGIN\pay slip for jr.rpt"
        End If
    End If
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'    CrystalReport1.PrintReport

'    Screen.MousePointer = vbDefault
    Set r = Nothing
    Set R1 = Nothing

    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
    MainComm.Execute
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Salary Sheet / Pay Slip"
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
    
    Call DeptName(cboDept)
    Call prcMonthName(cboMonthName)
    cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
  
    ' Call prcConReport(CrystalReport1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptSalarySheetPaySlip = Nothing
End Sub

Private Sub optJrMgt_Click()
    Frame3.Tag = "J"
    chkAcknowledgement.Visible = False
    chkMultiSlip.Visible = False
    If optPaySlip.Value = True Then chkBenCopy.Visible = True
        E.Visible = False
        B.Visible = False
End Sub

Private Sub optList_Click()
    chkMultiSlip.Visible = False
    chkBenCopy.Visible = False
        E.Visible = False
        B.Visible = False
End Sub

Private Sub optPaySlip_Click()
    chkBenCopy.Visible = True
    If optStaff.Value = True Then chkMultiSlip.Visible = True
   
    If optWorkForce.Value = True Or optStaff.Value = True Then
        chkAcknowledgement.Visible = True
        If optWorkForce.Value = True Then
        E.Visible = True
        B.Visible = True
        End If
    End If
End Sub

Private Sub optSheet_Click()
    chkMultiSlip.Visible = False
    chkBenCopy.Visible = False
       E.Visible = False
        B.Visible = False
End Sub

Private Sub optStaff_Click()
    Frame3.Tag = "F"
    If optPaySlip.Value = True Then
        chkMultiSlip.Visible = True
        chkBenCopy.Visible = True
        chkAcknowledgement.Visible = True
        E.Visible = False
        B.Visible = False
    End If
    
End Sub

Private Sub optWorkForce_Click()
    Frame3.Tag = "W"
    chkMultiSlip.Visible = False
    chkBenCopy.Visible = False
    
    If optPaySlip.Value = True Then
        chkAcknowledgement.Visible = True
        E.Visible = True
        B.Visible = True
    End If
    
    
End Sub

Private Sub txtFrom_Click()
    If txtFrom.Text <> "" Then txtTo.Text = txtFrom.Text
End Sub
