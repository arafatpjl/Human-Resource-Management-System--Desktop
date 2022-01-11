VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmRptUnpaidSummary 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7800
   ClientLeft      =   3549
   ClientTop       =   2561
   ClientWidth     =   5616
   ControlBox      =   0   'False
   Icon            =   "frmRptUnPaidSummary.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   5616
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkJun16 
      Caption         =   "June 2016"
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
      Height          =   255
      Left            =   3146
      TabIndex        =   30
      Top             =   6734
      Width           =   1300
   End
   Begin VB.Frame FrameCategory 
      Caption         =   " :: Employee Category :: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   675
      Left            =   120
      TabIndex        =   25
      Tag             =   "W"
      Top             =   936
      Width           =   5356
      Begin VB.OptionButton optJM 
         Caption         =   "JR. Mgt"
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
         Height          =   315
         Left            =   2760
         TabIndex        =   29
         Top             =   240
         Width           =   975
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
         Height          =   315
         Left            =   1560
         TabIndex        =   28
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Worker"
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
         Height          =   315
         Left            =   300
         TabIndex        =   27
         Top             =   240
         Value           =   -1  'True
         Width           =   1125
      End
      Begin VB.OptionButton optSM 
         Caption         =   "SR. Mgt"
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
         Height          =   315
         Left            =   4080
         TabIndex        =   26
         Top             =   240
         Width           =   975
      End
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
      Height          =   405
      Left            =   2880
      TabIndex        =   6
      Top             =   7267
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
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
      Height          =   405
      Left            =   1320
      TabIndex        =   5
      Top             =   7267
      Width           =   1455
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
      Left            =   1950
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "Select Name of Month"
      Top             =   2430
      Width           =   3525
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
      Left            =   1950
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2850
      Width           =   2775
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   765
      Left            =   120
      TabIndex        =   13
      Top             =   1586
      Width           =   5355
      Begin VB.CheckBox Chkstaff 
         Caption         =   "Staff"
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   3960
         TabIndex        =   24
         Top             =   480
         Width           =   1215
      End
      Begin VB.OptionButton optDept 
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
         Height          =   255
         Left            =   960
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   180
         Width           =   1815
      End
      Begin VB.OptionButton optAll 
         Caption         =   "All"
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
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   180
         Value           =   -1  'True
         Width           =   615
      End
      Begin VB.OptionButton optSubDept 
         Caption         =   "Sub Department Wise"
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
         Left            =   3000
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   180
         Width           =   2205
      End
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
      Left            =   1950
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   3270
      Width           =   2775
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   4800
      TabIndex        =   4
      Top             =   3270
      Width           =   675
   End
   Begin VB.CheckBox chkRest 
      Caption         =   "Show All Dept. && Sub Dept. without List added."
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
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   6420
      Width           =   3735
   End
   Begin VB.CheckBox chkAllSDept 
      Caption         =   "Add all Sub Dept. Under Selected Dept."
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
      Height          =   225
      Left            =   1950
      TabIndex        =   7
      Top             =   3690
      Width           =   3195
   End
   Begin VB.CheckBox chkDept 
      Caption         =   "Show Dept. Summary (List added)"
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
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   6720
      Width           =   2805
   End
   Begin VB.CommandButton cmdAddDept 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   4800
      TabIndex        =   2
      Top             =   2850
      Width           =   675
   End
   Begin MSFlexGridLib.MSFlexGrid flexDetails 
      Height          =   2370
      Left            =   120
      TabIndex        =   14
      Top             =   3990
      Width           =   5355
      _ExtentX        =   9441
      _ExtentY        =   4169
      _Version        =   393216
      Rows            =   1
      FixedCols       =   0
      RowHeightMin    =   285
      BackColor       =   -2147483626
      ForeColor       =   12582912
      BackColorFixed  =   -2147483645
      ForeColorFixed  =   16776960
      BackColorSel    =   -2147483642
      ForeColorSel    =   -2147483633
      BackColorBkg    =   -2147483626
      GridColor       =   -2147483630
      GridColorFixed  =   -2147483630
      AllowBigSelection=   -1  'True
      ScrollBars      =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.1509
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Height          =   741
      Left            =   0
      TabIndex        =   23
      Top             =   7085
      Width           =   5655
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Unpaid Summary (C)"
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
      Height          =   351
      Left            =   273
      TabIndex        =   22
      Top             =   234
      Width           =   2938
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   793
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   5655
   End
   Begin VB.Label Label4 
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
      Left            =   120
      TabIndex        =   20
      Top             =   2430
      Width           =   1335
   End
   Begin VB.Label Label3 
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
      Height          =   255
      Left            =   120
      TabIndex        =   19
      Top             =   2850
      Width           =   1095
   End
   Begin VB.Label Label2 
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
      Height          =   255
      Left            =   120
      TabIndex        =   18
      Top             =   3270
      Width           =   1455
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
      Index           =   4
      Left            =   1680
      TabIndex        =   17
      Top             =   2430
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
      Index           =   3
      Left            =   1680
      TabIndex        =   16
      Top             =   2850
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
      Left            =   1680
      TabIndex        =   15
      Top             =   3270
      Width           =   255
   End
End
Attribute VB_Name = "frmRptUnpaidSummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cmdAdd_Click()
If Len(cboSubDept) = 0 And chkAllSDept.Value = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

If chkAllSDept.Value = 1 Then
  Set r = New ADODB.Recordset
  StrRecord = "SELECT * FROM Sub_Dept_Name WHERE ComID=" & CompanyID & " AND DeptName='" & cboDept.Text & "';"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      With flexDetails
        .Rows = .Rows + 1
        .row = .Rows - 1
        .col = 0
        .Text = cboDept.Text
        .col = 1
        .Text = r![SubDeptName]
      End With
      r.MoveNext
    Loop
  End If
  r.Close
  Set r = Nothing
Else
  With flexDetails
      .Rows = .Rows + 1
      .row = .Rows - 1
      .col = 0
      .Text = cboDept.Text
      .col = 1
      .Text = cboSubDept.Text
  End With
  cboSubDept.SetFocus
End If
End Sub
Private Sub cmdAddDept_Click()
If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
With flexDetails
  .Rows = .Rows + 1
  .row = .Rows - 1
  .col = 0
  .Text = cboDept.Text
End With
cboDept.SetFocus
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()
Dim strDept As String, strSubDept As String, tblName As String
    If Len(cboMonthName) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonthName.SetFocus
        Exit Sub
    End If
    If optDept.Value = True And Len(cboDept) = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
        Exit Sub
    End If
    If optSubDept.Value = True And flexDetails.Rows = 1 Then
        MsgBox "Add Sub Department", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
        Exit Sub
    End If

    If chkJun16.Value = 1 Then tblName = "Salary_And_Wages_June16" Else tblName = "Salary_And_Wages"

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set r = New ADODB.Recordset
    Set R1 = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    
    MainConn.BeginTrans
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
    MainComm.Execute
    'UNPAID SUMMARY
    If optAll.Value = True Then
    'If chkDept.Value = 1 Then
    '  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Year],[Month],TotalEmp,TotalWorkDay,TotalOTHours,NetPayTK,DeptName,ComName,Address)" _
    '        & " SELECT " & tblName & ".Year," & tblName & ".Month,Count(" & tblName & ".EmployeeCode) AS TotalEmp,0,0,0," & tblName & ".DeptName," _
    '        & " Company_Information.Name,Company_Information.Address FROM " & tblName & " INNER JOIN Company_Information ON " & tblName & ".ComID = Company_Information.ID" _
    '        & " WHERE (((" & tblName & ".HeldUp) = 0) AND ((" & tblName & ".ComID) = " & CompanyID & ")) GROUP BY " & tblName & ".Year," & tblName & ".Month," & tblName & ".DeptName," _
    '        & " Company_Information.Name,Company_Information.Address HAVING (((" & tblName & ".Year)='" & PeriodYear & "') AND ((" & tblName & ".Month)='" & cboMonthName.Text & "'));"
    'Else
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Year],[Month],TotalEmp,TotalWorkDay,TotalOTHours,NetPayTK,DeptName,SubDeptName,ComName,Address)" _
            & " SELECT " & tblName & ".Year," & tblName & ".Month,Count(" & tblName & ".EmployeeCode) AS TotalEmp,0,0,0," & tblName & ".DeptName," & tblName & ".SubDeptName," _
            & " Company_Information.Name,Company_Information.Address FROM " & tblName & " INNER JOIN Company_Information ON " & tblName & ".ComID = Company_Information.ID" _
            & " WHERE (((" & tblName & ".HeldUp) = 0) AND ((" & tblName & ".ComID) = " & CompanyID & "))AND ((" & tblName & ".Wstatus) = '" & FrameCategory.Tag & "')" _
            & " GROUP BY " & tblName & ".Year," & tblName & ".Month," & tblName & ".DeptName," & tblName & ".SubDeptName," _
            & " Company_Information.Name,Company_Information.Address HAVING (((" & tblName & ".Year)='" & PeriodYear & "') AND ((" & tblName & ".Month)='" & cboMonthName.Text & "'));"
    'End If
    MainComm.Execute
  
    ElseIf optDept.Value = True Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Year],[Month],TotalEmp,TotalWorkDay,TotalOTHours,NetPayTK,DeptName,SubDeptName,ComName,Address)" _
            & " SELECT " & tblName & ".Year," & tblName & ".Month,Count(" & tblName & ".EmployeeCode) AS TotalEmp,0,0,0," & tblName & ".DeptName," & tblName & ".SubDeptName," _
            & " Company_Information.Name,Company_Information.Address FROM " & tblName & " INNER JOIN Company_Information ON " & tblName & ".ComID = Company_Information.ID" _
            & " WHERE (((" & tblName & ".HeldUp) = 0) AND ((" & tblName & ".ComID) = " & CompanyID & ")AND ((" & tblName & ".Wstatus) = '" & FrameCategory.Tag & "'))" _
            & " GROUP BY " & tblName & ".Year," & tblName & ".Month," & tblName & ".DeptName," & tblName & ".SubDeptName,Company_Information.Name,Company_Information.Address" _
            & " HAVING (((" & tblName & ".Year)='" & PeriodYear & "') AND ((" & tblName & ".Month)='" & cboMonthName.Text & "') AND ((" & tblName & ".DeptName)='" & cboDept.Text & "'));"
      MainComm.Execute
    End If

    If optSubDept.Value = True And flexDetails.Rows = 1 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Year],[Month],TotalEmp,TotalWorkDay,TotalOTHours,NetPayTK,DeptName,SubDeptName,ComName,Address)" _
            & " SELECT " & tblName & ".Year," & tblName & ".Month,Count(" & tblName & ".EmployeeCode) AS TotalEmp,0,0,0," & tblName & ".DeptName," & tblName & ".SubDeptName," _
            & " Company_Information.Name,Company_Information.Address FROM " & tblName & " INNER JOIN Company_Information ON " & tblName & ".ComID = Company_Information.ID" _
            & " WHERE (((" & tblName & ".HeldUp) = 0) AND ((" & tblName & ".ComID) = " & CompanyID & ")AND ((" & tblName & ".Wstatus) = '" & FrameCategory.Tag & "'))" _
            & " GROUP BY " & tblName & ".Year," & tblName & ".Month," & tblName & ".DeptName," & tblName & ".SubDeptName,Company_Information.Name,Company_Information.Address" _
            & " HAVING (((" & tblName & ".Year)='" & PeriodYear & "') AND ((" & tblName & ".Month)='" & cboMonthName.Text & "')" _
            & " AND ((" & tblName & ".DeptName)='" & cboDept.Text & "') AND ((" & tblName & ".SubDeptName)='" & cboSubDept.Text & "'));"
      MainComm.Execute
    
    ElseIf optSubDept.Value = True And flexDetails.Rows > 1 Then
      If chkRest.Value = 0 Then
        With flexDetails
          For intI = 1 To .Rows - 1
            .row = intI
            .col = 0
            strDept = .Text
            .col = 1
            strSubDept = .Text
            
            If Len(strSubDept) = 0 Then
              MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Year],[Month],TotalEmp,TotalWorkDay,TotalOTHours,NetPayTK,DeptName,SubDeptName,ComName,Address)" _
                    & " SELECT " & tblName & ".Year," & tblName & ".Month,Count(" & tblName & ".EmployeeCode) AS TotalEmp,0,0,0," & tblName & ".DeptName," & tblName & ".SubDeptName," _
                    & " Company_Information.Name,Company_Information.Address FROM " & tblName & " INNER JOIN Company_Information ON " & tblName & ".ComID = Company_Information.ID" _
                    & " WHERE (((" & tblName & ".HeldUp) = 0) AND ((" & tblName & ".ComID) = " & CompanyID & ")AND ((" & tblName & ".Wstatus) = '" & FrameCategory.Tag & "'))" _
                    & " GROUP BY " & tblName & ".Year," & tblName & ".Month," & tblName & ".DeptName," & tblName & ".SubDeptName,Company_Information.Name,Company_Information.Address" _
                    & " HAVING (((" & tblName & ".Year)='" & PeriodYear & "') AND ((" & tblName & ".Month)='" & cboMonthName.Text & "') AND ((" & tblName & ".DeptName)='" & strDept & "'));"
            Else
              MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Year],[Month],TotalEmp,TotalWorkDay,TotalOTHours,NetPayTK,DeptName,SubDeptName,ComName,Address)" _
                    & " SELECT " & tblName & ".Year," & tblName & ".Month,Count(" & tblName & ".EmployeeCode) AS TotalEmp,0,0,0," & tblName & ".DeptName," & tblName & ".SubDeptName," _
                    & " Company_Information.Name,Company_Information.Address FROM " & tblName & " INNER JOIN Company_Information ON " & tblName & ".ComID = Company_Information.ID" _
                    & " WHERE (((" & tblName & ".HeldUp) = 0) AND ((" & tblName & ".ComID) = " & CompanyID & ")AND ((" & tblName & ".Wstatus) = '" & FrameCategory.Tag & "'))" _
                    & " GROUP BY " & tblName & ".Year," & tblName & ".Month," & tblName & ".DeptName," & tblName & ".SubDeptName,Company_Information.Name,Company_Information.Address" _
                    & " HAVING (((" & tblName & ".Year)='" & PeriodYear & "') AND ((" & tblName & ".Month)='" & cboMonthName.Text & "') AND ((" & tblName & ".DeptName)='" & strDept & "') AND ((" & tblName & ".SubDeptName)='" & strSubDept & "'));"
            End If
            MainComm.Execute
          Next intI
        End With
    ElseIf chkRest.Value = 1 Then
      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Year],[Month],TotalEmp,TotalWorkDay,TotalOTHours,NetPayTK,DeptName,SubDeptName,ComName,Address)" _
            & " SELECT " & tblName & ".Year," & tblName & ".Month,Count(" & tblName & ".EmployeeCode) AS TotalEmp,0,0,0," & tblName & ".DeptName," & tblName & ".SubDeptName," _
            & " Company_Information.Name,Company_Information.Address FROM " & tblName & " INNER JOIN Company_Information ON " & tblName & ".ComID = Company_Information.ID" _
            & " WHERE (((" & tblName & ".HeldUp) = 0) AND ((" & tblName & ".ComID) = " & CompanyID & ")AND ((" & tblName & ".Wstatus) = '" & FrameCategory.Tag & "'))" _
            & " GROUP BY " & tblName & ".Year," & tblName & ".Month," & tblName & ".DeptName," & tblName & ".SubDeptName,Company_Information.Name,Company_Information.Address" _
            & " HAVING (((" & tblName & ".Year)='" & PeriodYear & "') AND ((" & tblName & ".Month)='" & cboMonthName.Text & "'));"
      MainComm.Execute
      
      With flexDetails
        For intI = 1 To .Rows - 1
          .row = intI
          .col = 0
          strDept = .Text
          .col = 1
          strSubDept = .Text
          If Len(strSubDept) = 0 Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary WHERE DeptName='" & strDept & "';"
          Else
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary WHERE ((DeptName='" & strDept & "') AND (SubDeptName='" & strSubDept & "'));"
          End If
          MainComm.Execute
        Next intI
      End With
    End If
    End If

    StrRecord = "SELECT DeptName,SubDeptName FROM Temp_Summary;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      Do Until r.EOF
        StrRecord = "SELECT DeptName,SubDeptName,Count(EmployeeCode) AS TotalPaid FROM " & tblName & " WHERE ((Year ='" & PeriodYear & "') AND (Month ='" & cboMonthName.Text & "')" _
                  & " AND (Paid=1) AND (HeldUp=0) AND (ComID=" & CompanyID & ") AND (Wstatus = '" & FrameCategory.Tag & "')) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & r![DeptName] & "') AND (SubDeptName='" & r![SubDeptName] & "'));"
        R1.Open StrRecord, MainConn, adOpenStatic
        If R1.EOF = False And R1.BOF = False Then
          MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET TotalWorkDay=" & R1![TotalPaid] & " WHERE ((DeptName='" & R1![DeptName] & "') AND (SubDeptName='" & R1![SubDeptName] & "'));"
          MainComm.Execute
        End If
        R1.Close
        
        StrRecord = "SELECT DeptName,SubDeptName,Count(EmployeeCode) AS UnPaid,Sum(NetPayTK) AS TotalPay FROM " & tblName & " WHERE ((Year ='" & PeriodYear & "') AND (Month ='" & cboMonthName.Text & "')" _
                  & " AND (Paid=0) AND (HeldUp=0) AND (ComID=" & CompanyID & ")AND (Wstatus = '" & FrameCategory.Tag & "')) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & r![DeptName] & "') AND (SubDeptName='" & r![SubDeptName] & "'));"
        R1.Open StrRecord, MainConn, adOpenStatic
        If R1.EOF = False And R1.BOF = False Then
          MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET TotalOTHours=" & R1![UnPaid] & ",NetPayTK=" & R1![TotalPay] & " WHERE ((DeptName='" & R1![DeptName] & "') AND (SubDeptName='" & R1![SubDeptName] & "'));"
          MainComm.Execute
        End If
        R1.Close
        
        r.MoveNext
      Loop
    End If
    r.Close
    '----- WITHOUT STAM COUNT ---------
    
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET EmpWithoutStamp = 0;"
    MainComm.Execute
                
    If optDept.Value = True Then
        StrRecord = "SELECT DeptName FROM Temp_Summary;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET EmpWithoutStamp = (SELECT Count(" & tblName & ".NetPayTK) AS EmpWithoutStamp From " & tblName & " " _
                    & " WHERE (((" & tblName & ".Month) ='" & cboMonthName.Text & "') AND ((" & tblName & ".Year) ='" & PeriodYear & "') AND ((" & tblName & ".ComID) =" & CompanyID & ")" _
                    & " AND ((" & tblName & ".Wstatus) = '" & FrameCategory.Tag & "') And ((" & tblName & ".Stamp) = 0) And ((" & tblName & ".Paid)=0) AND ((" & tblName & ".DeptName) = '" & r![DeptName] & "')))" _
                    & " WHERE DeptName='" & r![DeptName] & "';"
                MainComm.Execute
                r.MoveNext
            Loop
        End If
        r.Close
    Else
        StrRecord = "SELECT DeptName,SubDeptName FROM Temp_Summary;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET EmpWithoutStamp = (SELECT Count(" & tblName & ".NetPayTK) AS EmpWithoutStamp From " & tblName & " " _
                    & " WHERE (((" & tblName & ".Month) ='" & cboMonthName.Text & "') AND ((" & tblName & ".Year) ='" & PeriodYear & "') AND ((" & tblName & ".ComID) =" & CompanyID & ")" _
                    & " AND ((" & tblName & ".Wstatus) = '" & FrameCategory.Tag & "') And ((" & tblName & ".Stamp) = 0) And ((" & tblName & ".Paid)=0) AND ((" & tblName & ".DeptName) = '" & r![DeptName] & "')" _
                    & " And ((" & tblName & ".SubDeptName)= '" & r![SubDeptName] & "'))) WHERE DeptName='" & r![DeptName] & "' AND SubDeptName='" & r![SubDeptName] & "';"
                MainComm.Execute
                r.MoveNext
            Loop
        End If
        r.Close
    End If

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET SubSubDept = 'UNPAID SALARY SUMMARY ';"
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
    Screen.MousePointer = vbDefault
    Set r = Nothing
    Set R1 = Nothing
    
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    If optStaff.Value = True Then
    Set Report = Appl.OpenReport(ReportPath & "unpaid summary staff.rpt")
    
'    CrystalReport1.ReportFileName = ReportPath + "unpaid summary staff.rpt"
'    CrystalReport1.PrintReport
    
    Else
    Set Report = Appl.OpenReport(ReportPath & "unpaid summary.rpt")
    
'    CrystalReport1.ReportFileName = ReportPath + "unpaid summary.rpt"
'    CrystalReport1.PrintReport
    
    End If
    
'    Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
    MainComm.Execute
End Sub
Private Sub flexDetails_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Then
      With flexDetails
        If .RowSel = 0 Then
          Beep
        Else
          If MsgBox("Are you sure to Remove", vbYesNo + vbQuestion + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
          If (.RowSel = 1) And (.Rows = 2) Then .Rows = 1 Else .RemoveItem .RowSel
        End If
      End With
    End If
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Unpaid Summary"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
  
  prcMonthName cboMonthName
  DeptName cboDept
  cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
  With flexDetails
    .ColAlignment(0) = flexAlignLeftCenter
    .ColAlignment(1) = flexAlignLeftCenter
    .ColWidth(0) = 2500
    .ColWidth(1) = 2500
    .row = 0
    .col = 0
    .Text = "Department"
    .col = 1
    .Text = "Sub Department"
  End With
  Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJM.Enabled = True
    Else
    optJM.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSM.Enabled = True
    Else
    optSM.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
   Set r = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptUnpaidSummary = Nothing
End Sub

Private Sub optJM_Click()
FrameCategory.Tag = "J"
End Sub

Private Sub optSM_Click()
FrameCategory.Tag = "S"
End Sub

Private Sub optStaff_Click()
FrameCategory.Tag = "F"
End Sub

Private Sub optWorker_Click()
FrameCategory.Tag = "W"
End Sub
