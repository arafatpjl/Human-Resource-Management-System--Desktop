VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmRptBonusSummary 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7670
   ClientLeft      =   3354
   ClientTop       =   2964
   ClientWidth     =   5889
   ControlBox      =   0   'False
   Icon            =   "frmRptBonusSummary.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7670
   ScaleWidth      =   5889
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkBankPay 
      Caption         =   "Bank Payment Summary"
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
      Left            =   2756
      TabIndex        =   30
      Top             =   5850
      Width           =   2028
   End
   Begin VB.CheckBox chkCashPay 
      Caption         =   "Cash Payment Summary"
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
      Left            =   286
      TabIndex        =   29
      Top             =   5850
      Width           =   2028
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
      Height          =   615
      Left            =   240
      TabIndex        =   24
      Tag             =   "W"
      Top             =   660
      Width           =   5385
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
         Left            =   180
         TabIndex        =   28
         Top             =   300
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
         Left            =   2640
         TabIndex        =   27
         Top             =   300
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
         Left            =   4080
         TabIndex        =   26
         Top             =   300
         Width           =   1005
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
         TabIndex        =   25
         Top             =   300
         Width           =   735
      End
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
      Left            =   270
      TabIndex        =   20
      Top             =   6240
      Visible         =   0   'False
      Width           =   3735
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
      Height          =   247
      Left            =   270
      TabIndex        =   19
      Top             =   6565
      Visible         =   0   'False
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
      Left            =   4920
      TabIndex        =   18
      Top             =   2340
      Width           =   675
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
      Left            =   2070
      TabIndex        =   17
      Top             =   3180
      Width           =   3525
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
      Left            =   4920
      TabIndex        =   3
      Top             =   2760
      Width           =   675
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
      Left            =   2070
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2760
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
      Height          =   615
      Left            =   240
      TabIndex        =   9
      Top             =   1140
      Width           =   5385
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
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   240
         Width           =   2205
      End
      Begin VB.OptionButton OptAll 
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
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   615
      End
      Begin VB.OptionButton OptDept 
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
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   240
         Width           =   1815
      End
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
      Left            =   2070
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2340
      Width           =   2775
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
      Left            =   2070
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "Select Name of Month"
      Top             =   1920
      Width           =   3525
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Generate &Report"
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
      Left            =   2223
      TabIndex        =   4
      Top             =   7080
      Width           =   1935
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
      Left            =   4320
      TabIndex        =   5
      Top             =   7080
      Width           =   1155
   End
   Begin MSFlexGridLib.MSFlexGrid flexDetails 
      Height          =   2370
      Left            =   240
      TabIndex        =   10
      Top             =   3480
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
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   793
      Left            =   0
      TabIndex        =   23
      Top             =   6903
      Width           =   6136
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Bonus Summary"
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
      Height          =   360
      Left            =   105
      TabIndex        =   22
      Top             =   120
      Width           =   2745
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   615
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   5925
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
      Left            =   1800
      TabIndex        =   16
      Top             =   2760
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
      Index           =   1
      Left            =   1800
      TabIndex        =   15
      Top             =   2340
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
      Index           =   0
      Left            =   1800
      TabIndex        =   14
      Top             =   1920
      Width           =   255
   End
   Begin VB.Label Label1 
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
      Left            =   240
      TabIndex        =   13
      Top             =   2760
      Width           =   1455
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
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   2340
      Width           =   1095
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
      Left            =   240
      TabIndex        =   11
      Top             =   1920
      Width           =   1335
   End
End
Attribute VB_Name = "frmRptBonusSummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cmdAdd_Click()
    If Len(cboSubDept) = 0 And chkAllSDept.Value = 0 Then
        MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If

    If chkAllSDept.Value = 1 Then
        Set r = New ADODB.Recordset
        StrRecord = "SELECT * FROM Sub_Dept_Name WHERE ComID=" & CompanyID & " AND DeptName='" & cboDept.Text & "' AND Status = 0;"
        r.Open StrRecord, MainConn, adOpenStatic
        
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                With flexDetails
                    .Rows = .Rows + 1
                    .row = .Rows - 1

                    .col = 0:   .Text = cboDept.Text
                    .col = 1:   .Text = r![SubDeptName]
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
            .col = 0:   .Text = cboDept.Text
            .col = 1:   .Text = cboSubDept.Text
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
        
        .col = 0:  .Text = cboDept.Text
    End With
    cboDept.SetFocus
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    
    Dim V_OneT As Long, V_FiveH As Long, strDept As String, strSubDept As String, strBankCash As String
    Dim V_OneH As Integer, V_Fifty As Integer, V_Twenty As Integer, V_Ten As Integer, V_Five As Integer, V_Two As Integer, V_One As Integer

    If Len(cboMonthName) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonthName.SetFocus
    Exit Sub
    End If

    If OptDept.Value = True And Len(cboDept) = 0 Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If

    If optSubDept.Value = True And flexDetails.Rows = 1 Then
        MsgBox "Add Sub Department", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If

    If chkCashPay.Value = 1 Then
      strBankCash = " AND Bonus_Entry.EmployeeCode NOT IN (SELECT DISTINCT Empcode FROM Emp_Account WHERE (AccNo IS NOT NULL AND AccNo <> '' AND AccNo <> '=N/A=') AND SUBSTRING(HeldUp,1,1) = 'N')"
    ElseIf chkBankPay.Value = 1 Then
      strBankCash = " AND Bonus_Entry.EmployeeCode IN (SELECT DISTINCT Empcode FROM Emp_Account WHERE (AccNo IS NOT NULL AND AccNo <> '' AND AccNo <> '=N/A=') AND SUBSTRING(HeldUp,1,1) = 'N')"
    Else
      strBankCash = ""
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    Set r = New ADODB.Recordset
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
        MainComm.Execute
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
        MainComm.Execute
    
            If OptAll.Value = True Then
                If chkDept.Value = 1 Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,Basic,FracPayD,ComName,Address,Month,Year,DeptName,stamp,WSTATUS)" _
                        & " SELECT Bonus_Entry.EmployeeCode,Bonus_Entry.Basic,Bonus_Entry.FracPayD,Company_Information.Name,Bonus_Entry.ReportHeader," _
                        & " Bonus_Entry.Month,Bonus_Entry.Year,Bonus_Entry.DeptName,Bonus_Entry.stamp,Bonus_Entry.WSTATUS FROM Company_Information INNER JOIN Bonus_Entry" _
                        & " ON Company_Information.ID = Bonus_Entry.ComID WHERE (((Bonus_Entry.Month)='" & cboMonthName.Text & "')" _
                        & " AND ((Bonus_Entry.Year)='" & PeriodYear & "') AND ((Bonus_Entry.HeldUp)=0) AND ((Bonus_Entry.ComID)=" & CompanyID & "))AND ((Bonus_Entry.WSTATUS)='" & FrameCategory.Tag & "')" & strBankCash & ";"
                Else
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,Basic,FracPayD,ComName,Address,Month,Year,DeptName,SubDeptName,stamp,WSTATUS)" _
                        & " SELECT Bonus_Entry.EmployeeCode,Bonus_Entry.Basic,Bonus_Entry.FracPayD,Company_Information.Name,Bonus_Entry.ReportHeader," _
                        & " Bonus_Entry.Month,Bonus_Entry.Year,Bonus_Entry.DeptName,Bonus_Entry.SubDeptName,Bonus_Entry.stamp,Bonus_Entry.WSTATUS FROM Company_Information INNER JOIN Bonus_Entry" _
                        & " ON Company_Information.ID = Bonus_Entry.ComID WHERE (((Bonus_Entry.Month)='" & cboMonthName.Text & "')" _
                        & " AND ((Bonus_Entry.Year)='" & PeriodYear & "') AND ((Bonus_Entry.HeldUp)=0) AND ((Bonus_Entry.ComID)=" & CompanyID & "))AND ((Bonus_Entry.WSTATUS)='" & FrameCategory.Tag & "')" & strBankCash & ";"
                End If
                MainComm.Execute
            ElseIf OptDept.Value = True Then
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,Basic,FracPayD,ComName,Address,Month,Year,DeptName,SubDeptName,stamp,WSTATUS)" _
                    & " SELECT Bonus_Entry.EmployeeCode,Bonus_Entry.Basic,Bonus_Entry.FracPayD,Company_Information.Name,Bonus_Entry.ReportHeader," _
                    & " Bonus_Entry.Month,Bonus_Entry.Year,Bonus_Entry.DeptName,Bonus_Entry.SubDeptName,Bonus_Entry.stamp,Bonus_Entry.WSTATUS FROM Company_Information INNER JOIN Bonus_Entry" _
                    & " ON Company_Information.ID = Bonus_Entry.ComID WHERE (((Bonus_Entry.Month)='" & cboMonthName.Text & "') AND ((Bonus_Entry.Year)='" & PeriodYear & "')" _
                    & " AND ((Bonus_Entry.DeptName)='" & cboDept.Text & "') AND ((Bonus_Entry.HeldUp)=0) AND ((Bonus_Entry.ComID)=" & CompanyID & "))AND ((Bonus_Entry.WSTATUS)='" & FrameCategory.Tag & "')" & strBankCash & ";"
                MainComm.Execute
            End If

            If optSubDept.Value = True And flexDetails.Rows = 1 Then
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,Basic,FracPayD,ComName,Address,Month,Year,DeptName,SubDeptName,stamp,WSTATUS)" _
                    & " SELECT Bonus_Entry.EmployeeCode,Bonus_Entry.Basic,Bonus_Entry.FracPayD,Company_Information.Name,Bonus_Entry.ReportHeader,Bonus_Entry.Month,Bonus_Entry.Year," _
                    & " Bonus_Entry.DeptName,Bonus_Entry.SubDeptName,Bonus_Entry.stamp,Bonus_Entry.WSTATUS FROM Company_Information INNER JOIN Bonus_Entry ON Company_Information.ID = Bonus_Entry.ComID" _
                    & " WHERE (((Bonus_Entry.Month)='" & cboMonthName.Text & "') AND ((Bonus_Entry.Year)='" & PeriodYear & "') AND ((Bonus_Entry.DeptName)='" & cboDept.Text & "')" _
                    & " AND ((Bonus_Entry.SubDeptName)='" & cboSubDept.Text & "') AND ((Bonus_Entry.HeldUp)=0) AND ((Bonus_Entry.ComID)=" & CompanyID & "))AND ((Bonus_Entry.WSTATUS)='" & FrameCategory.Tag & "')" & strBankCash & ";"
                MainComm.Execute
            ElseIf optSubDept.Value = True And flexDetails.Rows > 1 Then
                If chkRest.Value = 0 Then
                    With flexDetails
                        For intI = 1 To .Rows - 1
                            .row = intI
                            .col = 0:   strDept = .Text
                            .col = 1:   strSubDept = .Text
                            
                            If Len(strSubDept) = 0 Then
                                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,Basic,FracPayD,ComName,Address,Month,Year,DeptName,SubDeptName,stamp,WSTATUS)" _
                                    & " SELECT Bonus_Entry.EmployeeCode,Bonus_Entry.Basic,Bonus_Entry.FracPayD,Company_Information.Name,Bonus_Entry.ReportHeader," _
                                    & " Bonus_Entry.Month,Bonus_Entry.Year,Bonus_Entry.DeptName,Bonus_Entry.SubDeptName,Bonus_Entry.stamp,Bonus_Entry.WSTATUS FROM Company_Information INNER JOIN Bonus_Entry" _
                                    & " ON Company_Information.ID = Bonus_Entry.ComID WHERE (((Bonus_Entry.Month)='" & cboMonthName.Text & "') AND ((Bonus_Entry.Year)='" & PeriodYear & "')" _
                                    & " AND ((Bonus_Entry.DeptName)='" & strDept & "') AND ((Bonus_Entry.HeldUp)=0) AND ((Bonus_Entry.ComID)=" & CompanyID & ")) AND ((Bonus_Entry.WSTATUS)='" & FrameCategory.Tag & "')" & strBankCash & ";"
                            Else
                                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,Basic,FracPayD,ComName,Address,Month,Year,DeptName,SubDeptName,stamp,WSTATUS)" _
                                    & " SELECT Bonus_Entry.EmployeeCode,Bonus_Entry.Basic,Bonus_Entry.FracPayD,Company_Information.Name,Bonus_Entry.ReportHeader," _
                                    & " Bonus_Entry.Month,Bonus_Entry.Year,Bonus_Entry.DeptName,Bonus_Entry.SubDeptName ,Bonus_Entry.stamp,Bonus_Entry.WSTATUS FROM Company_Information INNER JOIN Bonus_Entry" _
                                    & " ON Company_Information.ID = Bonus_Entry.ComID WHERE (((Bonus_Entry.Month)='" & cboMonthName.Text & "')" _
                                    & " AND ((Bonus_Entry.Year)='" & PeriodYear & "') AND ((Bonus_Entry.DeptName)='" & strDept & "') AND ((Bonus_Entry.SubDeptName)='" & strSubDept & "')" _
                                    & " AND ((Bonus_Entry.HeldUp)=0) AND ((Bonus_Entry.ComID)=" & CompanyID & ")) AND ((Bonus_Entry.WSTATUS)='" & FrameCategory.Tag & "')" & strBankCash & ";"
                            End If
                            MainComm.Execute
                        Next intI
                    End With
                ElseIf chkRest.Value = 1 Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Salary_And_Wages(EmployeeCode,Basic,FracPayD,ComName,Address,Month,Year,DeptName,SubDeptName,stamp,WSTATUS)" _
                        & " SELECT Bonus_Entry.EmployeeCode,Bonus_Entry.Basic,Bonus_Entry.FracPayD,Company_Information.Name,Bonus_Entry.ReportHeader," _
                        & " Bonus_Entry.Month,Bonus_Entry.Year,Bonus_Entry.DeptName,Bonus_Entry.SubDeptName,Bonus_Entry.stamp,Bonus_Entry.WSTATUS FROM Company_Information INNER JOIN Bonus_Entry" _
                        & " ON Company_Information.ID = Bonus_Entry.ComID WHERE (((Bonus_Entry.Month)='" & cboMonthName.Text & "')" _
                        & " AND ((Bonus_Entry.Year)='" & PeriodYear & "') AND ((Bonus_Entry.HeldUp)=0) AND ((Bonus_Entry.ComID)=" & CompanyID & "))AND ((Bonus_Entry.WSTATUS)='" & FrameCategory.Tag & "')" & strBankCash & ";"
                    MainComm.Execute
                    
                    With flexDetails
                        For intI = 1 To .Rows - 1
                            .row = intI
                            .col = 0:        strDept = .Text
                            .col = 1:        strSubDept = .Text
            
                            If Len(strSubDept) = 0 Then
                                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE DeptName='" & strDept & "';"
                            Else
                                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages WHERE ((DeptName='" & strDept & "') AND (SubDeptName='" & strSubDept & "'));"
                            End If
                            MainComm.Execute
                        Next intI
                    End With
                End If
            End If

            StrRecord = "SELECT EmployeeCode,Basic,stamp FROM Temp_Salary_And_Wages;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = True And r.BOF = True Then
                MsgBox "Record Not Found", vbCritical, cnstMsgInfo
                MainConn.RollbackTrans
                
                Screen.MousePointer = vbDefault
                cboMonthName.SetFocus
            Exit Sub
            End If

            Do Until r.EOF
                NoteCountingBonus (r![BASIC] - r![Stamp]), V_OneT, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One
      
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET OneT=" & V_OneT & ",FiveH=" & V_FiveH & ",OneH=" & V_OneH & "," _
                    & " Fifty=" & V_Fifty & ",Twenty=" & V_Twenty & ",Ten=" & V_Ten & ",Five=" & V_Five & "," _
                    & " Two=" & V_Two & ",One=" & V_One & " WHERE EmployeeCode='" & r![EmployeeCode] & " ';"
                MainComm.Execute
            r.MoveNext
            Loop
            r.Close

            If chkDept.Value = 1 Then
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages SET SubDeptName='ALL SUB DEPT';"
                MainComm.Execute
            End If

            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary(Year,Month,TotalEmp,TotalAmount,FracPayD,DeptName,SubDeptName,OneT,FiveH,OneH,Fifty," _
                & " Twenty,Ten,Five,Two,One,ComName,Address) SELECT Year,Month,Count(EmployeeCode) AS TotalEmp,Sum(Basic) AS TotalAmount," _
                & " Sum(FracPayD) AS TotalFracPayD,DeptName,SubDeptName,Sum(OneT) AS TotalOneT,Sum(FiveH) AS TotalFiveH,Sum(OneH) AS TotalOneH,Sum(Fifty) AS TotalFifty," _
                & " Sum(Twenty) AS TotalTwenty,Sum(Ten) AS TotalTen,Sum(Five) AS TotalFive, Sum(Two) AS TotalTwo,Sum(One) AS TotalOne,ComName,Address" _
                & " FROM Temp_Salary_And_Wages GROUP BY Year,Month,DeptName,SubDeptName,ComName,Address;"
            MainComm.Execute
            
            ''MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET SubSubDept = '" & FrameCategory.Tag & "';"
            If optWorker.Value = True Then
              If chkCashPay.Value = 1 Then
                MainComm.CommandText = "UPDATE Temp_Summary SET SubSubDept = 'Worker Bonus (Only Cash) ';"
              ElseIf chkBankPay.Value = 1 Then
                MainComm.CommandText = "UPDATE Temp_Summary SET SubSubDept = 'Worker Bonus (Only Bank) ';"
              Else
                MainComm.CommandText = "UPDATE Temp_Summary SET SubSubDept = 'Worker Bonus (Cash & Bank) ';"
              End If
            Else
              If chkCashPay.Value = 1 Then
                MainComm.CommandText = "UPDATE Temp_Summary SET SubSubDept = 'Staff Bonus (Only Cash) ';"
              ElseIf chkBankPay.Value = 1 Then
                MainComm.CommandText = "UPDATE Temp_Summary SET SubSubDept = 'Staff Bonus (Only Bank) ';"
              Else
                MainComm.CommandText = "UPDATE Temp_Summary SET SubSubDept = 'Staff Bonus (Cash & Bank) ';"
              End If
            End If
            MainComm.Execute
            
            ''=== For Stamp ==''
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET EmpWithoutStamp = 0;"
            MainComm.Execute
    
''          MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET EmpWithoutStamp = B.NoStampEmp FROM Temp_Summary A INNER JOIN (SELECT Year,Month,DeptName,SubDeptName," _
''                & " COUNT(CASE WHEN Stamp = 0 THEN EmployeeCode END) AS NoStampEmp FROM Bonus_Entry WHERE Wstatus = '" & FrameCategory.Tag & "'" _
''                & " GROUP BY Year,Month,DeptName,SubDeptName HAVING Month = '" & cboMonthName.Text & "' AND Year = '" & PeriodYear & "') B ON A.Month = B.Month AND A.Year = B.Year AND A.DeptName = B.DeptName AND A.SubDeptName = B.SubDeptName;"
''          MainComm.Execute

            If OptDept.Value = True Then
              StrRecord = "SELECT DeptName FROM Temp_Summary;"
              r.Open StrRecord, MainConn, adOpenStatic
              If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                  MainComm.CommandText = "UPDATE Temp_Summary SET EmpWithoutStamp = (SELECT Count(EmployeeCode) AS EmpWithoutStamp From Bonus_Entry" _
                        & " WHERE [Month] ='" & cboMonthName.Text & "' AND [Year] ='" & PeriodYear & "' AND ComID =" & CompanyID & " And WSTATUS='" & FrameCategory.Tag & "' AND Stamp=0" _
                        & " AND DeptName = '" & r![DeptName] & "'" & strBankCash & ")" _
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
                  MainComm.CommandText = "UPDATE Temp_Summary SET EmpWithoutStamp = (SELECT Count(EmployeeCode) AS EmpWithoutStamp From Bonus_Entry" _
                        & " WHERE [Month] ='" & cboMonthName.Text & "' AND [Year] ='" & PeriodYear & "' AND ComID =" & CompanyID & " And WSTATUS='" & FrameCategory.Tag & "' AND Stamp = 0" _
                        & " AND DeptName = '" & r![DeptName] & "' And SubDeptName='" & r![SubDeptName] & "'" & strBankCash & ")" _
                        & " WHERE DeptName='" & r![DeptName] & "' AND SubDeptName='" & r![SubDeptName] & "';"
                  MainComm.Execute
                  r.MoveNext
                Loop
              End If
              r.Close
            End If
            
''            If OptDept.Value = True Then
''                StrRecord = "SELECT DeptName FROM Temp_Summary;"
''                r.Open StrRecord, MainConn, adOpenStatic
''                If r.EOF = False And r.BOF = False Then
''                    Do Until r.EOF
''                        ''MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET EmpWithoutStamp = (SELECT Count(Salary_And_Wages.NetPayTK) AS EmpWithoutStamp From Salary_And_Wages " _
''                        ''    & " WHERE (((Salary_And_Wages.Month) ='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year) ='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp) =0) AND ((Salary_And_Wages.ComID) =" & CompanyID & ") And ((Salary_And_Wages.WSTATUS ) ='" & FrameCategory.Tag & "') AND ((Salary_And_Wages.NETPAYTK) <=  1000) " _
''                        ''    & " AND ((Salary_And_Wages.DeptName) = '" & r![DeptName] & "'))) " _
''                        ''    & " WHERE DeptName='" & r![DeptName] & "';"
''                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET EmpWithoutStamp = (SELECT Count(Salary_And_Wages.NetPayTK) AS EmpWithoutStamp From Salary_And_Wages" _
''                            & " WHERE (((Salary_And_Wages.Month) ='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year) ='" & PeriodYear & "') AND (Salary_And_Wages.ComID) =" & CompanyID & ") And ((Salary_And_Wages.WSTATUS ) ='" & FrameCategory.Tag & "') AND ((Salary_And_Wages.Stamp) = 0)" _
''                            & " AND ((Salary_And_Wages.DeptName) = '" & r![DeptName] & "'))) " _
''                            & " WHERE DeptName='" & r![DeptName] & "';"
''                        MainComm.Execute
''                        r.MoveNext
''                    Loop
''                End If
''                r.Close
''            Else
''                StrRecord = "SELECT DeptName,SubDeptName FROM Temp_Summary;"
''                r.Open StrRecord, MainConn, adOpenStatic
''                If r.EOF = False And r.BOF = False Then
''                    Do Until r.EOF
''                        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET EmpWithoutStamp = (SELECT Count(Salary_And_Wages.NetPayTK) AS EmpWithoutStamp From Salary_And_Wages " _
''                            & " WHERE (((Salary_And_Wages.Month) ='" & cboMonthName.Text & "') AND ((Salary_And_Wages.Year) ='" & PeriodYear & "') AND ((Salary_And_Wages.HeldUp) =0) AND ((Salary_And_Wages.ComID) =" & CompanyID & ") And Salary_And_Wages.WSTATUS='" & FrameCategory.Tag & "'AND ((Salary_And_Wages.Stamp) = 0)" _
''                            & " AND ((Salary_And_Wages.DeptName) = '" & r![DeptName] & "') And ((Salary_And_Wages.SubDeptName)='" & r![SubDeptName] & "'))) " _
''                            & " WHERE DeptName='" & r![DeptName] & "'AND SubDeptName='" & r![SubDeptName] & "';"
''                        MainComm.Execute
''                        r.MoveNext
''                    Loop
''                End If
''                r.Close
''            End If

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
    If chkDept.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "\bonus summary dept.rpt")
'        CrystalReport1.ReportFileName = ReportPath + "bonus summary dept.rpt"
    Else
    Set Report = Appl.OpenReport(ReportPath & "\bonus summary.rpt")
'        CrystalReport1.ReportFileName = ReportPath + "bonus summary.rpt"
    End If

    Report.DiscardSavedData
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1


''    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
''    MainComm.Execute
''
''    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
''    MainComm.Execute

    Screen.MousePointer = vbDefault
    Set r = Nothing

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
    MDIfrmMain.lblCaption.Caption = "Report - Bonus Summary"
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"

    Call DeptName(cboDept)
    Call prcMonthName(cboMonthName)
    cboMonthName.Text = UCase(Format(Date, "MMMM"))
  
    With flexDetails
        .ColAlignment(0) = flexAlignLeftCenter
        .ColAlignment(1) = flexAlignLeftCenter
        
        .ColWidth(0) = 2500
        .ColWidth(1) = 2500
    
        .row = 0
        .col = 0:    .Text = "Department"
        .col = 1:    .Text = "Sub Department"
    End With
  
'    Call prcConReport(CrystalReport1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptBonusSummary = Nothing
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
