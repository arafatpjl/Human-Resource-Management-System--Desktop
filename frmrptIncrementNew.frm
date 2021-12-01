VERSION 5.00
Begin VB.Form frmrptIncrementNew 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6435
   ClientLeft      =   3549
   ClientTop       =   2561
   ClientWidth     =   5356
   ControlBox      =   0   'False
   Icon            =   "frmrptIncrementNew.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6435
   ScaleWidth      =   5356
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox optEmp 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   6.79
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   260
      Left            =   312
      TabIndex        =   33
      Top             =   3224
      Width           =   208
   End
   Begin VB.ComboBox cboEmpCode 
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
      TabIndex        =   29
      Top             =   3240
      Width           =   1275
   End
   Begin VB.ComboBox cboEmpCodeTo 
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
      Left            =   3840
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   28
      Top             =   3240
      Width           =   1275
   End
   Begin VB.Frame Frame1 
      Height          =   1079
      Left            =   312
      TabIndex        =   9
      Tag             =   "General"
      Top             =   4440
      Width           =   4732
      Begin VB.TextBox txtEmpCode 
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
         Height          =   273
         Left            =   2444
         MaxLength       =   15
         TabIndex        =   8
         Top             =   702
         Width           =   1989
      End
      Begin VB.CheckBox chkSummary 
         Caption         =   "Summary"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   273
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   754
         Width           =   1605
      End
      Begin VB.CheckBox chkProposed 
         Caption         =   "Proposed"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   270
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   182
         Width           =   1395
      End
      Begin VB.CheckBox chkIndDetails 
         Caption         =   "Individual Details"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   2405
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   182
         Width           =   2041
      End
      Begin VB.CheckBox chkIncrDate 
         Caption         =   "Incr. Date Wise"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   195
         Left            =   270
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   468
         Width           =   1845
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Emp. Code"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   247
         Left            =   2444
         TabIndex        =   31
         Top             =   468
         Width           =   1313
      End
   End
   Begin VB.Frame FrameCategory 
      Caption         =   "  Employee Category  "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   300
      TabIndex        =   24
      Tag             =   "W"
      Top             =   1000
      Width           =   4815
      Begin VB.OptionButton optJRMgt 
         Caption         =   "JR. Mgt"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   3300
         TabIndex        =   2
         Top             =   270
         Width           =   1155
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2010
         TabIndex        =   1
         Top             =   270
         Width           =   1005
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Worker"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   480
         TabIndex        =   0
         Top             =   270
         Value           =   -1  'True
         Width           =   1155
      End
   End
   Begin VB.TextBox txtFromDate 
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
      Height          =   345
      Left            =   2130
      TabIndex        =   6
      Top             =   3630
      Width           =   2895
   End
   Begin VB.TextBox txtToDate 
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
      Height          =   345
      Left            =   2130
      TabIndex        =   7
      Top             =   4080
      Width           =   2895
   End
   Begin VB.TextBox txtIncrementDate 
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
      Height          =   345
      Left            =   2130
      TabIndex        =   3
      Top             =   1950
      Width           =   2895
   End
   Begin VB.CommandButton cmdRefresh 
      BackColor       =   &H00C0C000&
      Caption         =   "&Refresh"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   2314
      TabIndex        =   16
      Top             =   5876
      Width           =   1245
   End
   Begin VB.ComboBox cmbSubDepartment 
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
      Left            =   2130
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2850
      Width           =   2925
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
      Height          =   420
      Left            =   3770
      TabIndex        =   14
      Top             =   5876
      Width           =   1245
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
      Height          =   420
      Left            =   325
      TabIndex        =   15
      Top             =   5876
      Width           =   1275
   End
   Begin VB.ComboBox cmbDepartment 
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
      Left            =   2130
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2400
      Width           =   2925
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Emp. Code Form  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   260
      Left            =   300
      TabIndex        =   32
      Top             =   3240
      Width           =   1755
   End
   Begin VB.Label lblEmpTo 
      Alignment       =   2  'Center
      Caption         =   "To"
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
      Left            =   3480
      TabIndex        =   30
      Top             =   3240
      Width           =   315
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Height          =   845
      Left            =   0
      TabIndex        =   27
      Top             =   5642
      Width           =   5447
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Increment Report (New)"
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
      Left            =   225
      TabIndex        =   26
      Top             =   240
      Width           =   3555
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   25
      Top             =   0
      Width           =   5447
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Joining Date From  :"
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
      Left            =   300
      TabIndex        =   23
      Top             =   3630
      Width           =   1755
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Joining Date To  :"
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
      Left            =   300
      TabIndex        =   22
      Top             =   4080
      Width           =   1755
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Increment Date  :"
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
      Left            =   300
      TabIndex        =   21
      Top             =   1950
      Width           =   1755
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   0
      TabIndex        =   20
      Top             =   1800
      Width           =   5745
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   39
      Left            =   0
      TabIndex        =   19
      Top             =   5525
      Width           =   5629
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Sub Department  :"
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
      Left            =   300
      TabIndex        =   18
      Top             =   2850
      Width           =   1755
   End
   Begin VB.Label lblDept 
      Alignment       =   1  'Right Justify
      Caption         =   "Department  :"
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
      Left            =   300
      TabIndex        =   17
      Top             =   2400
      Width           =   1755
   End
End
Attribute VB_Name = "frmrptIncrementNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cboEmpCode_Click()
   cboEmpCodeTo.Text = cboEmpCode.Text
End Sub

Private Sub chkIncrDate_Click()
    Frame1.Tag = "GENERAL"
    
    If chkIncrDate.Value = 1 Then
        chkSummary.Value = 0
        chkProposed.Value = 0
        chkIndDetails.Value = 0
        
        Frame1.Tag = "INCRDATE"
    End If
End Sub

Private Sub chkIncrDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkIndDetails_Click()
    Frame1.Tag = "GENERAL"
    
    If chkIndDetails.Value = 1 Then
        chkIncrDate.Value = 0
        chkProposed.Value = 0
        chkSummary.Value = 0
        Frame1.Tag = "INDDETAIL"
    End If
End Sub

Private Sub chkIndDetails_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkProposed_Click()
    Frame1.Tag = "GENERAL"
    
    If chkProposed.Value = 1 Then
        chkSummary.Value = 0
        chkIncrDate.Value = 0
        chkIndDetails.Value = 0
        
        Frame1.Tag = "PROPOSED"
    End If
End Sub

Private Sub chkProposed_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkSummary_Click()
    Frame1.Tag = "GENERAL"
    
    If chkSummary.Value = 1 Then
        chkIncrDate.Value = 0
        chkProposed.Value = 0
        chkIndDetails.Value = 0
        
        Frame1.Tag = "SUMMARY"
    End If
End Sub

Private Sub chkSummary_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbDepartment_Click()
    If Len(cmbDepartment.Text) = 0 Then Exit Sub
    Call SubDeptName(cmbSubDepartment, cmbDepartment)
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbSubDepartment_Click()
  If Len(cmbSubDepartment) = 0 Then Exit Sub
  cboEmpCode.Clear
  cboEmpCodeTo.Clear
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((Employee_Information.Department)='" & cmbDepartment.Text & "') AND ((Employee_Information.Section)='" & cmbSubDepartment.Text & "') AND Employee_Information.MLEFT=0 AND ((Employee_Information.WSTATUS)='" & FrameCategory.Tag & "') AND ((Employee_Information.ComID)=" & CompanyID & ");"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      cboEmpCode.AddItem r![EmployeeCode]
      cboEmpCodeTo.AddItem r![EmployeeCode]
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()

Set Rs_rpt = New ADODB.Recordset
    If Len(txtIncrementDate.Text) = 0 Then
        MsgBox "Enter increment date ", vbInformation, App.Title
        txtIncrementDate.SetFocus
    Exit Sub
    End If
    
    If Frame1.Tag = "INDDETAILS" Then
        If Len(cmbDepartment.Text) = 0 Then
            MsgBox "Enter Department. ", vbInformation, App.Title
            cmbDepartment.SetFocus
        Exit Sub
        End If
        If Len(cmbSubDepartment.Text) = 0 Then
            MsgBox "Enter Sub Department.", vbInformation, App.Title
            cmbDepartment.SetFocus
        Exit Sub
        End If
    ElseIf Frame1.Tag = "GENERAL" Or Frame1.Tag = "PROPOSED" Or Frame1.Tag = "SUMMARY" Then
        If Len(txtFromDate.Text) = 0 Then
            MsgBox "Enter From Joining Date. ", vbInformation, App.Title
            txtFromDate.SetFocus
        Exit Sub
        End If
        If Len(txtToDate.Text) = 0 Then
            MsgBox "Enter To Joining Date.", vbInformation, App.Title
            txtToDate.SetFocus
        Exit Sub
        End If
    End If

    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    If chkIndDetails.Value = 0 Then
        
        If chkIncrDate.Value = 1 Then
        
        Mysql = "Exec prcAlterViewIncrementNew_list " & CompanyID & ", '" & txtIncrementDate.Text & "', '" & cmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtFromDate.Text & "', '" & txtToDate.Text & "', " & chkProposed.Value & ", " & chkIncrDate & ", '" & FrameCategory.Tag & "'"
         
         Else
         Mysql = "Exec prcAlterViewIncrementNew " & CompanyID & ", '" & txtIncrementDate.Text & "', '" & cmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtFromDate.Text & "', '" & txtToDate.Text & "', " & chkProposed.Value & ", " & chkIncrDate & ", '" & FrameCategory.Tag & "'"
        
         End If
        
        MainComm.CommandText = Mysql
        MainComm.Execute
    End If
    
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
   
   
'    With CrystalReport1

If optEmp.Value = 1 Or Len(txtEmpCode) > 0 Then
   Set Report = Appl.OpenReport(ReportPath & "rptIncrementInfoDetails.rpt")

Else
        If chkIndDetails.Value = 0 Then
            If chkSummary.Value = 0 Then
                If chkProposed.Value = 0 Then
                    If chkIncrDate.Value = 0 Then
                    Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew.rpt")
'                        .ReportFileName = ReportPath + "rptIncrementNew.rpt"
'                        .PrintFileName = ReportPath + "rptIncrementNew.rpt"
                    Else
'                        .ReportFileName = ReportPath + "rptIncrementNew_IncrDT.rpt"
'                        .PrintFileName = ReportPath + "rptIncrementNew_IncrDT.rpt"
'
Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew_IncrDT_List.rpt")
                    
'                        .ReportFileName = ReportPath + "rptIncrementNew_IncrDT_List.rpt"
'                        .PrintFileName = ReportPath + "rptIncrementNew_IncrDT_List.rpt"
                    
                    End If
                Else
                
                Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew_Proposed.rpt")
'                    .ReportFileName = ReportPath + "rptIncrementNew_Proposed.rpt"
'                    .PrintFileName = ReportPath + "rptIncrementNew_Proposed.rpt"
                End If
    
            Else
                If chkProposed.Value = 0 Then
                Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew_Summary.rpt")
'                    .ReportFileName = ReportPath + "rptIncrementNew_Summary.rpt"
'                    .PrintFileName = ReportPath + "rptIncrementNew_Summary.rpt"
                Else
                Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew_Proposed_Summary.rpt")
'                    .ReportFileName = ReportPath + "rptIncrementNew_Proposed_Summary.rpt"
'                    .PrintFileName = ReportPath + "rptIncrementNew_Proposed_Summary.rpt"
                End If
            End If
'            .WindowTitle = "Increment Information"
        Else
        Set Report = Appl.OpenReport(ReportPath & "rptIncrementInfoDetails.rpt")
'            .ReportFileName = ReportPath + "rptIncrementInfoDetails.rpt"
'            .PrintFileName = ReportPath + "rptIncrementInfoDetails.rpt"
'
'            .WindowTitle = "Particulars Increment Information"
        End If
        End If
        
        
 If optEmp.Value = 1 Then
       Mysql = "Select * From viewIncrementDetails Where (Department='" & cmbDepartment.Text & "') AND (Section='" & cmbSubDepartment.Text & "') AND (EmployeeCode In (Select EmployeeCode From ViewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') AND (EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboEmpCodeTo.Text & "')))) ORDER BY EmployeeCode, IncrDate"
                Rs_rpt.Open Mysql, MainConn, 3, 3
        
 ElseIf Len(txtEmpCode) > 0 Then
   Mysql = "Select * From viewIncrementDetails Where EmployeeCode = '" & txtEmpCode.Text & "' ORDER BY EmployeeCode, IncrDate"
   Rs_rpt.Open Mysql, MainConn, 3, 3
 
 Else
 
        If chkIndDetails.Value = 0 Then
            If chkSummary.Value = 0 Then
                
                If chkIncrDate.Value = 1 Then
''                MainComm.CommandText = "DELETE FROM  Temp_IncrementNew_LIST_2"
''            MainComm.Execute --off

                Mysql = "Select * From ViewIncrementNew_LIST Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section, EmployeeCode"
                Rs_rpt.Open Mysql, MainConn, 3, 3
''                MainComm.CommandText = "INSERT INTO  Temp_IncrementNew_LIST_2 " & Mysql & ""
''            MainComm.Execute --off
                Else
''                MainComm.CommandText = "DELETE FROM  Temp_IncrementNew_2"
''            MainComm.Execute --off
                Mysql = "Select * From ViewIncrementNew Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section, EmployeeCode"
                Rs_rpt.Open Mysql, MainConn, 3, 3
''                MainComm.CommandText = "INSERT INTO  Temp_IncrementNew_2 " & Mysql & ""
''            MainComm.Execute --off
                End If
                       
            Else
''            MainComm.CommandText = "DELETE FROM  Temp_IncrementNew_2"
''            MainComm.Execute --off
                '.SQLQuery = "Select * From incrementsummary Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section"
                 Mysql = "Select * From ViewIncrementNew Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section"
                 Rs_rpt.Open Mysql, MainConn, 3, 3
''            MainComm.CommandText = "INSERT INTO  Temp_IncrementNew_2 " & Mysql & ""
''            MainComm.Execute --off
               
            End If
        Else
            If Len(cmbDepartment.Text) <> 0 And Len(cmbSubDepartment.Text) <> 0 Then
''            MainComm.CommandText = "DELETE FROM  Temp_IncrementDetails_2"
''            MainComm.Execute --off
                Mysql = "Select * From viewIncrementDetails Where (EmployeeCode In (Select EmployeeCode From ViewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (Department = '" & cmbDepartment.Text & "') and (Section = '" & cmbSubDepartment.Text & "') and (IncrDate = '" & txtIncrementDate.Text & "')))) ORDER BY EmployeeCode, IncrDate"
                Rs_rpt.Open Mysql, MainConn, 3, 3
''                 MainComm.CommandText = "INSERT INTO  Temp_IncrementDetails_2 " & Mysql & ""
''            MainComm.Execute
            ElseIf Len(cmbDepartment.Text) <> 0 And Len(cmbSubDepartment.Text) = 0 Then
''            MainComm.CommandText = "DELETE FROM  Temp_IncrementDetails_2"
''            MainComm.Execute --off
                Mysql = "Select * From viewIncrementDetails Where (EmployeeCode In (Select EmployeeCode From ViewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (Department = '" & cmbDepartment.Text & "') and (IncrDate = '" & txtIncrementDate.Text & "')))) ORDER BY EmployeeCode, IncrDate"
                Rs_rpt.Open Mysql, MainConn, 3, 3
''            MainComm.CommandText = "INSERT INTO  Temp_IncrementDetails_2 " & Mysql & ""
''            MainComm.Execute --off
                '.SQLQuery = "Select * From viewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (Department = '" & cmbDepartment.Text & "')) ORDER BY EmployeeCode, IncrDate"
            Else
''            MainComm.CommandText = "DELETE FROM  Temp_IncrementDetails_2"
''            MainComm.Execute --off
                Mysql = "Select * From viewIncrementDetails Where (EmployeeCode In (Select EmployeeCode From ViewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (IncrDate = '" & txtIncrementDate.Text & "')))) ORDER BY EmployeeCode, IncrDate"
                Rs_rpt.Open Mysql, MainConn, 3, 3
''            MainComm.CommandText = "INSERT INTO  Temp_IncrementDetails_2 " & Mysql & ""
''            MainComm.Execute --off
                '.SQLQuery = "Select * From viewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "')) ORDER BY EmployeeCode, IncrDate"
            End If
        End If
   End If
'        Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'        .Destination = crptToWindow
'        .PrintReport
'    End With


''    If Frame1.Tag = "INDDETAIL" Then
''      If Len(txtEmpCode) = 0 And Len(txtIncrementDate) = 0 Then
''        MsgBox "Enter Employee Code", vbInformation, App.Title
''        txtEmpCode.SetFocus
''        Exit Sub
''
''      ElseIf Len(txtIncrementDate) > 0 Then
''        If Len(cmbDepartment) = 0 Then
''          MsgBox "Select Department", vbInformation, App.Title
''          cmbDepartment.SetFocus
''          Exit Sub
''        End If
''        If Len(cmbSubDepartment) = 0 Then
''          MsgBox "Select Sub Department", vbInformation, App.Title
''          cmbSubDepartment.SetFocus
''          Exit Sub
''        End If
''      End If
''
''    Else
''      If Len(txtIncrementDate.Text) = 0 Then
''        MsgBox "Enter increment date ", vbInformation, App.Title
''        txtIncrementDate.SetFocus
''        Exit Sub
''      End If
''
''      If Frame1.Tag = "GENERAL" Or Frame1.Tag = "PROPOSED" Or Frame1.Tag = "SUMMARY" Then
''        If Len(txtFromDate.Text) = 0 Then
''          MsgBox "Enter From Joining Date. ", vbInformation, App.Title
''          txtFromDate.SetFocus
''          Exit Sub
''        End If
''        If Len(txtToDate.Text) = 0 Then
''          MsgBox "Enter To Joining Date.", vbInformation, App.Title
''          txtToDate.SetFocus
''          Exit Sub
''        End If
''      End If
''    End If
''
''    Screen.MousePointer = vbHourglass
''
''    Set Rs_rpt = New ADODB.Recordset
''
''    Set MainComm = New ADODB.Command
''    MainComm.ActiveConnection = MainConn
''    MainComm.CommandTimeout = 500
''
''    If chkIndDetails.Value = 0 Then
''
''        If chkIncrDate.Value = 1 Then
''
''        Mysql = "Exec prcAlterViewIncrementNew_list " & CompanyID & ", '" & txtIncrementDate.Text & "', '" & cmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtFromDate.Text & "', '" & txtToDate.Text & "', " & chkProposed.Value & ", " & chkIncrDate & ", '" & FrameCategory.Tag & "'"
''
''         Else
''         Mysql = "Exec prcAlterViewIncrementNew " & CompanyID & ", '" & txtIncrementDate.Text & "', '" & cmbDepartment.Text & "', '" & cmbSubDepartment.Text & "', '" & txtFromDate.Text & "', '" & txtToDate.Text & "', " & chkProposed.Value & ", " & chkIncrDate & ", '" & FrameCategory.Tag & "'"
''
''         End If
''
''        MainComm.CommandText = Mysql
''        MainComm.Execute
''    End If
''
'''-----Dim Appl As New CRAXDRT.Application
''    '-----Dim Report As New CRAXDRT.Report
''
''
'''    With CrystalReport1
''
''If chkIndDetails.Value = 1 Then
''   Set Report = Appl.OpenReport(ReportPath & "rptIncrementInfoDetails.rpt")
''
''Else
''        If chkIndDetails.Value = 0 Then
''            If chkSummary.Value = 0 Then
''                If chkProposed.Value = 0 Then
''                    If chkIncrDate.Value = 0 Then
''                    Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew.rpt")
'''                        .ReportFileName = ReportPath + "rptIncrementNew.rpt"
'''                        .PrintFileName = ReportPath + "rptIncrementNew.rpt"
''                    Else
'''                        .ReportFileName = ReportPath + "rptIncrementNew_IncrDT.rpt"
'''                        .PrintFileName = ReportPath + "rptIncrementNew_IncrDT.rpt"
'''
''                    Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew_IncrDT_List.rpt")
''
'''                        .ReportFileName = ReportPath + "rptIncrementNew_IncrDT_List.rpt"
'''                        .PrintFileName = ReportPath + "rptIncrementNew_IncrDT_List.rpt"
''
''                    End If
''                Else
''
''                Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew_Proposed.rpt")
'''                    .ReportFileName = ReportPath + "rptIncrementNew_Proposed.rpt"
'''                    .PrintFileName = ReportPath + "rptIncrementNew_Proposed.rpt"
''                End If
''
''            Else
''                If chkProposed.Value = 0 Then
''                Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew_Summary.rpt")
'''                    .ReportFileName = ReportPath + "rptIncrementNew_Summary.rpt"
'''                    .PrintFileName = ReportPath + "rptIncrementNew_Summary.rpt"
''                Else
''                Set Report = Appl.OpenReport(ReportPath & "rptIncrementNew_Proposed_Summary.rpt")
'''                    .ReportFileName = ReportPath + "rptIncrementNew_Proposed_Summary.rpt"
'''                    .PrintFileName = ReportPath + "rptIncrementNew_Proposed_Summary.rpt"
''                End If
''            End If
'''            .WindowTitle = "Increment Information"
''        Else
''        Set Report = Appl.OpenReport(ReportPath & "rptIncrementInfoDetails.rpt")
'''            .ReportFileName = ReportPath + "rptIncrementInfoDetails.rpt"
'''            .PrintFileName = ReportPath + "rptIncrementInfoDetails.rpt"
'''
'''            .WindowTitle = "Particulars Increment Information"
''        End If
''        End If
''
''
'' ''If chkIndDetails.Value = 1 Then
'' If optEmp.Value = 1 Then
''''    Mysql = "SELECT A.CompanyName,A.CompanyAddress,A.BasicRate,A.HRRate,A.EmployeeCode,A.EmployeeName,A.JoiningDate,A.Department,A.Section,A.Designation," _
''''          & " A.OpenRate,A.CurrRate,A.WStatus,A.IncrDate,A.IncrRate,B.RatePay+IncrRate AS CurrGross,A.IncrMonth,A.IncrYear FROM viewIncrementDetails A" _
''''          & " LEFT JOIN Salary_And_Wages B ON A.EmployeeCode = B.EmpCode AND A.ComID = B.ComID AND A.IncrMonthP = B.[Month] AND A.IncrYearP = B.[Year]" _
''''          & " WHERE A.WStatus = '" & FrameCategory.Tag & "'"
''''
''''    If Len(txtEmpCode) > 0 Then
''''      Mysql = Mysql & " AND A.EmployeeCode = '" & txtEmpCode.Text & "'"
''''    Else
''''
''''      If Len(cmbDepartment) > 0 Then Mysql = Mysql & " AND A.Department = '" & cmbDepartment.Text & "'"
''''
''''      If Len(cmbSubDepartment) > 0 Then Mysql = Mysql & " AND A.Section = '" & cmbSubDepartment.Text & "'"
''''
''''      If Len(txtIncrementDate) > 0 Then
''''        Mysql = Mysql & " AND A.EmployeeCode IN (SELECT DISTINCT EmployeeCode FROM ViewIncrementDetails WHERE Comid = " & CompanyID & " AND WStatus = '" & FrameCategory.Tag & "' AND IncrDate = '" & txtIncrementDate.Text & "')"
''''
''''      ElseIf Len(cboEmpCode) > 0 And Len(cboEmpCodeTo) > 0 Then
''''        Mysql = Mysql & " AND A.EmployeeCode IN (SELECT DISTINCT EmployeeCode FROM ViewIncrementDetails WHERE Comid = " & CompanyID & " AND WStatus = '" & FrameCategory.Tag & "' AND EmployeeCode BETWEEN '" & cboEmpCode.Text & "' AND '" & cboEmpCodeTo.Text & "')"
''''      End If
''''
''''    End If
''''    Mysql = Mysql & " ORDER BY A.EmployeeCode,A.IncrDate;"
''''
''''    Rs_rpt.Open Mysql, MainConn, 3, 3
''
'' Else
''
''        If chkIndDetails.Value = 0 Then
''            If chkSummary.Value = 0 Then
''
''                If chkIncrDate.Value = 1 Then
''''                MainComm.CommandText = "DELETE FROM  Temp_IncrementNew_LIST_2"
''''            MainComm.Execute --off
''
''                Mysql = "Select * From ViewIncrementNew_LIST Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section, EmployeeCode"
''                Rs_rpt.Open Mysql, MainConn, 3, 3
''''                MainComm.CommandText = "INSERT INTO  Temp_IncrementNew_LIST_2 " & Mysql & ""
''''            MainComm.Execute --off
''                Else
''''                MainComm.CommandText = "DELETE FROM  Temp_IncrementNew_2"
''''            MainComm.Execute --off
''                Mysql = "Select * From ViewIncrementNew Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section, EmployeeCode"
''                Rs_rpt.Open Mysql, MainConn, 3, 3
''''                MainComm.CommandText = "INSERT INTO  Temp_IncrementNew_2 " & Mysql & ""
''''            MainComm.Execute --off
''                End If
''
''            Else
''''            MainComm.CommandText = "DELETE FROM  Temp_IncrementNew_2"
''''            MainComm.Execute --off
''                '.SQLQuery = "Select * From incrementsummary Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section"
''                 Mysql = "Select * From ViewIncrementNew Where WStatus = '" & FrameCategory.Tag & "'  ORDER BY Department, Section"
''                 Rs_rpt.Open Mysql, MainConn, 3, 3
''''            MainComm.CommandText = "INSERT INTO  Temp_IncrementNew_2 " & Mysql & ""
''''            MainComm.Execute --off
''
''            End If
''        Else
''            If Len(cmbDepartment.Text) <> 0 And Len(cmbSubDepartment.Text) <> 0 Then
''''            MainComm.CommandText = "DELETE FROM  Temp_IncrementDetails_2"
''''            MainComm.Execute --off
''                Mysql = "Select * From viewIncrementDetails Where (EmployeeCode In (Select EmployeeCode From ViewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (Department = '" & cmbDepartment.Text & "') and (Section = '" & cmbSubDepartment.Text & "') and (IncrDate = '" & txtIncrementDate.Text & "')))) ORDER BY EmployeeCode, IncrDate"
''                Rs_rpt.Open Mysql, MainConn, 3, 3
''''                 MainComm.CommandText = "INSERT INTO  Temp_IncrementDetails_2 " & Mysql & ""
''''            MainComm.Execute
''            ElseIf Len(cmbDepartment.Text) <> 0 And Len(cmbSubDepartment.Text) = 0 Then
''''            MainComm.CommandText = "DELETE FROM  Temp_IncrementDetails_2"
''''            MainComm.Execute --off
''                Mysql = "Select * From viewIncrementDetails Where (EmployeeCode In (Select EmployeeCode From ViewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (Department = '" & cmbDepartment.Text & "') and (IncrDate = '" & txtIncrementDate.Text & "')))) ORDER BY EmployeeCode, IncrDate"
''                Rs_rpt.Open Mysql, MainConn, 3, 3
''''            MainComm.CommandText = "INSERT INTO  Temp_IncrementDetails_2 " & Mysql & ""
''''            MainComm.Execute --off
''                '.SQLQuery = "Select * From viewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (Department = '" & cmbDepartment.Text & "')) ORDER BY EmployeeCode, IncrDate"
''            Else
''''            MainComm.CommandText = "DELETE FROM  Temp_IncrementDetails_2"
''''            MainComm.Execute --off
''                Mysql = "Select * From viewIncrementDetails Where (EmployeeCode In (Select EmployeeCode From ViewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "') and (IncrDate = '" & txtIncrementDate.Text & "')))) ORDER BY EmployeeCode, IncrDate"
''                Rs_rpt.Open Mysql, MainConn, 3, 3
''''            MainComm.CommandText = "INSERT INTO  Temp_IncrementDetails_2 " & Mysql & ""
''''            MainComm.Execute --off
''                '.SQLQuery = "Select * From viewIncrementDetails Where ((Comid = " & CompanyID & ") and (WStatus = '" & FrameCategory.Tag & "')) ORDER BY EmployeeCode, IncrDate"
''            End If
''        End If
''   End If
''
''Screen.MousePointer = vbDefault
''
'''        Report.DiscardSavedData
'''    frmMainReport.CRVIEWER.Refresh
''Report.Database.SetDataSource Rs_rpt
''    frmMainReport.CRVIEWER.ReportSource = Report
''    frmMainReport.CRVIEWER.ViewReport
''    frmMainReport.Show 1
'''        .Destination = crptToWindow
'''        .PrintReport
'''    End With
End Sub

Private Sub cmdRefresh_Click()
    cmbDepartment.ListIndex = -1
    'cmbSubDepartment.ListIndex = -1
    cmbSubDepartment.Clear
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Increment Information [New]"
    
    optJRMgt.Enabled = boJRMgt
    Call DeptName(cmbDepartment)
    ' ' Call prcConReport(CrystalReport1)
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJRMgt.Enabled = True
    Else
    optJRMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmrptIncrementNew = Nothing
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

Private Sub txtEmpCode_GotFocus()
  Call fncGotFocus(txtEmpCode)
End Sub

Private Sub txtEmpCode_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub

Private Sub txtEmpCode_LostFocus()
  txtEmpCode.Text = UCase(Trim(txtEmpCode.Text))
End Sub

Private Sub txtFromDate_GotFocus()
    Call fncGotFocus(txtFromDate)
End Sub

Private Sub txtIncrementDate_GotFocus()
    Call fncGotFocus(txtIncrementDate)
End Sub

Private Sub txtIncrementDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtIncrementDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtIncrementDate_LostFocus()
    Call FormatDate(txtIncrementDate)
End Sub

Private Sub txtFromDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFromDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtFromDate_LostFocus()
    Call FormatDate(txtFromDate)
End Sub

Private Sub txtToDate_GotFocus()
    Call fncGotFocus(txtToDate)
End Sub

Private Sub txtToDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtToDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtToDate_LostFocus()
    Call FormatDate(txtToDate)
End Sub


