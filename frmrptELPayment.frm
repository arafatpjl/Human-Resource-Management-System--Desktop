VERSION 5.00
Begin VB.Form frmrptELPayment 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5304
   ClientLeft      =   39
   ClientTop       =   -65
   ClientWidth     =   6214
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5304
   ScaleWidth      =   6214
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboBankName 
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
      Left            =   3060
      Sorted          =   -1  'True
      TabIndex        =   24
      Top             =   1651
      Width           =   2925
   End
   Begin VB.CheckBox chkAcknow 
      Caption         =   "Acknowledgement"
      Enabled         =   0   'False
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
      Left            =   572
      TabIndex        =   20
      Top             =   4706
      Width           =   1872
   End
   Begin VB.CheckBox Check1 
      Caption         =   "All Sub-Dept. in one pack."
      Enabled         =   0   'False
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
      Height          =   247
      Left            =   3055
      TabIndex        =   13
      Top             =   3926
      Width           =   2457
   End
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
      ForeColor       =   &H00000000&
      Height          =   260
      Left            =   5010
      TabIndex        =   12
      Top             =   3445
      Width           =   962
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
      ForeColor       =   &H00000000&
      Height          =   260
      Left            =   4108
      TabIndex        =   11
      Top             =   3445
      Width           =   780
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
      ForeColor       =   &H00000000&
      Height          =   260
      Left            =   3055
      TabIndex        =   10
      Top             =   3445
      Value           =   -1  'True
      Width           =   923
   End
   Begin VB.Frame Frame1 
      Caption         =   "Report Criteria "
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
      Height          =   3497
      Left            =   169
      TabIndex        =   19
      Tag             =   "W"
      Top             =   780
      Width           =   2639
      Begin VB.OptionButton ChkBankStatement 
         Caption         =   "Bank Statement"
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
         Left            =   150
         TabIndex        =   27
         Top             =   3068
         Width           =   1695
      End
      Begin VB.OptionButton ChkBankForwarding 
         Caption         =   "Bank Forwarding"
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
         Height          =   195
         Left            =   150
         TabIndex        =   26
         Top             =   2782
         Width           =   1781
      End
      Begin VB.OptionButton optPayPack 
         Caption         =   "Acknow. Of Pay Packets"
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
         Left            =   150
         TabIndex        =   6
         Top             =   2353
         Width           =   2385
      End
      Begin VB.OptionButton optPaid 
         Caption         =   "Paid "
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
         Left            =   150
         TabIndex        =   3
         Top             =   1248
         Width           =   2275
      End
      Begin VB.OptionButton optUnpaid 
         Caption         =   "Unpaid"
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
         Left            =   150
         TabIndex        =   4
         Top             =   1612
         Width           =   1989
      End
      Begin VB.OptionButton optPaidUnpaidSummary 
         Caption         =   "Paid/Unpaid Summary "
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
         Left            =   150
         TabIndex        =   5
         Top             =   1976
         Width           =   2385
      End
      Begin VB.OptionButton optSummary 
         Caption         =   "E/L Summary"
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
         Left            =   150
         TabIndex        =   2
         Top             =   910
         Width           =   2249
      End
      Begin VB.OptionButton optPaySlip 
         Caption         =   "Pay Slip"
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
         Left            =   150
         TabIndex        =   1
         Top             =   572
         Width           =   2385
      End
      Begin VB.OptionButton optSheet 
         Caption         =   "Sheet"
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
         Left            =   150
         TabIndex        =   0
         Top             =   260
         Value           =   -1  'True
         Width           =   2385
      End
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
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
      Left            =   4641
      TabIndex        =   15
      Top             =   4732
      Width           =   1287
   End
   Begin VB.CommandButton cmdShowReport 
      Caption         =   "&Show Report"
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
      Left            =   3030
      TabIndex        =   14
      Top             =   4732
      Width           =   1443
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
      ForeColor       =   &H00000000&
      Height          =   286
      Left            =   3055
      Sorted          =   -1  'True
      TabIndex        =   9
      Top             =   2964
      Width           =   2925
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
      ForeColor       =   &H00000000&
      Height          =   286
      Left            =   3055
      Sorted          =   -1  'True
      TabIndex        =   8
      Top             =   2301
      Width           =   2925
   End
   Begin VB.ComboBox cmbYear 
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
      ForeColor       =   &H00000000&
      Height          =   286
      Left            =   3991
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   962
      Width           =   1455
   End
   Begin VB.Label Label5 
      Caption         =   "Bank Name  :"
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
      Height          =   260
      Left            =   3055
      TabIndex        =   25
      Top             =   1404
      Width           =   1690
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   23
      Top             =   4560
      Width           =   6255
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Leave Encashment Report"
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
      Left            =   273
      TabIndex        =   22
      Top             =   130
      Width           =   4394
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   663
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   6253
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Sub-Department  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   2
      Left            =   3055
      TabIndex        =   18
      Top             =   2704
      Width           =   1755
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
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
      Height          =   195
      Index           =   1
      Left            =   3055
      TabIndex        =   17
      Top             =   2054
      Width           =   1755
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Year  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   0
      Left            =   3055
      TabIndex        =   16
      Top             =   962
      Width           =   611
   End
End
Attribute VB_Name = "frmrptELPayment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Check1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub chkAcknow_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbDepartment_Click()
On Error GoTo x
    Call SubDeptName(cmbSubDepartment, CmbDepartment)
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub cmbDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbsubDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmbYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cmdClose_Click()
    If MsgBox("Do you want to close.", vbInformation + vbYesNo, App.Title) = vbYes Then Unload Me
End Sub

Private Sub cmdShowReport_Click()
On Error GoTo x
    Dim tmprst As New Recordset
    Set Rs_rpt = New ADODB.Recordset
    
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    Dim QueryBank As String
    
    QueryBank = ""

    If cboBankName.Text = "" Then
       QueryBank = ""
    ElseIf cboBankName.Text = "=N/A=" Then
      QueryBank = " AND ( AccNo IN (NULL,'','=N/A=') OR AccNo IS NULL OR SUBSTRING(BankHeldUp,1,1) = 'Y')"
    Else
      QueryBank = " AND BankName = '" & cboBankName.Text & "' AND AccNo IS NOT NULL AND AccNo <> '' AND SUBSTRING(BankHeldUp,1,1) = 'N'"
    End If
    
    ''If fncBlank = True Then Exit Sub
    Screen.MousePointer = 11
  
'    Report.WindowTitle = "Encashment Leave Payment Information"
'    With CrystalReport1
'        report.FormulaFields(0).Text = "''": .Formulas(1) = "''": .Formulas(2) = "''"
        
        If optSheet.Value = True Then
        
        Set Report = Appl.OpenReport(ReportPath & "rptELSheet.rpt")
'            .ReportFileName = ReportPath & "rptELSheet.rpt"
'            .PrintFileName = ReportPath & "rptELSheet.rpt"
            
           If Len(Trim(CmbDepartment.Text)) = 0 And Len(Trim(cmbSubDepartment.Text)) = 0 Then
                Mysql = "Select * From view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND WSTATUS='" & Frame1.Tag & "' order by Dept, SubDept, EmpCode"
        
           ElseIf Len(Trim(cmbSubDepartment.Text)) = 0 Then
                Mysql = "Select * From view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' order by Dept, SubDept, EmpCode"
            Else
                Mysql = "Select * From view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND WSTATUS = '" & Frame1.Tag & "' order by Dept, SubDept, EmpCode"
            End If
        ElseIf optPaySlip.Value = True Then
            
            If optWorker.Value = True Then
                If chkAcknow.Value = 0 Then
                  If cboBankName.Text <> "=N/A=" Then
                    Set Report = Appl.OpenReport(ReportPath & "rptELPaySlip_Bank.rpt")
                  Else
                    Set Report = Appl.OpenReport(ReportPath & "rptELPaySlip.rpt")
                  End If
'                    .ReportFileName = ReportPath & "rptELPaySlip.rpt"
'                    .PrintFileName = ReportPath & "rptELPaySlip.rpt"
                
                    If Len(Trim(CmbDepartment.Text)) = 0 And Len(Trim(cmbSubDepartment.Text)) = 0 Then
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Wstatus = 'W' order by Dept,SubDept,EmpCode"
                    ElseIf Len(Trim(cmbSubDepartment.Text)) = 0 Then
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' AND Wstatus = 'W' order by Dept,SubDept,EmpCode"
                    Else
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND Wstatus = 'W' order by Dept, SubDept,EmpCode"
                    End If
                Else
                  If cboBankName.Text <> "=N/A=" Then
                    Set Report = Appl.OpenReport(ReportPath & "rptELAcknow_Bank.rpt")
                  Else
                    Set Report = Appl.OpenReport(ReportPath & "rptELAcknow.rpt")
                  End If
                
'                    .ReportFileName = ReportPath & "rptELAcknow.rpt"
'                    .PrintFileName = ReportPath & "rptELAcknow.rpt"
                
                    If Len(Trim(CmbDepartment.Text)) = 0 And Len(Trim(cmbSubDepartment.Text)) = 0 Then
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Wstatus = 'W' order by Dept, SubDept, EmpCode"
                    ElseIf Len(Trim(cmbSubDepartment.Text)) = 0 Then
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' AND Wstatus = 'W' order by Dept, SubDept, EmpCode"
                    Else
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND Wstatus = 'W' order by Dept, SubDept, EmpCode"
                    End If
                End If
            
            
            ElseIf optStaff.Value = True Then
            
            
'                If chkAcknow.Value = 0 Then
'                    .ReportFileName = ReportPath & "rptELPaySlipStaffMulti.rpt"
'                    .PrintFileName = ReportPath & "rptELPaySlipStaffMulti.rpt"
'                Else
'                    .ReportFileName = ReportPath & "rptELPaySlipAcknowlegment.rpt"
'                    .PrintFileName = ReportPath & "rptELPaySlipAcknowlegment.rpt"
'                End If
'
'                If Len(Trim(cmbSubDepartment.Text)) = 0 Then
'                    Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(cmbDepartment.Text) & "' AND (Wstatus = 'F') order by EmpCode " 'CAST(SUBSTRING(EmpCode, 4, LEN(EMPCODE)) AS NUMERIC)"
'                Else
'                    Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(cmbDepartment.Text) & "' and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND  (Wstatus = 'F')  order by EmpCode " 'CAST(SUBSTRING(EmpCode,4,LEN(EMPCODE)) AS NUMERIC)"
'                End If

              
              If chkAcknow.Value = 0 Then
'                    .ReportFileName = ReportPath & "rptELPaySlip.rpt"
'                    .PrintFileName = ReportPath & "rptELPaySlip.rpt"
'

'                    .ReportFileName = ReportPath & "rptELPaySlipStaffMulti.rpt"
'                    .PrintFileName = ReportPath & "rptELPaySlipStaffMulti.rpt"

                   
                    Set Report = Appl.OpenReport(ReportPath & "rptELPaySlipStaffMulti.rpt")
                    
                    If Len(Trim(CmbDepartment.Text)) <> 0 And Len(Trim(cmbSubDepartment.Text)) = 0 Then
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' AND Wstatus = 'F'  order by Dept, EmpCode"
                    
                    ElseIf Len(Trim(CmbDepartment.Text)) = 0 And Len(Trim(cmbSubDepartment.Text)) = 0 Then
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Wstatus = 'F'  order by Dept, EmpCode"
                    Else
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND Wstatus = 'F'  order by Dept, SubDept, EmpCode"
                    End If
                
                Else
'                    .ReportFileName = ReportPath & "rptELAcknow.rpt"
'                    .PrintFileName = ReportPath & "rptELAcknow.rpt"
'
'
                
                If Len(Trim(cmbSubDepartment.Text)) = 0 Then
                
                Set Report = Appl.OpenReport(ReportPath & "rptELAcknow_STAFF.rpt")
                        
'                    .ReportFileName = ReportPath & "rptELAcknow.rpt"
'                    .PrintFileName = ReportPath & "rptELAcknow.rpt"
                
                    Else
                    
                   Set Report = Appl.OpenReport(ReportPath & "rptELAcknow_STAFF.rpt")
'                    .ReportFileName = ReportPath & "rptELAcknow.rpt"
'                    .PrintFileName = ReportPath & "rptELAcknow.rpt"
                
                    End If
            
                
                    If Len(Trim(CmbDepartment.Text)) <> 0 And Len(Trim(cmbSubDepartment.Text)) = 0 Then
                        
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' AND Wstatus = 'F'  order by Dept, EmpCode"
                    ElseIf Len(Trim(CmbDepartment.Text)) = 0 And Len(Trim(cmbSubDepartment.Text)) = 0 Then
                        
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Wstatus = 'F'  order by Dept, SubDept, EmpCode"
                    
                    Else
                   
                        Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND Wstatus = 'F'  order by Dept, SubDept, EmpCode"
                    End If
                End If

            ElseIf optJM.Value = True Then
                If chkAcknow.Value = 0 Then
                
                Set Report = Appl.OpenReport(ReportPath & "rptELPaySlipEnvelop.rpt")
'                    .ReportFileName = ReportPath & "rptELPaySlipEnvelop.rpt"
'                    .PrintFileName = ReportPath & "rptELPaySlipEnvelop.rpt"
                Else
                Set Report = Appl.OpenReport(ReportPath & "rptELPaySlipAcknowlegment.rpt")
                
'                    .ReportFileName = ReportPath & "rptELPaySlipAcknowlegment.rpt"
'                    .PrintFileName = ReportPath & "rptELPaySlipAcknowlegment.rpt"
                End If
            
                If Len(Trim(cmbSubDepartment.Text)) = 0 Then
                    Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' AND  Wstatus = 'J'  order by  CAST(SUBSTRING(EmpCode,3,LEN(EMPCODE))AS NUMERIC)"
                Else
                    Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " and Dept='" & Trim(CmbDepartment.Text) & "' and SubDept = '" & Trim(cmbSubDepartment.Text) & "'  AND Wstatus = 'J'  order by CAST(SUBSTRING(EmpCode,3,LEN(EMPCODE)) AS NUMERIC)"
                End If
            End If
        ElseIf optSummary.Value = True Then
        
        Set Report = Appl.OpenReport(ReportPath & "rptELSummary.rpt")
'            .ReportFileName = ReportPath & "rptELSummary.rpt"
'            .PrintFileName = ReportPath & "rptELSummary.rpt"
            
            If Len(Trim(CmbDepartment.Text)) = 0 And Len(Trim(cmbSubDepartment.Text)) = 0 Then
              If optJM.Value = True Then
                  Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Wstatus = 'J'  order by Dept, SubDept"
              ElseIf optStaff.Value = True Then
                  Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Wstatus = 'F'  order by Dept, SubDept"
              Else
                  ''Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Wstatus = 'W' order by Dept, SubDept"
                  Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND WSTATUS='" & Frame1.Tag & "'  order by Dept, SubDept"
              End If
            ElseIf Len(Trim(CmbDepartment.Text)) > 0 Then
              If optJM.Value = True Then
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Wstatus = 'J' AND Dept = '" & Trim(CmbDepartment.Text) & "' order by Dept, SubDept"
              ElseIf optStaff.Value = True Then
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Wstatus = 'F' AND Dept = '" & Trim(CmbDepartment.Text) & "' order by Dept, SubDept"
              Else
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND WSTATUS = '" & Frame1.Tag & "' AND Dept = '" & Trim(CmbDepartment.Text) & "' order by Dept, SubDept"
              End If
            End If
        
        ElseIf optPaid.Value = True Then
          Set Report = Appl.OpenReport(ReportPath & "rptELPaidUnpaid.rpt")
        
'            .ReportFileName = ReportPath & "rptELPaidUnpaid.rpt"
'            .PrintFileName = ReportPath & "rptELPaidUnpaid.rpt"
            If Len(Trim(CmbDepartment)) = 0 And Len(Trim(cmbSubDepartment)) = 0 Then
                Mysql = "Select COUNT(*) AS 'PAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " AND WSTATUS='" & Frame1.Tag & "' and Paid = 1 "
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                Report.FormulaFields(1).Text = "'" & tmprst("PAID") & "'"
                
                Mysql = "Select COUNT(*) AS 'UNPAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " AND WSTATUS='" & Frame1.Tag & "' and Paid = 0 "
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                
                Report.FormulaFields(2).Text = "'" & tmprst("UNPAID") & "'"
                Report.FormulaFields(4).Text = "'PAID'"
                
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " AND WSTATUS='" & Frame1.Tag & "' and Paid = 1 ORDER BY DEPT, SUBDEPT, EMPCODE"
                
            ElseIf Len(Trim(cmbSubDepartment)) = 0 Then
                Mysql = "Select COUNT(*) AS 'PAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 1 "
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                Report.FormulaFields(1).Text = "'" & tmprst("PAID") & "'"
                
                Mysql = "Select COUNT(*) AS 'UNPAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 0 "
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                
                Report.FormulaFields(2).Text = "'" & tmprst("UNPAID") & "'"
                Report.FormulaFields(4).Text = "'PAID'"
'                .Formulas(1) = "UNPAID = '" & tmprst("UNPAID") & "'"
'                .Formulas(2) = "Status = 'PAID'"
                
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and  Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 1 ORDER BY DEPT, SUBDEPT, EMPCODE"
            Else
                Mysql = "Select COUNT(*) AS 'PAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "'  and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 1"
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                Report.FormulaFields(1).Text = "'" & tmprst("PAID") & "'"
'                report.FormulaFields(0).Text = "PAID = '" & tmprst("PAID") & "'"
                
                Mysql = "Select COUNT(*) AS 'UNPAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "'  and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 0"
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                Report.FormulaFields(2).Text = "'" & tmprst("UNPAID") & "'"
                Report.FormulaFields(4).Text = "'PAID'"
'                .Formulas(1) = "UNPAID = '" & tmprst("UNPAID") & "'"
'                .Formulas(2) = "Status = 'PAID'"
                
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and  Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "' and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 1 ORDER BY DEPT, SUBDEPT, EMPCODE"
            End If
        
        ElseIf optUnPaid.Value = True Then
          Set Report = Appl.OpenReport(ReportPath & "rptELPaidUnpaid.rpt")
        
''            .ReportFileName = ReportPath & "rptELPaidUnpaid.rpt"
''            .PrintFileName = ReportPath & "rptELPaidUnpaid.rpt"
            If Len(Trim(CmbDepartment)) = 0 And Len(Trim(cmbSubDepartment)) = 0 Then
                Mysql = "Select COUNT(*) AS 'PAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " AND WSTATUS='" & Frame1.Tag & "' and Paid = 1"
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                Report.FormulaFields(1).Text = "'" & tmprst("PAID") & "'"
                
                Mysql = "Select COUNT(*) AS 'UNPAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " AND WSTATUS='" & Frame1.Tag & "' and Paid = 0"
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                Report.FormulaFields(2).Text = "'" & tmprst("UNPAID") & "'"
                Report.FormulaFields(4).Text = "'UNPAID'"
                
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " AND WSTATUS='" & Frame1.Tag & "' and Paid = 0 ORDER BY DEPT,SUBDEPT,EMPCODE"

            ElseIf Len(Trim(cmbSubDepartment)) = 0 Then
                Mysql = "Select COUNT(*) AS 'PAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 1"
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
'                report.FormulaFields(0).Text = "PAID = '" & tmprst("PAID") & "'"
                Report.FormulaFields(1).Text = "'" & tmprst("PAID") & "'"
                
                Mysql = "Select COUNT(*) AS 'UNPAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 0"
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                Report.FormulaFields(2).Text = "'" & tmprst("UNPAID") & "'"
                Report.FormulaFields(4).Text = "'UNPAID'"
                
'                .Formulas(1) = "UNPAID = '" & tmprst("UNPAID") & "'"
'                .Formulas(2) = "Status = 'UNPAID'"
                
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and  Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 0 ORDER BY DEPT, SUBDEPT, EMPCODE"
            
            Else
                Mysql = "Select COUNT(*) AS 'PAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and  Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "'  and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 1"
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                
                Report.FormulaFields(1).Text = "'" & tmprst("PAID") & "'"
'                report.FormulaFields(0).Text = "PAID = '" & tmprst("PAID") & "'"
                
                Mysql = "Select COUNT(*) AS 'UNPAID' from Emp_EL_Payment Where comID = " & Val(CompanyID) & " and  Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "'  and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 0"
                MainComm.CommandText = Mysql
                Set tmprst = MainComm.Execute
                
                Report.FormulaFields(2).Text = "'" & tmprst("UNPAID") & "'"
                Report.FormulaFields(4).Text = "'UNPAID'"
                
'                .Formulas(1) = "UNPAID = '" & tmprst("UNPAID") & "'"
'                .Formulas(2) = "Status = 'UNPAID'"
                
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and  Year = " & Val(cmbYear.Text) & " and Dept='" & Trim(CmbDepartment.Text) & "' and SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' and Paid = 0 ORDER BY DEPT, SUBDEPT, EMPCODE"
            End If
        ElseIf optPaidUnpaidSummary.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "rptELPaidUnpaidSummary.rpt")
        
'            .ReportFileName = ReportPath & "rptELPaidUnpaidSummary.rpt"
'            .PrintFileName = ReportPath & "rptELPaidUnpaidSummary.rpt"
            
            Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and  Year = " & Val(cmbYear.Text) & " AND WSTATUS='" & Frame1.Tag & "' ORDER BY DEPT, SUBDEPT, EMPCODE"
        ElseIf optPayPack.Value = True Then
            If Check1.Value = 0 Then
            Set Report = Appl.OpenReport(ReportPath & "rptELAcknowPayPack.rpt")
'                .ReportFileName = ReportPath & "rptELAcknowPayPack.rpt"
'                .PrintFileName = ReportPath & "rptELAcknowPayPack.rpt"
            Else
            Set Report = Appl.OpenReport(ReportPath & "rptELAcknowPayPackOnePack.rpt")
'                .ReportFileName = ReportPath & "rptELAcknowPayPackOnePack.rpt"
'                .PrintFileName = ReportPath & "rptELAcknowPayPackOnePack.rpt"
            End If
            
            If Len(Trim(cmbSubDepartment.Text)) = 0 Then
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " AND Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Dept='" & Trim(CmbDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' ORDER BY DEPT, SUBDEPT, EMPCODE"
            Else
                Mysql = "Select * from view_EL_Payment_UP Where comID = " & Val(CompanyID) & " AND Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Dept='" & Trim(CmbDepartment.Text) & "' AND SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' ORDER BY DEPT, SUBDEPT, EMPCODE"
            End If
        End If
        
        If ChkBankStatement.Value = True Then
          If Len(Trim(CmbDepartment.Text)) = 0 And Len(Trim(cmbSubDepartment.Text)) = 0 Then
            Mysql = "Select * From view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND WSTATUS='" & Frame1.Tag & "' order by Dept, SubDept, EmpCode"
          ElseIf Len(Trim(CmbDepartment.Text)) > 0 And Len(Trim(cmbSubDepartment.Text)) = 0 Then
            Mysql = "Select * From view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Dept = '" & Trim(CmbDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' order by Dept, SubDept, EmpCode"
          Else
            Mysql = "Select * From view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND Dept = '" & Trim(CmbDepartment.Text) & "' AND SubDept = '" & Trim(cmbSubDepartment.Text) & "' AND WSTATUS='" & Frame1.Tag & "' order by Dept, SubDept, EmpCode"
          End If
          Set Report = Appl.OpenReport(ReportPath & "rptBank_StatementEL.rpt")
          
        Set r = New ADODB.Recordset
        
        StrRecord = "Select SUM(ELAmount-FracPayEL) as ELAmount From view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND WSTATUS='" & Frame1.Tag & "' "
            
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
          Report.FormulaFields.GetItemByName("InWordLocalFormat").Text = "'" & NumberInWords(r![ELAmount]) & "'"
          r.MoveNext
        Loop
        End If
        r.Close
        
         End If
        
        If ChkBankForwarding.Value = True Then
           Mysql = "Select * From view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND WSTATUS='" & Frame1.Tag & "' order by Dept, SubDept, EmpCode"
            
           Set Report = Appl.OpenReport(ReportPath & "rptBank_ForwardingEL.rpt") '
            
        Set r = New ADODB.Recordset
        
        StrRecord = "Select SUM(ELAmount-FracPayEL) as ELAmount  From view_EL_Payment_UP Where comID = " & Val(CompanyID) & " and Year = " & Val(cmbYear.Text) & " " & QueryBank & " AND WSTATUS='" & Frame1.Tag & "' "
            
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
        Report.FormulaFields.GetItemByName("InWordLocalFormat").Text = "'" & NumberInWords(r![ELAmount]) & "'"
        r.MoveNext
        Loop
        End If
        r.Close

      
         End If
         
        Rs_rpt.Open Mysql, MainConn, 3, 3
    
'         MainComm.CommandText = "DELETE FROM Temp_EL_Payment_2"
'         MainComm.Execute
       
        
'        MainComm.CommandText = "INSERT INTO  Temp_EL_Payment_2 " & Mysql & ""
'        MainComm.Execute
        
        
'        Report.SQLQueryString = Mysql
              
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    Report.Database.SetDataSource Rs_rpt
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
'        .Destination = crptToWindow
'        .PrintReport
        
'        report.FormulaFields(0).Text = "''": .Formulas(1) = "''": .Formulas(2) = "''"
'    End With
    Screen.MousePointer = 0
Exit Sub
x:
Screen.MousePointer = 0
MsgBox Err.Description, vbCritical, App.Title
End Sub
Public Function fncBlank() As Boolean
fncBlank = True
    If Trim(cmbYear.Text) = "" Then
        MsgBox "You should provide EL Year.", vbCritical, App.Title
        cmbYear.SetFocus
        Exit Function
    End If
    Dim intval As Integer
    
    If optSheet.Value = True Then intval = 1
    If optSummary.Value = True Then intval = 1
    If optPaidUnpaidSummary.Value = True Then intval = 1
    If optPaySlip.Value = True And optStaff.Value = True Then intval = 1
    If ChkBankForwarding.Value = True Or ChkBankStatement.Value = True Then intval = 1
    
    If intval = 0 Then
        If Trim(CmbDepartment.Text) = "" Then
            MsgBox "You should provide department name.", vbCritical, App.Title
            CmbDepartment.SetFocus
            Exit Function
        End If
    
''        If Trim(cmbSubDepartment.Text) = "" Then
''            MsgBox "You should provide sub-department name.", vbCritical, App.Title
''            cmbSubDepartment.SetFocus
''            Exit Function
''        End If
    End If
fncBlank = False
End Function

Private Sub Form_Load()
On Error GoTo x

   Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

   ' MainConn.BeginTrans
    

    Move (Screen.width - width) / 2, (Screen.Height - Height) / 2
'    prcConReport CrystalReport1
    
    Set r = New ADODB.Recordset
StrRecord = "SELECT BankName FROM New_Bank_Name WHERE CompID=" & CompanyID & ";"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    cboBankName.AddItem r![BankName]
    r.MoveNext
  Loop
End If
r.Close
Screen.MousePointer = vbDefault
Set r = Nothing
    
    Call prcAddYear
    Call DeptName(CmbDepartment)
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
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
'    optWorker.Enabled = False
'    optStaff.Enabled = False
'    optJM.Enabled = False
    
Exit Sub

x:
MsgBox Err.Description, vbCritical, App.Title
End Sub
Public Sub prcAddYear()
    Dim tmprst As New Recordset
    Mysql = "Select distinct Year from Emp_EL_Payment where ComID = " & CompanyID & " ORDER BY Year DESC;"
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
End Sub


Private Sub optJM_Click()
On Error Resume Next
    optWorker.FontBold = False
    optStaff.FontBold = False
    optJM.FontBold = True
    
    Frame1.Tag = "J"
End Sub

Private Sub optJM_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optPaid_Click()
On Error Resume Next
    cmbYear.Enabled = True
    CmbDepartment.Enabled = True
    cmbSubDepartment.Enabled = True
    
    optWorker.Enabled = False
    optStaff.Enabled = False
    optJM.Enabled = False
    
    Check1.Enabled = False
    chkAcknow.Enabled = False
End Sub

Private Sub optPaid_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optPaidUnpaidSummary_Click()
On Error Resume Next
    cmbYear.Enabled = True
    ''cmbDepartment.Enabled = False
    cmbSubDepartment.ListIndex = -1
    cmbSubDepartment.Enabled = False
    
    optWorker.Enabled = False
    optStaff.Enabled = False
    optJM.Enabled = False
    
    Check1.Enabled = False
    chkAcknow.Enabled = False
End Sub

Private Sub optPaidUnpaidSummary_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optPayPack_Click()
On Error Resume Next
    cmbYear.Enabled = True
    CmbDepartment.Enabled = True
    cmbSubDepartment.Enabled = True
    
    optWorker.Enabled = False
    optStaff.Enabled = False
    optJM.Enabled = False
    
    Check1.Enabled = True
    chkAcknow.Enabled = False
End Sub

Private Sub optPayPack_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optPaySlip_Click()
On Error Resume Next
    cmbYear.Enabled = True
    CmbDepartment.Enabled = True
    cmbSubDepartment.Enabled = True

    optWorker.Enabled = True
    optStaff.Enabled = True
    optJM.Enabled = True
    
    Check1.Enabled = False
    chkAcknow.Enabled = True
End Sub

Private Sub optPaySlip_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optSheet_Click()
On Error Resume Next
    cmbYear.Enabled = True
    CmbDepartment.Enabled = True
    cmbSubDepartment.Enabled = True
    
    optWorker.Enabled = False
    optStaff.Enabled = False
    optJM.Enabled = False
    
    Check1.Enabled = False
    chkAcknow.Enabled = False
End Sub

Private Sub optSheet_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optStaff_Click()
On Error Resume Next
    optWorker.FontBold = False
    optStaff.FontBold = True
    optJM.FontBold = False
    
    Frame1.Tag = "F"
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optSummary_Click()
On Error Resume Next
    cmbYear.Enabled = True
    ''cmbDepartment.Enabled = False
    cmbSubDepartment.ListIndex = -1
    cmbSubDepartment.Enabled = False

    optWorker.Enabled = False
    optStaff.Enabled = True
    optJM.Enabled = True
    
    Check1.Enabled = False
    chkAcknow.Enabled = False
End Sub

Private Sub optSummary_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optUnpaid_Click()
On Error Resume Next
    cmbYear.Enabled = True
    CmbDepartment.Enabled = True
    cmbSubDepartment.Enabled = True
    
    optWorker.Enabled = False
    optStaff.Enabled = False
    optJM.Enabled = False
    
    Check1.Enabled = False
    chkAcknow.Enabled = False
End Sub

Private Sub optUnpaid_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub optWorker_Click()
On Error Resume Next
    optWorker.FontBold = True
    optStaff.FontBold = False
    optJM.FontBold = False
    
    Frame1.Tag = "W"
    
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
