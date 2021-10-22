VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form frmRptAdvanceAcknowPayPkts 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3270
   ClientLeft      =   3270
   ClientTop       =   3390
   ClientWidth     =   4065
   Icon            =   "frmRptAdvanceAcknowPayPkts.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3270
   ScaleWidth      =   4065
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkOnePkts 
      Caption         =   "Show all Sub Department in one pkts."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   270
      TabIndex        =   8
      Top             =   2340
      Width           =   3015
   End
   Begin VB.ComboBox cboSubDept 
      BackColor       =   &H80000016&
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
      Left            =   270
      Sorted          =   -1  'True
      TabIndex        =   2
      Top             =   1860
      Width           =   3525
   End
   Begin VB.ComboBox cboDept 
      BackColor       =   &H80000016&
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
      Left            =   270
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1140
      Width           =   3525
   End
   Begin VB.ComboBox cboMonth 
      BackColor       =   &H80000016&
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
      Left            =   270
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "Select Name of Month"
      Top             =   420
      Width           =   3525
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
      Left            =   1710
      TabIndex        =   3
      Top             =   2760
      Width           =   2085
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
      Left            =   300
      TabIndex        =   4
      Top             =   2760
      Width           =   1335
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.Label Label1 
      Caption         =   "Sub Department : "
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
      Left            =   270
      TabIndex        =   7
      Top             =   1590
      Width           =   1575
   End
   Begin VB.Label lblDept 
      Caption         =   "Department : "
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
      Left            =   270
      TabIndex        =   6
      Top             =   870
      Width           =   1215
   End
   Begin VB.Label Label29 
      Caption         =   "Month :"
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
      Left            =   270
      TabIndex        =   5
      Top             =   150
      Width           =   825
   End
End
Attribute VB_Name = "frmRptAdvanceAcknowPayPkts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    SubDeptName cboSubDept, cboDept
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdPrint_Click()
    If Len(cboMonth) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonth.SetFocus
        Exit Sub
    End If
    If Len(cboDept) = 0 Then
        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
        Exit Sub
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
        MainComm.Execute

        If Len(cboSubDept) = 0 Then
            If chkOnePkts.Value = 1 Then
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Month],[Year],DeptName,TotalEmp,FiveH,OneH,ComName)" _
                      & " SELECT VIEW_EMP_ADVANCE_SALARY.Month,VIEW_EMP_ADVANCE_SALARY.Year,VIEW_EMP_ADVANCE_SALARY.Department,Count(VIEW_EMP_ADVANCE_SALARY.EmpCode) AS TotalEmp," _
                      & " Sum(VIEW_EMP_ADVANCE_SALARY.FiveH) AS Total500,Sum(VIEW_EMP_ADVANCE_SALARY.OneH) AS Total100,Company_Information.Name FROM VIEW_EMP_ADVANCE_SALARY INNER JOIN Company_Information ON VIEW_EMP_ADVANCE_SALARY.ComID = Company_Information.ID" _
                      & " Where (((VIEW_EMP_ADVANCE_SALARY.ComID) = " & CompanyID & ")) GROUP BY VIEW_EMP_ADVANCE_SALARY.Month,VIEW_EMP_ADVANCE_SALARY.Year,VIEW_EMP_ADVANCE_SALARY.Department,Company_Information.Name" _
                      & " HAVING (((VIEW_EMP_ADVANCE_SALARY.Month)='" & cboMonth.Text & "') AND ((VIEW_EMP_ADVANCE_SALARY.Year)='" & PeriodYear & "') AND ((VIEW_EMP_ADVANCE_SALARY.Department)='" & cboDept.Text & "'));"
                MainComm.Execute
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Summary SET SubDeptName='ALL';"
                MainComm.Execute
            Else
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Month],[Year],DeptName,SubDeptName,TotalEmp,FiveH,OneH,ComName)" _
                      & " SELECT VIEW_EMP_ADVANCE_SALARY.Month,VIEW_EMP_ADVANCE_SALARY.Year,VIEW_EMP_ADVANCE_SALARY.Department,VIEW_EMP_ADVANCE_SALARY.Section,Count(VIEW_EMP_ADVANCE_SALARY.EmpCode) AS TotalEmp," _
                      & " Sum(VIEW_EMP_ADVANCE_SALARY.FiveH) AS Total500,Sum(VIEW_EMP_ADVANCE_SALARY.OneH) AS Total100,Company_Information.Name" _
                      & " FROM VIEW_EMP_ADVANCE_SALARY INNER JOIN Company_Information ON VIEW_EMP_ADVANCE_SALARY.ComID = Company_Information.ID Where (((VIEW_EMP_ADVANCE_SALARY.ComID) = " & CompanyID & "))" _
                      & " GROUP BY VIEW_EMP_ADVANCE_SALARY.Month,VIEW_EMP_ADVANCE_SALARY.Year,VIEW_EMP_ADVANCE_SALARY.Department,VIEW_EMP_ADVANCE_SALARY.Section,Company_Information.Name" _
                      & " HAVING (((VIEW_EMP_ADVANCE_SALARY.Month)='" & cboMonth.Text & "') AND ((VIEW_EMP_ADVANCE_SALARY.Year)='" & PeriodYear & "') AND ((VIEW_EMP_ADVANCE_SALARY.Department)='" & cboDept.Text & "'));"
                MainComm.Execute
            End If
        Else
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Summary([Month],[Year],DeptName,SubDeptName,TotalEmp,FiveH,OneH,ComName)" _
                  & " SELECT VIEW_EMP_ADVANCE_SALARY.Month,VIEW_EMP_ADVANCE_SALARY.Year,VIEW_EMP_ADVANCE_SALARY.Department,VIEW_EMP_ADVANCE_SALARY.Section,Count(VIEW_EMP_ADVANCE_SALARY.EmpCode) AS TotalEmp," _
                  & " Sum(VIEW_EMP_ADVANCE_SALARY.FiveH) AS Total500,Sum(VIEW_EMP_ADVANCE_SALARY.OneH) AS Total100, Company_Information.Name" _
                  & " FROM VIEW_EMP_ADVANCE_SALARY INNER JOIN Company_Information ON VIEW_EMP_ADVANCE_SALARY.ComID = Company_Information.ID Where (((VIEW_EMP_ADVANCE_SALARY.ComID) = " & CompanyID & "))" _
                  & " GROUP BY VIEW_EMP_ADVANCE_SALARY.Month,VIEW_EMP_ADVANCE_SALARY.Year,VIEW_EMP_ADVANCE_SALARY.Department,VIEW_EMP_ADVANCE_SALARY.Section,Company_Information.Name HAVING (((VIEW_EMP_ADVANCE_SALARY.Month)='" & cboMonth.Text & "')" _
                  & " AND ((VIEW_EMP_ADVANCE_SALARY.Year)='" & PeriodYear & "') AND ((VIEW_EMP_ADVANCE_SALARY.Department)='" & cboDept.Text & "') AND ((VIEW_EMP_ADVANCE_SALARY.Section)='" & cboSubDept.Text & "'));"
            MainComm.Execute
        End If

        StrRecord = "SELECT DeptName FROM Temp_Summary;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.RecordCount = 0 Then
            MsgBox "Record not found", vbCritical, cnstMsgInfo
            MainConn.RollbackTrans
            Screen.MousePointer = vbDefault
        Exit Sub
        End If
        r.Close
    MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
        Exit Sub
    End If

    CrystalReport1.ReportFileName = ReportPath + "acknow pay pkts.rpt"
    CrystalReport1.PrintReport
    
    Screen.MousePointer = vbDefault
    Set r = Nothing
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
    MainComm.Execute

End Sub
Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Acknow. of Fund && Pay Pkts. Advance"
    DeptName cboDept
    prcMonthName cboMonth
    cboMonth.Text = UCase(Format(Date, "MMMM"))
    prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptAdvanceAcknowPayPkts = Nothing
End Sub
