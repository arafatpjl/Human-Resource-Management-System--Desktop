VERSION 5.00
Begin VB.Form frmrptProcess 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5135
   ClientLeft      =   39
   ClientTop       =   -65
   ClientWidth     =   5343
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.15
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmrptProcess.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5135
   ScaleWidth      =   5343
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox ChkExist 
      Caption         =   "Show Exist Employee"
      Enabled         =   0   'False
      Height          =   195
      Left            =   360
      TabIndex        =   15
      Top             =   1920
      Width           =   2175
   End
   Begin VB.TextBox TxtYear 
      Alignment       =   2  'Center
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3960
      TabIndex        =   14
      Top             =   2160
      Width           =   1215
   End
   Begin VB.ComboBox CmbMonth 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   2160
      Width           =   1815
   End
   Begin VB.ComboBox CmbDepartment 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   2880
      Width           =   3135
   End
   Begin VB.CommandButton cmdPreview 
      Caption         =   "&Preview"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   4050
      TabIndex        =   2
      Top             =   4470
      Width           =   1155
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   2520
      TabIndex        =   3
      Top             =   4470
      Width           =   1155
   End
   Begin VB.ComboBox cmbProcess 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   3480
      Width           =   3135
   End
   Begin VB.Frame FrameCategory 
      Caption         =   ":: Employee Category ::"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   360
      TabIndex        =   4
      Tag             =   "W"
      Top             =   1200
      Width           =   4785
      Begin VB.OptionButton OptJoinMonth 
         Caption         =   "Join Month Wise"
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
         Height          =   255
         Left            =   2400
         TabIndex        =   9
         Top             =   240
         Width           =   1995
      End
      Begin VB.OptionButton optRegular 
         Caption         =   "Regular"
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
         Height          =   255
         Left            =   600
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1155
      End
   End
   Begin VB.Label Label6 
      Caption         =   "Join Month :"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   360
      TabIndex        =   13
      Top             =   2160
      Width           =   1545
   End
   Begin VB.Label Label2 
      Caption         =   "Department :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   360
      TabIndex        =   11
      Top             =   2880
      Width           =   1545
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   -120
      TabIndex        =   8
      Top             =   4200
      Width           =   5535
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Process Wise (Worker)"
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
      Left            =   120
      TabIndex        =   7
      Top             =   240
      Width           =   3975
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   5415
   End
   Begin VB.Label Label1 
      Caption         =   "Process Name :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   360
      TabIndex        =   5
      Top             =   3480
      Width           =   1545
   End
End
Attribute VB_Name = "frmrptProcess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmbMonth_Click()
    CmbMonth.Tag = 0
    If CmbMonth.ListIndex >= 0 Then CmbMonth.Tag = CmbMonth.ItemData(CmbMonth.ListIndex)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPreview_Click()
On Error GoTo x
   
           
 Set Report = Appl.OpenReport(ReportPath & "\ProcessWise Emp List.rpt")

       Report.FormulaFields(2).Text = ChkExist.Value

 If optRegular.Value = True Then
    If Len(CmbDepartment.Text) > 0 And Len(cmbProcess) > 0 Then
       Mysql = " Select Process,A.EmployeeCode,A.Name,Department,Section,A.Designation,JoiningDate,CompName,COMID,MLEFT from Employee_Information A where WStatus = 'W' and mleft = 0 AND Process IS NOT NULL AND Process NOT IN ('','N/A') AND Department='" & CmbDepartment.Text & "' AND Process='" & cmbProcess.Text & "' Order By 1,4,5,2"
    ElseIf Len(CmbDepartment.Text) > 0 And Len(cmbProcess) = 0 Then
       Mysql = " Select Process,A.EmployeeCode,A.Name,Department,Section,A.Designation,JoiningDate,CompName,COMID,MLEFT from Employee_Information A where WStatus = 'W' and mleft = 0 AND Process IS NOT NULL AND Process NOT IN ('','N/A') AND Department='" & CmbDepartment.Text & "' Order By 1,4,5,2"
    ElseIf Len(CmbDepartment.Text) = 0 And Len(cmbProcess) > 0 Then
       Mysql = " Select Process,A.EmployeeCode,A.Name,Department,Section,A.Designation,JoiningDate,CompName,COMID,MLEFT from Employee_Information A where WStatus = 'W' and mleft = 0 AND Process IS NOT NULL AND Process NOT IN ('','N/A') AND Process='" & cmbProcess.Text & "' Order By 1,4,5,2"
    Else
       Mysql = " Select Process,A.EmployeeCode,A.Name,Department,Section,A.Designation,JoiningDate,CompName,COMID,MLEFT from Employee_Information A where WStatus = 'W' and mleft = 0 AND Process IS NOT NULL AND Process NOT IN ('','N/A') Order By 1,4,5,2"
    End If
    
 Else
    If Len(CmbMonth) = 0 Then
       MsgBox "Select Join Month", vbInformation, cnstMsgInfo
        CmbMonth.SetFocus
    Exit Sub
    End If
    
    If Len(TxtYear) = 0 Then
       MsgBox "Type Join Year", vbInformation, cnstMsgInfo
        TxtYear.SetFocus
    Exit Sub
    End If
    
    If Len(CmbDepartment.Text) > 0 And Len(cmbProcess) > 0 Then
       Mysql = " Select Process,A.EmployeeCode,A.Name,Department,Section,A.Designation,JoiningDate,CompName,COMID,MLEFT from Employee_Information A where WStatus = 'W' and MONTH(JoiningDate)=" & CmbMonth.Tag & " and Year(JoiningDate)=" & TxtYear.Text & " AND Process IS NOT NULL AND Process NOT IN ('','N/A') AND Department='" & CmbDepartment.Text & "' AND Process='" & cmbProcess.Text & "' Order By 1,4,5,2"
    ElseIf Len(CmbDepartment.Text) > 0 And Len(cmbProcess) = 0 Then
       Mysql = " Select Process,A.EmployeeCode,A.Name,Department,Section,A.Designation,JoiningDate,CompName,COMID,MLEFT from Employee_Information A where WStatus = 'W' and MONTH(JoiningDate)=" & CmbMonth.Tag & " and Year(JoiningDate)=" & TxtYear.Text & " AND Process IS NOT NULL AND Process NOT IN ('','N/A') AND Department='" & CmbDepartment.Text & "' Order By 1,4,5,2"
    ElseIf Len(CmbDepartment.Text) = 0 And Len(cmbProcess) > 0 Then
       Mysql = " Select Process,A.EmployeeCode,A.Name,Department,Section,A.Designation,JoiningDate,CompName,COMID,MLEFT from Employee_Information A where WStatus = 'W' and MONTH(JoiningDate)=" & CmbMonth.Tag & " and Year(JoiningDate)=" & TxtYear.Text & " AND Process IS NOT NULL AND Process NOT IN ('','N/A') AND Process='" & cmbProcess.Text & "' Order By 1,4,5,2"
    Else
       Mysql = " Select Process,A.EmployeeCode,A.Name,Department,Section,A.Designation,JoiningDate,CompName,COMID,MLEFT from Employee_Information A where WStatus = 'W' and MONTH(JoiningDate)=" & CmbMonth.Tag & " and Year(JoiningDate)=" & TxtYear.Text & " AND Process IS NOT NULL AND Process NOT IN ('','N/A') Order By 1,4,5,2"
    End If
 End If
        Set rs = New ADODB.Recordset
        
        rs.Open Mysql, MainConn, adOpenStatic
    
    Report.Database.SetDataSource rs
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1



Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Sub Form_Load()
    Move (Screen.width - width) / 2, (Screen.Height - Height) / 2

    TxtYear.Text = PeriodYear
    
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    Call prcADDProcessList
    
    Call prcAddDept
    
    Call prcADDMonth
    
End Sub

Public Sub prcADDProcessList()
    Dim tmprst As New Recordset
    Mysql = "Select Process from Employee_Information where MLeft=0 AND Wstatus='W' AND Process IS NOT NULL AND Process NOT IN ('','N/A') GROUP BY Process ORDER BY Process"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    cmbProcess.Clear
    If tmprst.BOF = False And tmprst.EOF = False Then
        Do While Not tmprst.EOF
            
            cmbProcess.AddItem tmprst("Process")
                
        tmprst.MoveNext
        Loop
    End If

    Set tmprst = Nothing
End Sub
Public Sub prcAddDept()
    Dim tmprst As New Recordset
    Mysql = "Select Department from Employee_Information where MLeft=0 AND Wstatus='W' AND Process IS NOT NULL AND Process NOT IN ('','N/A') GROUP BY Department ORDER BY Department"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    CmbDepartment.Clear
    If tmprst.BOF = False And tmprst.EOF = False Then
        Do While Not tmprst.EOF
            
            CmbDepartment.AddItem tmprst("Department")
                
        tmprst.MoveNext
        Loop
    End If

    Set tmprst = Nothing
End Sub

Public Sub prcADDMonth()
    Dim tmprst As New Recordset
    Mysql = "Select * from Month_Name ORDER BY SLNo"
    MainComm.CommandText = Mysql
    Set tmprst = MainComm.Execute
    
    CmbMonth.Clear
    If tmprst.BOF = False And tmprst.EOF = False Then
        Do While Not tmprst.EOF
            
            CmbMonth.AddItem tmprst("Month")
            CmbMonth.ItemData(CmbMonth.NewIndex) = tmprst![SLNO]
        tmprst.MoveNext
        Loop
    End If

    Set tmprst = Nothing
End Sub

Private Sub OptJoinMonth_Click()
    Label6.Enabled = True
    CmbMonth.Enabled = True
    TxtYear.Enabled = True
    ChkExist.Enabled = True
End Sub

Private Sub optRegular_Click()
    Label6.Enabled = False
    CmbMonth.Enabled = False
    TxtYear.Enabled = False
    ChkExist.Enabled = False
End Sub
