VERSION 5.00
Begin VB.Form frmRequisitionPaidUnpaid 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7440
   ClientLeft      =   2040
   ClientTop       =   2430
   ClientWidth     =   8145
   ControlBox      =   0   'False
   Icon            =   "frmRequisitionPaidUnpaid.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7440
   ScaleWidth      =   8145
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add "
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
      Left            =   150
      TabIndex        =   2
      Top             =   3000
      Width           =   1455
   End
   Begin VB.TextBox txtToDate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   2490
      Width           =   1485
   End
   Begin VB.TextBox txtFromDate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   90
      TabIndex        =   0
      Top             =   1800
      Width           =   1485
   End
   Begin VB.CommandButton cmdSave 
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
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4710
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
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
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5160
      Width           =   1455
   End
   Begin VB.CommandButton cmdClose 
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
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5610
      Width           =   1455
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
      Left            =   120
      TabIndex        =   4
      Top             =   3960
      Width           =   1455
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
      Left            =   120
      TabIndex        =   3
      Top             =   3480
      Width           =   1455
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
      Height          =   375
      Left            =   2910
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   9
      Top             =   5970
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
      Height          =   4470
      ItemData        =   "frmRequisitionPaidUnpaid.frx":0442
      Left            =   1800
      List            =   "frmRequisitionPaidUnpaid.frx":0444
      Sorted          =   -1  'True
      TabIndex        =   8
      Top             =   1410
      Width           =   6075
   End
   Begin VB.Label Label9 
      BackColor       =   &H8000000D&
      Caption         =   "Resignation"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   240
      TabIndex        =   16
      Top             =   240
      Width           =   6615
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   15
      Top             =   6480
      Width           =   10095
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   10095
   End
   Begin VB.Label Label3 
      Caption         =   "To Date :"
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
      TabIndex        =   13
      Top             =   2250
      Width           =   1065
   End
   Begin VB.Label Label2 
      Caption         =   "From Date :"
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
      TabIndex        =   12
      Top             =   1560
      Width           =   1065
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
      Left            =   1830
      TabIndex        =   11
      Top             =   6000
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
      Left            =   2670
      TabIndex        =   10
      Top             =   6000
      Width           =   255
   End
End
Attribute VB_Name = "frmRequisitionPaidUnpaid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAdd_Click()
On Error GoTo x
    If Len(txtFromDate.Text) = 0 Then
        MsgBox "You should provide from date.", vbCritical, App.Title
        txtFromDate.SetFocus
        Exit Sub
    End If
    If Len(txtToDate.Text) = 0 Then
        MsgBox "You should provide to date.", vbCritical, App.Title
        txtToDate.SetFocus
        Exit Sub
    End If
    Call prcAddEmployeeCode
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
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
On Error GoTo x
    If CodeList.ListCount = 0 Then
      MsgBox "Record not found to Paid", vbInformation, cnstMsgInfo
      cmdAdd.SetFocus
      Exit Sub
    End If

    If MsgBox("Are you sure to Paid the salary of existing employee", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then
      Exit Sub
    End If

    Screen.MousePointer = vbHourglass
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    
    MainConn.BeginTrans
        For intI = 0 To CodeList.ListCount - 1
            CodeList.Selected(intI) = True
            
            ''Update Salary
            StrRecord = " Update Salary_And_Wages Set Paid = 1 From Salary_And_Wages AS A, "
            StrRecord = StrRecord + " ( Select J.Comid, I.SYear, I.SMonth, I.SLNo, J.EmpCode from ResignationWages AS I Inner Join ResignationMain AS J on I.SLNO = J.SLNO "
''            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' and I.Requisition = 1 ) AS B "
            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' ) AS B "
            StrRecord = StrRecord + " Where A.ComID = B.ComID And A.EmployeeCode = B.EmpCode And A.Year = B.SYear And B.sMonth = A.Month "
            MainComm.CommandText = StrRecord
            MainComm.Execute
            
            '' Update Overtime
            StrRecord = " Update OverTime_Entry Set Paid = 1 From OverTime_Entry AS A, "
            StrRecord = StrRecord + " ( Select J.Comid, I.SYear, I.SMonth, I.SLNo, J.EmpCode from ResignationWages AS I Inner Join ResignationMain AS J on I.SLNO = J.SLNO "
''            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' and I.Requisition = 1 ) AS B "
            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' ) AS B "
            StrRecord = StrRecord + " Where A.ComID = B.ComID And A.EmployeeCode = B.EmpCode And A.Year = B.SYear And B.sMonth = A.Month "
            MainComm.CommandText = StrRecord
            MainComm.Execute
            
            
            
            StrRecord = " Update ResignationWages Set Paid = 1 "
            StrRecord = StrRecord + " from ResignationWages AS I Inner Join ResignationMain AS J on I.SLNO = J.SLNO "
''            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' and I.Requisition = 1 "
            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' "
            MainComm.CommandText = StrRecord
            MainComm.Execute
        
            ''Update EL
            StrRecord = " Update Emp_EL_Payment Set Paid = 1 From Emp_EL_Payment  as A, "
            StrRecord = StrRecord + " ( Select I.Comid, J.Year, J.SMonth, J.SLNO, I.EmpCode from ResignationEL AS J Inner Join ResignationMain AS I on J.SLNO = I.SLNO "
''            StrRecord = StrRecord + " Where I.Comid  = " & CompanyID & " and I.EmpCode = '" & CodeList.Text & "' and J.Requisition = 1 ) as B "
            StrRecord = StrRecord + " Where I.Comid  = " & CompanyID & " and I.EmpCode = '" & CodeList.Text & "' ) as B "
            StrRecord = StrRecord + " Where A.Comid = B.Comid And A.EmpCode = B.EmpCode And A.Year = B.Year "
            MainComm.CommandText = StrRecord
            MainComm.Execute
            
            
            
            
            StrRecord = " Update ResignationEL Set Paid = 1 "
            StrRecord = StrRecord + " from ResignationEL AS I Inner Join ResignationMain AS J on I.SLNO = J.SLNO "
''            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' and I.Requisition = 1 "
            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "'"
            MainComm.CommandText = StrRecord
            MainComm.Execute
        Next
    MainConn.CommitTrans
    MsgBox "Paid List Updated Successfully.", vbInformation, App.Title
    
    CodeList.Clear
    txtTotal.Text = ""
    Screen.MousePointer = vbDefault
Exit Sub
x:
MsgBox Err.Description, vbCritical, cnstMsgErDB
MainConn.RollbackTrans
Screen.MousePointer = vbDefault
End Sub

Private Sub CodeList_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cmdRemove_Click
End Sub

Private Sub Command1_Click()
On Error GoTo x
    If CodeList.ListCount = 0 Then
      MsgBox "Record not found to Paid", vbInformation, cnstMsgInfo
      cmdAdd.SetFocus
      Exit Sub
    End If

    If MsgBox("Are you sure to unpaid the salary of existing employee", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then
      Exit Sub
    End If

    Screen.MousePointer = vbHourglass
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    
    MainConn.BeginTrans
        For intI = 0 To CodeList.ListCount - 1
            CodeList.Selected(intI) = True
            
            ''Update Salary
            StrRecord = " Update Salary_And_Wages Set Paid = 0 From Salary_And_Wages AS A, "
            StrRecord = StrRecord + " ( Select J.Comid, I.SYear, I.SMonth, I.SLNo, J.EmpCode from ResignationWages AS I Inner Join ResignationMain AS J on I.SLNO = J.SLNO "
''            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' and I.Requisition = 1 ) AS B "
            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' ) AS B "
            StrRecord = StrRecord + " Where A.ComID = B.ComID And A.EmployeeCode = B.EmpCode And A.Year = B.SYear And B.sMonth = A.Month "
            MainComm.CommandText = StrRecord
            MainComm.Execute
            
            StrRecord = " Update ResignationWages Set Paid = 0 "
            StrRecord = StrRecord + " from ResignationWages AS I Inner Join ResignationMain AS J on I.SLNO = J.SLNO "
''            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' and I.Requisition = 1 "
            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' "
            MainComm.CommandText = StrRecord
            MainComm.Execute
        
            ''Update EL
            StrRecord = " Update Emp_EL_Payment Set Paid = 0 From Emp_EL_Payment  as A, "
            StrRecord = StrRecord + " ( Select I.Comid, J.SYear, J.SMonth, J.SLNO, I.EmpCode from ResignationEL AS J Inner Join ResignationMain AS I on J.SLNO = I.SLNO "
''            StrRecord = StrRecord + " Where I.Comid  = " & CompanyID & " and I.EmpCode = '" & CodeList.Text & "' and J.Requisition = 1 ) as B "
            StrRecord = StrRecord + " Where I.Comid  = " & CompanyID & " and I.EmpCode = '" & CodeList.Text & "' ) as B "
            StrRecord = StrRecord + " Where A.Comid = B.Comid And A.EmpCode = B.EmpCode And A.Month = B.sMonth And A.Year = B.SYear "
            MainComm.CommandText = StrRecord
            MainComm.Execute
            
            StrRecord = " Update ResignationEL Set Paid = 0 "
            StrRecord = StrRecord + " from ResignationEL AS I Inner Join ResignationMain AS J on I.SLNO = J.SLNO "
''            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' and I.Requisition = 1 "
            StrRecord = StrRecord + " Where J.Comid  = " & CompanyID & " and J.EmpCode = '" & CodeList.Text & "' "
            MainComm.CommandText = StrRecord
            MainComm.Execute
        Next
    MainConn.CommitTrans
    MsgBox "Unpaid List Updated Successfully.", vbInformation, App.Title
    CodeList.Clear
    txtTotal.Text = ""
    Screen.MousePointer = vbDefault
Exit Sub
x:
MsgBox Err.Description, vbCritical, App.Title
Screen.MousePointer = vbDefault
MainConn.RollbackTrans
End Sub

Private Sub Form_Load()
    Me.Move (Screen.width - Me.width) / 2, (Screen.Height - Height) / 2
''    If boJRMgt = False Then
''        Command1.Enabled = False
''    Else
''        Command1.Enabled = True
''    End If
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
End Sub
Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmELPaidUnpaidEntry = Nothing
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

Private Sub txtFromDate_GotFocus()
    txtFromDate.SelStart = 0
    txtFromDate.SelLength = Len(txtFromDate.Text)
End Sub

Private Sub txtFromDate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtFromDate_LostFocus()
    txtFromDate.Text = FormatDate(txtFromDate)
End Sub

Private Sub txtToDate_GotFocus()
    txtToDate.SelStart = 0
    txtToDate.SelLength = Len(txtToDate.Text)
End Sub
    
Private Sub txtToDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtToDate_LostFocus()
    txtToDate.Text = FormatDate(txtToDate)
End Sub

Public Sub prcAddEmployeeCode()
    Set r = New Recordset
    StrRecord = "Select Comid, EmpCode, BRDate From ResignationMain  Where Comid = " & CompanyID & " and BRDate Between '" & Format(txtFromDate.Text, cnstDtFrmtQ) & "' and '" & Format(txtToDate.Text, cnstDtFrmtQ) & "' "
    MainComm.CommandText = StrRecord
    Set r = MainComm.Execute
    
    If r.EOF = False And r.BOF = False Then
        Do While Not r.EOF
            Call prcRemoveMatchDate(r![empcode])
                
            CodeList.AddItem r![empcode]
            txtTotal.Text = CStr(CodeList.ListCount)
        r.MoveNext
        Loop
    End If
    Set r = Nothing
End Sub
