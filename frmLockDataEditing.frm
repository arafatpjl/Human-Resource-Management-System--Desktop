VERSION 5.00
Begin VB.Form frmLockDataEditing 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3720
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   4875
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmLockDataEditing.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3720
   ScaleWidth      =   4875
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Update"
      Height          =   405
      Left            =   3420
      TabIndex        =   5
      Top             =   3150
      Width           =   1305
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "C&lose"
      Height          =   405
      Left            =   210
      TabIndex        =   6
      Top             =   3150
      Width           =   1305
   End
   Begin VB.CheckBox chkLockOT 
      Caption         =   "Lock Monthly OT"
      ForeColor       =   &H00800080&
      Height          =   345
      Left            =   1650
      TabIndex        =   3
      Top             =   1800
      Width           =   2325
   End
   Begin VB.CheckBox chkLockIncrement 
      Caption         =   "Lock Increment "
      ForeColor       =   &H00800080&
      Height          =   345
      Left            =   1650
      TabIndex        =   4
      Top             =   2220
      Width           =   2325
   End
   Begin VB.CheckBox chkLockSalary 
      Caption         =   "Lock Monthly Salary"
      ForeColor       =   &H00800080&
      Height          =   345
      Left            =   1650
      TabIndex        =   2
      Top             =   1380
      Width           =   2325
   End
   Begin VB.TextBox txtYear 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      ForeColor       =   &H00000080&
      Height          =   315
      Left            =   1650
      Locked          =   -1  'True
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   900
      Width           =   975
   End
   Begin VB.ComboBox cmbMonth 
      BackColor       =   &H8000000E&
      ForeColor       =   &H00000080&
      Height          =   315
      Left            =   2730
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   900
      Width           =   1875
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   735
      Left            =   0
      TabIndex        =   11
      Top             =   3000
      Width           =   4935
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Lock Data Editing"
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
      Left            =   345
      TabIndex        =   10
      Top             =   120
      Width           =   2655
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   735
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   4935
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   -30
      TabIndex        =   8
      Top             =   2940
      Width           =   4905
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Select Month :"
      Height          =   315
      Index           =   0
      Left            =   180
      TabIndex        =   7
      Top             =   930
      Width           =   1485
   End
End
Attribute VB_Name = "frmLockDataEditing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim blnDataExist As Boolean

Private Sub chkLockIncrement_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkLockOT_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkLockSalary_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbMonth_Click()
    cmbMonth.Tag = 0
    If cmbMonth.ListIndex >= 0 Then cmbMonth.Tag = cmbMonth.ItemData(cmbMonth.ListIndex)
    
    Call prcDisplayData
End Sub

Private Sub cmbMonth_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo x
    If MsgBox("Do you want to update data?", vbQuestion + vbYesNo, App.Title) = vbNo Then Exit Sub
    If fncBlank = True Then Exit Sub
    
    MainConn.BeginTrans
        If blnDataExist = False Then
            Mysql = "Insert Lock_Data_Editing (ComId, LockYear, LockMonth, SalaryData, OTData, IncrementData) "
            Mysql = Mysql + " Values (" & CompanyID & ", " & CDbl(txtYear.Text) & ", " & cmbMonth.Tag & ", " & chkLockSalary.Value & ", " & chkLockOT.Value & ", " & chkLockIncrement.Value & ")"
            MainComm.CommandText = Mysql
            MainComm.Execute
        Else
            Mysql = "Update Lock_Data_Editing Set SalaryData = " & chkLockSalary.Value & ", OTData = " & chkLockOT.Value & ", IncrementData = " & chkLockIncrement.Value & " "
            Mysql = Mysql + " Where ComId = " & CompanyID & " and LockYear = " & CDbl(txtYear.Text) & " and LockMonth = " & cmbMonth.Tag & ""
            MainComm.CommandText = Mysql
            MainComm.Execute
        End If
    MainConn.CommitTrans
    MsgBox "Data Update Successfully Updated.", vbInformation, App.Title
Exit Sub
x:
MainConn.RollbackTrans
MsgBox Err.Description, vbCritical, App.Title
End Sub


Private Sub Form_Load()
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    MainConn.CommandTimeout = 500
    
    Call prcMakeCenter(Me)
    txtYear.Text = PeriodYear
    
    Call prcMonthName(cmbMonth)
    cmbMonth.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
End Sub

Private Sub prcDisplayData()
On Error GoTo x
    ''clear check box
    chkLockSalary.Value = 0
    chkLockOT.Value = 0
    chkLockIncrement.Value = 0
    
    If Len(txtYear.Text) = 0 Then Exit Sub
    If Len(cmbMonth.Text) = 0 Then Exit Sub
    
    Set r = New Recordset
        Mysql = "Select * From Lock_Data_Editing Where ((comid = " & CompanyID & ") and (LockYear = " & CDbl(txtYear.Text) & ") and (LockMonth = " & cmbMonth.Tag & "))"
        MainComm.CommandText = Mysql
        Set r = MainComm.Execute
                
        blnDataExist = False
        If r.EOF = False And r.BOF = False Then
            chkLockSalary.Value = r("SalaryData").Value
            chkLockOT.Value = r("OTData").Value
            chkLockIncrement.Value = r("IncrementData").Value
            
            blnDataExist = True
        End If
    Set r = Nothing
Exit Sub
x:
Set r = Nothing
MsgBox Err.Description, vbCritical, App.Title
End Sub

Private Function fncBlank() As Boolean
fncBlank = True
    If Len(txtYear.Text) = 0 Then
        MsgBox "You should provide year.", vbCritical, App.Title
        txtYear.SetFocus
    Exit Function
    End If
    
    If Len(cmbMonth.Text) = 0 Then
        MsgBox "You should provide month.", vbCritical, App.Title
        cmbMonth.SetFocus
    Exit Function
    End If
fncBlank = False
End Function

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtYear_LostFocus()
    Call prcDisplayData
End Sub
