VERSION 5.00
Begin VB.Form frmtransallow 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3810
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   6795
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3810
   ScaleWidth      =   6795
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdclose 
      Caption         =   "Close"
      Height          =   375
      Left            =   5280
      TabIndex        =   5
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton cmdshow 
      Caption         =   "Update"
      Height          =   375
      Left            =   3720
      TabIndex        =   4
      Top             =   3360
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   240
      TabIndex        =   8
      Top             =   960
      Width           =   6375
      Begin VB.ComboBox cboshift 
         Height          =   315
         Left            =   840
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   840
         Width           =   2415
      End
      Begin VB.ComboBox cbototime 
         Height          =   315
         ItemData        =   "frmtransportalw.frx":0000
         Left            =   3840
         List            =   "frmtransportalw.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1320
         Width           =   2415
      End
      Begin VB.ComboBox cbofrmtime 
         Height          =   315
         ItemData        =   "frmtransportalw.frx":0004
         Left            =   840
         List            =   "frmtransportalw.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1320
         Width           =   2415
      End
      Begin VB.TextBox txtdate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   840
         TabIndex        =   0
         Top             =   360
         Width           =   2385
      End
      Begin VB.Label Label7 
         Caption         =   "Shift :"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   840
         Width           =   615
      End
      Begin VB.Label Label5 
         Caption         =   "to"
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
         Left            =   3480
         TabIndex        =   11
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label Label4 
         Caption         =   "Time :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Date :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   0
      TabIndex        =   12
      Top             =   3120
      Width           =   7335
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "Transport Allowance"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   840
      TabIndex        =   7
      Top             =   240
      Width           =   4455
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   7335
   End
End
Attribute VB_Name = "frmtransallow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command2_Click()
Unload Me
End Sub

Private Sub cbofrmtime_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub cboshift_click()
    Set r = New Recordset
    cbofrmtime.Clear
    cbototime.Clear
    StrRecord = "Select fromtime,Totime From New_ShiftTime where Shift='" & cboshift.Text & "' "
    r.Open StrRecord, MainConn, adOpenStatic
    'cboshift.Clear
   
        cbofrmtime.AddItem r![Fromtime]
        cbototime.AddItem r![Totime]
     
    r.Close
    Set r = Nothing
End Sub

Private Sub cboshift_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub cbototime_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdShow_Click()
If Len(txtdate) = 0 Then
MsgBox "Insert date", vbInformation, "Inform"
txtdate.SetFocus
End If
If Len(cbofrmtime) = 0 Then
MsgBox "Select From date", vbInformation, "Inform"
frmtime.SetFocus
End If
If Len(cbototime) = 0 Then
MsgBox "Select To date", vbInformation, "Inform"
Totime.SetFocus
End If
On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

   Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    MainConn.BeginTrans
    


MainComm.CommandText = "delete from Emp_Daily_Transport where dailydate='" & txtdate & "' and comid=" & CompanyID & ""
MainComm.Execute


 MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Daily_Transport(ComID,DailyDate,EmpCode,TrInMin,TrInMax,TrOutMin,TrOutMax)" _
            & " SELECT " & CompanyID & ",'" & txtdate & "', dbo.Emp_Daily_Attendance.EmpCode, 'N','N','Y','N'" _
            & " FROM  dbo.Emp_Daily_Attendance INNER JOIN" _
            & " dbo.Employee_Information ON dbo.Emp_Daily_Attendance.ComID = dbo.Employee_Information.ComID AND" _
            & " dbo.Emp_Daily_Attendance.EmpCode = dbo.Employee_Information.EmployeeCode INNER JOIN" _
            & " dbo.new_Bus_Stop ON dbo.Employee_Information.BusStop = dbo.new_Bus_Stop.BusStop" _
            & " WHERE     (dbo.Emp_Daily_Attendance.TimeOut BETWEEN '" & cbofrmtime & "' AND '" & cbototime & "')" _
            & " AND (dbo.Emp_Daily_Attendance.DailyDate = '" & txtdate & "') AND (dbo.Emp_Daily_Attendance.BusAvail = 'Y') AND (dbo.Employee_Information.WStatus in ('W','F'));"
        
MainComm.Execute

MainComm.CommandText = "update  dbo.Emp_Daily_Attendance set dbo.Emp_Daily_Attendance.TransAllow=dbo.new_Bus_Stop.minrateW" _
                      & " FROM         dbo.Emp_Daily_Attendance INNER JOIN" _
                      & " dbo.Employee_Information ON dbo.Emp_Daily_Attendance.ComID = dbo.Employee_Information.ComID AND" _
                      & " dbo.Emp_Daily_Attendance.EmpCode = dbo.Employee_Information.EmployeeCode INNER JOIN" _
                      & " dbo.new_Bus_Stop ON dbo.Employee_Information.BusStop = dbo.new_Bus_Stop.BusStop" _
                      & " WHERE     (dbo.Emp_Daily_Attendance.TimeOut BETWEEN '" & cbofrmtime & "' AND '" & cbototime & "') AND" _
                      & " (dbo.Emp_Daily_Attendance.DailyDate = '" & txtdate & "') AND (dbo.Emp_Daily_Attendance.BusAvail = 'Y') AND (dbo.Employee_Information.WStatus in ('W','F'))"

MainComm.Execute






   
MainConn.CommitTrans

MsgBox "Updated successfully"


ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        MainConn.RollbackTrans
        Screen.MousePointer = vbDefault
        Err.Number = 0
    Exit Sub
    End If

'    CrystalReport1.ReportFileName = ReportPath + "emp attend id.rpt"
'    CrystalReport1.PrintReport

'    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Transport_Bill;"
'    MainComm.Execute



End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
End Sub

Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub Form_Load()
Set r = New Recordset
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    
    Mysql = "Select Shift From New_ShiftTime"
    MainComm.CommandText = Mysql
    Set r = MainComm.Execute
    cboshift.Clear
    While Not r.EOF
        cboshift.AddItem r.Fields("Shift")
        r.MoveNext
    Wend
    r.Close
    Set r = Nothing
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub txtdate_LostFocus()
  If Len(txtdate) = 0 Then Exit Sub
  txtdate.Text = FormatDate(txtdate)
End Sub
