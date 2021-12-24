VERSION 5.00
Begin VB.Form frmRptRecruitment 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6565
   ClientLeft      =   3211
   ClientTop       =   2366
   ClientWidth     =   5486
   ControlBox      =   0   'False
   Icon            =   "frmRptRecruitment.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6565
   ScaleWidth      =   5486
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkTemp 
      Caption         =   "Show Temp Left Only."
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
      Height          =   221
      Left            =   234
      TabIndex        =   38
      TabStop         =   0   'False
      Top             =   5590
      Width           =   2119
   End
   Begin VB.CheckBox chkAll 
      Caption         =   "Show All Employee Between Joining Date"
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
      Height          =   481
      Left            =   2860
      TabIndex        =   37
      TabStop         =   0   'False
      Top             =   5278
      Width           =   2093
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
      Height          =   550
      Left            =   240
      TabIndex        =   5
      Top             =   1469
      Width           =   5055
      Begin VB.OptionButton optAll 
         Caption         =   "Summary"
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
         Left            =   2880
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   180
         Width           =   1215
      End
      Begin VB.OptionButton optDept 
         Caption         =   "Department Wise Detail"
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
         Left            =   240
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   180
         Value           =   -1  'True
         Width           =   2415
      End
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
      Height          =   555
      Left            =   240
      TabIndex        =   26
      Tag             =   "W"
      Top             =   910
      Width           =   5057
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
         Left            =   247
         TabIndex        =   30
         Top             =   240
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
         Left            =   2444
         TabIndex        =   29
         Top             =   240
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
         Left            =   3640
         TabIndex        =   28
         Top             =   240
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
         Left            =   1482
         TabIndex        =   27
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Height          =   3302
      Left            =   240
      TabIndex        =   10
      Top             =   1859
      Width           =   5055
      Begin VB.ComboBox cboCompany 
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
         Left            =   2158
         Sorted          =   -1  'True
         TabIndex        =   33
         Top             =   2834
         Width           =   2769
      End
      Begin VB.ComboBox cboMachine 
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
         Left            =   2158
         Sorted          =   -1  'True
         TabIndex        =   31
         Top             =   2444
         Width           =   2769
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
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   360
         Width           =   2775
      End
      Begin VB.TextBox txtTo 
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
         Height          =   315
         Left            =   2160
         TabIndex        =   14
         Top             =   1989
         Width           =   2743
      End
      Begin VB.TextBox txtFrom 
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
         Height          =   315
         Left            =   2160
         TabIndex        =   13
         Top             =   1560
         Width           =   2743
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
         Height          =   286
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   767
         Width           =   2775
      End
      Begin VB.ComboBox cboDesig 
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
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1157
         Width           =   2775
      End
      Begin VB.Label Label12 
         Caption         =   "From Outside Company"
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
         Left            =   117
         TabIndex        =   36
         Top             =   2834
         Width           =   1872
      End
      Begin VB.Label Label10 
         Caption         =   "Process / Machine"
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
         Left            =   117
         TabIndex        =   35
         Top             =   2444
         Width           =   1560
      End
      Begin VB.Label Label8 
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
         Height          =   260
         Left            =   1920
         TabIndex        =   34
         Top             =   2834
         Width           =   260
      End
      Begin VB.Label Label7 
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
         Height          =   260
         Left            =   1920
         TabIndex        =   32
         Top             =   2444
         Width           =   260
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
         Left            =   120
         TabIndex        =   25
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label6 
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
         Left            =   1920
         TabIndex        =   24
         Top             =   360
         Width           =   255
      End
      Begin VB.Label lblSubDept 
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
         TabIndex        =   23
         Top             =   767
         Width           =   1455
      End
      Begin VB.Label Label6 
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
         Left            =   1920
         TabIndex        =   22
         Top             =   767
         Width           =   255
      End
      Begin VB.Label lblFrDate 
         Caption         =   "From Joining Date"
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
         Left            =   117
         TabIndex        =   21
         Top             =   1560
         Width           =   1781
      End
      Begin VB.Label lblFrom1 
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
         Left            =   1920
         TabIndex        =   20
         Top             =   1560
         Width           =   255
      End
      Begin VB.Label Label11 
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
         Height          =   255
         Left            =   1920
         TabIndex        =   19
         Top             =   1989
         Width           =   255
      End
      Begin VB.Label lblToDate 
         Caption         =   "To Joining Date"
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
         Left            =   117
         TabIndex        =   18
         Top             =   1989
         Width           =   1794
      End
      Begin VB.Label Label6 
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
         Left            =   1920
         TabIndex        =   17
         Top             =   1157
         Width           =   255
      End
      Begin VB.Label Label2 
         Caption         =   "Designation"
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
         TabIndex        =   16
         Top             =   1157
         Width           =   1455
      End
   End
   Begin VB.CheckBox chkInsurance 
      Caption         =   "Insurance"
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
      Height          =   221
      Left            =   2340
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   5122
      Visible         =   0   'False
      Width           =   1785
   End
   Begin VB.CheckBox chkLeft 
      Caption         =   "Show Final Left Only."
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
      Height          =   247
      Left            =   240
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   5265
      Width           =   2041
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
      Height          =   360
      Left            =   3270
      TabIndex        =   1
      Top             =   6045
      Width           =   1695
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
      Height          =   360
      Left            =   1740
      TabIndex        =   2
      Top             =   6045
      Width           =   1215
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   702
      Left            =   0
      TabIndex        =   9
      Top             =   5889
      Width           =   5538
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Recruitment Report"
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
      Left            =   286
      TabIndex        =   8
      Top             =   234
      Width           =   3471
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   819
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   5538
   End
End
Attribute VB_Name = "frmRptRecruitment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub

Private Sub chkAll_Click()
  chkLeft_Click
End Sub

Private Sub chkLeft_Click()
  If chkLeft.Value = 1 Then
    lblFrDate.Caption = "From Final Left Date"
    lblToDate.Caption = "To Final Left Date"
  ElseIf chkTemp.Value = 1 Then
    lblFrDate.Caption = "From Card Close Date"
    lblToDate.Caption = "To Card Close Date"
  Else
    lblFrDate.Caption = "From Joining Date"
    lblToDate.Caption = "To Joining Date"
  End If
End Sub

Private Sub chkLeft_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkTemp_Click()
  chkLeft_Click
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()
    Dim V_BeginDate As String
    Dim V_EndDate As String

''    If optDept.Value = True And Len(cboDept) = 0 Then
''      MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
''      cboDept.SetFocus
''      Exit Sub
''    End If
    If Len(txtFrom) = 0 Then
      MsgBox "Enter From Joining Date", vbInformation, cnstMsgInfo
      txtFrom.SetFocus
      Exit Sub
    End If
    If Len(txtTo) = 0 Then
      MsgBox "Enter To Joining Date", vbInformation, cnstMsgInfo
      txtTo.SetFocus
      Exit Sub
    End If

    V_BeginDate = Format(txtFrom, cnstDtFrmtQ)
    V_EndDate = Format(txtTo, cnstDtFrmtQ)

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Employee_Information;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Recruit_Information;"
            MainComm.Execute
            If optAll.Value = True Then
              If chkAll.Value = 1 Then
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Recruit_Information(Department,Section,TotalEmp,ComName,Address)" _
                    & " SELECT Employee_Information.Department,Employee_Information.Section,Count(Employee_Information.EmployeeCode)AS TotalEmp," _
                    & " Company_Information.Name,Company_Information.Address FROM Employee_Information INNER JOIN Company_Information ON" _
                    & " Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                    & " AND Employee_Information.JoiningDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "' AND Employee_Information.WStatus = '" & FrameCategory.Tag & "'" _
                    & " GROUP BY Employee_Information.Department,Employee_Information.Section,Company_Information.Name," _
                    & " Company_Information.Address ORDER BY Employee_Information.Department,Employee_Information.Section;"
                    
''              ElseIf chkLeft.Value = 1 Then
''                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Recruit_Information(Department,Section,TotalEmp,ComName,Address)" _
''                    & " SELECT Employee_Information.Department,Employee_Information.Section,Count(Employee_Information.EmployeeCode)AS TotalEmp," _
''                    & " Company_Information.Name,Company_Information.Address FROM Employee_Information INNER JOIN Company_Information ON" _
''                    & " Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
''                    & " AND Employee_Information.LeftDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "'" _
''                    & " AND Employee_Information.MLeft = 1 AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' GROUP BY Employee_Information.Department,Employee_Information.Section,Company_Information.Name," _
''                    & " Company_Information.Address ORDER BY Employee_Information.Department,Employee_Information.Section;"
''
''            ElseIf chkTemp.Value = 1 Then
''                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Recruit_Information(Department,Section,TotalEmp,ComName,Address)" _
''                    & " SELECT Employee_Information.Department,Employee_Information.Section,Count(Employee_Information.EmployeeCode)AS TotalEmp," _
''                    & " Company_Information.Name,Company_Information.Address FROM Employee_Information INNER JOIN Company_Information ON" _
''                    & " Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
''                    & " AND Employee_Information.DiscDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "'" _
''                    & " AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' GROUP BY Employee_Information.Department,Employee_Information.Section,Company_Information.Name," _
''                    & " Company_Information.Address ORDER BY Employee_Information.Department,Employee_Information.Section;"
              
              Else
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Recruit_Information(Department,Section,TotalEmp,ComName,Address)" _
                    & " SELECT Employee_Information.Department,Employee_Information.Section,Count(Employee_Information.EmployeeCode)AS TotalEmp," _
                    & " Company_Information.Name,Company_Information.Address FROM Employee_Information INNER JOIN Company_Information ON" _
                    & " Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                    & " AND Employee_Information.JoiningDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "'" _
                    & " AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' AND Employee_Information.MLeft = 0 GROUP BY Employee_Information.Department,Employee_Information.Section," _
                    & " Company_Information.Name,Company_Information.Address ORDER BY Employee_Information.Department,Employee_Information.Section;"
              End If
            Else
              If chkAll.Value = 1 Then
                    If cboDept.Text <> "" And cboSubDept.Text = "" Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.LeftDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.Department='" & cboDept.Text & "' AND Employee_Information.JoiningDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "'" _
                            & " AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' ORDER BY Employee_Information.EmployeeCode;"
                    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.LeftDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.Department='" & cboDept.Text & "' AND Employee_Information.Section='" & cboSubDept.Text & "' AND Employee_Information.JoiningDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "'" _
                            & " AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' ORDER BY Employee_Information.EmployeeCode;"
                    Else
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.LeftDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.JoiningDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "' AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' ORDER BY Employee_Information.EmployeeCode;"
                    End If
                    
              ElseIf chkLeft.Value = 1 Then
                    If cboDept.Text <> "" And cboSubDept.Text = "" Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.LeftDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.Department='" & cboDept.Text & "' AND Employee_Information.LeftDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "'" _
                            & " AND Employee_Information.MLeft = 1 AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' ORDER BY Employee_Information.EmployeeCode;"
                    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.LeftDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.Department='" & cboDept.Text & "' AND Employee_Information.Section='" & cboSubDept.Text & "' AND Employee_Information.LeftDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "'" _
                            & " AND Employee_Information.MLeft = 1 AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' ORDER BY Employee_Information.EmployeeCode;"
                    Else
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.LeftDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.LeftDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "' AND Employee_Information.MLeft = 1 AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' ORDER BY Employee_Information.EmployeeCode;"
                    End If
                
              ElseIf chkTemp.Value = 1 Then
                    If cboDept.Text <> "" And cboSubDept.Text = "" Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.DiscDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.Department='" & cboDept.Text & "' AND Employee_Information.DiscDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "' AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' ORDER BY Employee_Information.EmployeeCode;"
                    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.DiscDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.Department='" & cboDept.Text & "' AND Employee_Information.Section='" & cboSubDept.Text & "' AND Employee_Information.DiscDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "'" _
                            & " AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' ORDER BY Employee_Information.EmployeeCode;"
                    Else
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.DiscDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.DiscDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "' AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' ORDER BY Employee_Information.EmployeeCode;"
                    End If
                
              Else
                    If cboDept.Text <> "" And cboSubDept.Text = "" Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.LeftDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.Department='" & cboDept.Text & "' AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' AND Employee_Information.MLeft = 0 AND Employee_Information.JoiningDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "'" _
                            & " ORDER BY Employee_Information.EmployeeCode;"
                    ElseIf cboDept.Text <> "" And cboSubDept.Text <> "" Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.LeftDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID=" & CompanyID & "" _
                            & " AND Employee_Information.Department='" & cboDept.Text & "' AND Employee_Information.Section='" & cboSubDept.Text & "' AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' AND Employee_Information.MLeft = 0" _
                            & " AND Employee_Information.JoiningDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "' ORDER BY Employee_Information.EmployeeCode;"
                    Else
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(EmployeeCode,Name,FathersName,BirthDate,Designation,District,Department,Section,ComName,Address,JoiningDate,CurrRate,Experience,Process,WStatus,MLeft,LeftDate)" _
                            & " SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName,Employee_Information.BirthDate,Employee_Information.Designation,Employee_Information.District,Employee_Information.Department," _
                            & " Employee_Information.Section,Company_Information.Name,Company_Information.Address,Employee_Information.JoiningDate,Employee_Information.CurrRate,Employee_Information.Process,Employee_Information.ProcessCat,Employee_Information.WStatus," _
                            & " Employee_Information.MLeft,Employee_Information.LeftDate FROM Employee_Information INNER JOIN Company_Information ON Employee_Information.ComID = Company_Information.ID WHERE Employee_Information.ComID = " & CompanyID & "" _
                            & " AND Employee_Information.JoiningDate BETWEEN '" & V_BeginDate & "' AND '" & V_EndDate & "' AND Employee_Information.WStatus = '" & FrameCategory.Tag & "' AND Employee_Information.MLeft = 0 ORDER BY Employee_Information.EmployeeCode;"
                    End If
              End If
              MainComm.Execute
                
              MainComm.CommandText = "UPDATE A SET A.Sex = SUBSTRING(B.Sex,1,1),A.WStatus = B.WStatus,A.MLeft = B.MLeft FROM Temp_Employee_Information A INNER JOIN Employee_Information B ON A.EmployeeCode = B.EmployeeCode;"
              MainComm.Execute
            End If
    
            If boJRMgt = False Then
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Employee_Information WHERE Left(EmployeeCode,2)='JR';"
                MainComm.Execute
            End If
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.Process = B.ProcessCat,A.CompName = B.CompName FROM Temp_Employee_Information A INNER JOIN Employee_Information B ON A.EmployeeCode = B.EmployeeCode;"
            MainComm.Execute
            
            ''If optDept.Value = True Then
              If Len(cboDesig.Text) > 0 Then
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Employee_Information WHERE Designation <> '" & cboDesig.Text & "';"
                MainComm.Execute
              End If
              If Len(cboMachine) > 0 Then
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Employee_Information WHERE Process IS NULL OR Process NOT IN ('" & cboMachine.Text & "');"
                MainComm.Execute
              End If
              If Len(cboCompany) > 0 Then
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Employee_Information WHERE CompName IS NULL OR CompName NOT IN ('" & cboCompany.Text & "');"
                MainComm.Execute
              End If
            ''End If
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Employee_Information SET EntryDate = '" & V_BeginDate & "',MLDate = '" & V_EndDate & "';"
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

If optAll.Value = True Then
  Set Report = Appl.OpenReport(ReportPath & "\recruit information.rpt")
ElseIf chkLeft.Value = 1 Then
  Set Report = Appl.OpenReport(ReportPath & "\recruit info detail final left.rpt")
ElseIf chkTemp.Value = 1 Then
  Set Report = Appl.OpenReport(ReportPath & "\recruit info detail temp left.rpt")
Else
''    If chkInsurance.Value = 0 Then
''      Set Report = Appl.OpenReport(ReportPath & "\recruit information detail.rpt")
''    Else
      Set Report = Appl.OpenReport(ReportPath & "\recruit information detail.rpt")
''    End If
End If
'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'CrystalReport1.PrintReport
Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
  Set r = New ADODB.Recordset
  StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId = '" & bytUserID & "';"
  r.Open StrRecord, MainConn, adOpenStatic
    
  If r![Worker] = 1 Then optWorker.Enabled = True Else optWorker.Enabled = False
  If r![JRmgt] = 1 Then optJrMgt.Enabled = True Else optJrMgt.Enabled = False
  If r![SRmgt] = 1 Then optSrMgt.Enabled = True Else optSrMgt.Enabled = False
  If r![Staff] = 1 Then optStaff.Enabled = True Else optStaff.Enabled = False
  r.Close
   
  MDIfrmMain.lblCaption.Caption = "Report - Recruitment Information"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"

  Call DeptName(cboDept)
  Call Designation(cboDesig)
  Call Company(cboCompany)
  Call MachineName(cboMachine)
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptRecruitment = Nothing
End Sub

Private Sub optJrMgt_Click()
  FrameCategory.Tag = "J"
  boJRMgt = True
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

Private Sub txtFrom_GotFocus()
'  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFrom_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtFrom_LostFocus()
  txtFrom.Text = FormatDate(txtFrom)
End Sub
Private Sub txtTo_GotFocus()
'  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTo_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtTo_LostFocus()
  txtTo.Text = FormatDate(txtTo)
End Sub

