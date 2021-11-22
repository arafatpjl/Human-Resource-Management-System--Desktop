VERSION 5.00
Begin VB.Form frmRptEmpJoinLetter 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8970
   ClientLeft      =   2964
   ClientTop       =   2509
   ClientWidth     =   5512
   ControlBox      =   0   'False
   Icon            =   "frmRptEmpJoinLetter.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8970
   ScaleWidth      =   5512
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox ChkPACE 
      Caption         =   "PACE Participants"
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
      Left            =   3450
      TabIndex        =   46
      Top             =   7320
      Width           =   1755
   End
   Begin VB.CheckBox chkold 
      Caption         =   "Old"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   1920
      TabIndex        =   44
      Top             =   7680
      Width           =   1215
   End
   Begin VB.CheckBox chkapprentice 
      Caption         =   "Apprentice"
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
      Left            =   1920
      TabIndex        =   43
      Top             =   7320
      Width           =   1215
   End
   Begin VB.CheckBox chkBID 
      Caption         =   "Label : BEPZA ID"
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
      Left            =   210
      TabIndex        =   37
      Top             =   7830
      Visible         =   0   'False
      Width           =   1545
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
      Left            =   150
      TabIndex        =   34
      Tag             =   "W"
      Top             =   1110
      Width           =   5145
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
         Left            =   1830
         TabIndex        =   1
         Top             =   240
         Width           =   945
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
         Left            =   4020
         TabIndex        =   3
         Top             =   240
         Width           =   1035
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
         Left            =   2820
         TabIndex        =   2
         Top             =   240
         Width           =   1035
      End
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
         Left            =   540
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   1065
      End
   End
   Begin VB.CheckBox chkVotID 
      Caption         =   "Voter ID Card"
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
      Left            =   210
      TabIndex        =   15
      Top             =   7290
      Visible         =   0   'False
      Width           =   1545
   End
   Begin VB.CheckBox chkStaff 
      Caption         =   "Staff Joining Letter"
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
      Left            =   210
      TabIndex        =   16
      Top             =   7560
      Visible         =   0   'False
      Width           =   1725
   End
   Begin VB.Frame Frame1 
      Height          =   3975
      Left            =   60
      TabIndex        =   33
      Top             =   3240
      Width           =   1695
      Begin VB.OptionButton Opt_Transfer 
         Caption         =   "Transfer Later"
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
         Height          =   210
         Left            =   120
         TabIndex        =   45
         Top             =   3600
         Width           =   1455
      End
      Begin VB.OptionButton OptPersonal 
         Caption         =   "File Cover"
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
         Height          =   210
         Left            =   120
         TabIndex        =   39
         Top             =   3302
         Width           =   1455
      End
      Begin VB.OptionButton optbook 
         Caption         =   "Book"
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
         TabIndex        =   38
         Top             =   2977
         Width           =   1335
      End
      Begin VB.OptionButton optBusCard 
         Caption         =   "Bus Card"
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
         Height          =   285
         Left            =   120
         TabIndex        =   35
         Top             =   2670
         Width           =   1305
      End
      Begin VB.OptionButton optBlankInOutTime 
         Caption         =   "Blank In && Out Time Entry"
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
         Height          =   465
         Left            =   120
         TabIndex        =   14
         Top             =   2220
         Width           =   1365
      End
      Begin VB.OptionButton optVoterList 
         Caption         =   "Emp. Voter List"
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
         Height          =   285
         Left            =   120
         TabIndex        =   11
         Top             =   1080
         Width           =   1395
      End
      Begin VB.OptionButton optSheetBE 
         Caption         =   "Blank Attend. Sheet (Extra)"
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
         Height          =   405
         Left            =   120
         TabIndex        =   13
         Top             =   1800
         Width           =   1305
      End
      Begin VB.OptionButton optSheetB 
         Caption         =   "Blank Attend. Sheet."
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
         Height          =   405
         Left            =   120
         TabIndex        =   12
         Top             =   1380
         Width           =   1305
      End
      Begin VB.OptionButton optFID 
         Caption         =   "Factory ID Card"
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
         Height          =   285
         Left            =   120
         TabIndex        =   9
         Top             =   480
         Value           =   -1  'True
         Width           =   1485
      End
      Begin VB.OptionButton optBID 
         Caption         =   "BEPZA ID Card"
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
         Height          =   285
         Left            =   120
         TabIndex        =   10
         Top             =   780
         Width           =   1395
      End
      Begin VB.OptionButton optJoinLetter 
         Caption         =   "Joining Letter"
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
         Height          =   285
         Left            =   120
         TabIndex        =   8
         Top             =   180
         Width           =   1305
      End
   End
   Begin VB.ComboBox cboEmpCode 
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2580
      Width           =   3465
   End
   Begin VB.ComboBox cboToCode 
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   3000
      Width           =   3465
   End
   Begin VB.ListBox lstEmpCode 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      Columns         =   3
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   2392
      ItemData        =   "frmRptEmpJoinLetter.frx":000C
      Left            =   1830
      List            =   "frmRptEmpJoinLetter.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   26
      Top             =   3930
      Width           =   3465
   End
   Begin VB.CommandButton cmdRemoveAll 
      BackColor       =   &H00C0C000&
      Caption         =   "Re&move All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1830
      TabIndex        =   18
      Top             =   3450
      Width           =   1095
   End
   Begin VB.CommandButton cmdRemove 
      BackColor       =   &H00C0C000&
      Caption         =   "&Remove"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   3000
      TabIndex        =   19
      Top             =   3450
      Width           =   1035
   End
   Begin VB.CommandButton cmdAdd 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add to List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   4110
      TabIndex        =   17
      Top             =   3450
      Width           =   1185
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "&Generate Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3000
      TabIndex        =   20
      Top             =   8280
      Width           =   1785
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
      Height          =   375
      Left            =   1680
      TabIndex        =   21
      Top             =   8280
      Width           =   1155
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1740
      Width           =   3465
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
      Left            =   1830
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2160
      Width           =   3465
   End
   Begin VB.TextBox txtTotal 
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
      ForeColor       =   &H00000080&
      Height          =   315
      Left            =   4260
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   31
      Top             =   6540
      Width           =   1035
   End
   Begin VB.TextBox txtIssDate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   345
      Left            =   1800
      TabIndex        =   36
      Top             =   6540
      Width           =   1545
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   42
      Top             =   8040
      Width           =   5535
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Employee Joining Letter"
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
      Left            =   15
      TabIndex        =   41
      Top             =   240
      Width           =   3825
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   40
      Top             =   0
      Width           =   5535
   End
   Begin VB.Label lblTotal 
      Caption         =   "Total : "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   3600
      TabIndex        =   32
      Top             =   6540
      Width           =   615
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
      Index           =   3
      Left            =   1590
      TabIndex        =   30
      Top             =   2580
      Width           =   255
   End
   Begin VB.Label Label1 
      Caption         =   "Emp Code"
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
      Left            =   210
      TabIndex        =   29
      Top             =   2580
      Width           =   975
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
      Left            =   1590
      TabIndex        =   28
      Top             =   3000
      Width           =   255
   End
   Begin VB.Label lblTo 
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
      Left            =   720
      TabIndex        =   27
      Top             =   3000
      Width           =   435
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
      Left            =   1590
      TabIndex        =   25
      Top             =   1740
      Width           =   255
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   210
      TabIndex        =   24
      Top             =   1740
      Width           =   1095
   End
   Begin VB.Label lblSubDept 
      Caption         =   "Sub Dept."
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
      Left            =   210
      TabIndex        =   23
      Top             =   2160
      Width           =   975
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
      Left            =   1590
      TabIndex        =   22
      Top             =   2160
      Width           =   255
   End
End
Attribute VB_Name = "frmRptEmpJoinLetter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    SubDeptName cboSubDept, cboDept
End Sub

Private Sub cboEmpCode_Click()
    If Len(cboEmpCode) = 0 Then Exit Sub
    cboToCode.Text = cboEmpCode.Text
End Sub

Private Sub cboSubDept_Click()
    cboEmpCode.Clear
    cboToCode.Clear
    If Len(cboSubDept) = 0 Then Exit Sub
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            cboEmpCode.AddItem r![EmployeeCode]
            cboToCode.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
    End If
    r.Close
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub
Private Sub cmdAdd_Click()

    If Len(cboEmpCode) = 0 Or Len(cboToCode) = 0 Then
        MsgBox "Select Emp Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    If cboEmpCode.Text = cboToCode.Text Then
        lstEmpCode.AddItem cboEmpCode.Text
        txtTotal.Text = CStr(lstEmpCode.ListCount)
    Exit Sub
    End If

    Set r = New ADODB.Recordset
    If ChkPACE.Value = vbChecked Then
      StrRecord = "SELECT EmployeeCode FROM Employee_Information A INNER JOIN Employee_PACE_List B ON A.EmployeeCode = B.EmpCode AND A.ComID = B.ComID" _
                & " WHERE ((A.ComID=" & CompanyID & ") AND (A.Department='" & cboDept.Text & "') AND (A.[Section]='" & cboSubDept.Text & "') AND (A.MLeave=0) AND (A.MLeft=0)" _
                & " AND (A.WStatus = '" & FrameCategory.Tag & "') AND (B.PACE = 'Y')) GROUP BY A.EmployeeCode HAVING A.EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
    Else
      StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0) AND (WStatus = '" & FrameCategory.Tag & "'))" _
                & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
    End If
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        Do Until r.EOF
            lstEmpCode.AddItem r![EmployeeCode]
            txtTotal.Text = CStr(lstEmpCode.ListCount)
        r.MoveNext
        Loop
    End If
    r.Close
    Set r = Nothing
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    Dim intOpenRate As Integer
Dim a As String
Dim B As String
    ''  If Not (optVoterList.Value = True Or optSheetB.Value = True Or optSheetBE.Value = True) Then
    If Not optVoterList.Value = True Then
        If lstEmpCode.ListCount = 0 Then
            MsgBox "Empty Employee List", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    End If

    If optStaff.Value = True And optJoinLetter.Value = True Then chkStaff.Value = 1

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set r = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        lstEmpCode.ListIndex = -1
        If OptPersonal.Value = True Then
        
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Employee_Information;"
            MainComm.Execute
        
        For intI = 1 To lstEmpCode.ListCount
            lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
            
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Employee_Information(RegId,ComID,EmployeeCode,Name,FathersName,Age,BirthDate,Religion,PreAddress,PerAddress,NID,Phone,District,JoiningDate,Department,Section,Designation,DesigAddi,OpenRate,CurrRate,MothersName,HusbandName,Sex,Remarks " _
                                   & " ,[MLeave] ,[MLeft],[Reason],[BusStop],[BusLine],[WStatus],[BloodGroup],[EmpAttID],[BepzaID],[BusAvail],[AttOff],[ShiftID] ,[BusAvailDate] ,[AppDate],[EmpLVID],[FracPay],[FracPayOT],[LeftDate],[ImagePath],[localAddress],[Experience],[CompName],[Process],[DeleteRow],[UserName],[UserPass],[ComputerName],[EntryDate],[EntryTime]" _
                                    & " ,[MLdate]) SELECT [RegId],[ComID],[EmployeeCode],[Name],[FathersName],[Age],[BirthDate],[Religion],[PreAddress],[PerAddress],[NID],[Phone],[District],[JoiningDate],[Department],[Section],[Designation],[DesigAddi],[OpenRate],[CurrRate],[MothersName],[HusbandName],[Sex],[Remarks],[MLeave],[MLeft],[Reason],[BusStop],[BusLine],[WStatus],[BloodGroup],[EmpAttID],[BepzaID],[BusAvail]" _
                                    & " ,[AttOff],[ShiftID],[BusAvailDate],[AppDate],[EmpLVID],[FracPay],[FracPayOT],[LeftDate],[ImagePath],[localAddress],[Experience],[CompName],[Process],[DeleteRow],[UserName],[UserPass],[ComputerName],[EntryDate],[EntryTime],[MLdate] FROM Employee_Information WHERE (((Employee_Information.EmployeeCode)='" & lstEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & "));"
            MainComm.Execute
        Next intI


        ElseIf optJoinLetter.Value = True Or Opt_Transfer.Value = True Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
            MainComm.Execute

            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,PreAddress,PerAddress,JoiningDate,BirthDate,Department," _
                    & " Section,Designation,OpenRate,ComName,Address) SELECT Employee_Information.EmployeeCode,LTRIM(RTRIM(Employee_Information.Name)),Employee_Information.FathersName," _
                    & " Employee_Information.MothersName,Employee_Information.HusbandName,Employee_Information.PreAddress,Employee_Information.PerAddress,Employee_Information.JoiningDate," _
                    & " Employee_Information.AppDate,Employee_Information.Department,Employee_Information.Section,Employee_Information.Designation,Employee_Information.OpenRate," _
                    & " Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID" _
                    & " WHERE (((Employee_Information.EmployeeCode)='" & lstEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ")) " _
                    & " Order By Employee_Information.EmployeeCode ;"
                MainComm.Execute
            Next intI

            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info WHERE LEFT(EmpCode,2)='JR';"
            MainComm.Execute
  
            Dim dblOpenRate As Double
            StrRecord = "SELECT EmpCode, OpenRate,JOININGDATE FROM Temp_Emp_Detail_Info;"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    dblOpenRate = CDbl(r![OpenRate])
                    
'                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrBasic=[OpenRate]*" & V_rateBasic / 100 & ", Remarks='" & fncBanglaInWord(dblOpenRate) & "' WHERE EmpCode='" & r![EmpCode] & "';"
'                    MainComm.Execute
                    
   a = "01-dec-2013"
                    If chkold.Value = 1 Then
                      If r![JoiningDate] >= CDate(B) Then
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrBasic=([OpenRate]-560)*0.714286, Remarks='" & fncBanglaInWord(dblOpenRate) & "' WHERE EmpCode='" & r![empcode] & "';"
                    V_rateHRent = 40
                    Else
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrBasic=[OpenRate]*0.60, Remarks='" & fncBanglaInWord(dblOpenRate) & "' WHERE EmpCode='" & r![empcode] & "';"
                    V_rateHRent = 35
                    End If
                    MainComm.Execute
                    V_rateHRent = 35
                    
                    
                    a = "01-APR-2012"
                     MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrHRent=[CurrBasic]*" & V_rateHRent / 100 & ",CurrMedical=0,OpenSPAllow=0;"
                     MainComm.Execute
                     If r![JoiningDate] >= CDate(B) Then
                      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrMedical=560,OpenSPAllow=0 WHERE OpenRate>1499;"
                      MainComm.Execute
                     ElseIf r![JoiningDate] >= CDate(a) And r![JoiningDate] < CDate(B) Then
                      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrMedical=200,OpenSPAllow=100 WHERE OpenRate>1499;"
                      MainComm.Execute
                      Else
                      
                      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrMedical=150,OpenSPAllow=100 WHERE OpenRate>1499;"
                      MainComm.Execute
                      End If
                      
            
                         MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrSPAllow=[OpenRate]-([CurrBasic]+[CurrHRent]+[CurrMedical]+[OpenSPAllow]);"
                         MainComm.Execute
                    
                    
                   Else
                   
                   If optWorker.Value = 0 Then
                   MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrBasic=[OpenRate]*0.60, Remarks='" & fncBanglaInWord(dblOpenRate) & "' WHERE EmpCode='" & r![empcode] & "';"
                    MainComm.Execute
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrHRent=[OpenRate]*0.30,CurrMedical=[OpenRate]*0.1, OpenSPAllow=0;"
                    MainComm.Execute

                   Else
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrBasic=ROUND(([OpenRate]-560)*0.714286,0), Remarks='" & fncBanglaInWord(dblOpenRate) & "' WHERE EmpCode='" & r![empcode] & "';"
                    MainComm.Execute
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrHRent=ROUND(([OpenRate]-560)*0.714286*0.40,0),CurrMedical=560, OpenSPAllow=0;"
                    MainComm.Execute
                   End If
                   End If
                   
                   ' MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrMedical=[OpenRate]*0.10 WHERE OpenRate>1499;"
                    'MainComm.Execute
                
                r.MoveNext
                Loop
            End If
            r.Close

'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrHRent=[CurrBasic]*" & V_rateHRent / 100 & ",CurrMedical=0,OpenSPAllow=0;"
'            MainComm.Execute
'
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrMedical=200,OpenSPAllow=100 WHERE OpenRate>1499;"
'            MainComm.Execute
'
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrSPAllow=[OpenRate]-([CurrBasic]+[CurrHRent]+[CurrMedical]+[OpenSPAllow]);"
'            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET BirthDate = NULL WHERE BirthDate = '01-Jan-1900';"
            MainComm.Execute

        ElseIf optFID.Value = True Or optBID.Value = True Or optVoterList.Value = True Or optBusCard.Value = True Or optbook.Value = True Then
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Job_Card;"
            MainComm.Execute
            
            If optVoterList.Value = True And chkVotID.Value = 0 Then
            '''    '(1)
            '''    MainComm.CommandText = "TRUNCATE TABLE Temp_Emp_Voter_List;"
            '''    MainComm.Execute
            
            '''    StrRecord = "SELECT Salary_And_Wages.EmployeeCode,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department," _
            '''         & " Employee_Information.Section,Employee_Information.JoiningDate,Employee_Information.FathersName,Employee_Information.HusbandName" _
            '''         & " FROM Employee_Information INNER JOIN Salary_And_Wages ON (Employee_Information.EmployeeCode = Salary_And_Wages.EmployeeCode)" _
            '''         & " AND (Employee_Information.ComID = Salary_And_Wages.ComID) WHERE (((Employee_Information.ComID)=" & CompanyID & ")" _
            '''         & " AND ((Employee_Information.WStatus)='W') AND ((Salary_And_Wages.Month)='APRIL') AND ((Salary_And_Wages.Year)='2006'))" _
            '''         & " ORDER BY Employee_Information.Department,Employee_Information.[Section],Employee_Information.EmployeeCode;"
            
            '''    ''(2)
            '''    ''StrRecord = "SELECT ComID,EmployeeCode,[Name],Designation,Department,[Section],JoiningDate,FathersName,HusbandName" _
            '''              & " FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (WStatus='W') AND (MLeave=0) AND (MLeft=0) AND (JoiningDate BETWEEN '01-MAY-2006' AND '31-MAY-2006')) ORDER BY Department,[Section],EmployeeCode;"
            
            '''    ''(3)
            '''    ''StrRecord = "SELECT ComID,EmpCode,DeptName,SubDept FROM Temp_Emp_Voter_List WHERE ComID=" & CompanyID & " ORDER BY DeptName,SubDept,EmpCode;"
            '''    R.Open StrRecord, MainConn, adOpenStatic
            '''    If R.EOF = False And R.BOF = False Then
            '''      intOpenRate = 1
            '''      Do Until R.EOF
            '''        ''(1)(2)
            '''        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Voter_List(ComID,EmpCode,VoterNo,DailyDate,EmpName,EmpDesig,DeptName,SubDept,EmpStatus,SubHeder)" _
            '''              & " VALUES(" & CompanyID & ",'" & R![EmployeeCode] & "'," & intOpenRate & ",'" & R![JoiningDate] & "','" & R![Name] & "'," _
            '''              & " '" & R![Designation] & "','" & R![Department] & "','" & R![Section] & "','" & R![FathersName] & "','" & R![HusbandName] & "');"
            
            '''        ''(3)
            '''        ''MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Voter_List SET VoterNo = " & intOpenRate & " WHERE EmpCode = '" & R![EmpCode] & "';"
            '''        MainComm.Execute
            '''        intOpenRate = intOpenRate + 1
            '''        R.MoveNext
            '''      Loop
            '''    End If
            '''    R.Close
            '''

            '''    '(1)(2)
            '''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Voter_List SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "' WHERE ComID=" & CompanyID & ";"
            '''    MainComm.Execute

        ElseIf chkVotID.Value = 1 Then
            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
        
                StrRecord = "SELECT EmpCode,DailyDate,EmpName,EmpDesig,DeptName,SubDept,VoterNo FROM Temp_Emp_Voter_List WHERE ComID=" & CompanyID & " AND EmpCode='" & lstEmpCode.Text & "';"
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Job_Card(EmpCode,DailyDate,EmpName,EmpDesig,EmpStatus,DeptName,SubDept)" _
                        & " VALUES('" & r![empcode] & "','" & r![DailyDate] & "','" & r![Empname] & "','" & r![EmpDesig] & "','" & r![VoterNo] & "','" & r![DeptName] & "','" & r![subdept] & "');"
                    MainComm.Execute
                End If
                r.Close
            Next intI
        Else
            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                
                StrRecord = "SELECT EmployeeCode,LTRIM(RTRIM([Name])) as Name,Designation,Department,[Section],JoiningDate,BloodGroup, BusStop,phone From Employee_Information Where ComID=" & CompanyID & "" _
                    & " GROUP BY EmployeeCode,[Name],Designation,Department, [Section], JoiningDate, BloodGroup, BusStop ,phone HAVING EmployeeCode='" & lstEmpCode.Text & "';"
                r.Open StrRecord, MainConn, adOpenStatic
                If r.EOF = False And r.BOF = False Then

''                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Job_Card(EmpCode,DailyDate,EmpName,EmpDesig,EmpStatus,DeptName,SubDept)" _
''                        & " VALUES('" & r![EmployeeCode] & "','" & r![JoiningDate] & "','" & r![Name] & "','" & r![Designation] & "','" & r![BloodGroup] & "','" & r![Department] & "','" & r![Section] & "');"
''                    MainComm.Execute

                    If optBusCard.Value = False Then
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Job_Card(EmpCode,DailyDate,EmpName,EmpDesig,EmpStatus,DeptName,SubDept,Subheder)" _
                            & " VALUES('" & r![EmployeeCode] & "','" & r![JoiningDate] & "','" & r![Name] & "','" & r![Designation] & "','" & r![BloodGroup] & "','" & r![Department] & "','" & r![Section] & "','" & r![Phone] & "');"
                        MainComm.Execute
                    ElseIf optbook.Value = True Then
                       
                         MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Job_Card(EmpCode,DailyDate,EmpName,EmpDesig,EmpStatus,DeptName,SubDept)" _
                            & " VALUES('" & r![EmployeeCode] & "','" & r![JoiningDate] & "','" & r![Name] & "','" & r![Designation] & "','" & r![BusStop] & "','" & r![Department] & "','" & r![Section] & "');"
                        MainComm.Execute
                        
                    Else
                        
                        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Job_Card(EmpCode,DailyDate,EmpName,EmpDesig,EmpStatus,DeptName,SubDept)" _
                            & " VALUES('" & r![EmployeeCode] & "','" & r![JoiningDate] & "','" & r![Name] & "','" & r![Designation] & "','" & r![BusStop] & "','" & r![Department] & "','" & r![Section] & "');"
                        MainComm.Execute
                        
                     
                    End If
                End If
                r.Close
            Next intI
        End If
        
         
          MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Job_Card SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "';"
          MainComm.Execute
      
         
    ElseIf optSheetB.Value = True Or optSheetBE.Value = True Or optBlankInOutTime.Value = True Then
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten;"
        MainComm.Execute
  
    ''  If Len(cboSubDept) = 0 Then
    ''    StrRecord = "SELECT EmployeeCode,[Name],Designation,Department,[Section],JoiningDate From Employee_Information WHERE ((ComID=" & CompanyID & ")" _
    ''              & " AND (Department='" & cboDept.Text & "') AND (MLeave=0) AND (MLeft=0));"
    ''  Else
    ''    StrRecord = "SELECT EmployeeCode,[Name],Designation,Department,[Section],JoiningDate From Employee_Information WHERE ((ComID=" & CompanyID & ")" _
    ''              & " AND (Department='" & cboDept.Text & "') AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0));"
    ''  End If
    ''  R.Open StrRecord, MainConn, adOpenStatic
    ''  If R.EOF = False And R.BOF = False Then
    ''    Do Until R.EOF
    ''      MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Daily_Atten(EmpCode,DailyDate,EmpName,EmpDesig,DeptName,SubDept)VALUES('" & R![EmployeeCode] & "'," _
    ''            & " '" & R![JoiningDate] & "','" & R![Name] & "','" & R![Designation] & "','" & R![Department] & "','" & R![Section] & "');"
    ''      MainComm.Execute
    ''      R.MoveNext
    ''    Loop
    ''  End If
    ''  R.Close
  
        For intI = 1 To lstEmpCode.ListCount
            lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Daily_Atten(EmpCode,DailyDate,EmpName,EmpDesig,DeptName,SubDept) SELECT Employee_Information.EmployeeCode," _
                & " Employee_Information.JoiningDate,Employee_Information.Name,Employee_Information.Designation,Employee_Information.Department,Employee_Information.Section" _
                & " FROM Employee_Information WHERE (((Employee_Information.EmployeeCode)='" & lstEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & "));"
            MainComm.Execute
        Next intI

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Daily_Atten SET ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "';"
        MainComm.Execute
    
    End If
    
If ChkPACE.Value = vbChecked And optBID.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE A SET A.EmpCode = A.EmpCode + '(PACE)' FROM Temp_Emp_Job_Card A INNER JOIN Employee_PACE_List B ON A.EmpCode = B.EmpCode WHERE B.PACE = 'Y';"
  MainComm.Execute
End If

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

'With CrystalReport1
'    Report.SQLQueryString = ""
    If optJoinLetter.Value = True Then
'        report.FormulaFields(0).Text = "''": .Formulas(1) = "''": .Formulas(2) = "''"
        If chkStaff.Value = 1 Then
        
        Set Report = Appl.OpenReport(ReportPath & "rptJoiningLetterStaff.rpt")
'            .ReportFileName = ReportPath + "rptJoiningLetterStaff.rpt"
            ElseIf chkapprentice.Value = 1 Then
            
             Set Report = Appl.OpenReport(ReportPath & "rptJoiningLetterapprenticeWorker.rpt")
'            .ReportFileName = ReportPath + "rptJoiningLetterapprenticeWorker.rpt"
            ElseIf chkold.Value = 1 Then
            Set Report = Appl.OpenReport(ReportPath & "rptJoiningLetterWorkerold.rpt")
'            .ReportFileName = ReportPath + "rptJoiningLetterWorkerold.rpt"
        Else
        Set Report = Appl.OpenReport(ReportPath & "rptJoiningLetterWorker.rpt")
'            .ReportFileName = ReportPath + "rptJoiningLetterWorker.rpt"
        End If
        
        
        Report.FormulaFields(1).Text = "'" & NameBangla & "'"
        Report.FormulaFields(2).Text = "'" & AddressBangla & "'"
        Report.FormulaFields(3).Text = "'" & SignedBy & "'"
        

    ElseIf Opt_Transfer.Value = True Then
    
         
    Set Report = Appl.OpenReport(ReportPath & "rptTransferLetterWorker.rpt")
     
        Report.FormulaFields(1).Text = "'" & NameBangla & "'"
        Report.FormulaFields(2).Text = "'" & AddressBangla & "'"
        Report.FormulaFields(3).Text = "'" & SignedBy & "'"
        Report.FormulaFields(4).Text = "'" & Format(txtIssDate.Text, "dd/mm/yyyy") & "'"
        
       'Report.FormulaFields.GetItemByName("PrinDate").Text = "'" & Format(txtIssDate.Text, "dd/mm/yyyy") & "'"
        
        
    ElseIf OptPersonal.Value = True Then
    
    
    Set Report = Appl.OpenReport(ReportPath & "Attendance\rptPersonalFile.rpt")
    
'           .ReportFileName = ReportPath + "Attendance\rptPersonalFile.rpt"
        
    
    
    
    Else
'        report.FormulaFields(0).Text = "''"
        If optFID.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\rptEmpIdCard.rpt")
        
'                .ReportFileName = ReportPath + "Attendance\rptEmpIdCard.rpt"
        ElseIf optBusCard.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\rptBusID.rpt")
'            .ReportFileName = ReportPath + "Attendance\rptBusID.rpt"
            Report.FormulaFields(2).Text = "'" & txtIssDate.Text & "'"
            
        ElseIf optBID.Value = True Then
            If chkBID.Value = 0 Then
            
            Set Report = Appl.OpenReport(ReportPath & "Attendance\rptBepzaID.rpt")
'                .ReportFileName = ReportPath + "Attendance\rptBepzaID.rpt"
            Else
            Set Report = Appl.OpenReport(ReportPath & "Attendance\rptBepzaID_Label.rpt")
'                .ReportFileName = ReportPath + "Attendance\rptBepzaID_Label.rpt"
            End If
            
        
        ElseIf optbook.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\rptbook.rpt")
'          .ReportFileName = ReportPath + "Attendance\rptbook.rpt"
         
         
         
        Report.FormulaFields(1).Text = "'" & NameBangla & "'"
        Report.FormulaFields(2).Text = "'" & AddressBangla & "'"
      
           
        
        
        
        
        
        ElseIf optVoterList.Value = True Then
        
        
            'If chkVotID.Value = 0 Then
                '   .ReportFileName = ReportPath + "Attendance\voter list.rpt"
                '   .SQLQuery = "SELECT * FROM Temp_Emp_Voter_List Temp_Emp_Job_Card Where ComID =  " & CompanyID & " ORDER BY DeptName ASC, SubDept ASC, EmpCode ASC"
            'Else
            Set Report = Appl.OpenReport(ReportPath & "Attendance\voter id.rpt")
'                .ReportFileName = ReportPath + "Attendance\voter id.rpt"
            'End If
        
        
        ElseIf optSheetB.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\blank sheet.rpt")
        
'            .ReportFileName = ReportPath + "Attendance\blank sheet.rpt"
        ElseIf optSheetBE.Value = True Then
        
        Set Report = Appl.OpenReport(ReportPath & "Attendance\blank sheet extra.rpt")
'            .ReportFileName = ReportPath + "Attendance\blank sheet extra.rpt"
        ElseIf optBlankInOutTime.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "Attendance\rptBlankInOutTime.rpt")
'            .ReportFileName = ReportPath + "Attendance\rptBlankInOutTime.rpt"
        End If
    
    
    
    
    
    End If
'    .PrintReport
'    report.FormulaFields(0).Text = "''": .Formulas(1) = "''": .Formulas(2) = "''"
'End With

'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

Screen.MousePointer = vbDefault
Set r = Nothing

    If optJoinLetter.Value = True Then
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
        MainComm.Execute
    ElseIf optSheetB.Value = True Or optSheetBE.Value = True Then
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten;"
        MainComm.Execute
    End If

''  lstEmpCode.Clear
''  txtTotal.Text = ""
End Sub

Private Sub cmdRemove_Click()
    If lstEmpCode.ListIndex >= 0 Then
        lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
        txtTotal.Text = CStr(lstEmpCode.ListCount)
    End If
End Sub

Private Sub cmdRemoveAll_Click()
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub
Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Employee Joining Letter"
  
    Call DeptName(cboDept)
    ' Call prcConReport(CrystalReport1)
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJrMgt.Enabled = True
    Else
    optJrMgt.Enabled = False
    End If
    If r![SRmgt] = 1 Then
    optSrMgt.Enabled = True
    Else
    optSrMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
  
'    If boSRMgt = False And CompanyID = 1 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    End If
    txtIssDate.Text = Format(Date, cnstDtFrmtD)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptEmpJoinLetter = Nothing
End Sub

Private Sub optBID_Click()
    chkStaff.Visible = False
    chkVotID.Visible = False
    chkBID.Visible = True
End Sub

Private Sub optBlankInOutTime_Click()
    chkStaff.Visible = True
    chkVotID.Visible = False
    chkBID.Visible = False
End Sub



Private Sub optBusCard_Click()
    chkStaff.Visible = True
    chkVotID.Visible = False
    chkBID.Visible = False
End Sub

Private Sub optFID_Click()
    chkStaff.Visible = False
    chkVotID.Visible = False
    chkBID.Visible = False
End Sub

Private Sub optJoinLetter_Click()
    chkStaff.Visible = True
    chkVotID.Visible = False
    chkBID.Visible = False
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSheetB_Click()
    chkStaff.Visible = False
    chkVotID.Visible = False
    chkBID.Visible = False
End Sub
Private Sub optSheetBE_Click()
    chkStaff.Visible = False
    chkVotID.Visible = False
    chkBID.Visible = False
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

Private Sub optVoterList_Click()
    chkStaff.Visible = False
    chkVotID.Visible = True
    chkBID.Visible = False
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtIssDate_GotFocus()
    Call fncGotFocus(txtIssDate)
End Sub

Private Sub txtIssDate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtIssDate_LostFocus()
    Call FormatDate(txtIssDate)
End Sub
