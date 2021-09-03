VERSION 5.00
Begin VB.Form frmEmpTransportEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8021
   ClientLeft      =   6981
   ClientTop       =   2119
   ClientWidth     =   5850
   ControlBox      =   0   'False
   Icon            =   "frmEmpTransportEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8021
   ScaleWidth      =   5850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkIn 
      Caption         =   "In"
      Height          =   225
      Left            =   5160
      TabIndex        =   42
      Top             =   1770
      Width           =   465
   End
   Begin VB.TextBox txtTime 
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
      Left            =   4230
      MaxLength       =   5
      TabIndex        =   6
      Top             =   1740
      Width           =   855
   End
   Begin VB.CheckBox chkAll 
      Caption         =   "Allow All Stopage."
      ForeColor       =   &H00800080&
      Height          =   225
      Left            =   4080
      TabIndex        =   40
      Top             =   2160
      Width           =   1605
   End
   Begin VB.ComboBox cboBusStop 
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
      Left            =   1560
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   2130
      Width           =   2400
   End
   Begin VB.CommandButton cmdPreview 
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
      Height          =   375
      Left            =   2880
      TabIndex        =   20
      Top             =   7440
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      Caption         =   "Transport Out"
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
      Height          =   915
      Left            =   4110
      TabIndex        =   37
      Top             =   5790
      Width           =   1545
      Begin VB.CheckBox chkOutMax 
         Caption         =   "Max. Rate"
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
         TabIndex        =   16
         Top             =   570
         Width           =   1155
      End
      Begin VB.CheckBox chkOutMin 
         Caption         =   "Min. Rate"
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
         TabIndex        =   15
         Top             =   270
         Width           =   1155
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Transport In"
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
      Height          =   915
      Left            =   4110
      TabIndex        =   36
      Top             =   4470
      Width           =   1545
      Begin VB.CheckBox chkInMax 
         Caption         =   "Max. Rate"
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
         TabIndex        =   14
         Top             =   570
         Width           =   1155
      End
      Begin VB.CheckBox chkInMin 
         Caption         =   "Min. Rate"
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
         TabIndex        =   13
         Top             =   270
         Width           =   1155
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
      Left            =   930
      TabIndex        =   4
      Tag             =   "W"
      Top             =   1080
      Width           =   4695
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
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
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
         Left            =   3540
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
         Left            =   2340
         TabIndex        =   2
         Top             =   240
         Width           =   1035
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
         Left            =   1380
         TabIndex        =   1
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdAddEmp 
      BackColor       =   &H00C0C000&
      Caption         =   "&Add Present Emp."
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
      Left            =   1350
      TabIndex        =   21
      Top             =   4140
      Width           =   1515
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
      Caption         =   "&Delete"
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
      Left            =   1560
      TabIndex        =   19
      Top             =   7440
      Width           =   1215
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   2970
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   34
      Top             =   6720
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
      Left            =   2940
      TabIndex        =   12
      Top             =   4140
      Width           =   1065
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
      Left            =   210
      TabIndex        =   22
      Top             =   4140
      Width           =   1065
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
      Height          =   2028
      ItemData        =   "frmEmpTransportEntry.frx":000C
      Left            =   210
      List            =   "frmEmpTransportEntry.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   33
      Top             =   4560
      Width           =   3795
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   3690
      Width           =   2385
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   2910
      Width           =   4065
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   2520
      Width           =   4065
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
      Left            =   1590
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   3300
      Width           =   2385
   End
   Begin VB.TextBox txtDate 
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
      Left            =   1590
      TabIndex        =   5
      Top             =   1740
      Width           =   1875
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Update"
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
      Left            =   240
      TabIndex        =   17
      Top             =   7440
      Width           =   1215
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
      Left            =   4200
      TabIndex        =   18
      Top             =   7440
      Width           =   1215
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Daily Transport Entry"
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
      Left            =   195
      TabIndex        =   45
      Top             =   240
      Width           =   3225
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   44
      Top             =   7080
      Width           =   6975
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   0
      Left            =   0
      TabIndex        =   43
      Top             =   0
      Width           =   6975
   End
   Begin VB.Label Label4 
      Caption         =   "Time : "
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
      Left            =   3630
      TabIndex        =   41
      Top             =   1740
      Width           =   585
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
      Index           =   5
      Left            =   1350
      TabIndex        =   39
      Top             =   2130
      Width           =   255
   End
   Begin VB.Label Label3 
      Caption         =   "Bus Stopage"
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
      TabIndex        =   38
      Top             =   2130
      Width           =   1185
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
      Left            =   2340
      TabIndex        =   35
      Top             =   6750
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
      Index           =   0
      Left            =   1350
      TabIndex        =   32
      Top             =   2910
      Width           =   255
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
      TabIndex        =   31
      Top             =   2910
      Width           =   975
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
      TabIndex        =   30
      Top             =   2520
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
      Left            =   1350
      TabIndex        =   29
      Top             =   2520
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
      TabIndex        =   28
      Top             =   3690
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
      Index           =   2
      Left            =   1350
      TabIndex        =   27
      Top             =   3690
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
      TabIndex        =   26
      Top             =   3300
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
      Index           =   3
      Left            =   1350
      TabIndex        =   25
      Top             =   3300
      Width           =   255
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
      Index           =   4
      Left            =   1350
      TabIndex        =   24
      Top             =   1740
      Width           =   255
   End
   Begin VB.Label Label2 
      Caption         =   "Date"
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
      Top             =   1740
      Width           =   765
   End
End
Attribute VB_Name = "frmEmpTransportEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    SubDeptName cboSubDept, cboDept
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub cboEmpCode_Click()
    If Len(cboEmpCode) = 0 Then Exit Sub
    cboToCode.Text = cboEmpCode.Text
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDept_Click()
    cboEmpCode.Clear
    cboToCode.Clear
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub cboSubDept_LostFocus()
    If Len(cboSubDept) = 0 Then Exit Sub
    cboEmpCode.Clear
    cboToCode.Clear
    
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

Private Sub cboToCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub chkAll_Click()
    If ChKALL.Value = 1 Then cboBusStop.ListIndex = -1
End Sub

Private Sub cmdAdd_Click()
    If Len(cboEmpCode) = 0 Or Len(cboToCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    
    Set r = New ADODB.Recordset
    
    If Len(cboBusStop) = 0 Then
        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='" & FrameCategory.Tag & "') AND (MLeave=0) AND (MLeft=0) AND (BusAvail='Y')) GROUP BY EmployeeCode" _
            & " HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
    Else
        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='" & FrameCategory.Tag & "') AND (MLeave=0) AND (MLeft=0) AND (BusAvail='Y')" _
            & " AND (BusStop='" & cboBusStop.Text & "')) GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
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

Private Sub cmdAddEmp_Click()

Dim strTime1 As String, strTime2 As String

If Len(txtDate) = 0 Then
  MsgBox "Enter Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If (Len(txtTime) > 0 Or FrameCategory.Tag = "W") And Len(cboSubDept) = 0 Then
  MsgBox "Select Sub Dept.", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

Screen.MousePointer = vbHourglass
Set r = New ADODB.Recordset

If Len(txtTime) = 0 Then
  If Len(cboBusStop) = 0 Then
'    If optWorker.Value = True Then
    If Len(cboDept) = 0 And Len(cboSubDept) = 0 Then
      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "')" _
                & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
    ElseIf Len(cboDept) > 0 And Len(cboSubDept) = 0 Then
      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "')" _
                & " AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
    Else ''If Len(cboDept) > 0 And Len(cboSubDept) > 0 Then
      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
    End If
'    ElseIf optStaff.Value = True Then
'      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Left(Employee_Information.EmployeeCode,3)='STF') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
'    ElseIf optJrMgt.Value = True Then
'      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
'    ElseIf optSrMgt.Value = True Then
'      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
'    End If
  Else
'    If optWorker.Value = True Then
    If Len(cboDept) = 0 And Len(cboSubDept) = 0 Then
      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                & " AND (Employee_Information.MLeave = 0) AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "')" _
                & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
    ElseIf Len(cboDept) > 0 And Len(cboSubDept) = 0 Then
      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                & " AND (Employee_Information.BusStop='" & cboBusStop.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
    Else
      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
    End If
'    ElseIf optStaff.Value = True Then
'      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Left(Employee_Information.EmployeeCode,3)='STF')" _
'                & " AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "')" _
'                & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
'    ElseIf optJrMgt.Value = True Then
'      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
'    ElseIf optSrMgt.Value = True Then
'      StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
'    End If
  End If

Else
  
  strTime1 = Format(txtTime.Text, "HH:mm")
  strTime2 = Format(DateAdd("n", 15, CDate(strTime1)), "HH:mm")
  strTime1 = Format(DateAdd("n", -15, strTime1), "HH:mm")
  
  If Len(cboBusStop) = 0 Then
'    If optWorker.Value = True Then
      If chkIn.Value = 1 Then
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "')" _
                  & " AND (Emp_Daily_Attendance.TimeIn BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
      Else
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "')" _
                  & " AND (Emp_Daily_Attendance.TimeOut BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
      End If
'    ElseIf optStaff.Value = True Then
'      If chkIn.Value = 1 Then
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Left(Employee_Information.EmployeeCode,3)='STF')" _
'                  & " AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.Section = '" & cboSubDept.Text & "')" _
'                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      Else
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Left(Employee_Information.EmployeeCode,3)='STF')" _
'                  & " AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.Section = '" & cboSubDept.Text & "')" _
'                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeOut BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      End If
'    ElseIf optJrMgt.Value = True Then
'      If chkIn.Value = 1 Then
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "')" _
'                  & " AND (Emp_Daily_Attendance.TimeIn BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      Else
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "')" _
'                  & " AND (Emp_Daily_Attendance.TimeOut BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      End If
'    ElseIf optSrMgt.Value = True Then
'      If chkIn.Value = 1 Then
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "')" _
'                  & " AND (Emp_Daily_Attendance.TimeIn BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      Else
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "')" _
'                  & " AND (Emp_Daily_Attendance.TimeOut BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      End If
'    End If
  Else
'    If optWorker.Value = True Then
      If chkIn.Value = 1 Then
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "')" _
                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
      Else
        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "')" _
                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeOut BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
      End If
'    ElseIf optStaff.Value = True Then
'      If chkIn.Value = 1 Then
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Left(Employee_Information.EmployeeCode,3)='STF')" _
'                  & " AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "')" _
'                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      Else
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Left(Employee_Information.EmployeeCode,3)='STF')" _
'                  & " AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "')" _
'                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeOut BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      End If
'    ElseIf optJrMgt.Value = True Then
'      If chkIn.Value = 1 Then
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "')" _
'                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      Else
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "')" _
'                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeOut BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      End If
'    ElseIf optSrMgt.Value = True Then
'      If chkIn.Value = 1 Then
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "')" _
'                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      Else
'        StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
'                  & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
'                  & " AND (Employee_Information.MLeave = 0)  AND (Employee_Information.BusAvail='Y') AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
'                  & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Employee_Information.BusStop='" & cboBusStop.Text & "')" _
'                  & " AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeOut BETWEEN '" & strTime1 & "' AND '" & strTime2 & "'));"
'      End If
'    End If
  End If
End If
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    lstEmpCode.AddItem r![empcode]
    txtTotal.Text = CStr(lstEmpCode.ListCount)
    r.MoveNext
  Loop
End If
r.Close
Set r = Nothing
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdDelete_Click()
Dim strYear As String, strMonth As String

        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
If Len(txtDate) = 0 Then
  MsgBox "Enter Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If lstEmpCode.ListCount = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

strYear = Format(CDate(txtDate.Text), "YYYY")
strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))

Call Validity(txtDate, True)
If VAREXIT = 1 Then Exit Sub

If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

Set r = New ADODB.Recordset
If optSrMgt.Value = False Then
  StrRecord = "SELECT DeptName,SubDeptName FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
    Exit Sub
  End If
  r.Close
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 1
MainConn.BeginTrans

lstEmpCode.ListIndex = -1
For intI = 1 To lstEmpCode.ListCount
  lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET TransAllow=0 WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
  
  MainComm.CommandText = "SET NOCOUNT ON Insert Into Emp_Daily_Transport_DelEdit Select ComID,DailyDate,EmpCode,TrInMin,TrInMax,TrOutMin,TrOutMax," & DeleteRow & ",'" & strUser & "','" & getComName & "','" & Date & "',GETDATE() from Emp_Daily_Transport WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
  
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_Transport WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
  MainComm.Execute
Next intI

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

lstEmpCode.Clear
txtTotal.Text = ""
cboEmpCode.ListIndex = -1
cboToCode.ListIndex = -1
cboEmpCode.SetFocus
Screen.MousePointer = vbDefault
MsgBox "Successfully Deleted", vbInformation, cnstMsgQ
Set r = Nothing
End Sub
Private Sub cmdPreview_Click()

Dim strDate As String

If Len(txtDate) = 0 Then
  MsgBox "Enter Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
  cboDept.SetFocus
  Exit Sub
End If
If Len(cboSubDept) = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

strDate = Format(txtDate.Text, cnstDtFrmtQ)

On Error GoTo ErrorHandler
'Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Leave_Register;"
MainComm.Execute

If optWorker.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(FrDate,EmpCode,EmpName,JoinDate,DeptName,SubDept,EmpDesig,ComName,ComAdd,SubHeader,DayHalf,Remarks,ELAvail,ELDue)SELECT Emp_Daily_Transport.DailyDate,Emp_Daily_Transport.EmpCode," _
        & " Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.[Section],Employee_Information.Designation,Emp_Daily_Transport.TrInMin,Emp_Daily_Transport.TrInMax,Emp_Daily_Transport.TrOutMin," _
        & " Emp_Daily_Transport.TrOutMax,Employee_Information.BusStop,new_Bus_Stop.MINRATEW ,new_Bus_Stop.MAXRATEW  FROM Emp_Daily_Transport INNER JOIN Employee_Information ON Emp_Daily_Transport.ComID = Employee_Information.ComID" _
        & " AND Emp_Daily_Transport.EmpCode = Employee_Information.EmployeeCode INNER JOIN new_Bus_Stop ON Emp_Daily_Transport.ComID = new_Bus_Stop.ComID AND Employee_Information.BusStop = new_Bus_Stop.BusStop WHERE (Emp_Daily_Transport.DailyDate = '" & strDate & "')" _
        & " AND (Emp_Daily_Transport.ComID = " & CompanyID & ") AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.[Section] = '" & cboSubDept.Text & "') AND (Employee_Information.BusAvail = 'Y')" _
        & " AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "') AND (Employee_Information.MLeft = 0) AND (Employee_Information.MLeave = 0);"
ElseIf optStaff.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(FrDate,EmpCode,EmpName,JoinDate,DeptName,SubDept,EmpDesig,ComName,ComAdd,SubHeader,DayHalf,Remarks,ELAvail,ELDue)SELECT Emp_Daily_Transport.DailyDate,Emp_Daily_Transport.EmpCode," _
        & " Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.[Section],Employee_Information.Designation,Emp_Daily_Transport.TrInMin,Emp_Daily_Transport.TrInMax,Emp_Daily_Transport.TrOutMin," _
        & " Emp_Daily_Transport.TrOutMax,Employee_Information.BusStop,new_Bus_Stop.MinRateST,new_Bus_Stop.MaxRateST FROM Emp_Daily_Transport INNER JOIN Employee_Information ON Emp_Daily_Transport.ComID = Employee_Information.ComID" _
        & " AND Emp_Daily_Transport.EmpCode = Employee_Information.EmployeeCode INNER JOIN new_Bus_Stop ON Emp_Daily_Transport.ComID = new_Bus_Stop.ComID AND Employee_Information.BusStop = new_Bus_Stop.BusStop WHERE (Emp_Daily_Transport.DailyDate = '" & strDate & "')" _
        & " AND (Emp_Daily_Transport.ComID = " & CompanyID & ") AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.[Section] = '" & cboSubDept.Text & "') AND (Employee_Information.BusAvail = 'Y')" _
        & " AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "') AND (Employee_Information.MLeft = 0) AND (Employee_Information.MLeave = 0);"
ElseIf optJrMgt.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(FrDate,EmpCode,EmpName,JoinDate,DeptName,SubDept,EmpDesig,ComName,ComAdd,SubHeader,DayHalf,Remarks,ELAvail,ELDue)SELECT Emp_Daily_Transport.DailyDate,Emp_Daily_Transport.EmpCode," _
        & " Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.[Section],Employee_Information.Designation,Emp_Daily_Transport.TrInMin,Emp_Daily_Transport.TrInMax,Emp_Daily_Transport.TrOutMin," _
        & " Emp_Daily_Transport.TrOutMax,Employee_Information.BusStop,new_Bus_Stop.MinRateJR,new_Bus_Stop.MaxRateJR FROM Emp_Daily_Transport INNER JOIN Employee_Information ON Emp_Daily_Transport.ComID = Employee_Information.ComID" _
        & " AND Emp_Daily_Transport.EmpCode = Employee_Information.EmployeeCode INNER JOIN new_Bus_Stop ON Emp_Daily_Transport.ComID = new_Bus_Stop.ComID AND Employee_Information.BusStop = new_Bus_Stop.BusStop WHERE (Emp_Daily_Transport.DailyDate = '" & strDate & "')" _
        & " AND (Emp_Daily_Transport.ComID = " & CompanyID & ") AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.[Section] = '" & cboSubDept.Text & "') AND (Employee_Information.BusAvail = 'Y')" _
        & " AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "') AND (Employee_Information.MLeft = 0) AND (Employee_Information.MLeave = 0);"
ElseIf optSrMgt.Value = True Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Leave_Register(FrDate,EmpCode,EmpName,JoinDate,DeptName,SubDept,EmpDesig,ComName,ComAdd,SubHeader,DayHalf,Remarks,ELAvail,ELDue)SELECT Emp_Daily_Transport.DailyDate,Emp_Daily_Transport.EmpCode," _
        & " Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.[Section],Employee_Information.Designation,Emp_Daily_Transport.TrInMin,Emp_Daily_Transport.TrInMax,Emp_Daily_Transport.TrOutMin," _
        & " Emp_Daily_Transport.TrOutMax,Employee_Information.BusStop,new_Bus_Stop.MinRateSR,new_Bus_Stop.MaxRateSR FROM Emp_Daily_Transport INNER JOIN Employee_Information ON Emp_Daily_Transport.ComID = Employee_Information.ComID" _
        & " AND Emp_Daily_Transport.EmpCode = Employee_Information.EmployeeCode INNER JOIN new_Bus_Stop ON Emp_Daily_Transport.ComID = new_Bus_Stop.ComID AND Employee_Information.BusStop = new_Bus_Stop.BusStop WHERE (Emp_Daily_Transport.DailyDate = '" & strDate & "')" _
        & " AND (Emp_Daily_Transport.ComID = " & CompanyID & ") AND (Employee_Information.Department = '" & cboDept.Text & "') AND (Employee_Information.[Section] = '" & cboSubDept.Text & "') AND (Employee_Information.BusAvail = 'Y')" _
        & " AND (Employee_Information.WStatus = '" & FrameCategory.Tag & "') AND (Employee_Information.MLeft = 0) AND (Employee_Information.MLeave = 0);"
End If
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDays = 0,CLDays = 0,SLDays = 0;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET SLDays = [ELAvail] WHERE ComName = 'Y';" 'TrInMin
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET SLDays = ([SLDays]+[ELDue]) WHERE ComAdd = 'Y';" 'TrInMax
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET ELDays = [SLDays];"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET SLDays = 0;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET SLDays = [ELAvail] WHERE SubHeader = 'Y';" 'TrOutMin
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET SLDays = [SLDays]+[ELDue] WHERE DayHalf = 'Y';" 'TrOutMax
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET CLDays = [SLDays];"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Leave_Register SET SLDays=([ELDays]+[CLDays]),ComName='" & FindCompName(CompanyID) & "',ComAdd='" & FindCompAddress(CompanyID) & "',SubHeader = '" & UCase("Date : " & txtDate.Text) & "';"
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

'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
    Set Report = Appl.OpenReport(ReportPath & "emp trans allow.rpt")
    
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'CrystalReport1.ReportFileName = ReportPath + "emp trans allow.rpt"
'CrystalReport1.PrintReport
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdRemoveAll_Click()
  lstEmpCode.Clear
  txtTotal.Text = ""
End Sub
Private Sub cmdSave_Click()

Dim strYear As String, strMonth As String, curTrAllow As Currency
    
    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
            Exit Sub
    End If
    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
        Exit Sub
    End If
    If lstEmpCode.ListCount = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
        Exit Sub
    End If
    
    If chkInMin.Value = 1 And chkInMax.Value = 1 Then chkInMax.Value = 0
    If chkOutMin.Value = 1 And chkOutMax.Value = 1 Then chkOutMax.Value = 0
    
    If chkInMin.Value = 1 Then chkInMin.Tag = "Y" Else chkInMin.Tag = "N"
    If chkInMax.Value = 1 Then chkInMax.Tag = "Y" Else chkInMax.Tag = "N"
    If chkOutMin.Value = 1 Then chkOutMin.Tag = "Y" Else chkOutMin.Tag = "N"
    If chkOutMax.Value = 1 Then chkOutMax.Tag = "Y" Else chkOutMax.Tag = "N"

    strYear = Format(CDate(txtDate.Text), "YYYY")
    strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
    Call Validity(txtDate, True)
    If VAREXIT = 1 Then Exit Sub
    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    Set r = New ADODB.Recordset
    If optSrMgt.Value = False Then
        StrRecord = "SELECT DeptName,SubDeptName FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "') AND (EntryStatus='A')" _
            & " AND (ComID=" & CompanyID & ")) GROUP BY DeptName,SubDeptName HAVING ((DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
        Exit Sub
        End If
        r.Close
    End If
  
    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans

    lstEmpCode.ListIndex = -1
        For intI = 1 To lstEmpCode.ListCount
            lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
            curTrAllow = 0
            
            StrRecord = "SELECT new_Bus_Stop.MinRateW,new_Bus_Stop.MaxRateW,new_Bus_Stop.MinRateST,new_Bus_Stop.MaxRateST,new_Bus_Stop.MinRateJR,new_Bus_Stop.MaxRateJR,new_Bus_Stop.MinRateSR,new_Bus_Stop.MaxRateSR" _
                & " FROM Employee_Information INNER JOIN new_Bus_Stop ON Employee_Information.ComID = new_Bus_Stop.ComID AND Employee_Information.BusStop = new_Bus_Stop.BusStop" _
                & " WHERE ((Employee_Information.EmployeeCode = '" & lstEmpCode.Text & "') AND (Employee_Information.ComID = " & CompanyID & ") AND (Employee_Information.BusAvail = 'Y'));"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                If optWorker.Value = True Then
                    If chkInMin.Value = 1 Then curTrAllow = curTrAllow + r![MinRateW]
                    If chkInMax.Value = 1 Then curTrAllow = curTrAllow + r![MaxRateW]
                    If chkOutMin.Value = 1 Then curTrAllow = curTrAllow + r![MinRateW]
                    If chkOutMax.Value = 1 Then curTrAllow = curTrAllow + r![MaxRateW]
                ElseIf optStaff.Value = True Then
                    If chkInMin.Value = 1 Then curTrAllow = curTrAllow + r![MinRateST]
                    If chkInMax.Value = 1 Then curTrAllow = curTrAllow + r![MaxRateST]
                    If chkOutMin.Value = 1 Then curTrAllow = curTrAllow + r![MinRateST]
                    If chkOutMax.Value = 1 Then curTrAllow = curTrAllow + r![MaxRateST]
                ElseIf optJrMgt.Value = True Then
                    If chkInMin.Value = 1 Then curTrAllow = curTrAllow + r![MinRateJR]
                    If chkInMax.Value = 1 Then curTrAllow = curTrAllow + r![MaxRateJR]
                    If chkOutMin.Value = 1 Then curTrAllow = curTrAllow + r![MinRateJR]
                    If chkOutMax.Value = 1 Then curTrAllow = curTrAllow + r![MaxRateJR]
                ElseIf optSrMgt.Value = True Then
                    If chkInMin.Value = 1 Then curTrAllow = curTrAllow + r![MinRateSR]
                    If chkInMax.Value = 1 Then curTrAllow = curTrAllow + r![MaxRateSR]
                    If chkOutMin.Value = 1 Then curTrAllow = curTrAllow + r![MinRateSR]
                    If chkOutMax.Value = 1 Then curTrAllow = curTrAllow + r![MaxRateSR]
                End If
            End If
            r.Close
            DeleteRow = 2
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET TransAllow=" & curTrAllow & " WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance_Manual SET TransAllow=" & curTrAllow & " WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON Insert Into Emp_Daily_Transport_DelEdit Select ComID,DailyDate,EmpCode,TrInMin,TrInMax,TrOutMin,TrOutMax," & DeleteRow & ",'" & strUser & "','" & getComName & "','" & Date & "',GETDATE() from Emp_Daily_Transport WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_Transport WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (ComID=" & CompanyID & "));"
            MainComm.Execute
            
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Daily_Transport(ComID,DailyDate,EmpCode,TrInMin,TrInMax,TrOutMin,TrOutMax,DeleteRow,UserID,IDNo,EntryDate,EntryTime)" _
                & " VALUES(" & CompanyID & ",'" & Format(txtDate.Text, cnstDtFrmtQ) & "','" & lstEmpCode.Text & "','" & chkInMin.Tag & "','" & chkInMax.Tag & "','" & chkOutMin.Tag & "','" & chkOutMax.Tag & "'," & DeleteRow & ",'" & strUser & "','" & getComName & "','" & Date & "',GETDATE());"
            MainComm.Execute
        Next intI
    MainConn.CommitTrans
ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault
        MainConn.RollbackTrans
        Err.Number = 0
        Exit Sub
    End If
    lstEmpCode.Clear
    txtTotal.Text = ""
    cboEmpCode.ListIndex = -1
    cboToCode.ListIndex = -1
    cboEmpCode.SetFocus
    Screen.MousePointer = vbDefault
    MsgBox "Successfully Updated", vbInformation, cnstMsgQ
    Set r = Nothing
End Sub
Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub

Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Daily Transport Entry"
  
  '''--------------
'  Set r = New ADODB.Recordset
'StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
'r.Open StrRecord, MainConn, adOpenStatic
'If r![Editstatus] = 1 Then
'  cmdSave.Enabled = True
'  Else
'  cmdSave.Enabled = False
'  End If
'  If r![DelStatus] = 1 Then
'  cmdDelete.Enabled = True
'  Else
'  cmdDelete.Enabled = False
'  End If
'r.Close

'''''''-------------------------------

  addBusStop cboBusStop
  DeptName cboDept
  ' prcConReport CrystalReport1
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
'  If boSRMgt = False And CompanyID = 1 Then
'    optJrMgt.Enabled = False
'    optSrMgt.Enabled = False
'  ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'  ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'  End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpTransportEntry = Nothing
End Sub
Private Sub lstEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode <> vbKeyDelete Then Exit Sub
  If lstEmpCode.ListIndex >= 0 Then
    lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
    txtTotal.Text = CStr(lstEmpCode.ListCount)
  End If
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

Private Sub txtDate_GotFocus()
'  SendKeys "{Home}+{End}"
End Sub
Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub txtDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtDate_LostFocus()
  If Len(txtDate) = 0 Then Exit Sub
  txtDate.Text = FormatDate(txtDate)
End Sub
Private Sub txtTime_GotFocus()
'  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTime_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtTime_LostFocus()
  If Len(txtTime) = 0 Then Exit Sub
  txtTime.Text = frmtTime(txtTime)
End Sub
