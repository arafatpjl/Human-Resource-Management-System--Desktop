VERSION 5.00
Begin VB.Form frmEmpExtraDayEntryN 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7306
   ClientLeft      =   2639
   ClientTop       =   1820
   ClientWidth     =   6006
   ControlBox      =   0   'False
   Icon            =   "frmEmpExtraDayEntryN.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7306
   ScaleWidth      =   6006
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   4365
      Left            =   120
      TabIndex        =   25
      Top             =   1740
      Width           =   5775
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
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   1530
         Width           =   3525
      End
      Begin VB.ListBox lstDate 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1066
         ItemData        =   "frmEmpExtraDayEntryN.frx":0442
         Left            =   3870
         List            =   "frmEmpExtraDayEntryN.frx":0444
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   19
         Top             =   2700
         Width           =   1665
      End
      Begin VB.TextBox txtName 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   2040
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   16
         Top             =   1920
         Width           =   3495
      End
      Begin VB.ComboBox cboMonth 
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
         ItemData        =   "frmEmpExtraDayEntryN.frx":0446
         Left            =   2040
         List            =   "frmEmpExtraDayEntryN.frx":0448
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   360
         Width           =   3525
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
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   750
         Width           =   3525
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
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   1140
         Width           =   3525
      End
      Begin VB.TextBox txtDesig 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   2040
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   17
         Top             =   2310
         Width           =   3495
      End
      Begin VB.TextBox txtJoinDate 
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   2040
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   18
         Top             =   2700
         Width           =   1635
      End
      Begin VB.TextBox txtPeriod 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   10
         Top             =   3930
         Width           =   3495
      End
      Begin VB.TextBox txtPayDay 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   8
         Top             =   3090
         Width           =   1635
      End
      Begin VB.TextBox txtTiffDay 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   9
         Top             =   3480
         Width           =   1635
      End
      Begin VB.Label Label9 
         Caption         =   "Employee Code"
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
         Height          =   255
         Left            =   120
         TabIndex        =   45
         Top             =   1530
         Width           =   1335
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1800
         TabIndex        =   44
         Top             =   1530
         Width           =   255
      End
      Begin VB.Label Label13 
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
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   1800
         TabIndex        =   43
         Top             =   1920
         Width           =   255
      End
      Begin VB.Label Label17 
         Caption         =   "Name"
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
         Height          =   255
         Left            =   120
         TabIndex        =   42
         Top             =   1920
         Width           =   525
      End
      Begin VB.Label Label29 
         Caption         =   "Month Name"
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
         Height          =   255
         Left            =   120
         TabIndex        =   41
         Top             =   360
         Width           =   1245
      End
      Begin VB.Label Label13 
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
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   1800
         TabIndex        =   40
         Top             =   360
         Width           =   255
      End
      Begin VB.Label Label13 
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
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   1800
         TabIndex        =   39
         Top             =   750
         Width           =   255
      End
      Begin VB.Label Label58 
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   38
         Top             =   750
         Width           =   1245
      End
      Begin VB.Label Label59 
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   37
         Top             =   1140
         Width           =   1455
      End
      Begin VB.Label Label60 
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1800
         TabIndex        =   36
         Top             =   1140
         Width           =   255
      End
      Begin VB.Label Label1 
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   35
         Top             =   2310
         Width           =   1305
      End
      Begin VB.Label Label13 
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
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   1800
         TabIndex        =   34
         Top             =   2310
         Width           =   255
      End
      Begin VB.Label Label2 
         Caption         =   "Joining Date"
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
         Height          =   255
         Left            =   120
         TabIndex        =   33
         Top             =   2700
         Width           =   1305
      End
      Begin VB.Label Label13 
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
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   1800
         TabIndex        =   32
         Top             =   2700
         Width           =   255
      End
      Begin VB.Label Label3 
         Caption         =   "Extra Work Period"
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
         Height          =   255
         Left            =   120
         TabIndex        =   31
         Top             =   3930
         Width           =   1605
      End
      Begin VB.Label Label4 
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1800
         TabIndex        =   30
         Top             =   3930
         Width           =   255
      End
      Begin VB.Label Label5 
         Caption         =   "Total Extra Days"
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
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   3090
         Width           =   1545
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1800
         TabIndex        =   28
         Top             =   3090
         Width           =   255
      End
      Begin VB.Label Label8 
         Caption         =   "Tiffin Sub Days"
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
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   27
         Top             =   3480
         Width           =   1605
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1800
         TabIndex        =   26
         Top             =   3480
         Width           =   255
      End
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Save"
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
      Left            =   4680
      TabIndex        =   11
      ToolTipText     =   "Click for Save Record"
      Top             =   6600
      Width           =   885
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
      Left            =   3720
      TabIndex        =   12
      ToolTipText     =   "Click for Form Close"
      Top             =   6600
      Width           =   855
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
      Caption         =   "&Delete"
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
      Height          =   375
      Left            =   2760
      TabIndex        =   13
      ToolTipText     =   "Delete Record"
      Top             =   6600
      Width           =   885
   End
   Begin VB.CommandButton cmdSummary 
      BackColor       =   &H00C0C000&
      Caption         =   "Su&mmary"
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
      TabIndex        =   14
      Top             =   6600
      Width           =   1065
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00C0C000&
      Caption         =   "Pre&view"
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
      Left            =   360
      TabIndex        =   15
      Top             =   6600
      Width           =   1035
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
      Left            =   120
      TabIndex        =   21
      Top             =   1110
      Width           =   5775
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
         Left            =   1920
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   915
      End
      Begin VB.OptionButton optWorker 
         Caption         =   "Workers"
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
         Height          =   255
         Left            =   630
         TabIndex        =   0
         Top             =   240
         Width           =   1155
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
         Left            =   2910
         TabIndex        =   2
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
         Left            =   4110
         TabIndex        =   3
         Top             =   240
         Width           =   1035
      End
   End
   Begin VB.CommandButton cmdExtra 
      BackColor       =   &H00C0C000&
      Caption         =   "E&xtra Days"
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
      TabIndex        =   20
      Top             =   7800
      Width           =   1215
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   1095
      Index           =   2
      Left            =   0
      TabIndex        =   24
      Top             =   6240
      Width           =   7095
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Emp Extra Day Entry"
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
      Left            =   210
      TabIndex        =   23
      Top             =   360
      Width           =   3060
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   1095
      Index           =   1
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   7095
   End
End
Attribute VB_Name = "frmEmpExtraDayEntryN"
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

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
StrRecord = "SELECT Name,JoiningDate,Designation FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtName.Text = "  " & r![Name]
  txtdesig.Text = "  " & r![Designation]
  txtJoinDate.Text = Format(r![JoiningDate], cnstDtFrmtI)
End If
r.Close

txtPayDay.Text = "0"
txtTiffDay.Text = "0"
txtPeriod.Text = ""
cmdDelete.Enabled = False
lstDate.Enabled = True
For i = 0 To lstDate.ListCount - 1
  If lstDate.Selected(i) = True Then lstDate.Selected(i) = False
Next i

StrRecord = "SELECT ExtDay,TiffinDay,ExtPeriod FROM Emp_Monthly_Extra_Day WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
          & " AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtPayDay.Text = r![ExtDay]
  txtTiffDay.Text = r![TiffinDay]
  txtPeriod.Text = IIf(IsNull(r![ExtPeriod]), "", r![ExtPeriod])
  cmdDelete.Enabled = True
  lstDate.Enabled = False
End If
r.Close

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If
Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboMonth_Click()
  If Len(cboMonth) = 0 Then Exit Sub
  
  lstDate.Clear
  Set r = New ADODB.Recordset
  StrRecord = "SELECT A.prDate FROM Daily_Process_Status A INNER JOIN New_Month_Name B ON A.prMonth = B.MonthSL AND A.prYear = B.YearName" _
            & " WHERE A.prYear = '" & PeriodYear & "' AND B.MonthName = '" & cboMonth.Text & "' ORDER BY A.prDate;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      lstDate.AddItem Format(r![prDate], cnstDtFrmtI)
      r.MoveNext
    Loop
  End If
  r.Close
  Set r = Nothing
End Sub
Private Sub cboMonth_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboSubDept_Click()
  cboEmpCode.Clear
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboSubDept_LostFocus()
    If Len(cboSubDept) = 0 Then Exit Sub
    cboEmpCode.Clear
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      Do Until r.EOF
        cboEmpCode.AddItem r![EmployeeCode]
        r.MoveNext
      Loop
    End If
    r.Close
    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub
Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub
Private Sub cmdDelete_Click()

If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
  MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
  Exit Sub
End If
If Len(cboMonth) = 0 Then
  MsgBox "Select Month Name", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub

Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & cboMonth.Text & "') AND ([EntryStatus]='A') AND ([Year]='" & PeriodYear & "')" _
          & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Salary already Updated", vbCritical, cnstMsgInfo
  Exit Sub
End If
r.Close

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 1
MainConn.BeginTrans


MainComm.CommandText = "SET NOCOUNT ON Insert Into Emp_Monthly_Extra_Day_DelEdit Select ComID,dtMonth,dtYear,EmpCode,ExtDay,TiffinDay,ExtPeriod,DeptName,SubDept," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() FROM Emp_Monthly_Extra_Day WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
      & " AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Monthly_Extra_Day WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
      & " AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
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
       
txtName.Text = ""
txtdesig.Text = ""
txtJoinDate.Text = ""
txtPayDay.Text = "0"
txtTiffDay.Text = "0"
txtPeriod.Text = ""
cboEmpCode.SetFocus

For i = 0 To lstDate.ListCount - 1
  If lstDate.Selected(i) = True Then lstDate.Selected(i) = False
Next i

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdPreview_Click()

If Len(cboMonth) = 0 Then
  MsgBox "Select Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
'If Len(cboDept) = 0 Then
'  MsgBox "Select Department", vbInformation, cnstMsgInfo
'  cboDept.SetFocus
'  Exit Sub
'End If

On Error GoTo ErrorHandler
'Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans


MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Pay_Advice;"
MainComm.Execute

'StrRecord = "SELECT dtMonth,dtYear,EmpCode,ExtDay,TiffinDay,ExtPeriod,DeptName,SubDept,Emp_Monthly_Extra_Day.ComID FROM Emp_Monthly_Extra_Day INNER JOIN Employee_Information ON Emp_Monthly_Extra_Day.COMID=Employee_Information.COMID AND Emp_Monthly_Extra_Day.EMPCODE=Employee_Information.EMPLOYEECODE" _
'          & " WHERE ((dtMonth='" & cboMonth.Text & "') AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (Emp_Monthly_Extra_Day.ComID=" & CompanyID & ") AND (Employee_Information.WSTATUS='" & FrameCategory.Tag & "'));"
'r.Open StrRecord, MainConn, adOpenStatic
StrRecord = "SELECT dtMonth,dtYear,EmpCode,ExtDay,TiffinDay,ExtPeriod,DeptName,SubDept,Emp_Monthly_Extra_Day.ComID FROM Emp_Monthly_Extra_Day INNER JOIN Employee_Information ON Emp_Monthly_Extra_Day.COMID=Employee_Information.COMID AND Emp_Monthly_Extra_Day.EMPCODE=Employee_Information.EMPLOYEECODE" _
          & " WHERE ((dtMonth='" & cboMonth.Text & "') AND (dtYear='" & PeriodYear & "') AND (Emp_Monthly_Extra_Day.ComID=" & CompanyID & ") AND (Employee_Information.WSTATUS='" & FrameCategory.Tag & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Pay_Advice([Month],[Year],EmpCode,AttDay,ExtDay,TiffinDay,Dept,[Section],ExtPeriod) VALUES('" & r![dtmonth] & "'," _
          & " '" & r![dtyear] & "','" & r![empcode] & "'," & r![ComID] & "," & r![ExtDay] & "," & r![TiffinDay] & ",'" & r![DeptName] & "','" & r![subdept] & "','" & r![ExtPeriod] & "');"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

StrRecord = "SELECT Dept FROM Temp_Pay_Advice GROUP BY Dept;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

If Len(cboDept) > 0 And Len(cboSubDept) = 0 Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Pay_Advice WHERE Dept <>'" & cboDept.Text & "';"
  MainComm.Execute
End If

If Len(cboSubDept) > 0 Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Pay_Advice WHERE [Section] <>'" & cboSubDept.Text & "';"
  MainComm.Execute
End If

StrRecord = "SELECT Temp_Pay_Advice.EmpCode,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Designation,Employee_Information.WStatus" _
          & " FROM Employee_Information INNER JOIN Temp_Pay_Advice ON (Employee_Information.EmployeeCode = Temp_Pay_Advice.EmpCode)" _
          & " AND (Employee_Information.ComID = Temp_Pay_Advice.AttDay);"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Pay_Advice SET EmpName='" & r![Name] & "',JoinDate='" & r![JoiningDate] & "'," _
          & " Desig='" & r![Designation] & "',Wstatus='" & r![WSTATUS] & "' WHERE EmpCode='" & r![empcode] & "';"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Pay_Advice SET ComName='" & FindCompName(CompanyID) & "',Address='" & FindCompAddress(CompanyID) & "';"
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

Screen.MousePointer = vbDefault
'-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    
If Len(cboDept.Text) = 0 And Len(cboSubDept) = 0 Then
Set Report = Appl.OpenReport(ReportPath & "pay advice otAll.rpt")
'CrystalReport1.ReportFileName = ReportPath + "pay advice otAll.rpt"
Else
Set Report = Appl.OpenReport(ReportPath & "pay advice ot.rpt")
'CrystalReport1.ReportFileName = ReportPath + "pay advice ot.rpt"
End If
Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdSave_Click()

If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
  MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
  Exit Sub
End If

If Len(cboMonth) = 0 Then
  MsgBox "Select Month Name", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If
If CSng(txtPayDay.Text) < 0 Then
  MsgBox "Invalid Payable Day", vbCritical, cnstMsgInfo
  txtPayDay.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & cboMonth.Text & "') AND ([Year]='" & PeriodYear & "') AND (EntryStatus='A')" _
          & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Salary already Updated", vbCritical, cnstMsgInfo
  Exit Sub
End If
r.Close

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
DeleteRow = 0
MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Monthly_Extra_Day WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
      & " AND (dtMonth='" & cboMonth.Text & "') AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
MainComm.Execute

For i = 0 To lstDate.ListCount - 1
  If lstDate.Selected(i) = True Then
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET ExtraOT = '1900-01-01 01:00:00',DeleteRow=" & DeleteRow & ",UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE()" _
          & " WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate = '" & Format(lstDate.List(i), cnstDtFrmtQ) & "') AND (ComID = " & CompanyID & "));"
  Else
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Attendance SET ExtraOT = '1900-01-01 00:00:00' WHERE ((EmpCode='" & cboEmpCode.Text & "') AND (DailyDate = '" & Format(lstDate.List(i), cnstDtFrmtQ) & "') AND (ComID = " & CompanyID & "));"
  End If
  MainComm.Execute
Next i

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Monthly_Extra_Day(ComID,dtMonth,dtYear,EmpCode,ExtDay,TiffinDay,ExtPeriod,DeptName,SubDept,DeleteRow,UserId,IDNo,EntryDate,EntryTime)" _
      & " VALUES(" & CompanyID & ",'" & cboMonth.Text & "','" & PeriodYear & "','" & cboEmpCode.Text & "'," & CSng(txtPayDay.Text) & "," _
      & " " & CSng(txtTiffDay.Text) & ",'" & txtPeriod.Text & "','" & cboDept.Text & "','" & cboSubDept.Text & "'," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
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

txtName.Text = ""
txtdesig.Text = ""
txtJoinDate.Text = ""
txtPayDay.Text = "0"
txtTiffDay.Text = "0"
txtPeriod.Text = ""
cboEmpCode.SetFocus

For i = 0 To lstDate.ListCount - 1
  If lstDate.Selected(i) = True Then lstDate.Selected(i) = False
Next i

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdSummary_Click()

If Len(cboMonth) = 0 Then
  MsgBox "Select Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If Len(cboDept) = 0 Then
  MsgBox "Select Department", vbInformation, cnstMsgInfo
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

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Pay_Advice;"
MainComm.Execute

StrRecord = "SELECT dtMonth,dtYear,Sum(ExtDay) AS TExtDay,Sum(TiffinDay) AS TTiffDay,DeptName,SubDept FROM Emp_Monthly_Extra_Day" _
          & " WHERE ComID=" & CompanyID & " GROUP BY dtMonth,dtYear,DeptName,SubDept HAVING ((dtMonth='" & cboMonth.Text & "')" _
          & " AND (dtYear='" & PeriodYear & "') AND (DeptName='" & cboDept.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Pay_Advice([Month],[Year],ExtDay,TiffinDay,Dept,SubDept) VALUES('" & r![dtmonth] & "'," _
          & " '" & r![dtyear] & "'," & r![TExtDay] & "," & r![TTiffDay] & ",'" & r![DeptName] & "','" & r![subdept] & "');"
    MainComm.Execute
    r.MoveNext
  Loop
End If
r.Close

StrRecord = "SELECT Dept FROM Temp_Pay_Advice GROUP BY Dept;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Pay_Advice SET ComName='" & FindCompName(CompanyID) & "',Address='" & FindCompAddress(CompanyID) & "';"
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

Screen.MousePointer = vbDefault
'-----Dim Appl As New CRAXDRT.Application
'-----Dim Report As New CRAXDRT.Report
    Set Report = Appl.OpenReport(ReportPath & "\pay adv summary ot.rpt")
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'CrystalReport1.ReportFileName = ReportPath + "pay adv summary ot.rpt"
'CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Monthly Extra Days Entry"
  
  '''---------
  
'  Set r = New ADODB.Recordset
'StrRecord = "SELECT DelStatus FROM Sys_User_Name WHERE Userid='" & bytUserID & "';"
'r.Open StrRecord, MainConn, adOpenStatic
'If r![DelStatus] = 1 Then
'  cmdDelete.Enabled = True
'  Else
'   cmdDelete.Enabled = False
'   End If
  '''----------------
  
  FrameCategory.Tag = "F"
  
  prcMonthName cboMonth
  DeptName cboDept
  
  Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SREditIO,Staff FROM Sys_User_Name WHERE Userid='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    ''optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![JRmgt] = 1 Then
    optJrMgt.Enabled = True
    Else
    optJrMgt.Enabled = False
    End If
    If r![SREditIO] = 1 Then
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
'    optJrMgt.Enabled = False
'    optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 3 Then
'    optJrMgt.Enabled = False
'    optSrMgt.Enabled = False
'
'
'  End If
  ' prcConReport CrystalReport1
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpExtraDayEntry = Nothing
End Sub

Private Sub lstDate_ItemCheck(Item As Integer)
  Dim strPeriod As String
  txtPayDay.Text = "0"
  txtPeriod.Text = ""

  strPeriod = ""
  For i = 0 To lstDate.ListCount - 1
    If lstDate.Selected(i) = True Then
      txtPayDay.Text = CInt(txtPayDay.Text) + 1
      ''If chkNight.Value = 1 Then
      ''  strPeriod = strPeriod + Left(Trim(lstDate.List(i)), 2) + "(N),"
      ''Else
        strPeriod = strPeriod + Left(Trim(lstDate.List(i)), 2) + ","
      ''End If
    End If
  Next i
  
  If Len(strPeriod) > 0 Then strPeriod = Mid(strPeriod, 1, Len(strPeriod) - 1)
  txtPeriod.Text = strPeriod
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

Private Sub txtPeriod_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtPeriod_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub txtPeriod_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtPeriod_LostFocus()
  txtPeriod.Text = Trim(UCase(txtPeriod.Text))
End Sub
Private Sub txtDesig_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtJoinDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtName_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtPayDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtPayDay_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub txtPayDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtPayDay_LostFocus()
  If Len(txtPayDay) = 0 Then txtPayDay.Text = "0"
End Sub
Private Sub txtTiffDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTiffDay_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub txtTiffDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtTiffDay_LostFocus()
  If Len(txtTiffDay) = 0 Then txtTiffDay.Text = "0"
End Sub
