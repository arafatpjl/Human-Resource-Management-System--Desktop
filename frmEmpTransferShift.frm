VERSION 5.00
Begin VB.Form frmEmpTransferShift 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7800
   ClientLeft      =   6981
   ClientTop       =   2119
   ClientWidth     =   5655
   ControlBox      =   0   'False
   Icon            =   "frmEmpTransferShift.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   5655
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkdeptemp 
      Caption         =   "Department Wise EmployeeCode"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   6.79
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   45
      Top             =   2560
      Width           =   2496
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
      Left            =   1320
      TabIndex        =   15
      Top             =   4020
      Width           =   1515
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
      Height          =   585
      Left            =   300
      TabIndex        =   39
      Tag             =   "W"
      Top             =   1014
      Width           =   5044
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
         Left            =   1590
         TabIndex        =   1
         Top             =   240
         Width           =   832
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
         Left            =   3840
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
         Left            =   2610
         TabIndex        =   2
         Top             =   240
         Width           =   988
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
         Left            =   240
         TabIndex        =   0
         Tag             =   "W"
         Top             =   240
         Value           =   -1  'True
         Width           =   1079
      End
   End
   Begin VB.CommandButton cmdBackUp 
      BackColor       =   &H00C0C000&
      Caption         =   "Back Up"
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
      Left            =   1080
      TabIndex        =   38
      Top             =   6600
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmdDefault 
      BackColor       =   &H00C0C000&
      Caption         =   "Set &Default"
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
      Left            =   4170
      TabIndex        =   14
      Top             =   6210
      Width           =   1215
   End
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00C0C000&
      Caption         =   "&Z"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   -870
      TabIndex        =   37
      Top             =   4800
      Width           =   345
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00C0C000&
      Caption         =   "Auto Update"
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
      Left            =   4170
      TabIndex        =   36
      Top             =   6660
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtDays 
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
      Left            =   180
      Locked          =   -1  'True
      TabIndex        =   32
      Top             =   6600
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txtToDate 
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
      Left            =   3780
      TabIndex        =   5
      Top             =   1840
      Width           =   1665
   End
   Begin VB.Frame Frame1 
      Caption         =   "Shift Details"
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
      Height          =   2055
      Left            =   4050
      TabIndex        =   30
      Top             =   3150
      Width           =   1425
      Begin VB.CheckBox chkclr 
         Caption         =   "Not Clear"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.47
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   40
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox txtShiftIn 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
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
         Left            =   150
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   1290
         Width           =   1125
      End
      Begin VB.ComboBox cboShiftName 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   150
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   570
         Width           =   1125
      End
      Begin VB.Label Label4 
         Caption         =   "Shift Time In : "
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
         Left            =   150
         TabIndex        =   34
         Top             =   1020
         Width           =   1215
      End
      Begin VB.Label Label3 
         Caption         =   "Shift Name : "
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
         Left            =   150
         TabIndex        =   33
         Top             =   300
         Width           =   1065
      End
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Height          =   285
      Left            =   2940
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   28
      TabStop         =   0   'False
      Top             =   6570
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
      Left            =   2910
      TabIndex        =   10
      Top             =   4020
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
      Left            =   180
      TabIndex        =   16
      Top             =   4020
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
      ItemData        =   "frmEmpTransferShift.frx":000C
      Left            =   180
      List            =   "frmEmpTransferShift.frx":000E
      Sorted          =   -1  'True
      TabIndex        =   27
      Top             =   4410
      Width           =   3795
   End
   Begin VB.ComboBox cboToCode 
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
      Left            =   1560
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   3570
      Width           =   2385
   End
   Begin VB.ComboBox cboSubDept 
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
      Left            =   1560
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   2810
      Width           =   3885
   End
   Begin VB.ComboBox cboDept 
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
      Height          =   286
      Left            =   1560
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2288
      Width           =   3885
   End
   Begin VB.ComboBox cboEmpCode 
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
      Left            =   1560
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   3185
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
      Left            =   1560
      TabIndex        =   4
      Top             =   1840
      Width           =   1665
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
      Left            =   4170
      TabIndex        =   12
      Top             =   5310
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
      Left            =   4170
      TabIndex        =   13
      Top             =   5760
      Width           =   1215
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Transfer To Other Shift"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   208
      TabIndex        =   44
      Top             =   234
      Width           =   3523
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   793
      Index           =   2
      Left            =   0
      TabIndex        =   43
      Top             =   0
      Width           =   7696
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   611
      Index           =   1
      Left            =   -117
      TabIndex        =   42
      Top             =   7241
      Width           =   7696
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Height          =   195
      Index           =   0
      Left            =   0
      TabIndex        =   41
      Top             =   0
      Width           =   45
   End
   Begin VB.Label lblToDate 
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
      Left            =   3330
      TabIndex        =   31
      Top             =   1840
      Width           =   375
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
      Left            =   2310
      TabIndex        =   29
      Top             =   6600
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
      Left            =   1320
      TabIndex        =   26
      Top             =   2810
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
      Left            =   180
      TabIndex        =   25
      Top             =   2810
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
      Height          =   260
      Left            =   182
      TabIndex        =   24
      Top             =   2288
      Width           =   1092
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
      Height          =   260
      Index           =   1
      Left            =   1326
      TabIndex        =   23
      Top             =   2288
      Width           =   260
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
      Left            =   690
      TabIndex        =   22
      Top             =   3570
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
      Left            =   1320
      TabIndex        =   21
      Top             =   3570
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
      Left            =   180
      TabIndex        =   20
      Top             =   3185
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
      Left            =   1320
      TabIndex        =   19
      Top             =   3185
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
      Left            =   1320
      TabIndex        =   18
      Top             =   1840
      Width           =   255
   End
   Begin VB.Label Label2 
      Caption         =   "Date From"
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
      Left            =   180
      TabIndex        =   17
      Top             =   1840
      Width           =   945
   End
End
Attribute VB_Name = "frmEmpTransferShift"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    If chkdeptemp.Visible = True And chkdeptemp.Value = 1 Then
      cboEmpCode.Clear
      cboToCode.Clear
      Screen.MousePointer = vbHourglass
      Set r = New ADODB.Recordset
      StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & "AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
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
    Else
    SubDeptName cboSubDept, cboDept
    End If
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

Private Sub cboShiftName_Click()
    If Len(cboShiftName) = 0 Then Exit Sub
    txtShiftIn.Text = ""
    cboShiftName.Tag = ""
    Set r = New ADODB.Recordset
    StrRecord = "SELECT ShiftID,ShiftIn FROM Emp_General_Shift WHERE ShiftName = '" & cboShiftName.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        txtShiftIn.Text = Format(r![ShiftIn], "HH:mm AMPM")
        cboShiftName.Tag = r![ShiftID]
    End If
    r.Close
    Set r = Nothing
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

Private Sub chkdeptemp_Click()
  If chkdeptemp.Value = 1 Then
  cboSubDept.Enabled = False
  cboDept_Click
  Else: cboSubDept.Enabled = True
  End If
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
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
        & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='" & FrameCategory.Tag & "') AND (MLeave=0) AND (MLeft=0))" _
        & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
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

    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If
    
    txtToDate.Text = txtDate.Text
    
    If Len(cboSubDept) = 0 Then
        MsgBox "Select Sub Dept.", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If
    
  
    Screen.MousePointer = vbHourglass
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Emp_Daily_Attendance.EmpCode FROM Employee_Information INNER JOIN Emp_Daily_Attendance ON Employee_Information.ComID = Emp_Daily_Attendance.ComID" _
        & " AND Employee_Information.EmployeeCode = Emp_Daily_Attendance.EmpCode WHERE ((Employee_Information.ComID =" & CompanyID & ") AND (Employee_Information.MLeft = 0)" _
        & " AND (Employee_Information.MLeave = 0) AND (Employee_Information.WStatus='" & FrameCategory.Tag & "') AND (Employee_Information.Department = '" & cboDept.Text & "')" _
        & " AND (Employee_Information.Section = '" & cboSubDept.Text & "') AND (Emp_Daily_Attendance.DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "') AND (Emp_Daily_Attendance.TimeIn <> '00:00'));"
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

Private Sub cmdBackUp_Click()

Dim strToDate As String, strDB As String

If Len(txtToDate) = 0 Then
  MsgBox "Enter To Date", vbInformation, cnstMsgInfo
  txtToDate.SetFocus
  Exit Sub
End If

''''If CompanyID = 5 Then
  strToDate = Format(txtToDate.Text, cnstDtFrmtQ)
''''Else
''''  strToDate = Format(Month(CDate(txtToDate.Text)), "MM")
''''  strDB = "Back_PacPay.DBO.Emp_Daily_Attend_" & Format(CDate(txtToDate.Text), "MM") & Format(CDate(txtToDate.Text), "YY")
''''End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

''''If CompanyID = 5 Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Back_Up_Emp_Daily_Attend(ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,EmpStatus,DayStatus,BusAvail,MinTime, DinnerAllow, TransAllow)" _
        & " SELECT ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,EmpStatus,DayStatus,BusAvail,MinTime, DinnerAllow, TransAllow FROM Emp_Daily_Attendance WHERE DailyDate <= '" & strToDate & "';"
  MainComm.Execute

  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_Attendance WHERE DailyDate <= '" & strToDate & "';"
  MainComm.Execute
  
  
''''Else
''''
''''  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO " & strDB & "(ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,EmpStatus,DayStatus,BusAvail,MinTime)" _
''''      & " SELECT ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,EmpStatus,DayStatus,BusAvail,MinTime FROM Emp_Daily_Attendance WHERE Month(DailyDate) = " & CInt(strToDate) & ";"
''''  MainComm.Execute
''''
''''  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Daily_Attendance WHERE Month(DailyDate) = " & CInt(strToDate) & ";"
''''  MainComm.Execute
''''End If

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans
  Err.Number = 0
  Exit Sub
End If

Screen.MousePointer = vbDefault
MsgBox "Successfully Transfered", vbInformation, cnstMsgQ
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdDefault_Click()

If lstEmpCode.ListCount = 0 Then
  MsgBox "Empty Employee List", vbInformation, cnstMsgInfo
  Exit Sub
End If

If MsgBox("Are you sure to set Emp. Shift Default", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

lstEmpCode.ListIndex = -1
For intI = 1 To lstEmpCode.ListCount
  lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
  MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET ShiftID = " & cboShiftName.Tag & " WHERE (ComID = " & CompanyID & ") AND (EmployeeCode = '" & lstEmpCode.Text & "');"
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

Screen.MousePointer = vbDefault
MsgBox "Successfully Updated", vbInformation, cnstMsgQ
'lstEmpCode.Clear
'txtTotal.Text = ""

If chkclr.Value = 0 Then
    
    lstEmpCode.Clear
    txtTotal.Text = ""
    End If
    

End Sub
Private Sub cmdRemoveAll_Click()
  lstEmpCode.Clear
  txtTotal.Text = ""
End Sub
Private Sub cmdSave_Click()

    Dim strDate As String, strToDate As String, strMonth As String, strYear As String, intZ As Integer

    Dim dtSIn As Date, dtSLate As Date, dtSBreak As Date, dtAllowOT As Date, dtSRegHrs As Date
    Dim dtIn As Date, dtOut As Date, dtOut1 As Date, dtLateHrs As Date, dtMints As Date
    Dim dtTotalHrs As Date, dtOTHrs As Date, dtRestOT As Date
    Dim strTiffin As String, strEmpSt As String, strDaySt As String * 1, strFullOT As String * 1
'        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
'                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
'                Exit Sub
'        End If
    If Len(txtDate) = 0 Then
        MsgBox "Enter Date", vbInformation, cnstMsgInfo
        txtDate.SetFocus
    Exit Sub
    End If

    If Len(txtToDate) = 0 Then txtToDate.Text = txtDate.Text
    txtDays.Text = CInt(DateDiff("D", CDate(txtDate.Text), CDate(txtToDate.Text)) + 1)
    txtDays.Refresh

    If lstEmpCode.ListCount = 0 Then
        MsgBox "Empty Employee List", vbInformation, cnstMsgInfo
    Exit Sub
    End If
    If CInt(txtDays) > 180 Or CInt(txtDays) < 1 Then
        MsgBox "Invalid Date difference", vbInformation, cnstMsgInfo
        txtToDate.SetFocus
    Exit Sub
    End If
    Call Validity(txtDate, True)
    If VAREXIT = 1 Then Exit Sub
    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    strDate = Format(txtDate.Text, cnstDtFrmtQ)
    strToDate = Format(txtToDate.Text, cnstDtFrmtQ)
    strMonth = UCase(Format(CDate(txtDate.Text), "MMMM"))
    strYear = Format(CDate(txtDate.Text), "YYYY")
    strFullOT = "N"

''  strEmpSt = UCase(Format(CDate(txtToDate.Text), "MMMM"))
''  If strMonth <> strEmpSt Then
''      MsgBox "Year must be same between Date", vbInformation, cnstMsgInfo
''      txtToDate.SetFocus
''  Exit Sub
''  End If

    Set r = New ADODB.Recordset
    Screen.MousePointer = vbHourglass

''''Start
''  StrRecord = "SELECT Count(*) FROM Salary_and_Wages WHERE ((ComID=" & CompanyID & ") AND ([YEAR]=" & Format(txtDate.Text, "YYYY") & ") AND ([Month]='" & Format(txtDate.Text, "MMMM") & "'));"
''  r.Open StrRecord, MainConn, adOpenStatic
''  If r.Fields(0) > 0 Then
''      MsgBox "Salary already generated. So you can't update transfer shift data." & vbCrLf & " Please check from date.", vbCritical, cnstMsgInfo
''      txtDate.SetFocus
''  Screen.MousePointer = vbDefault
''  Exit Sub
''  End If
''  r.Close
'''' End
    '''''''DATA LOCK''''''''''
        StrRecord = "SELECT LockDate FROM Daily_Attend_Lock WHERE ComId =" & CompanyID & " AND LockDate >='" & txtDate.Text & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Date : " + txtDate.Text + " Locked. Please change date.", vbCritical, cnstMsgInfo
            Screen.MousePointer = vbDefault
            ''Exit Sub
        End If
        r.Close
        Screen.MousePointer = vbDefault
    '''''''''''''''''''''''''''

    strEmpSt = "T" 'True
    strTiffin = strDate
    For intI = 1 To CByte(txtDays.Text)
        StrRecord = "SELECT prDate FROM Daily_Process_Status WHERE ((ComID=" & CompanyID & ") AND (prDate='" & strTiffin & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.RecordCount = 0 Then
            strEmpSt = "F" 'False
        Exit For
        End If
        r.Close
        
        strTiffin = Format(DateAdd("d", intI, CDate(txtDate.Text)), cnstDtFrmtQ)
    Next intI
    If strEmpSt = "F" Then
        MsgBox "Date not found in 'Daily Process Status'", vbInformation, cnstMsgInfo
        Screen.MousePointer = vbDefault
    Exit Sub
    End If

    If optSrMgt.Value = False Then
        lstEmpCode.ListIndex = -1
        For intI = 1 To lstEmpCode.ListCount
            lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1

            StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE (([Month]='" & strMonth & "') AND ([Year]='" & strYear & "')" _
                & " AND (ComID=" & CompanyID & ")) GROUP BY  EmployeeCode HAVING EmployeeCode='" & lstEmpCode.Text & "';"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                MsgBox "Employee Code No. '" & lstEmpCode.Text & "'" & vbCrLf & "Attendance already adjusted with Salary", vbCritical, cnstMsgInfo
                Screen.MousePointer = vbDefault
            ''Exit Sub
            End If
            r.Close
        Next intI
        Screen.MousePointer = vbDefault
    End If

    StrRecord = "SELECT EmpCode FROM Download_Daily_Data GROUP BY EmpCode;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Another User busy with same Process", vbCritical, "Error"
        Screen.MousePointer = vbDefault
    Exit Sub
    End If
    r.Close

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    DeleteRow = 2
    MainConn.BeginTrans
    
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Download_Daily_Data;"
        MainComm.Execute

        lstEmpCode.ListIndex = -1
        If CByte(txtDays.Text) = 1 Then
            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                
                MainComm.CommandText = "SET NOCOUNT ON Insert Into Emp_Transfer_Shift_DelEdit Select ComID,EmpCode,DailyDate,ShiftID," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() FROM Emp_Transfer_Shift WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strDate & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Transfer_Shift WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strDate & "') AND (ComID=" & CompanyID & "));"
                MainComm.Execute
                                
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Transfer_Shift(ComID,EmpCode,DailyDate,ShiftID,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime)VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & strDate & "'," & cboShiftName.Tag & "," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Daily_Data(ComID,DailyDate,EmpAttID,EmpCode)VALUES(" & CompanyID & ",'" & strDate & "','D','" & lstEmpCode.Text & "');"
                MainComm.Execute
            Next intI
        Else
            For intI = 1 To lstEmpCode.ListCount
                lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                
                strTiffin = strDate
                For intZ = 1 To CByte(txtDays.Text)
                
                    MainComm.CommandText = "SET NOCOUNT ON Insert Into Emp_Transfer_Shift_DelEdit Select ComID,EmpCode,DailyDate,ShiftID," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() FROM Emp_Transfer_Shift WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strDate & "') AND (ComID=" & CompanyID & "));"
                    MainComm.Execute
                    
                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Transfer_Shift WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strTiffin & "') AND (ComID=" & CompanyID & "));"
                    MainComm.Execute
                    
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Transfer_Shift(ComID,EmpCode,DailyDate,ShiftID,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime)VALUES(" & CompanyID & ",'" & lstEmpCode.Text & "','" & strTiffin & "'," & cboShiftName.Tag & "," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
                    MainComm.Execute
                    
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Daily_Data(ComID,DailyDate,EmpAttID,EmpCode)VALUES(" & CompanyID & ",'" & strTiffin & "','D','" & lstEmpCode.Text & "');"
                    MainComm.Execute
                    
                    strTiffin = Format(DateAdd("d", intZ, CDate(txtDate.Text)), cnstDtFrmtQ)
                Next intZ
            Next intI
        End If

'   === Delete Unmatch Data ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET Download_Daily_Data.DayStatus = 'D' FROM Download_Daily_Data INNER JOIN Emp_Daily_Attendance" _
            & " ON Download_Daily_Data.DailyDate = Emp_Daily_Attendance.DailyDate AND Download_Daily_Data.EmpCode = Emp_Daily_Attendance.EmpCode AND Download_Daily_Data.ComID = Emp_Daily_Attendance.ComID;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Download_Daily_Data WHERE DayStatus IS NULL;"
        MainComm.Execute

'=== Adding Time from Daily Attendance ==='
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Daily_Data(ComID,EmpAttID,EmpCode,DailyDate,TimeIn,ShiftN,IfFullOT,BusAvail) SELECT Emp_Daily_Attendance.ComID," _
            & " Download_Daily_Data.EmpAttID,Emp_Daily_Attendance.EmpCode,Emp_Daily_Attendance.DailyDate,Emp_Daily_Attendance.TimeIn,Emp_Daily_Attendance.ShiftN," _
            & " Emp_Daily_Attendance.IfFullOT,Emp_Daily_Attendance.BusAvail FROM Download_Daily_Data INNER JOIN Emp_Daily_Attendance ON Download_Daily_Data.ComID = Emp_Daily_Attendance.ComID" _
            & " AND Download_Daily_Data.EmpCode = Emp_Daily_Attendance.EmpCode AND Download_Daily_Data.DailyDate = Emp_Daily_Attendance.DailyDate;"
        MainComm.Execute
        
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Daily_Data(ComID,EmpAttID,EmpCode,DailyDate,TimeIN,ShiftN,IfFullOT,BusAvail) SELECT Emp_Daily_Attendance.ComID," _
            & " Download_Daily_Data.EmpAttID,Emp_Daily_Attendance.EmpCode,Emp_Daily_Attendance.DailyDate,Emp_Daily_Attendance.TimeOut,Emp_Daily_Attendance.ShiftN," _
            & " Emp_Daily_Attendance.IfFullOT,Emp_Daily_Attendance.BusAvail FROM Download_Daily_Data INNER JOIN Emp_Daily_Attendance ON Download_Daily_Data.ComID = Emp_Daily_Attendance.ComID" _
            & " AND Download_Daily_Data.EmpCode = Emp_Daily_Attendance.EmpCode AND Download_Daily_Data.DailyDate = Emp_Daily_Attendance.DailyDate;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Daily_Data(ComID,EmpAttID,EmpCode,DailyDate,TimeIn,ShiftN,IfFullOT,BusAvail) SELECT Emp_Daily_Attendance.ComID," _
            & " Download_Daily_Data.EmpAttID,Emp_Daily_Attendance.EmpCode,Emp_Daily_Attendance.DailyDate,Emp_Daily_Attendance.MinTime,Emp_Daily_Attendance.ShiftN," _
            & " Emp_Daily_Attendance.IfFullOT,Emp_Daily_Attendance.BusAvail FROM Download_Daily_Data INNER JOIN Emp_Daily_Attendance ON Download_Daily_Data.ComID = Emp_Daily_Attendance.ComID" _
            & " AND Download_Daily_Data.EmpCode = Emp_Daily_Attendance.EmpCode AND Download_Daily_Data.DailyDate = Emp_Daily_Attendance.DailyDate;"
        MainComm.Execute

'=== Adding In && Out Time ==='
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Download_Daily_Data WHERE TimeIn = '01-Jan-1900';"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Download_Daily_Data(ComID,DailyDate,EmpCode,TimeIn,TimeOut) SELECT ComID,DailyDate,EmpCode," _
            & " Min(TimeIn) AS TimeIn,Max(TimeIn) AS TimeOut FROM Download_Daily_Data GROUP BY ComID,DailyDate,EmpCode;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Download_Daily_Data WHERE EmpAttID Is not null;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftN='N',Download_Daily_Data.IfFullOT='N',Download_Daily_Data.WStatus = Employee_Information.WStatus," _
            & " Download_Daily_Data.BusAvail = Employee_Information.BusAvail,Download_Daily_Data.ShiftID = Employee_Information.ShiftID FROM Employee_Information INNER JOIN Download_Daily_Data" _
            & " ON Employee_Information.ComID = Download_Daily_Data.ComID AND Employee_Information.EmployeeCode = Download_Daily_Data.EmpCode;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET Download_Daily_Data.IfFullOT = Emp_Daily_Attendance.IfFullOT FROM Emp_Daily_Attendance INNER JOIN Download_Daily_Data" _
            & " ON Emp_Daily_Attendance.DailyDate = Download_Daily_Data.DailyDate AND Emp_Daily_Attendance.EmpCode = Download_Daily_Data.EmpCode AND Emp_Daily_Attendance.ComID = Download_Daily_Data.ComID;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET TimeOut='00:00' WHERE [TimeIn]=[TimeOut];"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET MinTime = [TimeIn];"
        MainComm.Execute

'=== Updating Shift Information ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftID = Emp_Transfer_Shift.ShiftID FROM Emp_Transfer_Shift" _
            & " INNER JOIN Download_Daily_Data ON Emp_Transfer_Shift.ComID = Download_Daily_Data.ComID AND Emp_Transfer_Shift.EmpCode = Download_Daily_Data.EmpCode" _
            & " AND Emp_Transfer_Shift.DailyDate = Download_Daily_Data.DailyDate;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftIn = Emp_General_Shift.ShiftIn,Download_Daily_Data.ShiftLate = Emp_General_Shift.ShiftLate," _
            & " Download_Daily_Data.BreakHrs = Emp_General_Shift.BreakHrs,Download_Daily_Data.ShiftOT = Emp_General_Shift.AllowOT,Download_Daily_Data.ShiftN = Emp_General_Shift.ShiftN" _
            & " FROM Emp_General_Shift WHERE Download_Daily_Data.ShiftID = Emp_General_Shift.ShiftID;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET Download_Daily_Data.ShiftIn = Daily_Process_Others.InTime," _
              & " Download_Daily_Data.ShiftLate = Daily_Process_Others.LateTime,Download_Daily_Data.ShiftOT = Daily_Process_Others.AllowOT FROM Daily_Process_Others" _
              & " INNER JOIN Download_Daily_Data ON Daily_Process_Others.ComID = Download_Daily_Data.ComID AND Daily_Process_Others.prDate = Download_Daily_Data.DailyDate" _
              & " WHERE Download_Daily_Data.ShiftID = 1 AND Download_Daily_Data.EmpAttID Is null;"
        MainComm.Execute

'=== Updating In/Out Time (Night Shift) ==='
'        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET LateHrs = Download_Daily_Data.TimeIn WHERE ShiftN = 'Y';"
'        MainComm.Execute
'
'        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET TimeIn = Download_Daily_Data.TimeOut WHERE ShiftN = 'Y';"
'        MainComm.Execute
'
'        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET TimeOut = Download_Daily_Data.LateHrs WHERE ShiftN = 'Y';"
'        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Download_Daily_Data WHERE (TimeIn Is Null) AND (TimeOut Is Null);"
        MainComm.Execute

'=== Updating Day Status ==='
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET Download_Daily_Data.DayStatus = Daily_Process_Status.Status,Download_Daily_Data.DayHide = Daily_Process_Status.DayHide" _
            & " FROM Daily_Process_Status INNER JOIN Download_Daily_Data ON Daily_Process_Status.prDate = Download_Daily_Data.DailyDate AND Daily_Process_Status.ComID = Download_Daily_Data.ComID;"
        MainComm.Execute

        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET DayStatus = 'R',DayHide = 'N' WHERE DayStatus IS NULL;"
        MainComm.Execute

'=== Delete Data from Emp_Transfer_Shift if General Shift ==='
        If cboShiftName.Tag = "1" Then
            lstEmpCode.ListIndex = -1
            If CByte(txtDays.Text) = 1 Then
                For intI = 1 To lstEmpCode.ListCount
                    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1

                    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Transfer_Shift WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strDate & "') AND (ComID=" & CompanyID & "));"
                    MainComm.Execute
                Next intI
            Else
                For intI = 1 To lstEmpCode.ListCount
                    lstEmpCode.ListIndex = lstEmpCode.ListIndex + 1
                    strTiffin = strDate

                    For intZ = 1 To CByte(txtDays.Text)
                        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Transfer_Shift WHERE ((EmpCode='" & lstEmpCode.Text & "') AND (DailyDate='" & strTiffin & "') AND (ComID=" & CompanyID & "));"
                        MainComm.Execute

                        strTiffin = Format(DateAdd("d", intZ, CDate(txtDate.Text)), cnstDtFrmtQ)
                    Next intZ
                Next intI
            End If
        End If

'=== Updating Daily Hours ==='
'        MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET TimeOut='00:00' WHERE [TimeIn]=[TimeOut];"
'        MainComm.Execute
'
'        dtSRegHrs = Format("08:00", "HH:mm")
'        StrRecord = "SELECT ComID,DailyDate,EmpCode,ShiftIn,TimeIn,ShiftLate,BreakHrs,TimeOut,ShiftOT,ShiftN,IfFullOT,DayStatus,DayHide,BusAvail,WStatus FROM Download_Daily_Data;"
'        r.Open StrRecord, MainConn, adOpenStatic
'        If r.EOF = False And r.BOF = False Then
'            Do Until r.EOF
'                strDate = Format(r![DailyDate], cnstDtFrmtQ)
'                dtIn = Format(r![TimeIn], "HH:mm")
'                dtOut = Format(r![TimeOut], "HH:mm")
'                dtOut1 = dtOut
'                dtSIn = Format(r![ShiftIn], "HH:mm")
'                dtSLate = Format(r![ShiftLate], "HH:mm")
'
'                If r![BusAvail] = "Y" Then dtSLate = Format((dtSLate + "00:25"), "HH:mm")
'                dtSBreak = Format(r![BreakHrs], "HH:mm")
'                strFullOT = UCase(r![IfFullOT])
'                dtAllowOT = Format(r![ShiftOT], "HH:mm")
'                strDaySt = UCase(r![DayStatus])
'
'                strTiffin = "N"
'                dtTotalHrs = "00:00"
'                If Format(dtIn, "HH:mm") <> "00:00" And Format(dtOut, "HH:mm") <> "00:00" Then
'
'                If Format(dtOut, "HH:mm") < "23:50" Then
'                    dtMints = "00:" & CStr(Format(dtOut1, "nn"))
'                    If dtMints >= "00:56" And dtMints <= "00:59" Then
'                        dtOut1 = Format((dtOut1 + "01:00" - dtMints), "HH:mm")
'                    ElseIf dtMints >= "00:25" And dtMints <= "00:55" Then
'                        dtOut1 = Format((dtOut1 + "00:30" - dtMints), "HH:mm")
'                    ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
'                        dtOut1 = Format((dtOut1 + "00:00" - dtMints), "HH:mm")
'                    End If
'                End If
'
'                If r![ShiftN] = "N" Then
'                    dtMints = Format((dtIn - dtSLate), "HH:mm")
'                    If (dtIn <= dtSLate Or dtMints < "00:21") And (dtOut > dtSLate) Then
'                        dtTotalHrs = Format(dtSIn - dtOut1, "HH:mm")
'                    Else
'                        dtTotalHrs = Format(dtIn - dtOut1, "HH:mm")
'                    End If
'
'                    If (dtSIn <> "7:00") And (dtSIn <> "7:30") And (dtTotalHrs > "7:00") And (dtOut < "19:45" Or dtOut > "20:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
'                    If (dtSIn = "7:00") And (dtTotalHrs > "7:00") And (dtOut < "18:45" Or dtOut > "19:45") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
'                    If (dtSIn = "7:30") And (dtTotalHrs > "7:00") And (dtOut < "19:15" Or dtOut > "20:15") Then dtTotalHrs = Format((dtTotalHrs - dtSBreak), "HH:mm")
'                Else
'                    If dtIn < dtOut Then dtTotalHrs = Format(dtIn - dtOut1, "HH:mm")
'                    'If dtIn < dtOut Then dtTotalHrs = Format(dtSIn - dtOut1, "HH:mm")
'
'                    If dtIn > dtOut Then
'                        If dtOut > "19:00" And dtOut < "23:59" Then
'                            '' dtTotalHrs = Format(dtSIn - dtOut1, "HH:mm")
'                           dtTotalHrs = Format(dtIn - dtOut1, "HH:mm")
'                        Else
'                            ''  dtTotalHrs = Format(CDate(Format("12:00", "HH:mm")) + CDate(Format("12:00", "HH:mm")) - dtSIn + dtOut1, "HH:mm")
'                            dtTotalHrs = Format(CDate(Format("12:00", "HH:mm")) + CDate(Format("12:00", "HH:mm")) - dtIn + dtOut1, "HH:mm")
'                        End If
'                    End If
'                End If
'
'                dtMints = "00:" & CStr(Format(dtTotalHrs, "nn"))
'                If dtMints <> "00:00" Then
'                    If dtMints >= "00:56" And dtMints <= "00:59" Then
'                        dtTotalHrs = Format((dtTotalHrs + "01:00" - dtMints), "HH:mm")
'                    ElseIf dtMints >= "00:25" And dtMints <= "00:55" Then
'                        dtTotalHrs = Format((dtTotalHrs + "00:30" - dtMints), "HH:mm")
'                    ElseIf dtMints >= "00:00" And dtMints <= "00:24" Then
'                        dtTotalHrs = Format((dtTotalHrs + "00:00" - dtMints), "HH:mm")
'                    End If
'                End If
'                If dtTotalHrs >= "12:00" And dtOut < "21:00" Then strTiffin = "Y"
'            End If
'
'            dtLateHrs = "00:00"
'            strEmpSt = "-"
'
'            If strDaySt = "G" Or strDaySt = "W" Then
'                If Format(dtIn, "HH:mm") <> "00:00" Then strEmpSt = strDaySt
'
'                If dtIn > dtSLate And r![ShiftN] = "N" Then
'                    dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
'                End If
'
'                If dtTotalHrs >= "12:00" And dtOut < "20:00" Then strTiffin = "Y"
'            Else
'                If dtIn <> "00:00" And dtOut <> "00:00" And dtTotalHrs > "00:00" Then strEmpSt = "P"
'                'If strDaySt = "S" Then strEmpSt = strDaySt
'                If dtIn > dtSLate Then
'                'If dtIn > dtSLate And r![ShiftN] = "N" Then
'                    dtLateHrs = Format((dtIn - dtSLate), "HH:mm")
'                    strEmpSt = "L"
'                End If
'
'                If dtTotalHrs > "00:00" And dtTotalHrs < "06:00" Then strEmpSt = "H" 'Half Day
'                If dtTotalHrs > "00:00" And dtTotalHrs < "04:00" Then strEmpSt = "A" 'Absent Day
'            End If
'
'            dtOTHrs = "00:00"
'            dtRestOT = "00:00"
'            If strDaySt = "G" Or strDaySt = "W" Or (strDaySt = "S" And strFullOT = "Y") Then
'                dtOTHrs = Format((dtOTHrs + dtTotalHrs), "HH:mm")
'                If r![DayHide] = "Y" Then
'                    dtRestOT = dtOTHrs
'                    dtOTHrs = "00:00"
'                ElseIf dtTotalHrs > dtSRegHrs And dtAllowOT <> "00:00" Then
'                    dtRestOT = Format(dtOTHrs - dtSRegHrs, "HH:mm")
'                    dtOTHrs = dtSRegHrs
'                End If
'                dtTotalHrs = "00:00"
'            Else
'                If dtTotalHrs > dtSRegHrs Then dtOTHrs = Format(dtOTHrs + (dtTotalHrs - dtSRegHrs), "HH:mm")
'                If dtAllowOT <> "00:00" And dtOTHrs > dtAllowOT Then
'                    dtRestOT = Format(dtOTHrs - dtAllowOT, "HH:mm")
'                    dtOTHrs = dtAllowOT
'                End If
'
'                If strDaySt = "F" And r![ShiftN] = "N" Then dtOTHrs = dtOTHrs + "02:00" 'Hartal
'            End If
'
'            If r![WSTATUS] = "J" Then strTiffin = "N"
'
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET LateHrs='" & CStr(dtLateHrs) & "',DailyHrs='" & CStr(dtTotalHrs) & "',ValidOT='" & CStr(dtOTHrs) & "'," _
'                & " RestOT='" & CStr(dtRestOT) & "',TiffAllow='" & strTiffin & "',IfFullOT='" & strFullOT & "',EmpStatus='" & strEmpSt & "' WHERE ((EmpCode='" & r![empcode] & "') AND (DailyDate='" & strDate & "'));"
'            MainComm.Execute
'        r.MoveNext
'        Loop
'    End If
'    r.Close
'
'    MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET TimeOut = [TimeIn],TimeIn = '00:00',LateHrs = '00:00',EmpStatus = '-' WHERE TimeOut = '00:00' AND LateHrs > '04:00';"
'    MainComm.Execute
'
'    MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET ExtraOT = '00:00',TransAllow = 0,DinnerAllow = 0;"
'    MainComm.Execute
'
'    MainComm.CommandText = "SET NOCOUNT ON UPDATE Download_Daily_Data SET Download_Daily_Data.ExtraOT = Emp_Daily_Attendance.ExtraOT,Download_Daily_Data.TransAllow = Emp_Daily_Attendance.TransAllow," _
'        & " Download_Daily_Data.DinnerAllow = Emp_Daily_Attendance.DinnerAllow FROM Emp_Daily_Attendance INNER JOIN Download_Daily_Data ON Emp_Daily_Attendance.DailyDate = Download_Daily_Data.DailyDate" _
'        & " AND Emp_Daily_Attendance.EmpCode = Download_Daily_Data.EmpCode AND Emp_Daily_Attendance.ComID = Download_Daily_Data.ComID;"
'    MainComm.Execute
'
''=== Adding Daily Attendance Finally ==='
'    MainComm.CommandText = "SET NOCOUNT ON DELETE Emp_Daily_Attendance FROM Emp_Daily_Attendance INNER JOIN Download_Daily_Data ON Emp_Daily_Attendance.DailyDate = Download_Daily_Data.DailyDate" _
'        & " AND Emp_Daily_Attendance.EmpCode = Download_Daily_Data.EmpCode AND Emp_Daily_Attendance.ComID = Download_Daily_Data.ComID;"
'    MainComm.Execute
'
'    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Daily_Attendance(ComID,EmpCode,DailyDate,TimeIn,LateHrs,TimeOut,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,EmpStatus,DayStatus,BusAvail,MinTime," _
'        & " TransAllow,DinnerAllow) SELECT ComID,EmpCode,DailyDate,TimeIN,LateHrs,TimeOUT,DailyHrs,ValidOT,RestOT,ExtraOT,TiffAllow,ShiftN,IfFullOT,EmpStatus,DayStatus,BusAvail,MinTime,TransAllow,DinnerAllow FROM Download_Daily_Data;"
'    MainComm.Execute

    MainComm.CommandText = "UPDATE Download_Daily_Data SET USERNAME='" & strUser & "',USERPASS='" & StrPass & "',COMPUTERNAME='" & getComName & "',ENTRYDATE='" & Date & "',ENTRYTIME=GETDATE();"
    MainComm.Execute
    
MainConn.CommitTrans

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON EXEC prcAttend_Update_Shift_Change;"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Download_Daily_Data;"
MainComm.Execute

MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault
        MainConn.RollbackTrans
        Err.Number = 0
    Exit Sub
    End If

    Screen.MousePointer = vbDefault
    Set r = Nothing
    MsgBox "Successfully Transfered", vbInformation, cnstMsgQ
    If chkclr.Value = 0 Then
    
    lstEmpCode.Clear
    txtTotal.Text = ""
    End If
End Sub

Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Emp. Transfer to Other Shift"
'Set r = New ADODB.Recordset
'StrRecord = "SELECT Editstatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
'r.Open StrRecord, MainConn, adOpenStatic
'If r![Editstatus] = 1 Then
'  cmdSave.Enabled = True
'  cmdUpdate.Enabled = True
'  cmdDefault.Enabled = True
'    Else
'   cmdSave.Enabled = False
'   cmdUpdate.Enabled = False
'   cmdDefault.Enabled = False
'End If

  DeptName cboDept
  AddShiftName cboShiftName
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
   
   If optWorker.Value = True Or optSrMgt.Value = True Then
   chkdeptemp.Visible = False
   Else: chkdeptemp.Visible = True
   End If
   
'  If boSRMgt = False And CompanyID = 1 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'  ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'  End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpTransferShift = Nothing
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
    chkdeptemp.Visible = True
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub

Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"
    chkdeptemp.Visible = False
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub

Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
    chkdeptemp.Visible = True
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub

Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
    chkdeptemp.Visible = False
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub

Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_GotFocus()
  SendKeys "{Home}+{End}"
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
Private Sub txtToDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub

Private Sub txtToDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtToDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtToDate_LostFocus()
  If Len(txtToDate) = 0 Then Exit Sub
  txtToDate.Text = FormatDate(txtToDate)
End Sub
