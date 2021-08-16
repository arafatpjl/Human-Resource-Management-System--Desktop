VERSION 5.00
Begin VB.Form frmEmpAccountEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5239
   ClientLeft      =   6981
   ClientTop       =   2119
   ClientWidth     =   6838
   ControlBox      =   0   'False
   Icon            =   "frmEmpAccountEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5239
   ScaleWidth      =   6838
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Held Up                   "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2775
      Left            =   6708
      TabIndex        =   40
      Tag             =   "W"
      Top             =   741
      Visible         =   0   'False
      Width           =   6435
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
         Left            =   2700
         TabIndex        =   16
         Top             =   2280
         Width           =   1065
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
         Left            =   1710
         TabIndex        =   15
         Top             =   2280
         Width           =   945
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
         Left            =   4680
         TabIndex        =   10
         Top             =   420
         Width           =   1065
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
         Left            =   1710
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   420
         Width           =   2805
      End
      Begin VB.TextBox txtTotal 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   5640
         Locked          =   -1  'True
         TabIndex        =   42
         TabStop         =   0   'False
         Text            =   "0"
         Top             =   2220
         Width           =   615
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
         Height          =   1300
         ItemData        =   "frmEmpAccountEntry.frx":000C
         Left            =   1710
         List            =   "frmEmpAccountEntry.frx":000E
         Sorted          =   -1  'True
         TabIndex        =   41
         Top             =   840
         Width           =   4545
      End
      Begin VB.CheckBox chkNo 
         Caption         =   "No"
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
         Height          =   285
         Left            =   930
         TabIndex        =   7
         Top             =   0
         Width           =   555
      End
      Begin VB.CheckBox chkYes 
         Caption         =   "Yes"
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
         Height          =   285
         Left            =   1560
         TabIndex        =   8
         Top             =   0
         Width           =   705
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   4920
         TabIndex        =   45
         Top             =   2220
         Width           =   735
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
         Index           =   6
         Left            =   1440
         TabIndex        =   44
         Top             =   420
         Width           =   255
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "To Emp. Code"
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
         Left            =   90
         TabIndex        =   43
         Top             =   420
         Width           =   1335
      End
   End
   Begin VB.CommandButton cmdDelete 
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
      Left            =   2070
      TabIndex        =   13
      Top             =   4706
      Width           =   1155
   End
   Begin VB.Frame FrameCategory 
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
      Left            =   180
      TabIndex        =   17
      Tag             =   "W"
      Top             =   572
      Width           =   6435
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
         Height          =   225
         Left            =   3150
         TabIndex        =   19
         Top             =   240
         Width           =   795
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
         Left            =   1890
         TabIndex        =   18
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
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
         Left            =   4080
         TabIndex        =   20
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
         Left            =   5280
         TabIndex        =   21
         Top             =   240
         Width           =   1035
      End
      Begin VB.Label Label2 
         Caption         =   "Emp. Category"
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
         Height          =   221
         Left            =   273
         TabIndex        =   39
         Top             =   234
         Width           =   1274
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
         Index           =   7
         Left            =   1590
         TabIndex        =   38
         Top             =   240
         Width           =   255
      End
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
      Left            =   3690
      TabIndex        =   12
      Top             =   4706
      Width           =   1155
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
      Left            =   5340
      TabIndex        =   11
      Top             =   4706
      Width           =   1155
   End
   Begin VB.Frame Frame1 
      Height          =   3159
      Left            =   180
      TabIndex        =   24
      Top             =   1131
      Width           =   6435
      Begin VB.OptionButton optNo 
         Caption         =   "No"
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
         Left            =   2600
         TabIndex        =   55
         Top             =   2704
         Value           =   -1  'True
         Width           =   702
      End
      Begin VB.OptionButton optYes 
         Caption         =   "Yes"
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
         Left            =   1872
         TabIndex        =   54
         Top             =   2704
         Width           =   702
      End
      Begin VB.CommandButton cmdShow 
         BackColor       =   &H00C0C000&
         Caption         =   "Show"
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
         Left            =   5382
         TabIndex        =   51
         Top             =   1040
         Width           =   754
      End
      Begin VB.TextBox txtEmpCode 
         Alignment       =   2  'Center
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
         Left            =   3536
         MaxLength       =   30
         TabIndex        =   50
         Top             =   1066
         Width           =   1742
      End
      Begin VB.CheckBox chkLeft 
         Caption         =   "Show ML Employee"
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
         Height          =   345
         Left            =   6214
         TabIndex        =   46
         Top             =   1050
         Visible         =   0   'False
         Width           =   1725
      End
      Begin VB.TextBox txtAccountId 
         Alignment       =   2  'Center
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
         Left            =   1860
         MaxLength       =   30
         TabIndex        =   5
         Top             =   2310
         Width           =   3432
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
         Left            =   1860
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   660
         Width           =   4305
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
         Left            =   1860
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   4305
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
         Height          =   286
         ItemData        =   "frmEmpAccountEntry.frx":0010
         Left            =   1860
         List            =   "frmEmpAccountEntry.frx":0012
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1080
         Width           =   1534
      End
      Begin VB.ComboBox cboBank 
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
         ItemData        =   "frmEmpAccountEntry.frx":0014
         Left            =   1860
         List            =   "frmEmpAccountEntry.frx":0016
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1920
         Width           =   4305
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
         Index           =   9
         Left            =   1586
         TabIndex        =   53
         Top             =   2730
         Width           =   260
      End
      Begin VB.Label Label11 
         Caption         =   "A/C Held Up"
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
         Left            =   273
         TabIndex        =   52
         Top             =   2704
         Width           =   1079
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
         TabIndex        =   36
         Top             =   1890
         Width           =   255
      End
      Begin VB.Label Label5 
         Caption         =   "Bank Name"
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
         Left            =   270
         TabIndex        =   35
         Top             =   1890
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "A/C Number"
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
         Left            =   270
         TabIndex        =   34
         Top             =   2310
         Width           =   1185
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
         TabIndex        =   33
         Top             =   660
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
         Left            =   270
         TabIndex        =   32
         Top             =   660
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
         Left            =   270
         TabIndex        =   31
         Top             =   240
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
         Left            =   1590
         TabIndex        =   30
         Top             =   240
         Width           =   255
      End
      Begin VB.Label Label1 
         Caption         =   "Emp. Code"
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
         Left            =   270
         TabIndex        =   29
         Top             =   1080
         Width           =   1335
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
         TabIndex        =   28
         Top             =   1080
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
         Left            =   1590
         TabIndex        =   27
         Top             =   1500
         Width           =   255
      End
      Begin VB.Label Label7 
         Caption         =   "Emp. Name"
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
         Left            =   270
         TabIndex        =   26
         Top             =   1500
         Width           =   975
      End
      Begin VB.Label lblEmpName 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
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
         Left            =   1860
         TabIndex        =   3
         Top             =   1500
         Width           =   4305
         WordWrap        =   -1  'True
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
         Left            =   1590
         TabIndex        =   25
         Top             =   2310
         Width           =   255
      End
   End
   Begin VB.CommandButton cmdPreview 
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
      TabIndex        =   14
      Top             =   4706
      Width           =   1155
   End
   Begin VB.Frame Frame3 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   6344
      TabIndex        =   47
      Tag             =   "W"
      Top             =   3692
      Visible         =   0   'False
      Width           =   6435
      Begin VB.ComboBox cboMonthName 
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
         Left            =   3952
         Sorted          =   -1  'True
         TabIndex        =   6
         Top             =   208
         Width           =   2236
      End
      Begin VB.Label Label12 
         Caption         =   "Adjustment with the Payment Month of  "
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
         Left            =   273
         TabIndex        =   49
         Top             =   208
         Width           =   3341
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
         Index           =   8
         Left            =   3679
         TabIndex        =   48
         Top             =   208
         Width           =   260
      End
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   741
      Index           =   1
      Left            =   -65
      TabIndex        =   37
      Top             =   4524
      Width           =   7007
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Employee Bank Account Entry "
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   180
      TabIndex        =   23
      Top             =   60
      Width           =   3975
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   525
      Index           =   0
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   6975
   End
End
Attribute VB_Name = "frmEmpAccountEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboBank_Click()
  txtAccountId.Locked = False
  If (cboBank.Text) = "=N/A=" Then
    txtAccountId.Text = "=N/A="
    txtAccountId.Locked = True
  End If
End Sub
Private Sub cboDept_Click()
  cboEmpCode.ListIndex = -1
  cboToCode.ListIndex = -1
  lblEmpName.Caption = ""
  cboBank.ListIndex = -1
  txtAccountId.Text = ""
  chkYes.Value = 0
  chkNo.Value = 0
  
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
  cboEmpCode.Clear
  cboToCode.Clear
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboEmpCode_Click()
  lblEmpName.Caption = ""
  cboBank.ListIndex = -1
  cboBank.Locked = False
  txtAccountId.Text = ""
  txtAccountId.Locked = False
  ''chkNo.Value = 0
  ''chkYes.Value = 0
  ''chkYes.Tag = ""
  optNo.Value = True
  
  If Len(cboEmpCode) = 0 Then Exit Sub
  txtEmpCode.Text = cboEmpCode.Text
  cmdShow_Click

''  Set r = New ADODB.Recordset
''  StrRecord = "SELECT A.EmployeeCode,A.Name,B.BankID,C.BankName,B.Accno,B.HeldUp FROM Employee_Information A LEFT JOIN Emp_Account B ON A.ComID = B.Comid" _
''            & " AND A.EmployeeCode = B.Empcode LEFT JOIN New_Bank_Name C ON B.BankID = C.BankID WHERE A.EmployeeCode = '" & txtEmpCode.Text & "';"
''  r.Open StrRecord, MainConn, adOpenStatic
''  If r.RecordCount > 0 Then
''    lblEmpName.Caption = " " & r![Name]
''    If Not IsNull(r![BankName]) Then
''      cboBank.Text = r![BankName]
''      txtAccountId.Text = r![Accno]
''      If Left(r![HeldUp], 1) = "Y" Then optYes.Value = True
''    End If
''  End If
''  r.Close
''  Set r = Nothing
''
''  If Len(Trim(txtAccountId)) > 0 And (txtAccountId.Text) <> "=N/A=" Then
''    cboBank.Locked = True
''    txtAccountId.Locked = True
''  End If
''
''  ''If Len(cboEmpCode) > 0 Then cboToCode.Text = cboEmpCode.Text
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub
Private Sub cboSubDept_Click()
  If Len(cboSubDept) = 0 Then Exit Sub
  lblEmpName.Caption = ""
  cboBank.ListIndex = -1
  txtAccountId.Text = ""
  chkYes.Value = 0
  chkNo.Value = 0
  cboEmpCode.Clear
  cboToCode.Clear
  lstEmpCode.Clear
  
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  ''If chkLeft.Value = 1 Then
  ''  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
  ''            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 1) AND (WStatus = '" & FrameCategory.Tag & "'));"
  ''  ''StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
  ''  ''          & " AND ([Section]='" & cboSubDept.Text & "') AND ((MLeave = 1) or (MLeft = 1)) AND (WStatus = '" & FrameCategory.Tag & "'));"
  ''Else
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "'));"
  ''End If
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
If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If Len(cboToCode) = 0 Then cboToCode.Text = cboEmpCode.Text

On Error GoTo x
  Set r = New ADODB.Recordset
  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (WStatus='" & FrameCategory.Tag & "') AND (MLeave=0) AND (MLeft=0)" _
            & " AND (EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      lstEmpCode.AddItem r![EmployeeCode]
      r.MoveNext
    Loop
  End If
  txtTotal.Text = lstEmpCode.ListCount
  r.Close
x:
  If Err.Number <> 0 Then MsgBox Err.Description, vbCritical, App.Title
  Set r = Nothing
End Sub

Private Sub cmdDelete_Click()

If Len(txtEmpCode) = 0 Then
  MsgBox "Select/Enter Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "DELETE FROM Emp_Account WHERE ((EmpCode = '" & txtEmpCode.Text & "') AND (ComId = " & CompanyID & "));"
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

MsgBox "Deleted Successfully", vbInformation, "Confirmation"

cboEmpCode.ListIndex = -1
lblEmpName.Caption = ""
cboBank.ListIndex = -1
txtAccountId.Text = ""
''lstEmpCode.Clear
''txtTotal.Text = lstEmpCode.ListCount
''chkYes.Value = 0
''chkNo.Value = 0
txtEmpCode.Text = ""
cboEmpCode.SetFocus
Screen.MousePointer = vbDefault
End Sub

Private Sub cmdPreview_Click()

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

Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset

StrRecord = "select * from ViewbankAccount where comid = " & CompanyID & ""
    
If Len(cboDept) <> 0 Then
  StrRecord = StrRecord + " AND (Department = '" & cboDept.Text & "')"
End If

If Len(cboSubDept) <> 0 Then
  StrRecord = StrRecord + " AND (Section = '" & cboSubDept.Text & "')"
End If

If Len(cboBank) <> 0 Then
  StrRecord = StrRecord + " AND (BankName='" & cboBank.Text & "')"
End If

StrRecord = StrRecord + " AND (MLeft = 0) AND (WStatus = '" & FrameCategory.Tag & "');"

r.Open StrRecord, MainConn, adOpenStatic
    
Set Report = Appl.OpenReport(ReportPath & "\rptBankAccountsInfo.rpt")
    
Report.DiscardSavedData
Report.Database.SetDataSource r
Report.ParameterFields.GetItemByName("@ComName").AddCurrentValue StrComName

frmMainReport.CRVIEWER.Refresh
frmMainReport.CRVIEWER.ReportSource = Report
    
frmMainReport.CRVIEWER.ViewReport
frmMainReport.Show 1

Screen.MousePointer = vbDefault
Set r = Nothing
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
Private Sub cmdSave_Click()

If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
  MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
  Exit Sub
End If

If Len(Trim(txtEmpCode)) = 0 Then
  MsgBox "Select/Enter Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

''If chkYes.Value = 1 Then chkYes.Tag = "Y" Else chkYes.Tag = "N"

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

''If lstEmpCode.ListCount > 0 Then
''  lstEmpCode.ListIndex = -1
''  For intI = 0 To lstEmpCode.ListCount - 1
''    lstEmpCode.Selected(intI) = True
''    lstEmpCode.ListIndex = intI
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Account SET HeldUp = '" & chkYes.Tag & "' WHERE EmpCode = '" & lstEmpCode.Text & "';"
''    MainComm.Execute
''
'''    If Len(cboMonthName) > 0 Then
'''
'''    End If
''  Next intI
''
''Else
''
''End If

If optYes.Value = True Then
  MainComm.CommandText = "UPDATE Emp_Account SET HeldUp = 'YES' WHERE EmpCode = '" & txtEmpCode.Text & "' AND ComId = " & CompanyID & ";"
  MainComm.Execute

Else
  MainComm.CommandText = "DELETE FROM Emp_Account WHERE EmpCode = '" & txtEmpCode.Text & "' AND ComId = " & CompanyID & ";"
  MainComm.Execute

  MainComm.CommandText = "INSERT INTO Emp_Account(ComId,EmpCode,BankID,Accno,HeldUp) VALUES (" & CompanyID & ",'" & txtEmpCode.Text & "'," & findBankID(cboBank) & ",'" & txtAccountId.Text & "','NO');"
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

MsgBox "Updated Successfully", vbInformation, "Confirmation"

cboEmpCode.ListIndex = -1
''cboToCode.ListIndex = -1
lblEmpName.Caption = ""
cboBank.ListIndex = -1
txtAccountId.Text = ""
''lstEmpCode.Clear
''txtTotal.Text = lstEmpCode.ListCount
''chkYes.Value = 0
''chkNo.Value = 0
txtEmpCode.Text = ""
cboEmpCode.SetFocus
Screen.MousePointer = vbDefault
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdShow_Click()

lblEmpName.Caption = ""
cboBank.ListIndex = -1
cboBank.Locked = False
txtAccountId.Text = ""
txtAccountId.Locked = False
optNo.Value = True
  
If Len(Trim(txtEmpCode)) = 0 Then
  MsgBox "Enter Employee Code", vbInformation, cnstMsgInfo
  txtEmpCode.SetFocus
  Exit Sub
End If

Set r = New ADODB.Recordset
StrRecord = "SELECT A.EmployeeCode,A.Name,B.BankID,C.BankName,B.Accno,B.HeldUp FROM Employee_Information A LEFT JOIN Emp_Account B ON A.ComID = B.Comid" _
          & " AND A.EmployeeCode = B.Empcode LEFT JOIN New_Bank_Name C ON B.BankID = C.BankID WHERE A.EmployeeCode = '" & txtEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Employee Code not found", vbInformation, cnstMsgErDB
Else
  lblEmpName.Caption = " " & r![Name]
  If Not IsNull(r![BankName]) Then
    cboBank.Text = r![BankName]
    txtAccountId.Text = r![Accno]
    If Left(r![HeldUp], 1) = "Y" Then optYes.Value = True
  End If
End If
r.Close
Set r = Nothing
  
If Len(Trim(txtAccountId)) > 0 And (txtAccountId.Text) <> "=N/A=" Then
  cboBank.Locked = True
  txtAccountId.Locked = True
End If
  
End Sub
Private Sub Form_Load()

MDIfrmMain.lblCaption.Caption = "Employee Bank Account Entry"

DeptName cboDept
prcMonthName cboMonthName

Set r = New ADODB.Recordset
StrRecord = "SELECT Editstatus FROM Sys_User_Name WHERE Userid='" & bytUserID & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r![Editstatus] = 1 Then cmdSave.Enabled = True Else cmdSave.Enabled = False
r.Close

FrameCategory.Tag = "W"
optWorker.Enabled = False
optJrMgt.Enabled = False
optSrMgt.Enabled = False
optStaff.Enabled = False

StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE Userid='" & bytUserID & "' ;"
r.Open StrRecord, MainConn, adOpenStatic
If r![Worker] = 1 Then optWorker.Enabled = True
If r![JRmgt] = 1 Then optJrMgt.Enabled = True
If r![SRmgt] = 1 Then optSrMgt.Enabled = True
If r![Staff] = 1 Then optStaff.Enabled = True
r.Close

StrRecord = "SELECT BankName FROM New_Bank_Name WHERE CompID=" & CompanyID & ";"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    cboBank.AddItem r![BankName]
    r.MoveNext
  Loop
End If
r.Close
Set r = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpAccountEntry = Nothing
End Sub
Private Sub optJrMgt_Click()
  FrameCategory.Tag = "J"
  Call txtBoxNull
End Sub
Private Sub optJRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub optSrMgt_Click()
  FrameCategory.Tag = "S"
  Call txtBoxNull
End Sub
Private Sub optSRMgt_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub optStaff_Click()
  FrameCategory.Tag = "F"
  Call txtBoxNull
End Sub
Private Sub optStaff_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub optWorker_Click()
  FrameCategory.Tag = "W"
  Call txtBoxNull
End Sub
Private Sub optWorker_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtAccountId_GotFocus()
  txtGotFocus txtAccountId
End Sub
Sub txtBoxNull()
  cboDept.ListIndex = -1
  cboSubDept.Clear
  cboEmpCode.Clear
  cboToCode.Clear
  lblEmpName.Caption = ""
  cboBank.ListIndex = -1
  txtAccountId.Text = ""
  lstEmpCode.Clear
  txtTotal.Text = lstEmpCode.ListCount
  chkYes.Value = 0
  chkNo.Value = 0
End Sub
