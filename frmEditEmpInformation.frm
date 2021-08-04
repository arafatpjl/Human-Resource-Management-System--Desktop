VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmEditEmpInformation 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   9945
   ClientLeft      =   39
   ClientTop       =   39
   ClientWidth     =   12077
   ControlBox      =   0   'False
   Icon            =   "frmEditEmpInformation.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9945
   ScaleWidth      =   12077
   ShowInTaskbar   =   0   'False
   Begin VB.ComboBox cboMStatus 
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
      Height          =   286
      Left            =   8112
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   17
      Top             =   3380
      Width           =   2025
   End
   Begin VB.ComboBox cboNID 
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
      ItemData        =   "frmEditEmpInformation.frx":0442
      Left            =   312
      List            =   "frmEditEmpInformation.frx":0444
      Style           =   2  'Dropdown List
      TabIndex        =   136
      Top             =   3744
      Width           =   1725
   End
   Begin VB.ComboBox cboCategory 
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
      Height          =   286
      ItemData        =   "frmEditEmpInformation.frx":0446
      Left            =   2340
      List            =   "frmEditEmpInformation.frx":0456
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1092
      Width           =   1911
   End
   Begin VB.ComboBox cboMachine 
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
      Height          =   286
      Left            =   8398
      Style           =   2  'Dropdown List
      TabIndex        =   40
      Top             =   8280
      Width           =   2639
   End
   Begin VB.TextBox txtNID 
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
      Height          =   312
      Left            =   2340
      MaxLength       =   20
      TabIndex        =   9
      Top             =   3744
      Width           =   3341
   End
   Begin VB.TextBox txtDesig 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   9720
      TabIndex        =   131
      Top             =   8640
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdaddprocess 
      Caption         =   "!!!"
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
      Height          =   286
      Left            =   11115
      TabIndex        =   129
      Top             =   7680
      Width           =   351
   End
   Begin VB.ComboBox cboProcess 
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
      Height          =   286
      Left            =   8398
      Style           =   2  'Dropdown List
      TabIndex        =   39
      Top             =   7680
      Width           =   2639
   End
   Begin VB.TextBox txtupdate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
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
      Left            =   2340
      TabIndex        =   0
      Top             =   767
      Width           =   1911
   End
   Begin VB.TextBox txtExperience 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7560
      MaxLength       =   30
      TabIndex        =   42
      Top             =   8640
      Width           =   1950
   End
   Begin VB.CommandButton cmdNewWorkComName 
      BackColor       =   &H00C0C000&
      Caption         =   "!!!"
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
      Left            =   5880
      TabIndex        =   125
      Top             =   8640
      Width           =   345
   End
   Begin VB.ComboBox cmbWorkComName 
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
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   41
      Top             =   8640
      Width           =   3135
   End
   Begin VB.TextBox TxtPhone 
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
      Left            =   8112
      MaxLength       =   20
      TabIndex        =   18
      Top             =   3744
      Width           =   2899
   End
   Begin VB.CommandButton cmdSearch 
      Height          =   325
      Left            =   5122
      Picture         =   "frmEditEmpInformation.frx":048B
      Style           =   1  'Graphical
      TabIndex        =   120
      Top             =   1440
      Width           =   429
   End
   Begin VB.CommandButton cmdClose 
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
      Height          =   390
      Left            =   6480
      Style           =   1  'Graphical
      TabIndex        =   44
      ToolTipText     =   "Form Close"
      Top             =   9360
      Width           =   1455
   End
   Begin VB.CommandButton cmdSave 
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
      Height          =   390
      Left            =   3484
      TabIndex        =   43
      ToolTipText     =   "Update Record"
      Top             =   9360
      Width           =   1335
   End
   Begin VB.CommandButton cmdAddBusLine 
      BackColor       =   &H00C0C000&
      Caption         =   "!!!"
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
      Left            =   11115
      TabIndex        =   119
      Top             =   7124
      Width           =   351
   End
   Begin VB.ComboBox cboBusLine 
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
      Height          =   286
      Left            =   8398
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   38
      Top             =   7124
      Width           =   2639
   End
   Begin VB.CommandButton cmdTrans 
      Caption         =   "Trans&fer"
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
      Height          =   315
      Left            =   4800
      TabIndex        =   117
      Top             =   4560
      Visible         =   0   'False
      Width           =   885
   End
   Begin VB.CommandButton CmdTransShow 
      Caption         =   "&t"
      Height          =   285
      Left            =   6420
      TabIndex        =   116
      Top             =   10080
      Width           =   525
   End
   Begin VB.CommandButton cmdPicture 
      Caption         =   "Add Picture"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   468
      Left            =   5759
      TabIndex        =   115
      Top             =   3588
      Visible         =   0   'False
      Width           =   793
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Dept/Sub Dept"
      Height          =   345
      Left            =   600
      TabIndex        =   114
      Top             =   2850
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   345
      Left            =   1080
      TabIndex        =   109
      Top             =   1770
      Visible         =   0   'False
      Width           =   1005
   End
   Begin VB.CommandButton cmdFind 
      Caption         =   "&Find"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   5730
      TabIndex        =   108
      Top             =   2460
      Width           =   855
   End
   Begin VB.TextBox txtAttID 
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
      ForeColor       =   &H00800080&
      Height          =   285
      Left            =   5160
      MaxLength       =   14
      TabIndex        =   106
      Top             =   2130
      Width           =   1425
   End
   Begin VB.ComboBox cboBloodGroup 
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
      Height          =   286
      Left            =   8100
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   3016
      Width           =   2015
   End
   Begin VB.CommandButton cmdEditBloodGroup 
      BackColor       =   &H00C0C000&
      Caption         =   "!!!"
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
      Left            =   10166
      TabIndex        =   103
      Top             =   3016
      Width           =   351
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
      ForeColor       =   &H00800080&
      Height          =   286
      Left            =   8398
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   37
      Top             =   6570
      Width           =   2639
   End
   Begin VB.CommandButton cmdEditBusStop 
      BackColor       =   &H00C0C000&
      Caption         =   "!!!"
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
      Left            =   11115
      TabIndex        =   101
      Top             =   6570
      Width           =   351
   End
   Begin VB.CommandButton cmdRecall 
      Caption         =   "Left/Recall"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   5040
      Style           =   1  'Graphical
      TabIndex        =   46
      Top             =   9360
      Width           =   1215
   End
   Begin VB.TextBox txtRemarks 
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
      Height          =   559
      Left            =   8398
      MaxLength       =   50
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   36
      Top             =   5715
      Width           =   2639
   End
   Begin VB.TextBox txtSubDept 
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
      Left            =   6750
      MaxLength       =   50
      TabIndex        =   99
      Top             =   8280
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtDept 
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
      Left            =   3510
      MaxLength       =   50
      TabIndex        =   98
      Top             =   8280
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.TextBox txtEmpCode 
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
      Left            =   240
      MaxLength       =   50
      TabIndex        =   97
      Top             =   8280
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.ComboBox cboSex 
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
      Height          =   286
      Left            =   9420
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   1924
      Width           =   1095
   End
   Begin VB.CommandButton cmdShow 
      Caption         =   "&Show"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   325
      Left            =   4355
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1440
      Width           =   690
   End
   Begin VB.CommandButton cmdEditDistrict 
      BackColor       =   &H00C0C000&
      Caption         =   "!!!"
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
      Left            =   10166
      TabIndex        =   92
      Top             =   2652
      Width           =   351
   End
   Begin VB.CommandButton cmdEditReligion 
      BackColor       =   &H00C0C000&
      Caption         =   "!!!"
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
      Left            =   10166
      TabIndex        =   91
      Top             =   2288
      Width           =   351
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
      Height          =   390
      Left            =   2040
      Style           =   1  'Graphical
      TabIndex        =   45
      ToolTipText     =   "Delete Record"
      Top             =   9360
      Width           =   1215
   End
   Begin VB.ComboBox cboEmpCode 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.83
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   312
      Left            =   2340
      Sorted          =   -1  'True
      Style           =   1  'Simple Combo
      TabIndex        =   2
      Top             =   1440
      Width           =   1911
   End
   Begin VB.TextBox txtEmpName 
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
      Left            =   2340
      MaxLength       =   50
      TabIndex        =   4
      Top             =   1800
      Width           =   2715
   End
   Begin VB.Frame Frame2 
      Caption         =   "Educational Qualification"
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
      Height          =   2700
      Left            =   240
      TabIndex        =   60
      Top             =   5520
      Width           =   7995
      Begin VB.Frame Frame3 
         Caption         =   "Bus Availer"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1092
         Left            =   0
         TabIndex        =   110
         Top             =   845
         Width           =   1664
         Begin VB.TextBox txtBusAvailDate 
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
            Height          =   286
            Left            =   78
            TabIndex        =   34
            Top             =   702
            Width           =   1495
         End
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
            ForeColor       =   &H00800080&
            Height          =   255
            Left            =   810
            TabIndex        =   33
            Top             =   210
            Value           =   -1  'True
            Width           =   525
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
            ForeColor       =   &H00800080&
            Height          =   255
            Left            =   120
            TabIndex        =   32
            Top             =   210
            Width           =   615
         End
         Begin VB.Label Label22 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Availer Date : "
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
            Height          =   260
            Left            =   78
            TabIndex        =   141
            Top             =   468
            Width           =   1495
         End
      End
      Begin VB.TextBox txtBID 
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
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   91
         MaxLength       =   15
         TabIndex        =   35
         Top             =   2262
         Width           =   1534
      End
      Begin VB.CommandButton cmdFindB 
         Caption         =   "Find"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1800
         Style           =   1  'Graphical
         TabIndex        =   111
         Top             =   2327
         Width           =   675
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7095
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   585
         Width           =   735
      End
      Begin VB.TextBox txtDivision 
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
         Left            =   6120
         MaxLength       =   15
         TabIndex        =   30
         Top             =   585
         Width           =   855
      End
      Begin VB.TextBox txtPassYear 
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
         Left            =   6120
         MaxLength       =   15
         TabIndex        =   28
         Top             =   240
         Width           =   1695
      End
      Begin VB.TextBox txtInstitution 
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
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   29
         Top             =   585
         Width           =   2535
      End
      Begin VB.TextBox txtExamName 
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
         Left            =   1800
         MaxLength       =   20
         TabIndex        =   27
         Top             =   240
         Width           =   2535
      End
      Begin MSFlexGridLib.MSFlexGrid FlexGrid1 
         Height          =   1335
         Left            =   1770
         TabIndex        =   61
         Top             =   960
         Width           =   6165
         _ExtentX        =   11358
         _ExtentY        =   2468
         _Version        =   393216
         Rows            =   1
         Cols            =   5
         FixedCols       =   0
         BackColor       =   -2147483626
         ForeColor       =   0
         BackColorFixed  =   -2147483645
         ForeColorFixed  =   16776960
         BackColorSel    =   -2147483642
         ForeColorSel    =   -2147483633
         BackColorBkg    =   -2147483626
         GridColor       =   -2147483630
         GridColorFixed  =   -2147483630
         AllowBigSelection=   -1  'True
         ScrollBars      =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.1509
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label19 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "BEPZA ID No."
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
         Height          =   260
         Left            =   91
         TabIndex        =   112
         Top             =   2015
         Width           =   1534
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
         ForeColor       =   &H00000000&
         Height          =   260
         Index           =   16
         Left            =   1534
         TabIndex        =   69
         Top             =   234
         Width           =   260
      End
      Begin VB.Label lblExamName 
         Caption         =   "Name of Exam"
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
         Left            =   240
         TabIndex        =   68
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblInstitution 
         Caption         =   "Institution"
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
         Left            =   240
         TabIndex        =   67
         Top             =   585
         Width           =   1095
      End
      Begin VB.Label lblPassingYear 
         Caption         =   "Year of Passing"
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
         Left            =   4560
         TabIndex        =   66
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblDivision 
         Caption         =   "Class/Division"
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
         Left            =   4560
         TabIndex        =   65
         Top             =   585
         Width           =   1335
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
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   5
         Left            =   5880
         TabIndex        =   64
         Top             =   240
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
         ForeColor       =   &H00000000&
         Height          =   260
         Index           =   6
         Left            =   1534
         TabIndex        =   63
         Top             =   585
         Width           =   260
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
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   7
         Left            =   5880
         TabIndex        =   62
         Top             =   585
         Width           =   255
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Placement"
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
      Height          =   1395
      Left            =   240
      TabIndex        =   47
      Top             =   4080
      Width           =   11655
      Begin VB.ComboBox cboAdditional 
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
         Left            =   9480
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   240
         Width           =   2055
      End
      Begin VB.TextBox txtAppDate 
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
         Left            =   9210
         TabIndex        =   26
         Top             =   960
         Width           =   1605
      End
      Begin VB.CommandButton cmdEditDesignation 
         BackColor       =   &H00C0C000&
         Caption         =   "!!!"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   299
         Left            =   9022
         TabIndex        =   93
         ToolTipText     =   "Edit Designation"
         Top             =   240
         Width           =   351
      End
      Begin VB.ComboBox txtDepartment 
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
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   600
         Width           =   2535
      End
      Begin VB.TextBox txtJoiningDate 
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
         Left            =   1920
         TabIndex        =   19
         Top             =   240
         Width           =   2535
      End
      Begin VB.ComboBox cboSection 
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
         Left            =   7680
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   600
         Width           =   2655
      End
      Begin VB.ComboBox cboDesignation 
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
         Left            =   5880
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   240
         Width           =   3090
      End
      Begin VB.TextBox txtCurrRate 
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
         Left            =   6000
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   25
         Top             =   960
         Width           =   1515
      End
      Begin VB.TextBox txtOpenRate 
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
         Left            =   1920
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   24
         Top             =   960
         Width           =   1515
      End
      Begin VB.Label Label20 
         Caption         =   "Application Date : "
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
         Left            =   7650
         TabIndex        =   113
         Top             =   990
         Width           =   1515
      End
      Begin VB.Label Label28 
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
         Left            =   240
         TabIndex        =   59
         Top             =   600
         Width           =   1095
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
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   19
         Left            =   1651
         TabIndex        =   58
         Top             =   600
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
         ForeColor       =   &H00000000&
         Height          =   260
         Index           =   21
         Left            =   7436
         TabIndex        =   57
         Top             =   598
         Width           =   260
      End
      Begin VB.Label Label30 
         Caption         =   "Section / Sub Dept."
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
         Left            =   5400
         TabIndex        =   56
         Top             =   600
         Width           =   1695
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
         ForeColor       =   &H00000000&
         Height          =   260
         Index           =   20
         Left            =   5616
         TabIndex        =   55
         Top             =   234
         Width           =   260
      End
      Begin VB.Label Label29 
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4560
         TabIndex        =   54
         Top             =   240
         Width           =   1215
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
         ForeColor       =   &H00000000&
         Height          =   260
         Index           =   18
         Left            =   1651
         TabIndex        =   53
         Top             =   234
         Width           =   260
      End
      Begin VB.Label Label27 
         Caption         =   "Date of Joining"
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
         Left            =   240
         TabIndex        =   52
         Top             =   240
         Width           =   1335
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
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   24
         Left            =   5790
         TabIndex        =   51
         Top             =   960
         Width           =   255
      End
      Begin VB.Label Label4 
         Caption         =   "Current Rate"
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
         Left            =   4680
         TabIndex        =   50
         Top             =   960
         Width           =   1125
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
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   23
         Left            =   1651
         TabIndex        =   49
         Top             =   960
         Width           =   255
      End
      Begin VB.Label Label3 
         Caption         =   "Opening Rate"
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
         Left            =   240
         TabIndex        =   48
         Top             =   960
         Width           =   1215
      End
   End
   Begin VB.TextBox txtHusbandName 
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
      Left            =   2340
      MaxLength       =   50
      TabIndex        =   7
      Top             =   2880
      Width           =   4245
   End
   Begin VB.TextBox txtMotherName 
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
      Left            =   2340
      MaxLength       =   50
      TabIndex        =   6
      Top             =   2520
      Width           =   2715
   End
   Begin VB.TextBox txtPreAddress 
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
      Height          =   468
      Left            =   2340
      MaxLength       =   254
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   8
      Top             =   3240
      Width           =   3315
   End
   Begin VB.TextBox txtBirthDate 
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
      Left            =   8100
      TabIndex        =   11
      Top             =   1521
      Width           =   2415
   End
   Begin VB.TextBox txtFatherName 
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
      Left            =   2340
      MaxLength       =   50
      TabIndex        =   5
      Top             =   2160
      Width           =   2715
   End
   Begin VB.TextBox txtAge 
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
      Height          =   300
      Left            =   8100
      MaxLength       =   3
      TabIndex        =   12
      Top             =   1924
      Width           =   615
   End
   Begin VB.ComboBox txtReligion 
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
      Height          =   286
      Left            =   8100
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   2288
      Width           =   2015
   End
   Begin VB.TextBox txtPerAddress 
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
      Height          =   615
      Left            =   7140
      MaxLength       =   254
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   10
      Top             =   845
      Width           =   3375
   End
   Begin VB.ComboBox cboDistrict 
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
      Height          =   286
      Left            =   8100
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   2652
      Width           =   2015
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
      ForeColor       =   &H00000000&
      Height          =   260
      Index           =   27
      Left            =   7852
      TabIndex        =   140
      Top             =   3744
      Width           =   260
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
      ForeColor       =   &H00000000&
      Height          =   260
      Index           =   26
      Left            =   7852
      TabIndex        =   139
      Top             =   3380
      Width           =   260
   End
   Begin VB.Label Label35 
      Alignment       =   1  'Right Justify
      Caption         =   "Marrital Status"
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
      Left            =   6526
      TabIndex        =   138
      Top             =   3380
      Width           =   1274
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
      ForeColor       =   &H00000000&
      Height          =   260
      Index           =   17
      Left            =   2080
      TabIndex        =   137
      Top             =   3744
      Width           =   260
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
      ForeColor       =   &H00000000&
      Height          =   260
      Index           =   15
      Left            =   2080
      TabIndex        =   135
      Top             =   767
      Width           =   260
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
      ForeColor       =   &H00000000&
      Height          =   260
      Index           =   25
      Left            =   2080
      TabIndex        =   134
      Top             =   1092
      Width           =   260
   End
   Begin VB.Label Label37 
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
      Height          =   260
      Left            =   312
      TabIndex        =   133
      Top             =   1092
      Width           =   1599
   End
   Begin VB.Label Label36 
      Caption         =   "Machine : "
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
      Left            =   8385
      TabIndex        =   132
      Top             =   8034
      Width           =   1092
   End
   Begin VB.Label Label34 
      Caption         =   "Process : "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   234
      Left            =   8385
      TabIndex        =   130
      Top             =   7436
      Width           =   1092
   End
   Begin VB.Label lblexperience 
      Caption         =   "Experienced Company  :"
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
      Left            =   240
      TabIndex        =   128
      Top             =   8640
      Width           =   2295
   End
   Begin VB.Label Label33 
      Caption         =   "Update Date "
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
      Left            =   312
      TabIndex        =   127
      Top             =   767
      Width           =   1245
   End
   Begin VB.Label Label32 
      Caption         =   "Experience :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   221
      Left            =   6357
      TabIndex        =   126
      Top             =   8697
      Width           =   1040
   End
   Begin VB.Label Label26 
      BackColor       =   &H8000000D&
      Height          =   855
      Left            =   0
      TabIndex        =   124
      Top             =   9120
      Width           =   12135
   End
   Begin VB.Label Label25 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Edit Employee Information"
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
      Left            =   169
      TabIndex        =   123
      Top             =   130
      Width           =   4004
   End
   Begin VB.Label Label24 
      BackColor       =   &H8000000D&
      Height          =   663
      Left            =   0
      TabIndex        =   122
      Top             =   0
      Width           =   12135
   End
   Begin VB.Label Label23 
      Alignment       =   1  'Right Justify
      Caption         =   "Phone No."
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
      Left            =   6786
      TabIndex        =   121
      Top             =   3744
      Width           =   1001
   End
   Begin VB.Label Label21 
      AutoSize        =   -1  'True
      Caption         =   "Bus Line : "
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
      Height          =   208
      Left            =   8385
      TabIndex        =   118
      Top             =   6890
      Width           =   845
   End
   Begin VB.Label Label18 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Attend. ID No."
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
      Left            =   5160
      TabIndex        =   107
      Top             =   1860
      Width           =   1425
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
      ForeColor       =   &H00000000&
      Height          =   260
      Index           =   14
      Left            =   7839
      TabIndex        =   105
      Top             =   3016
      Width           =   260
   End
   Begin VB.Label Label17 
      Alignment       =   1  'Right Justify
      Caption         =   "Blood Group"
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
      Left            =   6760
      TabIndex        =   104
      Top             =   3016
      Width           =   1040
   End
   Begin VB.Label Label16 
      Caption         =   "Bus Stoppage : "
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
      Left            =   8398
      TabIndex        =   102
      Top             =   6331
      Width           =   1339
   End
   Begin VB.Label Label14 
      Caption         =   "Remarks : "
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
      Left            =   8424
      TabIndex        =   100
      Top             =   5473
      Width           =   910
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
      ForeColor       =   &H00000000&
      Height          =   260
      Index           =   0
      Left            =   7839
      TabIndex        =   96
      Top             =   2288
      Width           =   260
   End
   Begin VB.Label Label1 
      Caption         =   "Sex"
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
      Left            =   8820
      TabIndex        =   95
      Top             =   1924
      Width           =   375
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
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   13
      Left            =   9180
      TabIndex        =   94
      Top             =   1924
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
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   22
      Left            =   2080
      TabIndex        =   90
      Top             =   1440
      Width           =   255
   End
   Begin VB.Label Label31 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   312
      TabIndex        =   89
      Top             =   1440
      Width           =   1335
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
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   1
      Left            =   2080
      TabIndex        =   88
      Top             =   1800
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
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   12
      Left            =   2080
      TabIndex        =   87
      Top             =   2880
      Width           =   255
   End
   Begin VB.Label Label11 
      Caption         =   "Husband Name"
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
      Left            =   312
      TabIndex        =   86
      Top             =   2880
      Width           =   1455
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
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   10
      Left            =   2080
      TabIndex        =   85
      Top             =   2520
      Width           =   255
   End
   Begin VB.Label Label10 
      Caption         =   "Mother's Name"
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
      Left            =   312
      TabIndex        =   84
      Top             =   2520
      Width           =   1335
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
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   11
      Left            =   2080
      TabIndex        =   83
      Top             =   3240
      Width           =   255
   End
   Begin VB.Label Label15 
      Caption         =   "Present Address"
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
      Left            =   312
      TabIndex        =   82
      Top             =   3240
      Width           =   1455
   End
   Begin VB.Label Label9 
      Alignment       =   1  'Right Justify
      Caption         =   "Age"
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
      Left            =   6786
      TabIndex        =   81
      Top             =   1924
      Width           =   1001
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Date of Birth"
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
      Left            =   6708
      TabIndex        =   80
      Top             =   1521
      Width           =   1092
   End
   Begin VB.Label Label2 
      Caption         =   "Father's Name"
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
      Left            =   312
      TabIndex        =   79
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Label Label7 
      Caption         =   "Employee Name"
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
      Left            =   312
      TabIndex        =   78
      Top             =   1800
      Width           =   1455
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
      ForeColor       =   &H00000000&
      Height          =   260
      Index           =   2
      Left            =   7839
      TabIndex        =   77
      Top             =   1924
      Width           =   260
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
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   3
      Left            =   2080
      TabIndex        =   76
      Top             =   2160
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
      ForeColor       =   &H00000000&
      Height          =   260
      Index           =   4
      Left            =   7839
      TabIndex        =   75
      Top             =   1521
      Width           =   260
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      Caption         =   "Religion"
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
      Left            =   6786
      TabIndex        =   74
      Top             =   2288
      Width           =   1001
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Permanent Address"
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
      Index           =   0
      Left            =   5200
      TabIndex        =   73
      Top             =   845
      Width           =   1690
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
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   8
      Left            =   6945
      TabIndex        =   72
      Top             =   845
      Width           =   195
   End
   Begin VB.Label Label12 
      Alignment       =   1  'Right Justify
      Caption         =   "District"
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
      Left            =   6786
      TabIndex        =   71
      Top             =   2652
      Width           =   1001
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
      ForeColor       =   &H00000000&
      Height          =   260
      Index           =   9
      Left            =   7839
      TabIndex        =   70
      Top             =   2652
      Width           =   260
   End
End
Attribute VB_Name = "frmEditEmpInformation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Dim designation1 As String
    Dim deptname1 As String
    Dim section1 As String
    Dim salary1 As String

Private Sub cboAdditional_GotFocus()
'    cboAdditional.Clear
'    Set rs = New ADODB.Recordset
'    rs.Open "Select DISTINCT Designation from Designation_Additional WHERE STATUS=0 ORDER by designation", MainConn, adOpenStatic
'        If rs.EOF = False And rs.BOF = False Then
'            Do Until rs.EOF
'                cboAdditional.AddItem rs![Designation]
'            rs.MoveNext
'            Loop
'
''        Else
''        cboAdditional.AddItem ("N/A")
'        End If
'
'    rs.Close
'    Set rs = Nothing
    
End Sub

Private Sub cboAdditional_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub cboBloodGroup_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboBusLine_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboBusStop_Click()
    Call addBusStopLine(cboBusLine, cboBusStop)
End Sub

Private Sub cboBusStop_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboCategory_Click()
    If Mid(cboCategory.Text, 1, 1) = "W" Or Mid(cboCategory.Text, 1, 1) = "F" Then
        cboCategory.Tag = 1
    Else
        cboCategory.Tag = 2
    End If
End Sub

Private Sub cboDesignation_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboDistrict_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_GotFocus()
'    SendKeys "{Home}+{End}"
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_KeyPress(KeyAscii As Integer)
    SingleCodeFunc KeyAscii
End Sub

Private Sub cboEmpCode_LostFocus()
    cboEmpCode.Text = Trim(UCase(cboEmpCode.Text))
End Sub

Private Sub cboMachine_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboMStatus_Click()
  If Len(cboMStatus) = 0 Then Exit Sub
  cboMStatus.Tag = Left(cboMStatus.Text, 1)
End Sub
Private Sub cboNID_Click()
  If Len(cboNID) = 0 Then Exit Sub
  cboNID.Tag = Left(cboNID.Text, 1)
End Sub
Private Sub cboprocess_GotFocus()
'If Len(cboDesignation) = 0 Then
'MsgBox "Select the Designation", vbInformation, "Information"
'cboDesignation.SetFocus
'Exit Sub
'End If
'Call ProcessName(cboprocess, cboDesignation)
End Sub

Private Sub cboProcess_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSection_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSex_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbWorkComName_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub cmdAdd_Click()
If FlexGrid1.row = 0 Then
        If Len(txtExamName) = 0 Then
          MsgBox "Type Name of Exam", vbInformation, cnstMsgInfo
          txtExamName.SetFocus
          Exit Sub
        End If
    
        With FlexGrid1
            .Rows = .Rows + 1
            .row = .Rows - 1
            .col = 0
            .Text = txtExamName.Text
            .col = 1
            .Text = txtPassYear.Text
            .col = 2
            .Text = txtInstitution.Text
            .col = 3
            .Text = txtDivision.Text
            .col = 4
            .Text = .row
        End With

        If MsgBox("Continue for Multiple Entry", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbYes Then
          txtExamName.SetFocus
        Else
          txtRemarks.SetFocus
        End If
        txtExamName.Text = ""
        txtPassYear.Text = ""
        txtInstitution.Text = ""
        txtDivision.Text = ""
 Else
    MsgBox "You Can Not Enter Multiple Entry", vbInformation, cnstMsgQ
    txtExamName.Text = ""
    txtPassYear.Text = ""
    txtInstitution.Text = ""
    txtDivision.Text = ""
    Exit Sub
 End If
End Sub

Private Sub cmdAddBusLine_Click()
'    frmCreateBusLine.Show 1
End Sub

Private Sub cmdaddprocess_Click()
frmCreateProcess.Show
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
If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code No.", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If
If Len(txtEmpName) = 0 Then
  MsgBox "Employee Name not found", vbInformation, cnstMsgInfo
  txtEmpName.SetFocus
  Exit Sub
End If
If Len(txtJoiningDate) = 0 Then
  MsgBox "Date of Joining not found", vbInformation, cnstMsgInfo
  txtJoiningDate.SetFocus
  Exit Sub
End If
If Len(txtOpenRate) = 0 Then
  MsgBox "Opening Rate not found", vbInformation, cnstMsgInfo
  txtOpenRate.SetFocus
  Exit Sub
End If
''If Len(txtCurrRate) = 0 Then
''  MsgBox "Current Rate not found", vbInformation, cnstMsgInfo
''  txtCurrRate.SetFocus
''  Exit Sub
''End If

If MsgBox("Are you sure to Delete this Record Permanently", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub

Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM OverTime_Entry WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "This record cannot be Deleted", vbInformation, cnstMsgInfo
  Exit Sub
End If
r.Close

StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "This record cannot be Deleted", vbInformation, cnstMsgInfo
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

MainComm.CommandText = "SET NOCOUNT ON Insert Into Employee_Information_DelEdit (RegId,ComID,EmployeeCode,Name,FathersName,Age,BirthDate,Religion,PreAddress,PerAddress,NID,Phone,District,JoiningDate,Department,[Section],Designation,DesigAddi,OpenRate,CurrRate,MothersName,HusbandName,Sex,Remarks,MLeave,MLeft,Reason,BusStop,BusLine,WStatus,BloodGroup,EmpAttID,BepzaID,BusAvail,AttOff,ShiftID,BusAvailDate,AppDate,EmpLVID,FracPay,FracPayOT,LeftDate,LocalAddress,Experience,CompName,Process,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime,MLDate,DiscDate)" _
                    & " Select RegId,ComID,EmployeeCode,Name,FathersName,Age,BirthDate,Religion,PreAddress,PerAddress,NID,Phone,District,JoiningDate,Department,[Section],Designation,DesigAddi,OpenRate,CurrRate,MothersName,HusbandName,Sex,Remarks,MLeave,MLeft,Reason,BusStop,BusLine,WStatus,BloodGroup,EmpAttID,BepzaID,BusAvail,AttOff,ShiftID,BusAvailDate,AppDate,EmpLVID,FracPay,FracPayOT,LeftDate,LocalAddress,Experience,CompName,Process," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "','" & Now & "',MLDate,DiscDate FROM Employee_Information WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Employee_Information WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Edu_Qualification WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Absent_Entry WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Salary_And_Wages WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM OverTime_Entry WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Bonus_Entry WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Increment_Information WHERE ComID=" & CompanyID & " AND EmpCode='" & cboEmpCode.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Pro_Fund WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Mat_Leave_Benifit WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON DELETE FROM New_Emp_PF_Member WHERE ComID=" & CompanyID & " AND EmpCode='" & cboEmpCode.Text & "';"
MainComm.Execute

MainComm.CommandText = "DELETE FROM Acc_New_Ledger WHERE ((comID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
MainComm.Execute
MainComm.CommandText = "DELETE FROM Acc_Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
MainComm.Execute
MainComm.CommandText = "DELETE FROM Acc_Salary_And_Wages WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
MainComm.Execute

MainConn.CommitTrans

Call Emphistory(cboEmpCode, txtEmpName, cboDesignation, txtDepartment, cboSection, txtJoiningDate, 1)
ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  MainConn.RollbackTrans

  Err.Number = 0
  Exit Sub
End If


Screen.MousePointer = vbDefault

MsgBox "Successfully Deleted", vbInformation, cnstMsgInfo

Call TextBoxNull

cboEmpCode.ListIndex = -1
cboEmpCode.SetFocus
End Sub

Private Sub cmdEditBloodGroup_Click()
'    frmEditBloodGroup.Show 1
End Sub

Private Sub cmdEditBusStop_Click()
'    frmEditBusStop.Show 1
End Sub

Private Sub cmdEditDesignation_Click()
'    frmEditDesignation.Show 1
End Sub

Private Sub cmdEditDistrict_Click()
'    frmEditDistrict.Show 1
End Sub

Private Sub cmdEditReligion_Click()
'    frmEditReligion.Show 1
End Sub

Private Sub cmdFind_Click()
    If Len(txtAttID) = 0 Then Exit Sub
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmpAttID='" & txtAttID.Text & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        cboEmpCode.Text = r![EmployeeCode]
        cmdShow_Click
    Else
        MsgBox "Record not found", vbInformation, cnstMsgInfo
        Call TextBoxNull
        txtAttID.SetFocus
        cboEmpCode.Text = ""
    End If
    Set r = Nothing
End Sub

Private Sub cmdFindB_Click()
    If Len(txtBID) = 0 Then Exit Sub

    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (BepzaID='" & txtBID.Text & "'));"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        cboEmpCode.Text = r![EmployeeCode]
        cmdShow_Click
    Else
        MsgBox "Record not found", vbInformation, cnstMsgInfo
        Call TextBoxNull
        txtBID.SetFocus
        cboEmpCode.Text = ""
    End If
    Set r = Nothing
End Sub

Private Sub cmdNewWorkComName_Click()
frmCreateWorkCompany.Show 1
    cmbWorkComName.SetFocus
End Sub

Private Sub cmdPicture_Click()
    frmUpdateEmployeePicture.Show 1
End Sub

Private Sub cmdRecall_Click()
  frmRecallEmployee.Show 1
End Sub

Private Sub cmdSave_Click()

Dim V_NewCode As String, strJRMgt As String * 1
Dim V_ComID As Byte, EmpCategory As String
Dim Exam As String
Dim PYear As String
Dim Inst As String
Dim Divi As String
DeleteRow = 2
    
    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
      MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
      Exit Sub
    End If
    
    If Len(txtupdate) = 0 Then
      MsgBox "Enter Date", vbInformation, cnstMsgInfo
      txtupdate.SetFocus
      Exit Sub
    End If
    If Len(cboCategory.Text) = 0 Then
        MsgBox "Select employee category.", vbInformation, cnstMsgInfo
        cboCategory.SetFocus
        Exit Sub
    End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code No.", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
        Exit Sub
    End If
    If Len(txtEmpName) = 0 Then
        MsgBox "Type Name of Employee", vbInformation, cnstMsgInfo
        txtEmpName.SetFocus
        Exit Sub
    End If
    If Len(cboSex) = 0 Then
        MsgBox "Select Male/Female", vbInformation, cnstMsgInfo
        cboSex.SetFocus
        Exit Sub
    End If
    If Len(txtReligion) = 0 Then
        MsgBox "Select Religion of Employee", vbInformation, cnstMsgInfo
        txtReligion.SetFocus
        Exit Sub
    End If
    If Len(cboDistrict) = 0 Then
        MsgBox "Select Name of District", vbInformation, cnstMsgInfo
        cboDistrict.SetFocus
        Exit Sub
    End If
    If Len(cboBloodGroup) = 0 Then
        MsgBox "Select Name of Blood Group", vbInformation, cnstMsgInfo
        cboBloodGroup.SetFocus
        Exit Sub
    End If
    If Len(txtJoiningDate) = 0 Then
        MsgBox "Type Date of Joining", vbInformation, cnstMsgInfo
        txtJoiningDate.SetFocus
        Exit Sub
    End If
    If Len(txtAppDate) = 0 Then
        MsgBox "Type Date of Application", vbInformation, cnstMsgInfo
        txtAppDate.SetFocus
        Exit Sub
    End If
    If optYes.Value = True Then
        If Len(txtBusAvailDate) = 0 Then
            MsgBox "Type Bus Availer Date", vbInformation, cnstMsgInfo
            txtBusAvailDate.SetFocus
            Exit Sub
        End If
        If Len(cboBusLine) = 0 Then
            MsgBox "Select Bus Line", vbInformation, cnstMsgInfo
            cboBusLine.SetFocus
            Exit Sub
        End If
    End If
    If Len(cboDesignation) = 0 Then
        MsgBox "Select Name of Designation", vbInformation, cnstMsgInfo
        cboDesignation.SetFocus
        Exit Sub
    End If
    If Len(cboAdditional) = 0 Then
        MsgBox "You should provide equivalent designation", vbInformation, cnstMsgInfo
        cboAdditional.SetFocus
        Exit Sub
    End If
    If Len(txtDepartment) = 0 Then
        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
        txtDepartment.SetFocus
        Exit Sub
    End If
    If Len(cboSection) = 0 Then
        MsgBox "Select Name of Sub Department", vbInformation, cnstMsgInfo
        cboSection.SetFocus
        Exit Sub
    End If
    If Len(txtOpenRate) = 0 Then
        MsgBox "Type Opening Rate of Employee", vbInformation, cnstMsgInfo
        txtOpenRate.SetFocus
        Exit Sub
    End If
''    If Len(txtCurrRate) = 0 Then
''        MsgBox "Type Current Rate of Employee", vbInformation, cnstMsgInfo
''        txtCurrRate.SetFocus
''        Exit Sub
''    End If
    If Len(cmbWorkComName) = 0 Then
        MsgBox "Select Company Name", vbInformation, "Company Name"
        cmbWorkComName.SetFocus
        Exit Sub
    End If
    If Len(cboProcess) = 0 Then
        MsgBox "Select process Name", vbInformation, "Process Name"
        cboProcess.SetFocus
        Exit Sub
    End If
    If Len(cboMachine) = 0 Then
        MsgBox "Select Process/Machine Name", vbInformation, "Machine Name"
        cboMachine.SetFocus
        Exit Sub
    End If
    
    If cboEmpCode.Text <> txtEmpCode.Text Then
        Set r = New ADODB.Recordset
        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Duplicate Employee Code", vbInformation, cnstMsgInfo
            cboEmpCode.SetFocus
        Exit Sub
        End If
        r.Close
    End If
    
    
    Call Validity(txtupdate, True)
    If VAREXIT = 1 Then Exit Sub
    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    If Len(txtExamName) = 0 And FlexGrid1.Rows = 1 Then
        If MsgBox("You do not Entry any Record of Educational Qualification, Continue", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
    End If
    V_ComID = CompanyID
    V_NewCode = cboEmpCode.Text
    
    ''  Employee Category
    EmpCategory = Mid(cboCategory.Text, 1, 1)
    If optYes.Value = True Then Exam = "Y" Else Exam = "N"

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Employee_Information_DelEdit(ComID,EmployeeCode,[Name],FathersName,Age,BirthDate,Religion,PreAddress,PerAddress,NID,Phone,District,JoiningDate,Department,[Section],Designation,DesigAddi,OpenRate,CurrRate,MothersName,HusbandName," _
                    & " Sex,Remarks,MLeave,MLeft,BusStop,BusLine,WStatus,BloodGroup,EmpAttID,BusAvail,AttOff,ShiftID,AppDate,BusAvailDate,EmpLVID,FracPay,FracPayOT,Experience,CompName,Process,ProcessCat,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime)" _
                    & " Select ComID,EmployeeCode,[Name],FathersName,Age,BirthDate,Religion,PreAddress,PerAddress,NID,Phone,District,JoiningDate,Department,[Section],Designation,DesigAddi,OpenRate,CurrRate,MothersName,HusbandName," _
                    & " Sex,Remarks,MLeave,MLeft,BusStop,BusLine,WStatus,BloodGroup,EmpAttID,BusAvail,AttOff,ShiftID,AppDate,BusAvailDate,EmpLVID,FracPay,FracPayOT,Experience,CompName,Process,ProcessCat," & DeleteRow & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE() from Employee_Information" _
                    & " WHERE ((ComID=" & V_ComID & ") AND (EmployeeCode='" & txtEmpCode.Text & "')) ;"
MainComm.Execute
          
                
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET EmployeeCode='" & V_NewCode & "',Name='" & txtEmpName.Text & "',FathersName='" & txtFatherName.Text & "',MothersName='" & txtMotherName.Text & "'," _
        & " HusbandName='" & txtHusbandName.Text & "', Age='" & txtAge.Text & "',BirthDate='" & Format(txtBirthDate.Text, cnstDtFrmtQ) & "',Sex='" & cboSex.Text & "',Religion='" & txtReligion.Text & "'," _
        & " PreAddress='" & txtPreAddress.Text & "',PerAddress='" & txtPerAddress.Text & "',NID='" & cboNID.Tag & cboMStatus.Tag & txtNID.Text & "', phone='" & TxtPhone.Text & "', District='" & cboDistrict.Text & "',JoiningDate='" & Format(txtJoiningDate.Text, cnstDtFrmtQ) & "'," _
        & " Department='" & txtDepartment.Text & "',[Section]='" & cboSection.Text & "',Designation='" & cboDesignation.Text & "',DesigAddi='" & cboAdditional & "',Remarks='" & txtRemarks.Text & "',BusStop='" & cboBusStop.Text & "'," _
        & " BusLine='" & cboBusLine.Text & "',BloodGroup='" & cboBloodGroup.Text & "', WStatus='" & EmpCategory & "', BusAvail='" & Exam & "', EmpLVId = " & cboCategory.Tag & ", AppDate='" & Format(txtAppDate.Text, cnstDtFrmtQ) & "'," _
        & " BusAvailDate='" & Format(txtBusAvailDate.Text, cnstDtFrmtQ) & "',Experience='" & txtExperience & "',CompName='" & cmbWorkComName & "',Process='" & cboProcess & "',ProcessCat='" & cboMachine & "',DeleteRow=" & DeleteRow & "," _
        & " UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((ComID=" & V_ComID & ") AND (EmployeeCode='" & txtEmpCode.Text & "'));"
    MainComm.Execute
        
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Edu_Qualification_DelEdit(ComID,EmployeeCode,ExamName,PassingYear,Institution,Division,SLNo,DeleteRow,UserID,IDNo,Entrydate,Entrytime)" _
        & " Select ComID,EmployeeCode,ExamName,PassingYear,Institution,Division,SLNo," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE() from Emp_Edu_Qualification" _
        & " WHERE ComID=" & V_ComID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
        
    MainComm.Execute
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Emp_Edu_Qualification WHERE ComID=" & V_ComID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
    MainComm.Execute
    
    If Len(txtExamName) <> 0 And FlexGrid1.Rows = 1 Then
        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Edu_Qualification VALUES(" & V_ComID & ",'" & V_NewCode & "','" & txtExamName.Text & "'," _
                & " '" & txtPassYear.Text & "','" & txtInstitution.Text & "','" & txtDivision.Text & "',1,0," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
        MainComm.Execute
    End If
    With FlexGrid1
        If .Rows > 1 Then
            For intI = 1 To .Rows - 1
                .row = intI
                .col = 0:        Exam = .Text
                .col = 1:        PYear = .Text
                .col = 2:        Inst = .Text
                .col = 3:        Divi = .Text
                .col = 4:        SNo = CByte(.Text)
                
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Edu_Qualification VALUES(" & V_ComID & ",'" & V_NewCode & "'," _
                          & " '" & Exam & "','" & PYear & "','" & Inst & "','" & Divi & "'," & SNo & ",0," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
                MainComm.Execute
            Next intI
        End If
    End With
    If txtDepartment.Text <> txtDept.Text Then

        MainComm.CommandText = "Exec PRCDEPTINFO " & V_ComID & ",'" & txtDepartment.Text & "','" & EmpCategory & "','" & txtEmpCode.Text & "' "
        MainComm.Execute
    
    End If
    If cboSection.Text <> txtSubDept.Text Then
    
        MainComm.CommandText = "Exec PRCSECTIONINFO " & V_ComID & ",'" & cboSection.Text & "','" & EmpCategory & "','" & txtEmpCode.Text & "' "
        MainComm.Execute
    
    End If
    If V_NewCode <> txtEmpCode.Text Then
    
        MainComm.CommandText = "Exec PRCEMPCODEINFO " & V_ComID & ",'" & V_NewCode & "','" & EmpCategory & "','" & txtEmpCode.Text & "' "
        MainComm.Execute

        MainComm.CommandText = "Exec PrcEmpBackPacPay_Transfer " & CompanyID & "," & CompanyID & ",'" & V_NewCode & "','" & txtEmpCode.Text & "' "
        MainComm.Execute
   
        MainComm.CommandText = "Exec PrcEmpBackPacPay_TransferN " & CompanyID & "," & CompanyID & ",'" & V_NewCode & "','" & txtEmpCode.Text & "' "
        MainComm.Execute
        
        MainComm.CommandText = "Exec PrcEmpBackPacPay_TransferOT " & CompanyID & "," & CompanyID & ",'" & V_NewCode & "','" & txtEmpCode.Text & "' "
        MainComm.Execute
   End If
    
   If cboDesignation.Text <> txtDesig.Text Then
    
        MainComm.CommandText = "Exec PRCDESIGNATION " & V_ComID & ",'" & cboDesignation.Text & "','" & txtEmpCode.Text & "' "
        MainComm.Execute
    
    End If
    
     MainConn.CommitTrans
     
     Call Emphistory(V_NewCode, txtEmpName, cboDesignation, txtDepartment, cboSection, txtJoiningDate, 2)

ErrorHandler:
   If Err.Number <> 0 Then
      MsgBox Err.Description, vbCritical, cnstMsgErDB
     Screen.MousePointer = vbDefault
    MainConn.RollbackTrans

     Err.Number = 0
     Exit Sub
    End If
    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

    
    Call TextBoxNull
    
    Screen.MousePointer = vbDefault
    cboEmpCode.SetFocus
End Sub

Private Sub cmdSearch_Click()
    frmSearching.Show 1
End Sub

Private Sub cmdShow_Click()
     
'     r.Open "Select * from ViewUserPermission where EmployeeCode='" &  & "'"
    
    If Len(cboEmpCode) = 0 Then Exit Sub
    
    Call TextBoxNull
    
    Set r = New ADODB.Recordset
    Set R1 = New ADODB.Recordset
'    Set rs = New ADODB.Recordset
'    rs.Open "Select DStatus from Sys_User_Name WHERE Userid='" & bytUserID & "'", MainConn, adOpenStatic
'    If rs![DStatus] = 1 Then
'    If boJRMgt = True Or boSRMgt = True Or MDIfrmMain.lblPassword = "SOFTPROG" Then
'       StrRecord = "SELECT * FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
'        r.Open StrRecord, MainConn, adOpenStatic
'    End If

'Else
'        StrRecord = "SELECT * FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "') AND (WStatus IN ('W', 'F')));"
'    End If

'Set r = New ADODB.Recordset
StrRecord = "SELECT dbo.Sub_Dept_Name.DeptName, dbo.Sub_Dept_Name.SubDeptName, dbo.Sys_SubDept_MS.UserId," _
& " dbo.Sys_SubDept_MS.Menu_Dept_Id , dbo.Sys_SubDept_MS.Menu_SubDept_Id, dbo.Sub_Dept_Name.ComID, dbo.Employee_Information.EmployeeCode" _
& " FROM  dbo.Sys_SubDept_MS INNER JOIN dbo.Sub_Dept_Name ON dbo.Sys_SubDept_MS.Menu_Dept_Id = dbo.Sub_Dept_Name.DeptId AND" _
& " dbo.Sys_SubDept_MS.Menu_SubDept_Id = dbo.Sub_Dept_Name.SubdeptId INNER JOIN" _
& " dbo.Employee_Information ON dbo.Sub_Dept_Name.DeptName = dbo.Employee_Information.Department AND" _
& " dbo.Sub_Dept_Name.SubDeptName = dbo.Employee_Information.[Section]" _
& " WHERE(dbo.Employee_Information.EmployeeCode = '" & cboEmpCode.Text & "') AND (dbo.Sys_SubDept_MS.UserId =" & bytUserID & " )"
r.Open StrRecord, MainConn, adOpenStatic
        If r.RecordCount <= 0 Then
            MsgBox " Employee Code Not valid ", vbInformation, cnstMsgInfo
            cboEmpCode.SetFocus
        Exit Sub
        Else
StrRecord = "SELECT * FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
        End If
        r.Close


    'If CompanyID <> 1 Then StrRecord = "SELECT * FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
'    If CompanyID = 1 Or CompanyID = 7 Then
'    Else
'        StrRecord = "SELECT * FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
'    End If
    R1.Open StrRecord, MainConn, adOpenStatic
    If R1.RecordCount = 0 Then
        MsgBox "Record not found", vbInformation, cnstMsgInfo
        Call TextBoxNull
        cboEmpCode.SetFocus
    Exit Sub
    End If

    txtEmpCode.Text = R1![EmployeeCode]
    If Len(R1![EmpAttID]) <> 0 Then txtAttID.Text = R1![EmpAttID]
    txtEmpName.Text = R1![Name]
    txtFatherName.Text = R1![FathersName]
    txtMotherName.Text = R1![MothersName]
    txtHusbandName.Text = R1![HusbandName]
    txtAge.Text = R1![Age]

    If Len(R1![Sex]) <> 0 Then cboSex.Text = R1![Sex] Else cboSex.ListIndex = -1
    
    If R1![WSTATUS] = "S" Then
        cboCategory.ListIndex = 3
    ElseIf R1![WSTATUS] = "J" Then
        cboCategory.ListIndex = 2
    ElseIf R1![WSTATUS] = "F" Then
        cboCategory.ListIndex = 1
    ElseIf R1![WSTATUS] = "W" Then
        cboCategory.ListIndex = 0
    End If
    
    If Len(R1![BepzaID]) <> 0 Then txtBID.Text = R1![BepzaID]

On Error Resume Next
    cboDistrict.Text = R1![District]
    If Len(R1![BloodGroup]) <> 0 Then cboBloodGroup.Text = R1![BloodGroup]
    txtBirthDate.Text = Format(R1![BirthDate], "DD-MMM-YYYY")
    txtReligion.Text = R1![Religion]
    txtPreAddress.Text = R1![PreAddress]
    txtPerAddress.Text = R1![PerAddress]
    
    If Left(R1![NID], 1) = "N" Then
      cboNID.Text = "National ID"
    ElseIf Left(R1![NID], 1) = "P" Then
      cboNID.Text = "Passport No."
    ElseIf Left(R1![NID], 1) = "B" Then
      cboNID.Text = "Birth Reg. No."
    End If
    
    txtNID.Text = Right(R1![NID], Len(R1![NID]) - 2)
    
    If Right(Left(R1![NID], 2), 1) = "S" Then
      cboMStatus.Text = "SINGLE"
    ElseIf Right(Left(R1![NID], 2), 1) = "M" Then
      cboMStatus.Text = "MARRIED"
    ElseIf Right(Left(R1![NID], 2), 1) = "D" Then
      cboMStatus.Text = "DIVORCED"
    ElseIf Right(Left(R1![NID], 2), 1) = "W" Then
      cboMStatus.Text = "WIDOWED"
    End If
    
    ''If Not IsNull(R1![NID]) Then txtNID.Text = R1![NID] Else txtNID.Text = ""
    TxtPhone.Text = R1![Phone]
    txtJoiningDate.Text = Format(R1![JoiningDate], "DD-MMM-YYYY")
    cboDesignation.Text = R1![Designation]
    cboDesignation.Tag = R1![Designation]
    If Not IsNull(R1![DesigAddi]) Then cboAdditional.Text = R1![DesigAddi] Else cboAdditional.Text = ""
   
    txtDepartment.Text = R1![Department]
    txtDept.Text = R1![Department]
    cboSection.Text = R1![Section]
    txtSubDept.Text = R1![Section]
    txtOpenRate.Text = Format(R1![OpenRate], "##,##0.00")
    txtCurrRate.Text = Format(R1![CurrRate], "##,##0.00")
'    cmbWorkComName.Text = R1![CompName]
'    txtExperience.Text = R1![Experience]

    If Not IsNull(R1![Remarks]) Then txtRemarks.Text = R1![Remarks]
    If Len(R1![BusStop]) <> 0 Then cboBusStop.Text = R1![BusStop]
    If Len(R1![BusLine]) <> 0 Then cboBusLine.Text = R1![BusLine]
    If R1![BusAvail] = "Y" Then optYes.Value = True Else optNo.Value = True
    If R1![AppDate] <> "01-Jan-1900" Then txtAppDate.Text = Format(R1![AppDate], "DD-MMM-YYYY")
    If R1![BusAvailDate] <> "01-Jan-1900" Then txtBusAvailDate.Text = Format(R1![BusAvailDate], "DD-MMM-YYYY")
    
    If Len(R1![CompName]) <> 0 Then cmbWorkComName.Text = R1![CompName] Else cmbWorkComName.Text = "N/A"
    If Len(R1![Experience]) <> 0 Then txtExperience.Text = R1![Experience] Else txtExperience.Text = "0"
    If Not IsNull(R1![Process]) Then cboProcess.Text = R1![Process] Else cboProcess.Text = "N/A"
    If Not IsNull(R1![ProcessCat]) Then cboMachine.Text = R1![ProcessCat] Else cboMachine.Text = "N/A"
    
    R1.Close
  
    StrRecord = "SELECT * FROM Emp_Edu_Qualification WHERE ComID=" & CompanyID & " AND EmployeeCode='" & cboEmpCode.Text & "';"
'    StrRecord = "SELECT ExamName,PassingYear,Institution,Division,SLNO FROM Emp_Edu_Qualification WHERE ComID=" & CompanyID & "AND EmployeeCode='" & cboEmpCode.Text & "';"
    R1.Open StrRecord, MainConn, adOpenStatic
    FlexGrid1.Rows = 1
    
    If R1.EOF = False And R1.BOF = False Then
        Do Until R1.EOF
            With FlexGrid1
                .Rows = .Rows + 1
                .row = .Rows - 1

                .col = 0:        .Text = R1![ExamName]
                .col = 1:        .Text = R1![PassingYear]
                .col = 2:        .Text = R1![Institution]
                .col = 3:        .Text = R1![Division]
                .col = 4:        .Text = R1![SLNO]
            End With
        R1.MoveNext
        Loop
    End If
    R1.Close
    Set R1 = Nothing
    designation1 = cboDesignation
    deptname1 = txtDepartment
    section1 = cboSection
    salary1 = txtCurrRate
    
End Sub

Private Sub cmdTrans_Click()

Dim TempEmpCatStr As String
Dim strEmpBank As String, strEmpAcc As String, strHeldUp As String
    
    If Mid(cboCategory.Text, 1, 1) = "J" Then
        TempEmpCatStr = "J"
    Else
        MsgBox "Select Employee Category.."
        cboCategory.SetFocus
        Exit Sub
    End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code No.", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
        Exit Sub
    End If
    If Len(txtEmpName) = 0 Then
        MsgBox "Type Name of Employee", vbInformation, cnstMsgInfo
        txtEmpName.SetFocus
        Exit Sub
    End If
    If Len(cboSex) = 0 Then
        MsgBox "Select Male/Female", vbInformation, cnstMsgInfo
        cboSex.SetFocus
        Exit Sub
    End If
    If Len(txtReligion) = 0 Then
        MsgBox "Select Religion of Employee", vbInformation, cnstMsgInfo
        txtReligion.SetFocus
        Exit Sub
    End If
    If Len(cboDistrict) = 0 Then
        MsgBox "Select Name of District", vbInformation, cnstMsgInfo
        cboDistrict.SetFocus
        Exit Sub
    End If
    If Len(cboBloodGroup) = 0 Then
        MsgBox "Select Name of Blood Group", vbInformation, cnstMsgInfo
        cboBloodGroup.SetFocus
        Exit Sub
    End If
    If Len(txtJoiningDate) = 0 Then
        MsgBox "Type Date of Joining", vbInformation, cnstMsgInfo
        txtJoiningDate.SetFocus
        Exit Sub
    End If
    If Len(cboDesignation) = 0 Then
        MsgBox "Select Name of Designation", vbInformation, cnstMsgInfo
        cboDesignation.SetFocus
        Exit Sub
    End If
    If Len(txtDepartment) = 0 Then
        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
        txtDepartment.SetFocus
        Exit Sub
    End If
    If Len(cboSection) = 0 Then
        MsgBox "Select Name of Sub Department", vbInformation, cnstMsgInfo
        cboSection.SetFocus
        Exit Sub
    End If
    If Len(txtOpenRate) = 0 Then
        MsgBox "Type Opening Rate of Employee", vbInformation, cnstMsgInfo
        txtOpenRate.SetFocus
        Exit Sub
    End If
    If Len(txtCurrRate) = 0 Then
        MsgBox "Type Current Rate of Employee", vbInformation, cnstMsgInfo
        txtCurrRate.SetFocus
        Exit Sub
    End If
    If CCur(txtCurrRate) <= 0 Then
        MsgBox "Invalid Current Rate of Employee", vbInformation, cnstMsgInfo
        txtCurrRate.SetFocus
        Exit Sub
    End If
    
On Error GoTo ErrorHandler

    Set r = New ADODB.Recordset
    
    StrRecord = "SELECT * From DataPayRoll.Dbo.Emp_General_Info Where (CompID=" & CompanyID & ") And (Empcode='" & cboEmpCode.Text & "');"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount > 0 Then
        MsgBox "Employee Information already been transfered...", vbCritical, cnstMsgInfo
        Exit Sub
    End If
    r.Close
    
    StrRecord = "SELECT Religion FROM DataPayRoll.Dbo.new_Religion Where (CompID=" & CompanyID & ") And (Religion='" & txtReligion.Text & "');"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
      MsgBox "Religion name not found in JR Payroll", vbCritical, cnstMsgInfo
      Exit Sub
    End If
    r.Close

    StrRecord = "SELECT BloodGroup FROM DataPayRoll.Dbo.new_Blood_Group Where (CompID=" & CompanyID & ") And (BloodGroup='" & cboBloodGroup.Text & "');"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
      MsgBox "Blood Group name not found in JR Payroll", vbCritical, cnstMsgInfo
      Exit Sub
    End If
    r.Close
    
    StrRecord = "SELECT BusStopName FROM DataPayRoll.Dbo.new_Bus_Stoppage Where (CompID=" & CompanyID & ") And (BusStopName='" & cboBusStop.Text & "');"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
      MsgBox "Bus Stop Name not found in JR Payroll", vbCritical, cnstMsgInfo
      Exit Sub
    End If
    r.Close
    
    StrRecord = "SELECT District FROM DataPayRoll.Dbo.new_District Where (CompID=" & CompanyID & ") And (District='" & cboDistrict.Text & "');"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
      MsgBox "District name not found in JR Payroll", vbCritical, cnstMsgInfo
      Exit Sub
    End If
    r.Close

    StrRecord = "SELECT Designation FROM DataPayRoll.Dbo.new_Designation Where (CompID=" & CompanyID & ") And (Designation='" & cboDesignation.Text & "');"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
      MsgBox "Designation name not found in JR Payroll", vbCritical, cnstMsgInfo
      Exit Sub
    End If
    r.Close

    StrRecord = "SELECT DeptName FROM DataPayRoll.Dbo.new_Dept_Name Where (CompID=" & CompanyID & ") And (DeptName='" & txtDepartment.Text & "');"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
      MsgBox "Department name not found in JR Payroll", vbCritical, cnstMsgInfo
      Exit Sub
    End If
    r.Close
    
    StrRecord = "SELECT DISTINCT S.SubDept FROM DataPayRoll.dbo.New_Dept_Name D INNER JOIN DataPayRoll.dbo.New_Sub_Dept S ON D.DeptID = S.DeptID AND D.CompID = S.CompID" _
              & " WHERE (S.CompID=" & CompanyID & ") AND (S.SubDept = '" & cboSection.Text & "') AND (D.DeptName = '" & txtDepartment.Text & "')"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
      MsgBox "Section name not found in JR Payroll", vbCritical, cnstMsgInfo
      Exit Sub
    End If
    r.Close
    
    Set R1 = New ADODB.Recordset
    StrRecord = "SELECT ShiftName FROM viewEmployeeInformation WHERE (comid=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "');"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount > 0 Then
      StrRecord = "SELECT ShiftName FROM DataPayRoll.Dbo.Emp_General_Shift Where (CompID=" & CompanyID & ") And (ShiftName='" & r![ShiftName] & "');"
      R1.Open StrRecord, MainConn, adOpenStatic
      If R1.RecordCount = 0 Then
        MsgBox "Shift name not found in JR Payroll", vbCritical, cnstMsgInfo
        Exit Sub
      End If
      R1.Close
    End If
    r.Close
    
    strEmpBank = "=N/A="
    strEmpAcc = "=N/A="
    strHeldUp = "N"

''    StrRecord = "SELECT EI.EmployeeCode,BN.BankName,EA.Accno,EA.HeldUp FROM dbo.New_Bank_Name BN INNER JOIN dbo.Emp_Account EA ON BN.BankID = EA.BankID" _
''              & " INNER JOIN dbo.Employee_Information EI ON EA.Comid = EI.ComID AND EA.Empcode = EI.EmployeeCode WHERE ((EI.ComID = " & CompanyID & ") AND (EI.EmployeeCode = '" & cboEmpCode.Text & "'));"
''    r.Open StrRecord, MainConn, adOpenStatic
''    If r.RecordCount > 0 Then
''      StrRecord = "SELECT BankName FROM DataPayRoll.Dbo.new_Bank_Name Where (CompID=" & CompanyID & ") And (BankName='" & r![BankName] & "');"
''      R1.Open StrRecord, MainConn, adOpenStatic
''      If R1.RecordCount = 0 Then
''        MsgBox "Bank name not found in JR Payroll", vbCritical, cnstMsgInfo
''        Exit Sub
''      End If
''      R1.Close
''      If Not IsNull(r![BankName]) Then strEmpBank = r![BankName]
''      If Not IsNull(r![Accno]) Then strEmpAcc = r![Accno]
''      If Not IsNull(r![HeldUp]) Then strHeldUp = Left(r![HeldUp], 1)
''    End If
''    r.Close
    Set R1 = Nothing
    
    If MsgBox("Are you sure to Transfer Employee Information to JR Payroll System", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
    
    MainComm.CommandText = "SET NOCOUNT ON Exec PrcEmpTransferDataPayRoll " & CompanyID & "," & cboEmpCode.Text & ",'" & TempEmpCatStr & "','" & strEmpBank & "','" & strEmpAcc & "','" & strHeldUp & "';"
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
  
  MsgBox "Data Successfully Migrated..", vbOKOnly, cnstMsgInfo
  
  Set r = Nothing
  Call TextBoxNull
  cboEmpCode.Text = ""
  cmdTrans.Visible = False
  cmdTrans.Enabled = False
  Screen.MousePointer = vbDefault
End Sub

Private Sub CmdTransShow_Click()
    cmdTrans.Visible = True
    cmdTrans.Enabled = True
    cmdTrans.SetFocus
End Sub

Private Sub Command1_Click()
    Dim V_ComID As Byte
    V_ComID = CompanyID

    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
'MainComm.ActiveConnection = AttenDBConn

'AttenDBConn.BeginTrans
'PFDBConn.BeginTrans         ''Not Used

'=== Update Attendance Database Table ==='

''MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Extra_OT SET EmpCode='" & txtEmpName.Text & "' WHERE ((ComID=" & V_ComID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
''MainComm.Execute
''MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Full_OT SET EmpCode='" & txtEmpName.Text & "' WHERE ((ComID=" & V_ComID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
''MainComm.Execute
''MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Off_On SET EmpCode='" & txtEmpName.Text & "' WHERE ((ComID=" & V_ComID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
''MainComm.Execute
''MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Shift_N SET EmpCode='" & txtEmpName.Text & "' WHERE ((ComID=" & V_ComID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
''MainComm.Execute
''MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Daily_Time SET EmpCode='" & txtEmpName.Text & "' WHERE ((ComID=" & V_ComID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
''MainComm.Execute
''MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Leave_Entry SET EmpCode='" & txtEmpName.Text & "' WHERE ((ComID=" & V_ComID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
''MainComm.Execute
''MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Monthly_Attend SET EmpCode='" & txtEmpName.Text & "' WHERE ((ComID=" & V_ComID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
MainComm.Execute
  
'=== Update PF Database Table ==='
'    MainComm.ActiveConnection = PFDBConn    ''Not Used
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Acc_New_Ledger SET EmpCode='" & txtEmpName.Text & "' WHERE ((comID=" & V_ComID & ") AND (EmpCode='" & cboEmpCode.Text & "'));"
        MainComm.Execute
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Acc_Employee_Information SET EmployeeCode='" & txtEmpName.Text & "' WHERE ((ComID=" & V_ComID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
        MainComm.Execute
        MainComm.CommandText = "SET NOCOUNT ON UPDATE Acc_Salary_And_Wages SET EmployeeCode='" & txtEmpName.Text & "' WHERE ((ComID=" & V_ComID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
        MainComm.Execute


ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault

        Err.Number = 0
    Exit Sub
    End If

    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

    Screen.MousePointer = vbDefault
    cboEmpCode.SetFocus
End Sub

Private Sub Command2_Click()
    Dim strEmpCode As String, V_ComID As Byte

    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code No.", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    If Len(txtDepartment) = 0 Then
        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
        txtDepartment.SetFocus
    Exit Sub
    End If
    If Len(cboSection) = 0 Then
        MsgBox "Select Name of Sub Department", vbInformation, cnstMsgInfo
        cboSection.SetFocus
    Exit Sub
    End If

    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    V_ComID = CompanyID
    strEmpCode = txtEmpCode.Text

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

''  Set R = New ADODB.Recordset
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
    ''  StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & V_ComID & ") AND (Department='" & txtDepartment.Text & "')" _
    ''      & " AND ([Section]='" & cboSection.Text & "') AND (MLeave=0) AND (MLeft=0));"
    ''  R.Open StrRecord, MainConn, adOpenStatic
    ''  If R.EOF = False And R.BOF = False Then
    ''      Do Until R.EOF
    ''          strEmpCode = R![EmployeeCode]
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET Department='" & txtDepartment.Text & "',[Section]='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmployeeCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET DeptName='" & txtDepartment.Text & "',SubDeptName='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmployeeCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET DeptName='" & txtDepartment.Text & "',SubDeptName='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmployeeCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET DeptName='" & txtDepartment.Text & "',SubDeptName='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmployeeCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Pro_Fund SET DeptName='" & txtDepartment.Text & "',SubDeptName='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmployeeCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Absent_Entry SET DeptName='" & txtDepartment.Text & "',SubDeptName='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmployeeCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET DeptName='" & txtDepartment.Text & "',SubDeptName='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmpCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Mat_Leave_Benifit SET DeptName='" & txtDepartment.Text & "',SubDeptName='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmployeeCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Pay_Advice_Officer SET Dept='" & txtDepartment.Text & "',SubDept='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmpCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Monthly_Attend SET DeptName='" & txtDepartment.Text & "',SubDept='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmpCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Monthly_Extra_Day SET DeptName='" & txtDepartment.Text & "',SubDept='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmpCode='" & strEmpCode & "';"
                MainComm.Execute
                
                MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_EL_Payment SET Dept='" & txtDepartment.Text & "',SubDept='" & cboSection.Text & "' WHERE ComID=" & V_ComID & " AND EmpCode='" & strEmpCode & "';"
                MainComm.Execute
''          R.MoveNext
''          Loop
''      End If
''      R.Close
    MainConn.CommitTrans

ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault
        MainConn.RollbackTrans
        Err.Number = 0
    Exit Sub
    End If

    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

    Call TextBoxNull
    
    Screen.MousePointer = vbDefault
    cboEmpCode.SetFocus
End Sub


Private Sub FlexGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Then
        With FlexGrid1
            If .RowSel = 0 Then
                Beep
            Else
                .row = .RowSel
                .col = 0:    s = .Text
                
                If MsgBox("Are you sure to Delete Name of Exam " + s, vbYesNo + vbDefaultButton2, cnstMsgQ) = vbYes Then
                    If (.RowSel = 1) And (.Rows = 2) Then
                        .Rows = 1
                    Else
                        .RemoveItem .RowSel
                    End If
                End If
            End If
        End With
    End If
End Sub
Private Sub Form_Load()

MDIfrmMain.lblCaption.Caption = Me.Caption
Top = (frmEditEmpInformation.Height - Height) / 2
Left = (frmEditEmpInformation.width - width) / 2 + 1600
'   If boJRMgt = True Then
'       MDIfrmMain.lblCaption.Caption = Me.Caption + " - JR"
'       chkJRMgt.Enabled = False
'   End If

Set r = New ADODB.Recordset
Set R1 = New ADODB.Recordset
StrRecord = "SELECT Permission FROM PermissionFlag;"
R1.Open StrRecord, MainConn, adOpenStatic
If R1![Permission] = 0 Then
  StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE UserId = '" & bytUserID & "';"
  r.Open StrRecord, MainConn, adOpenStatic
    'If r![Editstatus] = 1 Then
    '  cmdSave.Enabled = True
    '  Else
    '   cmdSave.Enabled = False
    'End If
  If r![DelStatus] = 1 Then cmdDelete.Enabled = True Else cmdDelete.Enabled = False
  r.Close
End If
R1.Close
   
cboSex.AddItem "MALE"
cboSex.AddItem "FEMALE"

cboMStatus.AddItem "SINGLE"
cboMStatus.AddItem "MARRIED"
cboMStatus.AddItem "DIVORCED"
cboMStatus.AddItem "WIDOWED"
cboMStatus.Text = "SINGLE"
    
Call DeptName(txtDepartment)
Call Religion(txtReligion)
Call Designation(cboDesignation)
Call AddDesigAddi(cboAdditional)
Call District(cboDistrict)
Call addBloodGroup(cboBloodGroup)
Call addBusStop(cboBusStop)
Call Company(cmbWorkComName)
Call ProcessName(cboProcess)
Call MachineName(cboMachine)

'Call addBusStopLine(cboBusLine, cboBusStop)
With FlexGrid1
    .ColAlignment(0) = flexAlignLeftCenter
    .ColAlignment(1) = flexAlignLeftCenter
    .ColAlignment(2) = flexAlignLeftCenter
    .ColAlignment(3) = flexAlignLeftCenter
    .ColAlignment(4) = flexAlignLeftCenter
    .ColWidth(0) = 1300
    .ColWidth(1) = 1000
    .ColWidth(2) = 2000
    .ColWidth(3) = 1200
    .ColWidth(4) = 550
    .row = 0
    .col = 0:    .Text = "Name of Exam"
    .col = 1:    .Text = "Year"
    .col = 2:    .Text = "Institution"
    .col = 3:    .Text = "Class/Division"
    .col = 4:    .Text = "SL No"
End With

If boValidConn = True Then
    cmdDelete.Enabled = True
    'cmdRecall.Enabled = False
    txtOpenRate.Enabled = False
    txtOpenRate.PasswordChar = "*"
    txtCurrRate.Enabled = False
    txtCurrRate.PasswordChar = "*"
End If

cboNID.AddItem "National ID"
cboNID.AddItem "Passport No."
cboNID.AddItem "Birth Reg. No."
cboNID.Text = "National ID"

Set r = Nothing
Set R1 = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
    boValidConn = False
    boJRMgt = False
    
    MDIfrmMain.lblCaption.Caption = ""
    Set frmEditEmpInformation = Nothing
End Sub

Private Sub txtAge_GotFocus()
    Call fncGotFocus(txtAge)
End Sub

Private Sub txtAge_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtAge_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtAppDate_GotFocus()
    Call fncGotFocus(txtAppDate)
End Sub

Private Sub txtAppDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtAppDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtAppDate_LostFocus()
    txtAppDate.Text = FormatDate(txtAppDate)
End Sub

Private Sub txtAttID_GotFocus()
    Call fncGotFocus(txtAttID)
End Sub

Private Sub txtAttID_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtAttID_LostFocus()
    txtAttID.Text = UCase(Trim(txtAttID.Text))
End Sub

Private Sub txtBID_GotFocus()
    Call fncGotFocus(txtBID)
End Sub

Private Sub txtBID_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub txtBID_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtBID_LostFocus()
    txtBID.Text = UCase(Trim(txtBID.Text))
End Sub

Private Sub txtBirthDate_GotFocus()
    Call fncGotFocus(txtBirthDate)
End Sub

Private Sub txtBirthDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtBirthDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtBirthDate_LostFocus()
    txtBirthDate.Text = FormatDate(txtBirthDate)
    If Len(txtBirthDate) <> 0 Then txtAge.Text = Year(Date) - Year(txtBirthDate.Text)
End Sub



Private Sub txtBusAvailDate_GotFocus()
    Call fncGotFocus(txtBusAvailDate)
End Sub

Private Sub txtBusAvailDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtBusAvailDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtBusAvailDate_LostFocus()
    txtBusAvailDate.Text = FormatDate(txtBusAvailDate)
End Sub

Private Sub txtCurrRate_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtCurrRate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtCurrRate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtCurrRate_LostFocus()
    txtCurrRate.Text = Format(txtCurrRate.Text, "##,##0.00")
End Sub

Private Sub txtDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDepartment_Click()
    Call SubDeptName(cboSection, txtDepartment)
End Sub

Private Sub txtDivision_KeyDown(KeyCode As Integer, Shift As Integer)
     Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDivision_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtDivision_LostFocus()
    txtDivision.Text = Trim(UCase(txtDivision.Text))
End Sub

Private Sub txtEmpName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtEmpName_KeyPress(KeyAscii As Integer)
    SingleCodeFunc KeyAscii
End Sub

Private Sub txtEmpName_LostFocus()
    txtEmpName.Text = Trim(UCase(txtEmpName.Text))
End Sub

Private Sub txtExamName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtExamName_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtExamName_LostFocus()
    txtExamName.Text = Trim(UCase(txtExamName.Text))
End Sub

Private Sub txtExperience_KeyDown(KeyCode As Integer, Shift As Integer)
Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFatherName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtFatherName_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtFatherName_LostFocus()
    txtFatherName.Text = Trim(UCase(txtFatherName.Text))
End Sub

Private Sub txtHusbandName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtHusbandName_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtHusbandName_LostFocus()
    txtHusbandName.Text = Trim(UCase(txtHusbandName.Text))
End Sub

Private Sub txtInstitution_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtInstitution_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtInstitution_LostFocus()
    txtInstitution.Text = Trim(UCase(txtInstitution.Text))
End Sub

Private Sub txtJoiningDate_GotFocus()
    Call fncGotFocus(txtJoiningDate)
End Sub

Private Sub txtJoiningDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtJoiningDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtJoiningDate_LostFocus()
    txtJoiningDate.Text = FormatDate(txtJoiningDate)
End Sub

Private Sub txtMotherName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtMotherName_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtMotherName_LostFocus()
    txtMotherName.Text = Trim(UCase(txtMotherName.Text))
End Sub

Private Sub txtOpenRate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtOpenRate_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtOpenRate_LostFocus()
    txtOpenRate.Text = Format(txtOpenRate.Text, "##,##0.00")
End Sub

Private Sub txtPassYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPassYear_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtPassYear_LostFocus()
    txtPassYear = Trim(txtPassYear.Text)
End Sub

Private Sub txtPerAddress_GotFocus()
    SendKeys "^{Home}+^{End}"
End Sub

Private Sub txtPerAddress_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPerAddress_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtPerAddress_LostFocus()
    txtPerAddress.Text = Trim(UCase(txtPerAddress.Text))
End Sub

Private Sub txtPreAddress_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPreAddress_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtPreAddress_LostFocus()
    txtPreAddress.Text = Trim(UCase(txtPreAddress.Text))
    If Len(txtPreAddress.Text) = 0 Then txtPerAddress.Text = txtPreAddress.Text
End Sub

Private Sub txtReligion_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub TextBoxNull()
    txtEmpCode.Text = ""
    txtEmpName.Text = ""
    txtFatherName.Text = ""
    txtMotherName.Text = ""
    txtHusbandName.Text = ""
    txtAge.Text = ""
    cboSex.ListIndex = -1
    txtReligion.ListIndex = -1
    cboDistrict.ListIndex = -1
    txtDepartment.ListIndex = -1
    cboSection.ListIndex = -1
    txtDept.Text = ""
    txtSubDept.Text = ""
    cboDesignation.ListIndex = -1
    cboAdditional.ListIndex = -1
    txtBirthDate.Text = ""
    txtPerAddress.Text = ""
    txtPreAddress.Text = ""
    TxtPhone.Text = ""
    txtAttID.Text = ""
    txtNID.Text = ""
    txtJoiningDate.Text = ""
    txtAppDate.Text = ""
    txtBusAvailDate.Text = ""
    txtOpenRate.Text = ""
    txtCurrRate.Text = ""
    txtExamName.Text = ""
    txtPassYear.Text = ""
    txtInstitution.Text = ""
    txtDivision.Text = ""
    FlexGrid1.Rows = 1
    txtRemarks.Text = ""
    cboBusStop.ListIndex = -1
    cboBusLine.ListIndex = -1
    optNo.Value = True
    cboCategory.ListIndex = -1
    cboProcess.ListIndex = -1
    cboMachine.ListIndex = -1
    cboBloodGroup.ListIndex = -1
End Sub

Private Sub txtRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtRemarks_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Or KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub txtRemarks_LostFocus()
    txtRemarks.Text = Trim(UCase(txtRemarks.Text))
End Sub

Private Sub txtupdate_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtupdate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtupdate_LostFocus()
  txtupdate.Text = FormatDate(txtupdate)
End Sub
