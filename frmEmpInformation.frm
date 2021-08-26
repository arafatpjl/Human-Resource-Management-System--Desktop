VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmEmpInformation 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   9568
   ClientLeft      =   39
   ClientTop       =   6539
   ClientWidth     =   12077
   ControlBox      =   0   'False
   Icon            =   "frmEmpInformation.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9568
   ScaleWidth      =   12077
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdFFEntry 
      Caption         =   "Fire Fighter Entry"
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
      Left            =   338
      Style           =   1  'Graphical
      TabIndex        =   127
      Top             =   8996
      Width           =   1625
   End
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
      Height          =   286
      Left            =   8216
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   3224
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
      ItemData        =   "frmEmpInformation.frx":0442
      Left            =   420
      List            =   "frmEmpInformation.frx":0444
      Style           =   2  'Dropdown List
      TabIndex        =   122
      Top             =   3575
      Width           =   1725
   End
   Begin VB.CommandButton cmdLetter 
      Caption         =   "Showcause &Letter"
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
      Left            =   2158
      Style           =   1  'Graphical
      TabIndex        =   121
      Top             =   8996
      Width           =   1781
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
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   8880
      Style           =   2  'Dropdown List
      TabIndex        =   36
      Top             =   8280
      Width           =   2595
   End
   Begin VB.CommandButton cmdResign 
      Caption         =   "&Resigned Info."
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
      Left            =   10023
      Style           =   1  'Graphical
      TabIndex        =   119
      Top             =   9000
      Width           =   1547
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
      Height          =   315
      Left            =   2460
      MaxLength       =   20
      TabIndex        =   6
      Top             =   3575
      Width           =   4095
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
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   8880
      Style           =   2  'Dropdown List
      TabIndex        =   35
      Top             =   7680
      Width           =   2595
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
      Left            =   11550
      TabIndex        =   115
      Top             =   7680
      Width           =   377
   End
   Begin VB.TextBox txtphone 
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
      Left            =   8229
      MaxLength       =   20
      TabIndex        =   15
      Top             =   3575
      Width           =   3445
   End
   Begin VB.Frame Frame4 
      Caption         =   "Experience Information"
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
      Height          =   675
      Left            =   300
      TabIndex        =   106
      Top             =   8025
      Width           =   8415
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
         Height          =   286
         Left            =   4082
         TabIndex        =   109
         Top             =   255
         Width           =   377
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
         ForeColor       =   &H00000000&
         Height          =   286
         Left            =   1155
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   255
         Width           =   2886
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
         Left            =   5610
         MaxLength       =   30
         TabIndex        =   38
         Top             =   240
         Width           =   2670
      End
      Begin VB.Label Label22 
         Caption         =   "Com. Name :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   75
         TabIndex        =   108
         Top             =   285
         Width           =   1065
      End
      Begin VB.Label Label21 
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
         Height          =   195
         Left            =   4545
         TabIndex        =   107
         Top             =   300
         Width           =   1035
      End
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
      Left            =   10699
      TabIndex        =   105
      Top             =   7035
      Width           =   377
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
      ForeColor       =   &H00000000&
      Height          =   286
      Left            =   8880
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   34
      Top             =   7035
      Width           =   1770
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
      ItemData        =   "frmEmpInformation.frx":0446
      Left            =   2460
      List            =   "frmEmpInformation.frx":0456
      Style           =   2  'Dropdown List
      TabIndex        =   102
      Top             =   741
      Width           =   2431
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
      Height          =   507
      Left            =   5759
      TabIndex        =   101
      Top             =   2938
      Visible         =   0   'False
      Width           =   793
   End
   Begin VB.CommandButton cmdTransfer 
      Caption         =   "&Transfer Emp."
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
      Left            =   4134
      Style           =   1  'Graphical
      TabIndex        =   100
      Top             =   9000
      Visible         =   0   'False
      Width           =   1521
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "&Edit"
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
      Left            =   7436
      Style           =   1  'Graphical
      TabIndex        =   97
      Top             =   9000
      Width           =   1065
   End
   Begin VB.CommandButton cmdAddBloodGroup 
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
      Height          =   260
      Left            =   10296
      TabIndex        =   94
      Top             =   2873
      Width           =   375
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
      Height          =   286
      Left            =   8220
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   2873
      Width           =   2025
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
      ForeColor       =   &H00000000&
      Height          =   286
      Left            =   8880
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   33
      Top             =   6480
      Width           =   1770
   End
   Begin VB.CommandButton cmdAddBusStop 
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
      Left            =   10699
      TabIndex        =   92
      Top             =   6480
      Width           =   377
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
      Height          =   585
      Left            =   8880
      MaxLength       =   50
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   32
      ToolTipText     =   "Type Remarks"
      Top             =   5640
      Width           =   1815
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
      ForeColor       =   &H00000000&
      Height          =   286
      Left            =   9540
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   1830
      Width           =   1095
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
      Height          =   286
      Left            =   8220
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   2522
      Width           =   2025
   End
   Begin VB.TextBox txtEmpCode 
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
      Left            =   2460
      MaxLength       =   15
      TabIndex        =   0
      Top             =   1110
      Width           =   2415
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
      Height          =   315
      Left            =   2460
      MaxLength       =   50
      TabIndex        =   1
      ToolTipText     =   "Type Employee Name"
      Top             =   1470
      Width           =   4095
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
      Height          =   2715
      Left            =   300
      TabIndex        =   57
      Top             =   5295
      Width           =   8415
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
         Height          =   315
         Left            =   165
         TabIndex        =   30
         ToolTipText     =   "Type Date of Joining"
         Top             =   1545
         Width           =   1515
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
         Left            =   165
         TabIndex        =   31
         ToolTipText     =   "Type Date of Joining"
         Top             =   2130
         Width           =   1515
      End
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
         Height          =   495
         Left            =   240
         TabIndex        =   98
         Top             =   840
         Width           =   1395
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
            Left            =   90
            TabIndex        =   28
            Top             =   195
            Width           =   645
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
            Left            =   750
            TabIndex        =   29
            Top             =   195
            Value           =   -1  'True
            Width           =   555
         End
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
         Left            =   7545
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   585
         Width           =   750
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
         TabIndex        =   26
         ToolTipText     =   "Type Division or Class"
         Top             =   585
         Width           =   1335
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
         TabIndex        =   24
         ToolTipText     =   "Type Year of Passing"
         Top             =   240
         Width           =   1335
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
         TabIndex        =   25
         ToolTipText     =   "Type Institution"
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
         TabIndex        =   23
         ToolTipText     =   "Type Name of Exam"
         Top             =   240
         Width           =   2535
      End
      Begin MSFlexGridLib.MSFlexGrid FlexGrid1 
         Height          =   1680
         Left            =   1770
         TabIndex        =   58
         Top             =   945
         Width           =   6525
         _ExtentX        =   12029
         _ExtentY        =   3091
         _Version        =   393216
         Rows            =   1
         Cols            =   5
         FixedCols       =   0
         BackColor       =   -2147483626
         ForeColor       =   12582912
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
         Caption         =   "Bus Availer Date : "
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
         Left            =   165
         TabIndex        =   104
         Top             =   1335
         Width           =   1515
      End
      Begin VB.Label Label18 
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
         Left            =   165
         TabIndex        =   99
         Top             =   1890
         Width           =   1515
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
         Index           =   16
         Left            =   1560
         TabIndex        =   66
         Top             =   240
         Width           =   255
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
         TabIndex        =   65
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
         TabIndex        =   64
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
         TabIndex        =   63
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
         TabIndex        =   62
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
         TabIndex        =   61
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
         Height          =   255
         Index           =   6
         Left            =   1560
         TabIndex        =   60
         Top             =   585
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
         Index           =   7
         Left            =   5880
         TabIndex        =   59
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
      Height          =   1380
      Left            =   300
      TabIndex        =   43
      Top             =   3900
      Width           =   11535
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
         Height          =   315
         Left            =   9480
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   240
         Width           =   1935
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
         Height          =   315
         Left            =   2160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   600
         Width           =   2655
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
         Height          =   315
         Left            =   2160
         TabIndex        =   16
         ToolTipText     =   "Type Date of Joining"
         Top             =   240
         Width           =   2655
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
         Height          =   315
         Left            =   6840
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   600
         Width           =   3015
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
         Height          =   315
         Left            =   6360
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   240
         Width           =   2625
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
         Height          =   315
         Left            =   6840
         MaxLength       =   20
         TabIndex        =   22
         Top             =   945
         Width           =   3015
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
         Height          =   315
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   21
         Top             =   945
         Width           =   2655
      End
      Begin VB.CommandButton cmdAddD 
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
         Left            =   9015
         TabIndex        =   44
         ToolTipText     =   "Add New Designation"
         Top             =   240
         Width           =   375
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
         TabIndex        =   56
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
         Left            =   1680
         TabIndex        =   55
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
         Height          =   255
         Index           =   21
         Left            =   6600
         TabIndex        =   54
         Top             =   600
         Width           =   255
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
         Left            =   4950
         TabIndex        =   53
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
         Height          =   255
         Index           =   20
         Left            =   6120
         TabIndex        =   52
         Top             =   240
         Width           =   255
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
         Left            =   4950
         TabIndex        =   51
         Top             =   240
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
         Index           =   18
         Left            =   1680
         TabIndex        =   50
         Top             =   240
         Width           =   255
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
         TabIndex        =   49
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
         Left            =   6600
         TabIndex        =   48
         Top             =   945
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
         Left            =   4950
         TabIndex        =   47
         Top             =   945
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
         Height          =   255
         Index           =   23
         Left            =   1680
         TabIndex        =   46
         Top             =   945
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
         TabIndex        =   45
         Top             =   945
         Width           =   1215
      End
   End
   Begin VB.TextBox txtPerAddress 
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
      Height          =   585
      Left            =   7260
      MaxLength       =   254
      MultiLine       =   -1  'True
      ScrollBars      =   1  'Horizontal
      TabIndex        =   7
      ToolTipText     =   "Type Employee Permanent Address"
      Top             =   741
      Width           =   3375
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
      Height          =   286
      Left            =   8220
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   2190
      Width           =   2025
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
      Height          =   315
      Left            =   8220
      MaxLength       =   3
      TabIndex        =   9
      ToolTipText     =   "Type Employee Age"
      Top             =   1830
      Width           =   615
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
      Height          =   315
      Left            =   2460
      MaxLength       =   50
      TabIndex        =   2
      ToolTipText     =   "Type Father's Name"
      Top             =   1830
      Width           =   4095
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
      Height          =   315
      Left            =   8220
      TabIndex        =   8
      ToolTipText     =   "Type Date of Birth"
      Top             =   1470
      Width           =   2415
   End
   Begin VB.TextBox txtPreAddress 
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
      Height          =   615
      Left            =   2460
      MaxLength       =   254
      MultiLine       =   -1  'True
      ScrollBars      =   1  'Horizontal
      TabIndex        =   5
      ToolTipText     =   "Type Employee Present Address"
      Top             =   2925
      Width           =   3195
   End
   Begin VB.CommandButton cmdAddR 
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
      Left            =   10296
      TabIndex        =   42
      Top             =   2190
      Width           =   375
   End
   Begin VB.CommandButton cmdAddDis 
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
      Height          =   260
      Left            =   10296
      TabIndex        =   41
      Top             =   2522
      Width           =   375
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
      Height          =   315
      Left            =   2460
      MaxLength       =   50
      TabIndex        =   3
      ToolTipText     =   "Type Mother's Name"
      Top             =   2190
      Width           =   4095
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
      Height          =   315
      Left            =   2460
      MaxLength       =   50
      TabIndex        =   4
      ToolTipText     =   "Type Husband Name"
      Top             =   2550
      Width           =   4095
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
      Height          =   375
      Left            =   8736
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   9000
      Width           =   1065
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "&Save Record"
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
      Left            =   5850
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   9000
      Width           =   1365
   End
   Begin VB.Label Label36 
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
      Left            =   6682
      TabIndex        =   126
      Top             =   3224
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
      Index           =   26
      Left            =   7982
      TabIndex        =   125
      Top             =   3224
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
      Left            =   2220
      TabIndex        =   124
      Top             =   741
      Width           =   260
   End
   Begin VB.Label Label35 
      Caption         =   "Employee Category"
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
      Left            =   442
      TabIndex        =   123
      Top             =   741
      Width           =   1599
   End
   Begin VB.Label Label34 
      BackStyle       =   0  'Transparent
      Caption         =   "Category / Machine"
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
      Left            =   8880
      TabIndex        =   120
      Top             =   8040
      Width           =   2565
   End
   Begin VB.Label Label33 
      Caption         =   "National ID"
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
      Left            =   420
      TabIndex        =   118
      Top             =   3600
      Visible         =   0   'False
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
      Index           =   17
      Left            =   2223
      TabIndex        =   117
      Top             =   3575
      Width           =   260
   End
   Begin VB.Label Label32 
      BackStyle       =   0  'Transparent
      Caption         =   "Process Name"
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
      Left            =   8880
      TabIndex        =   116
      Top             =   7440
      Width           =   2205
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
      Left            =   7982
      TabIndex        =   114
      Top             =   3575
      Width           =   260
   End
   Begin VB.Label Label26 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   113
      Top             =   8760
      Width           =   12180
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "New Employee Information"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.63
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   325
      TabIndex        =   111
      Top             =   130
      Width           =   4225
   End
   Begin VB.Label Label25 
      BackColor       =   &H8000000D&
      Height          =   663
      Left            =   0
      TabIndex        =   112
      Top             =   0
      Width           =   12181
   End
   Begin VB.Label Label23 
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
      Left            =   6903
      TabIndex        =   110
      Top             =   3575
      Width           =   1040
   End
   Begin VB.Label Label20 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bus Line"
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
      Height          =   195
      Left            =   8880
      TabIndex        =   103
      Top             =   6825
      Width           =   690
   End
   Begin VB.Label Label17 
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
      Left            =   6903
      TabIndex        =   96
      Top             =   2873
      Width           =   1040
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
      Left            =   7982
      TabIndex        =   95
      Top             =   2873
      Width           =   260
   End
   Begin VB.Label Label16 
      Caption         =   "Bus Stoppage"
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
      Height          =   240
      Left            =   8880
      TabIndex        =   93
      Top             =   6255
      Width           =   1275
   End
   Begin VB.Label Label14 
      Caption         =   "Remarks"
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
      Left            =   8880
      TabIndex        =   91
      Top             =   5395
      Width           =   1456
   End
   Begin VB.Label Label12 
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
      Left            =   8940
      TabIndex        =   90
      Top             =   1830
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
      Left            =   9300
      TabIndex        =   89
      Top             =   1830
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
      Index           =   9
      Left            =   7982
      TabIndex        =   88
      Top             =   2522
      Width           =   260
   End
   Begin VB.Label Label8 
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
      Left            =   6903
      TabIndex        =   87
      Top             =   2522
      Width           =   611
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
      Left            =   7020
      TabIndex        =   86
      Top             =   741
      Width           =   255
   End
   Begin VB.Label Label6 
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
      Left            =   5226
      TabIndex        =   85
      Top             =   741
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
      Index           =   22
      Left            =   2220
      TabIndex        =   84
      Top             =   1110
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
      Left            =   420
      TabIndex        =   83
      Top             =   1110
      Width           =   1335
   End
   Begin VB.Label Label7 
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
      Height          =   255
      Left            =   6900
      TabIndex        =   82
      Top             =   2190
      Width           =   735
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
      Index           =   0
      Left            =   7980
      TabIndex        =   81
      Top             =   2190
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
      Index           =   4
      Left            =   7980
      TabIndex        =   80
      Top             =   1470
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
      Index           =   3
      Left            =   2220
      TabIndex        =   79
      Top             =   1830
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
      Index           =   1
      Left            =   2220
      TabIndex        =   78
      Top             =   1470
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
      Index           =   2
      Left            =   7980
      TabIndex        =   77
      Top             =   1830
      Width           =   255
   End
   Begin VB.Label Label1 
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
      Left            =   420
      TabIndex        =   76
      Top             =   1470
      Width           =   1455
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
      Left            =   420
      TabIndex        =   75
      Top             =   1830
      Width           =   1335
   End
   Begin VB.Label Label5 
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
      Height          =   255
      Left            =   6900
      TabIndex        =   74
      Top             =   1470
      Width           =   1095
   End
   Begin VB.Label Label9 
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
      Height          =   255
      Left            =   6900
      TabIndex        =   73
      Top             =   1830
      Width           =   615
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
      Left            =   420
      TabIndex        =   72
      Top             =   2925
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
      Index           =   11
      Left            =   2220
      TabIndex        =   71
      Top             =   2910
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
      Left            =   420
      TabIndex        =   70
      Top             =   2190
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
      Index           =   10
      Left            =   2220
      TabIndex        =   69
      Top             =   2190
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
      Left            =   420
      TabIndex        =   68
      Top             =   2550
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
      Index           =   12
      Left            =   2220
      TabIndex        =   67
      Top             =   2550
      Width           =   255
   End
End
Attribute VB_Name = "frmEmpInformation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cboAdditional_GotFocus()
    cboAdditional.Clear
    Set rs = New ADODB.Recordset
    rs.Open "Select DISTINCT Designation from Designation_Additional WHERE STATUS=0 ORDER by designation", MainConn, adOpenStatic
        If rs.EOF = False And rs.BOF = False Then
            Do Until rs.EOF
                cboAdditional.AddItem rs![Designation]
            rs.MoveNext
            Loop
            
'        Else
'        cboAdditional.AddItem ("N/A")
        End If
    
    rs.Close
    Set rs = Nothing
    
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

Private Sub cboDesignation_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub cboDistrict_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboDistrict_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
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

Private Sub cboSection_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub cboSex_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cmbWorkComName_Click()
    cmbWorkComName.Tag = cmbWorkComName.ItemData(cmbWorkComName.ListIndex)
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
        
        .col = 0:    .Text = txtExamName.Text
        .col = 1:    .Text = txtPassYear.Text
        .col = 2:    .Text = txtInstitution.Text
        .col = 3:    .Text = txtDivision.Text
        .col = 4:    .Text = .row
    End With

'    If MsgBox("Continue for Multiple Entry", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbYes Then
'        txtExamName.SetFocus
'    Else
'        txtAppDate.SetFocus
'    End If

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

Private Sub cmdAddBloodGroup_Click()
'    frmCreateBloodGroup.Show 1
End Sub

Private Sub cmdAddBusLine_Click()
'    frmCreateBusLine.Show 1
End Sub

Private Sub cmdAddBusStop_Click()
'    frmCreateBusStop.Show 1
End Sub

Private Sub cmdAddD_Click()
'    frmCreateDesignation.Show 1
End Sub

Private Sub cmdAddDis_Click()
'    frmCreateDistrict.Show 1
End Sub

Private Sub cmdaddprocess_Click()
  frmCreateProcess.Show
End Sub

Private Sub cmdAddR_Click()
'    frmCreateReligion.Show 1
End Sub

Private Sub cmdClose_Click()
    If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    Unload Me
End Sub

Private Sub cmdEdit_Click()
    Unload Me
    boValidConn = True
    frmEditEmpInformation.Show
    Set r = New ADODB.Recordset
StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
r.Open StrRecord, MainConn, adOpenStatic
'If r![Editstatus] = 1 Then
'  frmEditEmpInformation.cmdSave.Enabled = True
'  Else
'   frmEditEmpInformation.cmdSave.Enabled = False
'End If
If r![DelStatus] = 1 Then
  frmEditEmpInformation.cmdDelete.Enabled = True
  Else
   frmEditEmpInformation.cmdDelete.Enabled = False
End If
   r.Close
End Sub

Private Sub cmdFFEntry_Click()
  Unload Me
  frmEmpSPActivityEntry.Show 1
End Sub

Private Sub cmdLetter_Click()
  Unload Me
  frmEmpShowCause.Show 1
  ''txtEmpName.Text = strUser & "-" & getComName
End Sub
Private Sub cmdNewWorkComName_Click()
    frmCreateWorkCompany.Show 1
    cmbWorkComName.SetFocus
End Sub
Private Sub cmdPicture_Click()
    frmUpdateEmployeePicture.Show 1
End Sub

Private Sub cmdResign_Click()
  Unload Me
  frmEmpResignedInfo.Show 1
End Sub

Private Sub cmdSave_Click()
    
Dim Exam As String, EmpCategory As String, PYear As String, Inst As String, Divi As String
Dim SNo As Byte, RegID As Double
    
If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
  MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
  Exit Sub
End If
If Len(cboCategory.Text) = 0 Then
  MsgBox "Select employee category.", vbInformation, cnstMsgInfo
  cboCategory.SetFocus
  Exit Sub
End If
If Len(txtEmpCode) = 0 Then
  MsgBox "Type Employee Code No.", vbInformation, cnstMsgInfo
  txtEmpCode.SetFocus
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
  MsgBox "Select Blood Group", vbInformation, cnstMsgInfo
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
End If
If Len(cboDesignation) = 0 Then
  MsgBox "Select Name of Designation", vbInformation, cnstMsgInfo
  cboDesignation.SetFocus
  Exit Sub
End If
If Len(cboAdditional) = 0 Then
  MsgBox "Select equivalent designation", vbInformation, cnstMsgInfo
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
If Len(txtCurrRate) = 0 Then
  MsgBox "Type Current Rate of Employee", vbInformation, cnstMsgInfo
  txtCurrRate.SetFocus
  Exit Sub
End If
If Len(cboBusStop) = 0 Then
  MsgBox "Select Bus Stoppage", vbInformation, cnstMsgInfo
  cboBusStop.SetFocus
  Exit Sub
End If
 
If Len(cboBusLine) = 0 Then
  MsgBox "Select Bus Line", vbInformation, cnstMsgInfo
  cboBusLine.SetFocus
  Exit Sub
End If
If Len(cmbWorkComName) = 0 Then
  MsgBox "Select Company Name", vbInformation, cnstMsgInfo
  cmbWorkComName.SetFocus
  Exit Sub
End If
If Len(txtExperience) = 0 Then
  MsgBox "Insert Experience", vbInformation, cnstMsgInfo
  txtExperience.SetFocus
  Exit Sub
End If
If Len(cboProcess) = 0 Then
  MsgBox "Select Process Name", vbInformation, "Process Name"
  cboProcess.SetFocus
  Exit Sub
End If
If Len(cboMachine) = 0 Then
  MsgBox "Select Category/Machine Name", vbInformation, "Machine Name"
  cboMachine.SetFocus
  Exit Sub
End If
 
 Call Validity(txtJoiningDate, True)
 If VAREXIT = 1 Then Exit Sub
 
 If MsgBox("Are you sure to Save this Record", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub


 Set MainComm = New ADODB.Command
 MainComm.ActiveConnection = MainConn
 Set R1 = New ADODB.Recordset
 
 MainComm.CommandTimeout = 500

  
    StrRecord = "SELECT EMPLOYEECODE FROM Employee_Information WHERE EMPLOYEECODE='" & txtEmpCode.Text & "'"
    R1.Open StrRecord, MainConn, adOpenStatic
         If R1.RecordCount > 0 Then
           MsgBox "EmployeeCode Is Already Exist", vbInformation
         Exit Sub
         End If
    R1.Close
    
    If Len(txtExamName) = 0 And FlexGrid1.Rows = 1 Then
        If MsgBox("You do not Entry any Record of Educational Qualification, Continue", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
    End If
    ''  Employee Category
    EmpCategory = Mid(cboCategory.Text, 1, 1)
    
    If optYes.Value = True Then Exam = "Y" Else Exam = "N"

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    Set r = New ADODB.Recordset
    
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
    
    StrRecord = "SELECT MAX(REGID)as MaxID FROM EMSMAIN.DBO.Employee_Information_EMS"
    r.Open StrRecord, MainConn, adOpenStatic
    RegID = r![maxid] + 1
    
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO EMSMAIN.DBO.Employee_Information_EMS(RegId,ComID,EmployeeCode,[Name],FathersName,Age,BirthDate,Religion,PreAddress,PerAddress,NID,Phone,District,JoiningDate,Department,[Section],Designation,DesigAddi,OpenRate,CurrRate,MothersName,HusbandName," _
          & " Sex,Remarks,MLeave,MLeft,BusStop,BusLine,WStatus,BloodGroup,EmpAttID,BusAvail,AttOff,ShiftID,AppDate,BusAvailDate,EmpLVID,FracPay,FracPayOT,Experience,CompName,Process,ProcessCat,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime)" _
          & " VALUES(" & RegID & "," & CompanyID & ",'" & txtEmpCode.Text & "','" & txtEmpName.Text & "','" & txtFatherName.Text & "','" & txtAge.Text & "','" & Format(txtBirthDate.Text, cnstDtFrmtQ) & "','" & txtReligion.Text & "','" & txtPreAddress.Text & "','" & txtPerAddress.Text & "'," _
          & " '" & cboNID.Tag & cboMStatus.Tag & txtNID.Text & "','" & TxtPhone.Text & "','" & cboDistrict.Text & "','" & Format(txtJoiningDate.Text, cnstDtFrmtQ) & "','" & txtDepartment.Text & "','" & cboSection.Text & "','" & cboDesignation.Text & "','" & cboAdditional & "'," _
          & " " & CCur(txtOpenRate.Text) & "," & CCur(txtCurrRate.Text) & ",'" & txtMotherName.Text & "','" & txtHusbandName.Text & "','" & cboSex.Text & "','" & txtRemarks.Text & "',0,0,'" & cboBusStop.Text & "','" & cboBusLine.Text & "','" & EmpCategory & "','" & cboBloodGroup.Text & "','" & RegID & "','" & Exam & "'," _
          & " 'N',1,'" & Format(txtAppDate.Text, cnstDtFrmtQ) & "','" & Format(txtBusAvailDate.Text, cnstDtFrntQ) & "'," & cboCategory.Tag & ",0,0,'" & txtExperience & "','" & cmbWorkComName & "','" & cboProcess & "','" & cboMachine & "',0,'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
    MainComm.Execute
    
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Employee_Information(RegId,ComID,EmployeeCode,[Name],FathersName,Age,BirthDate,Religion,PreAddress,PerAddress,NID,Phone,District,JoiningDate,Department,[Section],Designation,DesigAddi,OpenRate,CurrRate,MothersName,HusbandName," _
          & " Sex,Remarks,MLeave,MLeft,BusStop,BusLine,WStatus,BloodGroup,EmpAttID,BusAvail,AttOff,ShiftID,AppDate,BusAvailDate,EmpLVID,FracPay,FracPayOT,Experience,CompName,Process,ProcessCat,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime)" _
          & " VALUES(" & RegID & "," & CompanyID & ",'" & txtEmpCode.Text & "','" & txtEmpName.Text & "','" & txtFatherName.Text & "','" & txtAge.Text & "','" & Format(txtBirthDate.Text, cnstDtFrmtQ) & "','" & txtReligion.Text & "','" & txtPreAddress.Text & "','" & txtPerAddress.Text & "'," _
          & " '" & cboNID.Tag & cboMStatus.Tag & txtNID.Text & "','" & TxtPhone.Text & "','" & cboDistrict.Text & "','" & Format(txtJoiningDate.Text, cnstDtFrmtQ) & "','" & txtDepartment.Text & "','" & cboSection.Text & "','" & cboDesignation.Text & "','" & cboAdditional & "'," _
          & " " & CCur(txtOpenRate.Text) & "," & CCur(txtCurrRate.Text) & ",'" & txtMotherName.Text & "','" & txtHusbandName.Text & "','" & cboSex.Text & "','" & txtRemarks.Text & "',0,0,'" & cboBusStop.Text & "','" & cboBusLine.Text & "','" & EmpCategory & "','" & cboBloodGroup.Text & "','" & RegID & "','" & Exam & "'," _
          & " 'N',1,'" & Format(txtAppDate.Text, cnstDtFrmtQ) & "','" & Format(txtBusAvailDate.Text, cnstDtFrntQ) & "'," & cboCategory.Tag & ",0,0,'" & txtExperience & "','" & cmbWorkComName & "','" & cboProcess & "','" & cboMachine & "',0,'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
    MainComm.Execute
        
                
    If Len(txtExamName) <> 0 And FlexGrid1.Rows = 1 Then
                
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Edu_Qualification(ComID,EmployeeCode,ExamName,PassingYear,Institution,Division,SLNo,DeleteRow,UserID,IDNo,Entrydate,Entrytime)" _
                & " VALUES(" & CompanyID & ",'" & txtEmpCode.Text & "','" & txtExamName.Text & "','" & txtPassYear.Text & "','" & txtInstitution.Text & "','" & txtDivision.Text & "',1,0," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
            MainComm.Execute
        
''
''           MainComm.CommandText = "SET NOCOUNT ON INSERT INTO EMSMAIN.DBO.Emp_Edu_Qualification(ComID,EmployeeCode,ExamName,PassingYear,Institution,Division,SLNo,DeleteRow,UserID,IDNo,Entrydate,Entrytime)" _
''                & " VALUES(" & CompanyID & ",'" & txtEmpCode.Text & "','" & txtExamName.Text & "','" & txtPassYear.Text & "','" & txtInstitution.Text & "','" & txtDivision.Text & "',1,0," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
''            MainComm.Execute
''
        End If
            
        With FlexGrid1
            If .Rows > 1 Then
                For intI = 1 To .Rows - 1
                    .row = intI
                    .col = 0:      Exam = .Text
                    .col = 1:      PYear = .Text
                    .col = 2:      Inst = .Text
                    .col = 3:      Divi = .Text
                    .col = 4:      SNo = CByte(.Text)
                
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Edu_Qualification(ComID,EmployeeCode,ExamName,PassingYear,Institution,Division,SLNo,DeleteRow,UserId,IDNo,EntryDate,EntryTime)" _
                        & " VALUES(" & CompanyID & ",'" & txtEmpCode.Text & "','" & Exam & "','" & PYear & "','" & Inst & "','" & Divi & "'," & SNo & ",0," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
                    MainComm.Execute
                   
                    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO EMSMAIN.DBO.Emp_Edu_Qualification(ComID,EmployeeCode,ExamName,PassingYear,Institution,Division,SLNo,DeleteRow,UserId,IDNo,EntryDate,EntryTime)" _
                        & " VALUES(" & CompanyID & ",'" & txtEmpCode.Text & "','" & Exam & "','" & PYear & "','" & Inst & "','" & Divi & "'," & SNo & ",0," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
                    MainComm.Execute
                   
                Next intI
            End If
        End With

        ''' New Table : Emp_Experience
        If cmbWorkComName.Text = "" And txtExperience.Text = "" Then
        Else
        'MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Experience(ComID,EmpCode,WorkComID,Experience)" _
        '    & " VALUES(" & CompanyID & ",'" & txtEmpCode.Text & "'," & cmbWorkComName.Tag & ",'" & txtExperience.Text & "');"
        'MainComm.Execute
        ''''
        End If
        If boJRMgt = True Then
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET EmpLVID = 2 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & txtEmpCode.Text & "'));"
            MainComm.Execute
        
            MainComm.CommandText = "SET NOCOUNT ON UPDATE EMSMAIN.DBO.Employee_Information_EMS SET EmpLVID = 2 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & txtEmpCode.Text & "'));"
            MainComm.Execute
        
        
        End If
    
   ''BANK ACCOUNT INSERT
   '' If company is J2L then insert for worker and staff else insert only for staff
    
    If ComID = 5 Then

       MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Account(ComId,EmpCode,BankID,Accno,HeldUp)VALUES(" & CompanyID & ",'" & txtEmpCode.Text & "'," & findBankID("=N/A=") & ",'=N/A=','NO');"
       MainComm.Execute

    Else
        
      If cboCategory.Text = "F - STAFF" Then

        MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Account(ComId,EmpCode,BankID,Accno,HeldUp)VALUES(" & CompanyID & ",'" & txtEmpCode.Text & "'," & findBankID("=N/A=") & ",'=N/A=','NO');"
        MainComm.Execute

      End If

    End If
    
    MainConn.CommitTrans
    
    Call Emphistory(txtEmpCode, txtEmpName, cboDesignation, txtDepartment, cboSection, txtJoiningDate, 0)
    
ErrorHandler:
     If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB
        Screen.MousePointer = vbDefault
        MainConn.RollbackTrans
        Err.Number = 0
       
    Exit Sub
    End If

    txtEmpCode.Text = ""
    txtEmpName.Text = ""
    txtFatherName.Text = ""
    txtMotherName.Text = ""
    txtHusbandName.Text = ""
    txtAge.Text = ""
    TxtPhone.Text = ""
    txtNID.Text = ""
    cboSex.ListIndex = -1
    txtReligion.ListIndex = -1
    cboDistrict.ListIndex = -1
    cboBloodGroup.ListIndex = -1
    txtDepartment.ListIndex = -1
    cboSection.ListIndex = -1
    cboDesignation.ListIndex = -1
    txtBirthDate.Text = ""
    txtPerAddress.Text = ""
    txtPreAddress.Text = ""
    txtJoiningDate.Text = ""
    txtAppDate.Text = ""
    txtBusAvailDate.Text = ""
    txtOpenRate.Text = ""
    txtCurrRate.Text = ""
    txtExamName.Text = ""
    txtPassYear.Text = ""
    txtInstitution.Text = ""
    txtDivision.Text = ""
    txtRemarks.Text = ""
    FlexGrid1.Rows = 1
    optNo.Value = True
    cboCategory.ListIndex = -1
    cboProcess.ListIndex = -1
    cboMachine.ListIndex = -1
    txtEmpCode.SetFocus
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdTransfer_Click()
    Unload Me
    frmTransferEmployee.Show 1
End Sub

Private Sub Command1_Click()
''If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
''
''On Error GoTo ErrorHandler
''Screen.MousePointer = vbHourglass
''
''Set R = New ADODB.Recordset
''Set MainComm = New ADODB.Command
''MainComm.ActiveConnection = MainConn
''
''MainConn.BeginTrans
''''
''''''=== Change Emp Code ==='
''''
''''''StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE (Left([EmployeeCode],3))='020' AND ComID=2 GROUP BY EmployeeCode;"
''''''R.Open StrRecord, MainConn, adOpenStatic
''''''If R.EOF = False And R.BOF = False Then
''''''  Do Until R.EOF
''''''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET EmployeeCode='200' + '" & Right(R![EmployeeCode], Len(R![EmployeeCode]) - 3) & "' WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''''''    MainComm.Execute
''''''    R.MoveNext
''''''  Loop
''''''End If
''''''R.Close
''''
''''''MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET GrossPayD=[RatePay]/58 WHERE [Month]='JANUARY' AND [Year]=2004;"
''''''MainComm.Execute
''''
''''''=== Update Emp Code to ST Code ==='
''''
'''''''StrRecord = "SELECT OldCode,NewLine,NewCode FROM Jeans_2000;"
'''''''R.Open StrRecord, TempConn, adOpenStatic
'''''''If R.EOF = False And R.BOF = False Then
'''''''  Do Until R.EOF
''''''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET DeptName='QAD' WHERE SubDeptName='LINE # QC' AND ComID=2;"
''''''    MainComm.Execute
''''''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET Department='QAD' WHERE [Section]='LINE # QC' AND ComID=2;"
''''''    MainComm.Execute
''''''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Edu_Qualification SET EmployeeCode='" & R![NewCode] & "' WHERE EmployeeCode='" & R![OldCode] & "' AND ComID=1;"
''''''    'MainComm.Execute
''''''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Absent_Entry SET DeptName='QAD' WHERE SubDeptName='LINE # QC' AND ComID=2;"
''''''    MainComm.Execute
''''''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Pro_Fund SET DeptName='QAD' WHERE SubDeptName='LINE # QC' AND ComID=2;"
''''''    MainComm.Execute
''''''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Increment_Information SET EmpCode='" & R![NewCode] & "' WHERE EmpCode='" & R![OldCode] & "' AND ComID=1;"
''''''    'MainComm.Execute
''''''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET DeptName='QAD' WHERE SubDeptName='LINE # QC' AND ComID=2;"
''''''    MainComm.Execute
''''''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Mat_Leave_Benifit SET DeptName='QAD' WHERE SubDeptName='LINE # QC' AND ComID=2;"
''''''    MainComm.Execute
''''''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE New_Emp_PF_Member SET EmpCode='" & R![NewCode] & "' WHERE EmpCode='" & R![OldCode] & "' AND ComID=1;"
''''''    'MainComm.Execute
''''''    MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET DeptName='QAD' WHERE SubDeptName='LINE # QC' AND ComID=2;"
''''''    MainComm.Execute
''''''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET DeptName='QAD' WHERE SubDeptName='LINE # QC' AND ComID=2;"
''''''    MainComm.Execute
'''''''    R.MoveNext
'''''''  Loop
'''''''End If
'''''''R.Close
''''
'''=== Transfer Company (Update Only Company ID) ==='
''
'''StrRecord = "SELECT Employee_Information.EmployeeCode FROM Employee_Information WHERE (((Employee_Information.Department)='" & txtDepartment.Text & "')" _
'''          & " AND ((Employee_Information.[Section])='" & cboSection.Text & "') AND ((Employee_Information.WStatus)='W') AND ((Employee_Information.ComID)=2));"
'''R.Open StrRecord, MainConn, adOpenStatic
'''If R.EOF = False And R.BOF = False Then
'''  Do Until R.EOF
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET ComID=1 WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET ComID=1,SubDeptName='FINISHING (04)' WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Bonus_Entry SET ComID=2 WHERE EmployeeCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
''
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET ComID=1 WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET ComID=1,[Section]='FINISHING (04)' WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET ComID=2 WHERE EmployeeCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
''
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Edu_Qualification SET ComID=2 WHERE EmployeeCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Edu_Qualification SET ComID=2 WHERE EmployeeCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
''
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Absent_Entry SET ComID=1 WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Absent_Entry SET ComID=1,SubDeptName='FINISHING (04)' WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Absent_Entry SET ComID=2 WHERE EmployeeCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
''
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Pro_Fund SET ComID=1 WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Pro_Fund SET ComID=1,SubDeptName='FINISHING (04)' WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Emp_Pro_Fund SET ComID=2 WHERE EmployeeCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
''
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Increment_Information SET ComID=2 WHERE EmpCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Increment_Information SET ComID=2 WHERE EmpCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
''
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET ComID=1 WHERE EmpCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET ComID=1,SubDeptName='FINISHING (04)' WHERE EmpCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Left_Absent_Payment SET ComID=2 WHERE EmpCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
''
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Mat_Leave_Benifit SET ComID=1 WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Mat_Leave_Benifit SET ComID=1,SubDeptName='FINISHING (04)' WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Mat_Leave_Benifit SET ComID=2 WHERE EmployeeCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
''
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE New_Emp_PF_Member SET ComID=2 WHERE EmpCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE New_Emp_PF_Member SET ComID=2 WHERE EmpCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
''
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET ComID=1 WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET ComID=1,SubDeptName='FINISHING (04)' WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE OverTime_Entry SET ComID=2 WHERE EmployeeCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
''
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET ComID=1 WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    'MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET ComID=1,SubDeptName='FINISHING (04)' WHERE EmployeeCode='" & R![EmployeeCode] & "' AND ComID=2;"
''    MainComm.CommandText = "SET NOCOUNT ON UPDATE Salary_And_Wages SET ComID=2 WHERE EmployeeCode='" & txtEmpCode.Text & "' AND ComID=1;"
''    MainComm.Execute
'''    R.MoveNext
'''  Loop
'''End If
'''R.Close
''
''MainConn.CommitTrans
''
''ErrorHandler:
''If Err.Number <> 0 Then
''  MsgBox Err.Description, vbCritical, cnstMsgErDB
''  Screen.MousePointer = vbDefault
''  MainConn.RollbackTrans
''  Err.Number = 0
''  Exit Sub
''End If
''
''MsgBox "Update Successfully", vbInformation, cnstMsgInfo
''
''Screen.MousePointer = vbDefault
''
''Set R = Nothing

''=== Change Emp Code to ST Code ==='

''Dim strNewCode As String, intSL As Integer
''
''If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
''
''On Error GoTo ErrorHandler
''Screen.MousePointer = vbHourglass
''
''Set R = New ADODB.Recordset
''Set R1 = New ADODB.Recordset
''
''Set MainComm = New ADODB.Command
''MainComm.ActiveConnection = TempConn
''
''TempConn.BeginTrans

''StrRecord = "SELECT EmployeeCode,[Name],JoiningDate,Designation,[Section] FROM Employee_Information" _
''          & " WHERE ((Department='" & txtDepartment.Text & "') AND (JoiningDate >= '" & Format(txtJoiningDate.Text, "DD-MMM-YYYY") & "') AND (ComID=" & CompanyID & "));"
'''StrRecord = "SELECT OldCode FROM Pacific_Jeans_Washing;"
''R.Open StrRecord, MainConn, adOpenStatic
''If R.EOF = False And R.BOF = False Then
''  Do Until R.EOF
''    'StrRecord = "SELECT [Name],JoiningDate,Designation,[Section] FROM Employee_Information WHERE ((EmployeeCode='" & R![OldCode] & "') AND (ComID=" & CompanyID & "));"
''    'R1.Open StrRecord, MainConn, adOpenStatic
''    'If R1.EOF = False And R1.BOF = False Then
''    '  MainComm.CommandText = "SET NOCOUNT ON UPDATE Pacific_Jeans_Washing SET EmpName='" & R1![Name] & "',Designation='" & R1![Designation] & "',JoinDate='" & Format(R1![JoiningDate], cnstDtFrmtI) & "',[Section]='" & R1![Section] & "' WHERE OldCode='" & R![OldCode] & "';"
''    '  MainComm.Execute
''    'End If
''    'R1.Close
''    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Pacific_Jeans_Washing(OldCode,OldLine,NewLine,EmpName,Designation,JoinDate,[Section])" _
''          & " VALUES('" & R![EmployeeCode] & "','" & Mid(R![EmployeeCode], 3, 1) & "','" & R![Section] & "','" & R![Name] & "','" & R![Designation] & "','" & Format(R![JoiningDate], cnstDtFrmtI) & "','" & txtDepartment.Text & "');"
''    MainComm.Execute
''    R.MoveNext
''  Loop
''End If
''R.Close
''
'''StrRecord = "SELECT NewLine FROM Pacific_Jeans_Join_Dec GROUP BY NewLine;"
'''StrRecord = "SELECT JoinDate,OldCode FROM Jeans_2000_Before_Merge WHERE Dept='" & txtDepartment.Text & "' GROUP BY JoinDate,OldCode ORDER BY JoinDate,OldCode;"
''StrRecord = "SELECT JoinDate,OldCode,OldLine,NewLine FROM Pacific_Jeans_Washing WHERE JoinDate >=" & "#" + Format(txtJoiningDate.Text, cnstDtFrmtI) + "#" & " AND NewLine='" & cboSection.Text & "' ORDER BY JoinDate;"
''R.Open StrRecord, TempConn, adOpenStatic
''If R.EOF = False And R.BOF = False Then
''  intI = CInt(txtEmpCode.Text)
''  Do Until R.EOF
''
''    'StrRecord = "SELECT JoinDate,OldCode From Pacific_Jeans_Join_Dec Where NewLine ='" & R![NewLine] & "' ORDER BY JoinDate,OldCode;"
''    'StrRecord = "SELECT JoinDate,OldCode From Pacific_Jeans_Join_Dec Where NewLine ='" & txtEmpName.Text & "' ORDER BY JoinDate,OldCode;"
''    'R1.Open StrRecord, TempConn, adOpenStatic
''    'If R1.EOF = False And R1.BOF = False Then
''    '  For intI = 1 To R1.RecordCount
''
''        strNewCode = "W" & Right(R![NewLine], 1) & R![OldLine]
''        'intI = intI + CInt(txtEmpCode.Text)
''        intI = intI + 1
''        If intI > 0 And intI < 10 Then
''          strNewCode = strNewCode + "000" + CStr(intI)
''        ElseIf intI > 9 And intI < 100 Then
''          strNewCode = strNewCode + "00" + CStr(intI)
''        ElseIf intI > 99 And intI < 999 Then
''          strNewCode = strNewCode + "0" + CStr(intI)
''        Else
''          strNewCode = strNewCode + CStr(intI)
''        End If
''
''        MainComm.CommandText = "SET NOCOUNT ON UPDATE Pacific_Jeans_Washing SET NewCode='" & strNewCode & "' WHERE OldCode='" & R![OldCode] & "';"
''        MainComm.Execute
''        'intI = intI - CInt(txtEmpCode.Text)
''        'R1.MoveNext
''      'Next intI
''    'End If
''    'R1.Close
''    R.MoveNext
''  Loop
''End If
''R.Close
''
''TempConn.CommitTrans
''
''ErrorHandler:
''If Err.Number <> 0 Then
''  MsgBox Err.Description, vbCritical, cnstMsgErDB
''  Screen.MousePointer = vbDefault
''  TempConn.RollbackTrans
''  Err.Number = 0
''  Exit Sub
''End If
''
''MsgBox "Update Successfully", vbInformation, cnstMsgInfo
''
''Screen.MousePointer = vbDefault
''
''Set R = Nothing
''Set R1 = Nothing
End Sub



Private Sub FlexGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Then
        With FlexGrid1
            If .RowSel = 0 Then
                Beep
            Else
                .row = .RowSel
                .col = 0:   s = .Text
                
                If MsgBox("Are you sure to Delete Name of Exam " + s, vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbYes Then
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
''------------------------
'Set r = New ADODB.Recordset
'StrRecord = "SELECT Editstatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "' AND Editstatus=0;"
'r.Open StrRecord, MainConn, adOpenStatic
'If r.RecordCount = 0 Then
'  cmdEdit.Enabled = True
'  Else
'   cmdEdit.Enabled = False
'   End If
'
'r.Close
''-----------------------------

'" & strUser & "'



''    Call prcMakeCenter(Me)
    'Me.Height = 7155
    'Me.width = 11940
    'Me.Left = 0
    'Me.Top = 0
    Top = (frmEmpInformation.Height - Height) / 2
  Left = (frmEmpInformation.width - width) / 2 + 1600
    MDIfrmMain.lblCaption.Caption = Me.Caption
    
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = Me.Caption + " - JR"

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
    Call District(cboDistrict)
    Call addBloodGroup(cboBloodGroup)
    Call addBusStop(cboBusStop)
    Call Company(cmbWorkComName)
    Call ProcessName(cboProcess)
    Call MachineName(cboMachine)
    
'    Call addBusStopLine(cboBusLine)
    'Call addWorkComName(cmbWorkComName)    'New Table : New_Wrok_Company

    With FlexGrid1
        .ColAlignment(0) = flexAlignLeftCenter
        .ColAlignment(1) = flexAlignLeftCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignLeftCenter
    
        .ColWidth(0) = 1300
        .ColWidth(1) = 1200
        .ColWidth(2) = 2000
        .ColWidth(3) = 1200
        .ColWidth(4) = 600
    
        .row = 0
        .col = 0:    .Text = "Name of Exam"
        .col = 1:    .Text = "Year"
        .col = 2:    .Text = "Institution"
        .col = 3:    .Text = "Class/Division"
        .col = 4:    .Text = "SL No"
    End With
    
    cboNID.AddItem "National ID"
    cboNID.AddItem "Passport No."
    cboNID.AddItem "Birth Reg. No."
    cboNID.Text = "National ID"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmEmpInformation = Nothing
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
    If txtBirthDate.Text <> "" Then txtAge.Text = Year(Date) - Year(txtBirthDate.Text)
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
    Call fncGotFocus(txtCurrRate)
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

Private Sub txtDepartment_Click()
    Call SubDeptName(cboSection, txtDepartment)
End Sub

Private Sub txtDepartment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDepartment_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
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

Private Sub txtEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtEmpCode_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtEmpCode_LostFocus()
    If Len(txtEmpCode) = 0 Then Exit Sub
    txtEmpCode.Text = Trim(UCase(txtEmpCode.Text))

    Set r = New ADODB.Recordset
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ComID=" & CompanyID & "AND EmployeeCode='" & txtEmpCode.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
        MsgBox "Duplicate Employee Code", vbInformation, cnstMsgInfo
        txtEmpCode.SetFocus
    End If
    r.Close
    Set r = Nothing
End Sub

Private Sub txtEmpName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtEmpName_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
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
    txtCurrRate.Text = txtOpenRate.Text
End Sub

Private Sub txtPassYear_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPassYear_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtPassYear_LostFocus()
    txtPassYear.Text = Trim(txtPassYear.Text)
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
    If KeyCode = 13 Then
        txtPerAddress.SetFocus
        SendKeys "^{Home}+^{End}"
    End If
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

Private Sub txtReligion_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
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
