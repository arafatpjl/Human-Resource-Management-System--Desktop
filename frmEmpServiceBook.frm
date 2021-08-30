VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmEmpServiceBook 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   9581
   ClientLeft      =   2821
   ClientTop       =   3003
   ClientWidth     =   10751
   ControlBox      =   0   'False
   Icon            =   "frmEmpServiceBook.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9581
   ScaleWidth      =   10751
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
      Caption         =   "&Delete Incr. Details"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   364
      Left            =   4056
      TabIndex        =   44
      Top             =   9074
      Width           =   1976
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
      Height          =   364
      Left            =   6188
      TabIndex        =   43
      Top             =   9074
      Width           =   1040
   End
   Begin VB.Frame Frame5 
      Caption         =   "Increment Details"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   3016
      Left            =   3952
      TabIndex        =   84
      Tag             =   "W"
      Top             =   5824
      Width           =   6656
      Begin VB.CheckBox chkPromo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Promo"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   221
         Left            =   1820
         TabIndex        =   98
         Top             =   0
         Width           =   741
      End
      Begin VB.TextBox txtSubsI 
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
         ForeColor       =   &H00000000&
         Height          =   273
         Left            =   4238
         TabIndex        =   39
         Top             =   728
         Width           =   767
      End
      Begin VB.TextBox txtGrossI 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   4238
         TabIndex        =   34
         Top             =   494
         Width           =   767
      End
      Begin VB.TextBox txtSPAllowI 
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
         ForeColor       =   &H00000000&
         Height          =   273
         Left            =   2730
         TabIndex        =   38
         Top             =   728
         Width           =   767
      End
      Begin VB.CommandButton cmdAdd 
         BackColor       =   &H00C0C000&
         Caption         =   "Add New"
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
         Left            =   5330
         TabIndex        =   40
         Top             =   728
         Width           =   1014
      End
      Begin VB.TextBox txtMedicalI 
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
         ForeColor       =   &H00000000&
         Height          =   273
         Left            =   1144
         MaxLength       =   50
         TabIndex        =   37
         Top             =   728
         Width           =   741
      End
      Begin VB.TextBox txtHRentI 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   5746
         MaxLength       =   50
         TabIndex        =   36
         Top             =   494
         Width           =   767
      End
      Begin VB.TextBox txtBasicI 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   4992
         MaxLength       =   50
         TabIndex        =   35
         Top             =   494
         Width           =   767
      End
      Begin VB.TextBox txtValueI 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   3484
         MaxLength       =   50
         TabIndex        =   33
         Top             =   494
         Width           =   767
      End
      Begin VB.TextBox txtEmpCodeI 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   2600
         MaxLength       =   50
         TabIndex        =   32
         Top             =   494
         Width           =   897
      End
      Begin VB.TextBox txtDesigI 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   1144
         MaxLength       =   50
         TabIndex        =   31
         Top             =   494
         Width           =   1469
      End
      Begin VB.TextBox txtIncrDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   104
         TabIndex        =   30
         Top             =   494
         Width           =   1053
      End
      Begin MSFlexGridLib.MSFlexGrid FlexIncr 
         Height          =   1976
         Left            =   78
         TabIndex        =   87
         Top             =   1066
         Width           =   6786
         _ExtentX        =   11981
         _ExtentY        =   3475
         _Version        =   393216
         Rows            =   1
         Cols            =   13
         FixedCols       =   0
         RowHeightMin    =   255
         BackColor       =   -2147483634
         ForeColor       =   0
         BackColorFixed  =   12632256
         ForeColorFixed  =   16711680
         BackColorSel    =   -2147483626
         ForeColorSel    =   12583104
         BackColorBkg    =   -2147483626
         GridColor       =   -2147483630
         GridColorFixed  =   -2147483630
         AllowBigSelection=   -1  'True
         SelectionMode   =   1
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
      Begin VB.Label Label43 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "PF Subs"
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
         Height          =   273
         Left            =   3484
         TabIndex        =   97
         Top             =   728
         Width           =   767
      End
      Begin VB.Label Label41 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "SP Allow"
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
         Height          =   273
         Left            =   1872
         TabIndex        =   96
         Top             =   728
         Width           =   871
      End
      Begin VB.Label Label39 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Medical"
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
         Height          =   273
         Left            =   104
         TabIndex        =   95
         Top             =   728
         Width           =   1053
      End
      Begin VB.Label Label37 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Gross"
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
         Left            =   4238
         TabIndex        =   94
         Top             =   234
         Width           =   767
      End
      Begin VB.Label Label36 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "H.Rent"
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
         Left            =   5746
         TabIndex        =   93
         Top             =   234
         Width           =   767
      End
      Begin VB.Label Label35 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Basic"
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
         Left            =   4992
         TabIndex        =   92
         Top             =   234
         Width           =   767
      End
      Begin VB.Label Label34 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Incr.Val"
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
         Left            =   3484
         TabIndex        =   91
         Top             =   234
         Width           =   767
      End
      Begin VB.Label Label33 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   260
         Left            =   104
         TabIndex        =   90
         Top             =   234
         Width           =   1053
      End
      Begin VB.Label Label32 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Emp.Code"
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
         Left            =   2600
         TabIndex        =   89
         Top             =   234
         Width           =   897
      End
      Begin VB.Label Label31 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         Height          =   260
         Left            =   1144
         TabIndex        =   88
         Top             =   234
         Width           =   1469
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "EL Encashment Details"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   3016
      Left            =   182
      TabIndex        =   83
      Tag             =   "W"
      Top             =   5824
      Width           =   3796
      Begin MSFlexGridLib.MSFlexGrid FlexEL 
         Height          =   2886
         Left            =   78
         TabIndex        =   86
         Top             =   208
         Width           =   3809
         _ExtentX        =   6709
         _ExtentY        =   5080
         _Version        =   393216
         Rows            =   1
         Cols            =   4
         FixedCols       =   0
         RowHeightMin    =   255
         BackColor       =   -2147483634
         ForeColor       =   0
         BackColorFixed  =   12632256
         ForeColorFixed  =   16711680
         BackColorSel    =   -2147483626
         ForeColorSel    =   12583104
         BackColorBkg    =   -2147483626
         GridColor       =   -2147483630
         GridColorFixed  =   -2147483630
         AllowBigSelection=   -1  'True
         ScrollBars      =   2
         SelectionMode   =   1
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
   End
   Begin VB.Frame Frame3 
      Caption         =   "Leave Details"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   2938
      Left            =   182
      TabIndex        =   82
      Tag             =   "W"
      Top             =   2834
      Width           =   3796
      Begin MSFlexGridLib.MSFlexGrid FlexLeave 
         Height          =   2756
         Left            =   78
         TabIndex        =   85
         Top             =   208
         Width           =   3809
         _ExtentX        =   6709
         _ExtentY        =   4864
         _Version        =   393216
         Rows            =   1
         Cols            =   5
         FixedCols       =   0
         RowHeightMin    =   255
         BackColor       =   -2147483634
         ForeColor       =   0
         BackColorFixed  =   12632256
         ForeColorFixed  =   16711680
         BackColorSel    =   -2147483626
         ForeColorSel    =   12583104
         BackColorBkg    =   -2147483626
         GridColor       =   -2147483630
         GridColorFixed  =   -2147483630
         AllowBigSelection=   -1  'True
         ScrollBars      =   2
         SelectionMode   =   1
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
      Height          =   468
      Left            =   1872
      TabIndex        =   46
      Tag             =   "W"
      Top             =   572
      Width           =   2106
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
         Left            =   120
         TabIndex        =   51
         Top             =   156
         Value           =   -1  'True
         Width           =   1014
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
         Left            =   1183
         TabIndex        =   47
         Top             =   156
         Width           =   728
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Select Employee "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   1911
      Left            =   182
      TabIndex        =   48
      Top             =   923
      Width           =   3796
      Begin VB.TextBox txtSubDept 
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
         Left            =   208
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   1508
         Width           =   3393
      End
      Begin VB.TextBox txtDept 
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
         Left            =   208
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   936
         Width           =   3393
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
         Height          =   338
         Left            =   2964
         TabIndex        =   1
         Top             =   299
         Width           =   650
      End
      Begin VB.TextBox txtEmpCode 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   312
         Left            =   1300
         MaxLength       =   15
         TabIndex        =   0
         Top             =   325
         Width           =   1573
      End
      Begin VB.Label Label1 
         Caption         =   "Emp. Code : "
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
         Left            =   195
         TabIndex        =   54
         Top             =   325
         Width           =   1105
      End
      Begin VB.Label Label59 
         Caption         =   "Sub Department : "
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
         Left            =   195
         TabIndex        =   50
         Top             =   1274
         Width           =   1456
      End
      Begin VB.Label Label58 
         Caption         =   "Department : "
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
         Left            =   195
         TabIndex        =   49
         Top             =   689
         Width           =   1092
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Details of Employee "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   5200
      Left            =   3952
      TabIndex        =   45
      Top             =   572
      Width           =   6656
      Begin VB.TextBox txtMStatus 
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
         ForeColor       =   &H00000000&
         Height          =   273
         Left            =   4888
         MaxLength       =   10
         TabIndex        =   29
         Top             =   4784
         Width           =   1599
      End
      Begin VB.TextBox txtOpenDate 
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
         ForeColor       =   &H00000000&
         Height          =   273
         Left            =   3302
         Locked          =   -1  'True
         TabIndex        =   28
         Top             =   4784
         Width           =   1599
      End
      Begin VB.TextBox txtBGroup 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Height          =   273
         Left            =   130
         Locked          =   -1  'True
         TabIndex        =   26
         Top             =   4784
         Width           =   1599
      End
      Begin VB.TextBox txtHeight 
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
         ForeColor       =   &H00000000&
         Height          =   273
         Left            =   1716
         MaxLength       =   20
         TabIndex        =   27
         Top             =   4784
         Width           =   1599
      End
      Begin VB.TextBox txtExper 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   2548
         MaxLength       =   50
         TabIndex        =   24
         Top             =   4316
         Width           =   1677
      End
      Begin VB.TextBox txtReligion 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   130
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   4316
         Width           =   1235
      End
      Begin VB.TextBox txtCurrRate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   195
         Left            =   4342
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   1547
         Width           =   1027
      End
      Begin VB.TextBox txtOpenRate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   195
         Left            =   3302
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   1547
         Width           =   1053
      End
      Begin VB.TextBox txtDesig 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   4732
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   546
         Width           =   1755
      End
      Begin VB.TextBox txtJoinDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   3302
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   546
         Width           =   1443
      End
      Begin VB.TextBox txtPerAdd 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Height          =   442
         Left            =   130
         Locked          =   -1  'True
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   17
         Top             =   3146
         Width           =   6357
      End
      Begin VB.TextBox txtNID 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   4212
         MaxLength       =   30
         TabIndex        =   25
         Top             =   4316
         Width           =   2275
      End
      Begin VB.TextBox txtEdu 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   1352
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   4316
         Width           =   1209
      End
      Begin VB.TextBox txtEmpName 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   130
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   546
         Width           =   3185
      End
      Begin VB.TextBox txtDist 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   4888
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   21
         Top             =   3822
         Width           =   1599
      End
      Begin VB.TextBox txtThana 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   3302
         MaxLength       =   30
         TabIndex        =   20
         Top             =   3822
         Width           =   1599
      End
      Begin VB.TextBox txtPO 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   1716
         MaxLength       =   30
         TabIndex        =   19
         Top             =   3822
         Width           =   1599
      End
      Begin VB.TextBox txtVillage 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   130
         MaxLength       =   30
         TabIndex        =   18
         Top             =   3822
         Width           =   1599
      End
      Begin VB.TextBox txtPreAdd 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Height          =   442
         Left            =   130
         Locked          =   -1  'True
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   16
         Top             =   2496
         Width           =   6357
      End
      Begin VB.TextBox txtRelation 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   3302
         MaxLength       =   15
         TabIndex        =   14
         Top             =   2028
         Width           =   1053
      End
      Begin VB.TextBox txtBirthDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   195
         Left            =   5356
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   1547
         Width           =   1131
      End
      Begin VB.TextBox txtPhone 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   4342
         MaxLength       =   50
         TabIndex        =   15
         Top             =   2028
         Width           =   2145
      End
      Begin VB.TextBox txtNName 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   130
         MaxLength       =   50
         TabIndex        =   13
         Top             =   2028
         Width           =   3185
      End
      Begin VB.TextBox txtMName 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   3302
         MaxLength       =   50
         TabIndex        =   8
         Top             =   1040
         Width           =   3185
      End
      Begin VB.TextBox txtSName 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   130
         MaxLength       =   50
         TabIndex        =   9
         Top             =   1547
         Width           =   3185
      End
      Begin VB.TextBox txtFName 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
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
         Height          =   221
         Left            =   130
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   1040
         Width           =   3185
      End
      Begin VB.Label Label30 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Maritial Status"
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
         Left            =   4888
         TabIndex        =   81
         Top             =   4550
         Width           =   1599
      End
      Begin VB.Label Label22 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "SB Open Date"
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
         Left            =   3302
         TabIndex        =   80
         Top             =   4550
         Width           =   1599
      End
      Begin VB.Label Label21 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Height"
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
         Left            =   1716
         TabIndex        =   79
         Top             =   4550
         Width           =   1599
      End
      Begin VB.Label Label20 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   260
         Left            =   130
         TabIndex        =   78
         Top             =   4550
         Width           =   1599
      End
      Begin VB.Label Label19 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   260
         Left            =   130
         TabIndex        =   77
         Top             =   4056
         Width           =   1235
      End
      Begin VB.Label Label29 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   260
         Left            =   4888
         TabIndex        =   76
         Top             =   3562
         Width           =   1599
      End
      Begin VB.Label Label28 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Upazilla/Thana"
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
         Left            =   3302
         TabIndex        =   75
         Top             =   3562
         Width           =   1599
      End
      Begin VB.Label Label27 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Post Office"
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
         Left            =   1716
         TabIndex        =   74
         Top             =   3562
         Width           =   1599
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Village"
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
         Left            =   130
         TabIndex        =   73
         Top             =   3562
         Width           =   1599
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   260
         Left            =   130
         TabIndex        =   72
         Top             =   2912
         Width           =   3185
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   260
         Left            =   130
         TabIndex        =   71
         Top             =   2262
         Width           =   3185
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Open. Gross"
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
         Left            =   3302
         TabIndex        =   70
         Top             =   1274
         Width           =   1053
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         Height          =   260
         Left            =   4732
         TabIndex        =   69
         Top             =   286
         Width           =   1755
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   260
         Left            =   3302
         TabIndex        =   68
         Top             =   286
         Width           =   1443
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Experience"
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
         Left            =   2548
         TabIndex        =   67
         Top             =   4056
         Width           =   1677
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Education"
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
         Left            =   1352
         TabIndex        =   66
         Top             =   4056
         Width           =   1209
      End
      Begin VB.Label Label26 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "National ID Card (If any)"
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
         Left            =   4212
         TabIndex        =   65
         Top             =   4056
         Width           =   2275
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Curr. Gross"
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
         Left            =   4342
         TabIndex        =   64
         Top             =   1274
         Width           =   1027
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   260
         Left            =   5356
         TabIndex        =   63
         Top             =   1274
         Width           =   1131
      End
      Begin VB.Label Label25 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Emergency Phone No."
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
         Left            =   4342
         TabIndex        =   62
         Top             =   1768
         Width           =   2145
      End
      Begin VB.Label Label24 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Relation"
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
         Left            =   3302
         TabIndex        =   61
         Top             =   1768
         Width           =   1053
      End
      Begin VB.Label Label23 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Nominee Name (If any)"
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
         Left            =   130
         TabIndex        =   60
         Top             =   1768
         Width           =   3185
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   260
         Left            =   3302
         TabIndex        =   59
         Top             =   780
         Width           =   3185
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Spouse Name (If any)"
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
         Left            =   130
         TabIndex        =   58
         Top             =   1274
         Width           =   3185
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   260
         Left            =   130
         TabIndex        =   57
         Top             =   780
         Width           =   3185
      End
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Name of Employee"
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
         Left            =   130
         TabIndex        =   56
         Top             =   286
         Width           =   3185
      End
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
      Height          =   364
      Left            =   7384
      TabIndex        =   42
      Top             =   9074
      Width           =   1014
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Update Incr. Details"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   364
      Left            =   8567
      TabIndex        =   41
      Top             =   9074
      Width           =   1976
   End
   Begin VB.Label Label16 
      BackColor       =   &H8000000D&
      Height          =   702
      Left            =   0
      TabIndex        =   55
      Top             =   8918
      Width           =   10855
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Employee Service Book"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.27
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   351
      Left            =   143
      TabIndex        =   52
      Top             =   78
      Width           =   10543
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   507
      Left            =   -13
      TabIndex        =   53
      Top             =   0
      Width           =   10855
   End
End
Attribute VB_Name = "frmEmpServiceBook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim bytRowNo As Byte, boEdit As Boolean
Private Sub cmdAdd_Click()

Dim strDate As String

If Len(txtIncrDate) = 0 Then
  MsgBox "Enter Date", vbInformation, cnstMsgInfo
  txtIncrDate.SetFocus
  Exit Sub
End If
If Len(txtDesigI) = 0 Then
  MsgBox "Enter Designation", vbInformation, cnstMsgInfo
  txtDesigI.SetFocus
  Exit Sub
End If
If Len(txtValueI) = 0 Then
  MsgBox "Enter Increment Value", vbInformation, cnstMsgInfo
  txtValueI.SetFocus
  Exit Sub
End If
If Len(txtGrossI) = 0 Then
  MsgBox "Enter Gross Pay", vbInformation, cnstMsgInfo
  txtGrossI.SetFocus
  Exit Sub
End If
If Len(txtBasicI) = 0 Then
  MsgBox "Enter Basic", vbInformation, cnstMsgInfo
  txtBasicI.SetFocus
  Exit Sub
End If
If Len(txtHRentI) = 0 Then
  MsgBox "Enter House Rent", vbInformation, cnstMsgInfo
  txtHRentI.SetFocus
  Exit Sub
End If
If Len(txtMedicalI) = 0 Then
  MsgBox "Enter Medical", vbInformation, cnstMsgInfo
  txtMedicalI.SetFocus
  Exit Sub
End If
If Len(txtSPAllowI) = 0 Then
  MsgBox "Enter SP Allow", vbInformation, cnstMsgInfo
  txtSPAllowI.SetFocus
  Exit Sub
End If
If Len(txtSubsI) = 0 Then
  MsgBox "Enter PF Subs", vbInformation, cnstMsgInfo
  txtSubsI.SetFocus
  Exit Sub
End If

With FlexIncr
  If .Rows > 1 Then
    For intI = 1 To .Rows - 1
      .row = intI
      .col = 0:  strDate = .Text
      
      If boEdit = False And strDate = txtIncrDate.Text Then
        MsgBox "Duplicate Increment Date", vbInformation, cnstMsgInfo
        Exit Sub
      End If
    Next intI
  End If
End With

With FlexIncr
  If boEdit = False Then
    .Rows = .Rows + 1
    .row = .Rows - 1
  Else
    .row = bytRowNo
  End If
  .col = 1:  .Text = txtDesigI.Text
  .col = 2:  .Text = txtEmpCodeI.Text
  
  If .row > 1 Then
    .col = 0:  .Text = txtIncrDate.Text
    .col = 3:  .Text = txtValueI.Text
    .col = 4:  .Text = txtGrossI.Text
    .col = 5:  .Text = txtBasicI.Text
    .col = 6:  .Text = txtHRentI.Text
    .col = 7:  .Text = txtMedicalI.Text
    .col = 8:  .Text = txtSPAllowI.Text
    .col = 9:  .Text = txtSubsI.Text
    .col = 10: If chkPromo.Value = 1 Then .Text = "PROMOTION" Else .Text = "INCREMENT"
    
    If boEdit = False Then
      .col = 11:  .Text = txtGrossI.Text
      .col = 12:  .Text = txtGrossI.Text
    End If
  End If
End With

boEdit = False
cmdAdd.Caption = "Add New"
txtIncrDate.Text = ""
txtDesigI.Text = ""
txtEmpCodeI.Text = ""
txtValueI.Text = ""
txtBasicI.Text = ""
txtHRentI.Text = ""
txtGrossI.Text = ""
txtMedicalI.Text = ""
txtSPAllowI.Text = ""
txtSubsI.Text = ""
chkPromo.Value = 0
txtIncrDate.SetFocus
End Sub
Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub

Private Sub cmdDelete_Click()

If Len(txtEmpCode) = 0 Then
  MsgBox "Enter Employee Code", vbInformation, cnstMsgInfo
  txtEmpCode.SetFocus
  Exit Sub
End If
If FlexIncr.Rows = 1 Then
  MsgBox "Increment Data not found to Delete", vbInformation, cnstMsgInfo
  Exit Sub
End If

If MsgBox("Are you sure to Delete Increment Details", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "DELETE FROM Emp_Service_Book_Incr WHERE EmpCode = '" & txtEmpCode.Text & "' AND ComID = " & CompanyID & ";"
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

MsgBox "Increment Data Deleted Successfully", vbInformation, "Confirmation"

Call clearInputData
txtEmpCode.SetFocus
End Sub

Private Sub cmdPreview_Click()

If Len(Trim(txtEmpCode)) = 0 Then
  MsgBox "Enter Employee Code", vbInformation, cnstMsgInfo
  txtEmpCode.SetFocus
  Exit Sub
End If
If txtEmpCode.Tag = "Y" Then
  MsgBox "Employee Information not found", vbInformation, cnstMsgInfo
  txtEmpCode.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn

MainConn.BeginTrans

MainComm.CommandText = "DELETE FROM Temp_Emp_Service_Book WHERE UserPC = '" & strUser & "-" & getComName & "';"
MainComm.Execute
MainComm.CommandText = "DELETE FROM Temp_Emp_Service_Book_Incr WHERE UserPC = '" & strUser & "-" & getComName & "';"
MainComm.Execute
MainComm.CommandText = "DELETE FROM Temp_Emp_Service_Book_Leave WHERE UserPC = '" & strUser & "-" & getComName & "';"
MainComm.Execute
MainComm.CommandText = "DELETE FROM Temp_Emp_Service_Book_ELPay WHERE UserPC = '" & strUser & "-" & getComName & "';"
MainComm.Execute

MainComm.CommandText = "INSERT INTO Temp_Emp_Service_Book SELECT View_Emp_ServiceBook.*,'" & txtVillage.Text & "' AS PerVill,'" & txtPO.Text & "' AS PerPO,'" & txtThana.Text & "' AS PerThana,'NONE' AS ComNameB,'NONE' AS ComAddB," _
      & " '" & strUser & "-" & getComName & "' AS UserPC FROM View_Emp_ServiceBook WHERE EmployeeCode = '" & txtEmpCode.Text & "' AND WStatus = '" & FrameCategory.Tag & "';"
MainComm.Execute

StrRecord = "SELECT EmpCode,BirthDate,CASE WHEN ((DateDiff(MM,BirthDate, (CAST('" & Date & "' AS DateTime) + 1))) / 12) = 0 THEN CAST(((DateDiff(MM,BirthDate, (CAST('" & Date & "' AS DateTime) + 1))) % 12) AS varchar(2)) + 'M '" _
          & " WHEN ((DateDiff(MM,BirthDate, (CAST('" & Date & "' AS DateTime) + 1))) % 12) > 0 THEN CAST(((DateDiff(MM,BirthDate, (CAST('" & Date & "' AS DateTime) + 1))) / 12) AS varchar(3)) + 'Y '" _
          & " + CAST(((DateDiff(MM,BirthDate, (CAST('" & Date & "' AS DateTime) + 1))) % 12) AS varchar(2)) + 'M ' ELSE CAST(((DateDiff(MM,BirthDate, (CAST('" & Date & "' AS DateTime) + 1))) / 12) AS varchar(3)) + 'Y ' END AS EmpAge" _
          & " FROM Temp_Emp_Service_Book WHERE EmpCode = '" & txtEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Employee Information not found. Please select " & vbCrLf & "Proper Category or Enter Valid Employee Code.", vbInformation, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  txtEmpCode.SetFocus
  Exit Sub
Else
  MainComm.CommandText = "UPDATE Temp_Emp_Service_Book SET EmpAge = '" & r![EmpAge] & "' WHERE EmpCode = '" & txtEmpCode.Text & "';"
  MainComm.Execute
  MainComm.CommandText = "UPDATE B SET B.ComNameB = A.NameBangla,B.ComAddB = A.AddressBangla FROM Company_Information A INNER JOIN Temp_Emp_Service_Book B ON A.ID = B.ComID;"
  MainComm.Execute
End If
r.Close

MainComm.CommandText = "INSERT INTO Temp_Emp_Service_Book_Incr(ComID,EmpCode,IncrDate,IncrRate,Designation,CodeEmp,CurrRate,[Basic],HRent,Medical,SpAllow,PFSubs,[Status],PageNo,UserPC)" _
      & " SELECT ComID,EmpCode,IncrDate,IncrRate,Designation,CodeEmp,RatePay,[Basic],HRent,Medical,SpAllow,PFSubs,[Status],1 AS PageNo,'" & strUser & "-" & getComName & "' AS UserPC FROM Emp_Service_Book_Incr WHERE EmpCode = '" & txtEmpCode.Text & "';"
MainComm.Execute

bytRowNo = 1
StrRecord = "SELECT EmpCode,IncrDate FROM Temp_Emp_Service_Book_Incr WHERE EmpCode = '" & txtEmpCode.Text & "' ORDER BY IncrDate;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MainComm.CommandText = "INSERT INTO Temp_Emp_Service_Book_Incr(ComID,EmpCode,[Status],PageNo,UserPC) VALUES (" & CompanyID & ",'" & txtEmpCode.Text & "','NO RECORD FOUND',1,'" & strUser & "-" & getComName & "');"
  MainComm.Execute

ElseIf r.RecordCount > 15 Then
  r.MoveFirst
  For intI = 1 To r.RecordCount
    
    If intI > 15 And intI < 31 Then
      bytRowNo = 2
    ElseIf intI > 30 And intI < 46 Then
      bytRowNo = 3
    ElseIf intI > 45 And intI < 61 Then
      bytRowNo = 4
    ElseIf intI > 60 Then
      bytRowNo = 5
    End If
    
    MainComm.CommandText = "UPDATE Temp_Emp_Service_Book_Incr SET PageNo = " & bytRowNo & " WHERE EmpCode = '" & txtEmpCode.Text & "' AND IncrDate = '" & Format(r![IncrDate], cnstDtFrmtI) & "';"
    MainComm.Execute
    r.MoveNext
  Next intI
End If
r.Close

MainComm.CommandText = "INSERT INTO Temp_Emp_Service_Book_Leave SELECT ComID,EmpCode,CAST(FrDate AS DATE) AS FrDate,CAST(ToDate AS DATE) AS ToDate,LType,LDays,DayHalf,1 AS PageNo,'" & strUser & "-" & getComName & "' AS UserPC" _
      & " FROM Emp_Leave_Entry WHERE EmpCode = '" & txtEmpCode.Text & "' AND LType = 'EL' ORDER BY EmpCode,FrDate,LType;"
MainComm.Execute

bytRowNo = 1
StrRecord = "SELECT EmpCode,FrDate FROM Temp_Emp_Service_Book_Leave WHERE EmpCode = '" & txtEmpCode.Text & "' ORDER BY FrDate;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MainComm.CommandText = "INSERT INTO Temp_Emp_Service_Book_Leave(ComID,EmpCode,PageNo,UserPC) VALUES (" & CompanyID & ",'" & txtEmpCode.Text & "',1,'" & strUser & "-" & getComName & "');"
  MainComm.Execute

ElseIf r.RecordCount > 30 Then
  r.MoveFirst
  For intI = 1 To r.RecordCount
    
    If intI > 30 And intI < 61 Then
      bytRowNo = 2
    ElseIf intI > 60 And intI < 91 Then
      bytRowNo = 3
    ElseIf intI > 90 And intI < 121 Then
      bytRowNo = 4
    ElseIf intI > 120 Then
      bytRowNo = 5
    End If
    
    MainComm.CommandText = "UPDATE Temp_Emp_Service_Book_Leave SET PageNo = " & bytRowNo & " WHERE EmpCode = '" & txtEmpCode.Text & "' AND FrDate = '" & Format(r![FrDate], cnstDtFrmtI) & "';"
    MainComm.Execute
    r.MoveNext
  Next intI
End If
r.Close

MainComm.CommandText = "INSERT INTO Temp_Emp_Service_Book_ELPay SELECT ComID,EmpCode,[Year] AS ELYear,[Month] AS SMonth,'EL' AS LType,ELDay,ELAmount,'Y' AS PayStatus,1 AS PageNo,'" & strUser & "-" & getComName & "' AS UserPC" _
      & " FROM Emp_EL_Payment WHERE EmpCode = '" & txtEmpCode.Text & "' UNION ALL SELECT ComID,A.EmpCode,B.[Year] AS ELYear,B.SMonth,'EL' AS LType,B.[Days] AS ELDay,B.Amount AS ELAmount,'F' AS PayStatus,1,'" & strUser & "-" & getComName & "' AS UserPC" _
      & " FROM ResignationMain A LEFT JOIN ResignationEL B ON A.SLNo = B.SLNO WHERE EmpCode = '" & txtEmpCode.Text & "' ORDER BY 3;"
MainComm.Execute

bytRowNo = 1
StrRecord = "SELECT EmpCode,ELYear FROM Temp_Emp_Service_Book_ELPay WHERE EmpCode = '" & txtEmpCode.Text & "' ORDER BY ELYear;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MainComm.CommandText = "INSERT INTO Temp_Emp_Service_Book_ELPay(ComID,EmpCode,PageNo,UserPC) VALUES (" & CompanyID & ",'" & txtEmpCode.Text & "',1,'" & strUser & "-" & getComName & "');"
  MainComm.Execute

ElseIf r.RecordCount > 14 Then
  r.MoveFirst
  For intI = 1 To r.RecordCount
    
    If intI > 14 And intI < 29 Then
      bytRowNo = 2
    ElseIf intI > 28 And intI < 43 Then
      bytRowNo = 3
    ElseIf intI > 42 And intI < 57 Then
      bytRowNo = 4
    ElseIf intI > 56 Then
      bytRowNo = 5
    End If
    
    MainComm.CommandText = "UPDATE Temp_Emp_Service_Book_ELPay SET PageNo = " & bytRowNo & " WHERE EmpCode = '" & txtEmpCode.Text & "' AND ELYear = " & r![ELYear] & ";"
    MainComm.Execute
    r.MoveNext
  Next intI
End If
r.Close

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

StrRecord = "SELECT * FROM Temp_Emp_Service_Book WHERE UserPC = '" & strUser & "-" & getComName & "';"
r.Open StrRecord, MainConn, adOpenStatic
Set Report = Appl.OpenReport(ReportPath & "rptEmpServiceBook.rpt")

Report.DiscardSavedData
frmMainReport.CRVIEWER.ReportSource = Report
Report.Database.SetDataSource r
frmMainReport.CRVIEWER.ViewReport
frmMainReport.CRVIEWER.Zoom (82)
frmMainReport.Show 1

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub

Private Sub cmdSave_Click()

Dim strIncrDate As String, strDesig As String, strEmpCode As String, strStatus As String
Dim curIncrVal As Currency, curCurrRate As Currency, curPayRate As Currency
Dim curRatePay As Currency, curBasic As Currency, curHRent As Currency
Dim curMedical As Currency, curSPAllow As Currency, curPFSub As Currency

If Len(txtEmpCode) = 0 Then
  MsgBox "Enter Employee Code", vbInformation, cnstMsgInfo
  txtEmpCode.SetFocus
  Exit Sub
End If
If FlexIncr.Rows = 1 Then
  MsgBox "Increment Data not found to Update", vbInformation, cnstMsgInfo
  Exit Sub
End If

If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

''If txtNName.Tag = "N" Then
''  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO tblEmpNominee(ComID,EmpCode,Name,PermanentAddress,Relation,EmpMStatus,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime)" _
''        & " VALUES(" & CompanyID & ",'" & txtEmpCode.Text & "','" & UCase(Trim(txtNName.Text)) & "','" & UCase(Trim(txtDist.Text)) & "','" & UCase(Trim(txtRelation.Text)) & "'," _
''        & " '" & UCase(Trim(txtMStatus.Text)) & "',0,'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
''  MainComm.Execute
''
''Else
''  MainComm.CommandText = "SET NOCOUNT ON UPDATE tblEmpNominee SET Name = '" & UCase(Trim(txtNName.Text)) & "',Relation = '" & UCase(Trim(txtRelation.Text)) & "'," _
''        & " EmpMStatus = '" & UCase(Trim(txtMStatus.Text)) & "' WHERE ((EmpCode = '" & txtEmpCode.Text & "') AND (ComID = " & CompanyID & "));"
''  MainComm.Execute
''End If
''
''MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MothersName = '" & UCase(Trim(txtMName.Text)) & "',HusbandName = '" & UCase(Trim(txtSName.Text)) & "'," _
''      & " Phone = '" & UCase(Trim(txtPhone.Text)) & "',Experience ='" & UCase(Trim(txtExper.Text)) & "',NID ='" & UCase(Trim(txtNID.Text)) & "'" _
''      & " WHERE ((EmployeeCode = '" & txtEmpCode.Text & "') AND (ComID = " & CompanyID & "));"
''MainComm.Execute

MainComm.CommandText = "DELETE FROM Emp_Service_Book_Incr WHERE EmpCode = '" & txtEmpCode.Text & "' AND ComID = " & CompanyID & ";"
MainComm.Execute

With FlexIncr
  For intI = 1 To .Rows - 1
    .row = intI
    .col = 0:   strIncrDate = .Text
    .col = 1:   strDesig = .Text
    .col = 2:   strEmpCode = .Text
    .col = 3:   curIncrVal = .Text
    .col = 4:   curRatePay = .Text
    .col = 5:   curBasic = .Text
    .col = 6:   curHRent = .Text
    .col = 7:   curMedical = .Text
    .col = 8:   curSPAllow = .Text
    .col = 9:   curPFSub = .Text
    .col = 10:  strStatus = .Text
    .col = 11:  curCurrRate = .Text
    .col = 12:  curPayRate = .Text
    
    MainComm.CommandText = "INSERT INTO Emp_Service_Book_Incr(ComID,EmpCode,IncrDate,IncrRate,Designation,CodeEmp,CurrRate,PayRate,RatePay,[Basic],HRent,Medical,SpAllow,PFSubs,[Status])" _
          & " VALUES(" & CompanyID & ",'" & txtEmpCode.Text & "','" & Format(strIncrDate, cnstDtFrmtQ) & "'," & curIncrVal & ",'" & strDesig & "','" & strEmpCode & "'," & curCurrRate & "," _
          & " " & curPayRate & "," & curRatePay & "," & curBasic & "," & curHRent & "," & curMedical & "," & curSPAllow & "," & curPFSub & ",'" & strStatus & "');"
    MainComm.Execute
  Next intI
End With

MainConn.CommitTrans

ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If

MsgBox "Increment Data Updated Successfully", vbInformation, "Confirmation"

Call clearInputData
txtEmpCode.SetFocus
End Sub
Private Sub cmdShow_Click()

Call clearInputData

If Len(Trim(txtEmpCode)) = 0 Then
  MsgBox "Enter Employee Code", vbInformation, cnstMsgInfo
  txtEmpCode.SetFocus
  Exit Sub
End If

Set r = New ADODB.Recordset
''StrRecord = "SELECT A.EmployeeCode,A.Name,A.Designation,A.DesigAddi,A.Section,A.Department,A.FathersName,A.MothersName,A.HusbandName,B.Name AS Nominee,B.Relation,A.PerAddress,A.District,A.PreAddress,A.Phone," _
''          & " CAST(A.BirthDate AS DATE) AS BirthDate,A.Religion,CASE WHEN SUBSTRING(A.NID,1,1) = 'N' THEN SUBSTRING(A.NID,3,LEN(A.NID)) ELSE '' END AS NID,C.ExamName,CAST(A.JoiningDate AS DATE) AS JoiningDate," _
''          & " A.Experience,A.BloodGroup,A.OpenRate,A.CurrRate,A.LeftDate,CASE WHEN B.EmpMStatus IS NOT NULL THEN B.EmpMStatus ELSE 'SINGLE' END AS EmpMStatus,CASE WHEN D.Reason IS NULL THEN A.Reason ELSE D.Reason END AS Reason," _
''          & " D.Detail,D.Remarks,D.PayDate FROM Employee_Information A LEFT JOIN tblEmpNominee B ON A.EmployeeCode = B.EmpCode AND A.ComID = B.ComID LEFT JOIN (SELECT ComID,EmployeeCode,ExamName,MAX(SLNo) AS LasSL FROM Emp_Edu_Qualification" _
''          & " GROUP BY ComID,EmployeeCode,ExamName) C ON A.EmployeeCode = C.EmployeeCode AND A.ComID = C.ComID LEFT JOIN (SELECT A.Comid,A.Empcode,CAST(A.FinalPayDate AS DATE) AS PayDate,A.Remarks,B.Reason,B.Detail FROM tblResignEmpInfo A" _
''          & " LEFT JOIN tblResignReason B ON A.Comid = B.Comid AND A.Empcode = B.Empcode) D ON A.EmployeeCode = D.Empcode AND A.ComID = D.Comid WHERE A.EmployeeCode = '" & txtEmpCode.Text & "' AND A.WStatus = '" & FrameCategory.Tag & "';"
StrRecord = "SELECT * FROM View_Emp_ServiceBook WHERE EmployeeCode = '" & txtEmpCode.Text & "' AND WStatus = '" & FrameCategory.Tag & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Employee Information not found", vbInformation, cnstMsgInfo
  txtEmpCode.Tag = "Y"
  txtEmpCode.SetFocus
  Exit Sub
End If
txtDept.Text = r![Department]
txtSubDept.Text = r![Section]
txtEmpName.Text = r![Name]
txtJoinDate.Text = Format(r![JoiningDate], "DD-MMM-YYYY")
txtdesig.Text = r![Designation]
If Not IsNull(r![FathersName]) Then txtFName.Text = r![FathersName]
If Not IsNull(r![MothersName]) Then txtMName.Text = r![MothersName]
If Not IsNull(r![HusbandName]) Then txtSName.Text = r![HusbandName]
txtOpenRate.Text = Format(r![OpenRate], "##,##0.00")
txtCurrRate.Text = Format(r![CurrRate], "##,##0.00")
If Not IsNull(r![BirthDate]) Then
  If r![BirthDate] <> "01-Jan-1900" Then txtBirthDate.Text = Format(r![BirthDate], "DD-MMM-YYYY")
End If
If Not IsNull(r![Nominee]) Then txtNName.Text = r![Nominee] Else txtNName.Tag = "N"
If Not IsNull(r![Relation]) Then txtRelation.Text = r![Relation]
If Not IsNull(r![Phone]) Then txtPhone.Text = r![Phone]
If Not IsNull(r![PreAddress]) Then txtPreAdd.Text = r![PreAddress]
If Not IsNull(r![PerAddress]) Then txtPerAdd.Text = r![PerAddress]
''If Not IsNull(r![]) Then txtVillage.Text = r![]
''If Not IsNull(r![]) Then txtPO.Text = r![]
''If Not IsNull(r![]) Then txtThana.Text = r![]
If Not IsNull(r![District]) Then txtDist.Text = r![District]
If Not IsNull(r![Religion]) Then txtReligion.Text = r![Religion]
If Not IsNull(r![ExamName]) Then txtEdu.Text = r![ExamName]
If Not IsNull(r![Experience]) Then txtExper.Text = r![Experience]
If Not IsNull(r![NID]) Then txtNID.Text = r![NID]
If Not IsNull(r![BloodGroup]) Then txtBGroup.Text = r![BloodGroup]
''If Not IsNull(r![]) Then txtHeight.Text = r![]
txtOpenDate.Text = Format(r![JoiningDate], "DD-MMM-YYYY")
If Not IsNull(r![EmpMStatus]) Then txtMStatus.Text = r![EmpMStatus]
r.Close

StrRecord = "SELECT DISTINCT ComID,EmpCode FROM Emp_Service_Book_Incr WHERE EmpCode = '" & txtEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount > 0 Then boEdit = True
r.Close

StrRecord = "SELECT EmpCode,CAST(FrDate AS DATE) AS FrDate,CAST(ToDate AS DATE) AS ToDate,LType,LDays,DayHalf FROM Emp_Leave_Entry WHERE EmpCode = '" & txtEmpCode.Text & "' AND LType IN ('EL','CL','SL') ORDER BY FrDate,LType;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount > 0 Then
  With FlexLeave
    Do Until r.EOF
      .Rows = .Rows + 1
      .row = .Rows - 1
      .col = 0:  .Text = Format(r![FrDate], "DD-MMM-YYYY")
      .col = 1:  .Text = Format(r![ToDate], "DD-MMM-YYYY")
      .col = 2:  .Text = Trim(r![LType])
      .col = 3:  .Text = r![LDays]
      .col = 4:  .Text = r![DayHalf]
      r.MoveNext
    Loop
    .row = 0
  End With
End If
r.Close

StrRecord = "SELECT ComID,EmpCode,[Year] AS ELYear,[Month] AS SMonth,'EL' AS LType,ELDay,ELAmount,'Y' AS PayStatus FROM Emp_EL_Payment WHERE EmpCode = '" & txtEmpCode.Text & "'" _
          & " UNION ALL SELECT ComID,A.EmpCode,B.[Year] AS ELYear,B.SMonth,'EL' AS LType,B.[Days] AS ELDay,B.Amount AS ELAmount,'F' AS PayStatus" _
          & " FROM ResignationMain A LEFT JOIN ResignationEL B ON A.SLNo = B.SLNO WHERE EmpCode = '" & txtEmpCode.Text & "' ORDER BY 3;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount > 0 Then
  With flexEL
    Do Until r.EOF
      .Rows = .Rows + 1
      .row = .Rows - 1
      .col = 0:  .Text = r![ELYear]
      .col = 1:  .Text = r![sMonth]
      .col = 2:  .Text = r![ELDay]
      .col = 3:  .Text = Format(r![ELAmount], "##,##0.00")
      r.MoveNext
    Loop
    .row = 0
  End With
End If
r.Close

If boEdit = True Then
  StrRecord = "SELECT * FROM Emp_Service_Book_Incr WHERE EmpCode = '" & txtEmpCode.Text & "' ORDER BY IncrDate;"
Else
  StrRecord = "SELECT * FROM View_Emp_ServiceBook_Incr WHERE EmpCode = '" & txtEmpCode.Text & "' ORDER BY IncrDate;"
End If
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount > 0 Then
  With FlexIncr
    Do Until r.EOF
      .Rows = .Rows + 1
      .row = .Rows - 1
      .col = 0:  .Text = Format(r![IncrDate], "DD-MMM-YYYY")
      .col = 1:  .Text = r![Designation]
      .col = 2:  .Text = r![empcode]
      .col = 3:  .Text = Format(r![IncrRate], "##,##0")
      .col = 4:  .Text = Format((r![RatePay]), "##,##0")
      .col = 5:  .Text = Format(r![BASIC], "##,##0")
      .col = 6:  .Text = Format(r![HRent], "##,##0")
      .col = 7:  .Text = Format(r![Medical], "##,##0")
      .col = 8:  .Text = Format(r![SPAllow], "##,##0")
      .col = 9:  .Text = Format(r![PFSubs], "##,##0")
      .col = 10:  .Text = r![Status]
      .col = 11:  .Text = Format((r![CurrRate]), "##,##0")
      .col = 12:  .Text = Format((r![PayRate]), "##,##0")
      r.MoveNext
    Loop
    .row = 0
  End With
End If
r.Close
Set r = Nothing
boEdit = False

End Sub
Private Sub FlexIncr_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
  With FlexIncr
    If .RowSel = 0 Then Exit Sub
    .col = 0:   txtIncrDate.Text = .Text
    .col = 1:   txtDesigI.Text = .Text
    .col = 2:   txtEmpCodeI.Text = .Text
    .col = 3:   txtValueI.Text = .Text
    .col = 4:   txtGrossI.Text = .Text
    .col = 5:   txtBasicI.Text = .Text
    .col = 6:   txtHRentI.Text = .Text
    .col = 7:   txtMedicalI.Text = .Text
    .col = 8:   txtSPAllowI.Text = .Text
    .col = 9:   txtSubsI.Text = .Text
    .col = 10:  If Left(.Text, 1) = "P" Then chkPromo.Value = 1 Else chkPromo.Value = 0
    bytRowNo = .row
  End With
  boEdit = True
  cmdAdd.Caption = "Replace"
  txtIncrDate.SetFocus
End If

If KeyCode = vbKeyDelete Then
  With FlexIncr
    If .RowSel = 0 Then
      Beep
    Else
      If MsgBox("Are you sure to Delete", vbYesNo + vbQuestion + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
      If (.RowSel = 1) And (.Rows = 2) Then .Rows = 1 Else .RemoveItem .RowSel
      .row = 0
    End If
  End With
  boEdit = False
  cmdAdd.Caption = "Add New"
End If
End Sub
Private Sub Form_Load()
  optWorker.Enabled = False
  optStaff.Enabled = False
  
  Set r = New ADODB.Recordset
  StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.RecordCount > 0 Then
    If r![Worker] = 1 Then optWorker.Enabled = True
    If r![Staff] = 1 Then optStaff.Enabled = True
  End If
  r.Close
  Set r = Nothing
  
With FlexLeave
    .ColAlignment(0) = flexAlignCenterCenter
    .ColAlignment(1) = flexAlignCenterCenter
    .ColAlignment(2) = flexAlignCenterCenter
    .ColAlignment(3) = flexAlignCenterCenter
    .ColAlignment(4) = flexAlignRightCenter
    .ColWidth(0) = 1200
    .ColWidth(1) = 1200
    .ColWidth(2) = 500
    .ColWidth(3) = 500
    .ColWidth(4) = 0
    .row = 0
    .col = 0:  .Text = "From"
    .col = 1:  .Text = "To"
    .col = 2:  .Text = "Type"
    .col = 3:  .Text = "Day"
    .col = 4:  .Text = "HalfDay"
End With

With flexEL
    .ColAlignment(0) = flexAlignCenterCenter
    .ColAlignment(1) = flexAlignCenterCenter
    .ColAlignment(2) = flexAlignCenterCenter
    .ColAlignment(3) = flexAlignRightCenter
    .ColWidth(0) = 600
    .ColWidth(1) = 1200
    .ColWidth(2) = 600
    .ColWidth(3) = 1000
    .row = 0
    .col = 0:  .Text = "Year"
    .col = 1:  .Text = "Month"
    .col = 2:  .Text = "Day"
    .col = 3:  .Text = "Amount"
End With

With FlexIncr
    .ColAlignment(0) = flexAlignCenterCenter
    .ColAlignment(1) = flexAlignLeftCenter
    .ColAlignment(2) = flexAlignCenterCenter
    .ColAlignment(3) = flexAlignRightCenter
    .ColAlignment(4) = flexAlignRightCenter
    .ColAlignment(5) = flexAlignRightCenter
    .ColAlignment(6) = flexAlignRightCenter
    .ColAlignment(7) = flexAlignRightCenter
    .ColAlignment(8) = flexAlignRightCenter
    .ColAlignment(9) = flexAlignCenterCenter
    .ColAlignment(10) = flexAlignLeftCenter
    .ColAlignment(11) = flexAlignRightCenter
    .ColAlignment(12) = flexAlignRightCenter
    
    .ColWidth(0) = 1100
    .ColWidth(1) = 1500
    .ColWidth(2) = 900
    .ColWidth(3) = 800
    .ColWidth(4) = 700
    .ColWidth(5) = 700
    .ColWidth(6) = 700
    .ColWidth(7) = 700
    .ColWidth(8) = 700
    .ColWidth(9) = 700
    .ColWidth(10) = 1100
    .ColWidth(11) = 0
    .ColWidth(12) = 0
    
    .row = 0
    .col = 0:   .Text = "Date"
    .col = 1:   .Text = "Designation"
    .col = 2:   .Text = "Emp.Code"
    .col = 3:   .Text = "Incr.Val"
    .col = 4:   .Text = "Gross"
    .col = 5:   .Text = "Basic"
    .col = 6:   .Text = "H.Rent"
    .col = 7:   .Text = "Medical"
    .col = 8:   .Text = "SPAllow"
    .col = 9:   .Text = "PF Sub"
    .col = 10:  .Text = "Status"
    .col = 11:  .Text = "CurrRate"
    .col = 12:  .Text = "PayRate"
End With
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpServiceBook = Nothing
End Sub
Private Sub optStaff_Click()
  FrameCategory.Tag = "F"
End Sub
Private Sub optWorker_Click()
  FrameCategory.Tag = "W"
End Sub
Private Sub txtBasicI_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtBirthDate_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtBirthDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub
Private Sub txtBirthDate_LostFocus()
  If Len(txtBirthDate) = 0 Then Exit Sub
  txtBirthDate.Text = FormatDate(txtBirthDate)
End Sub
Private Sub txtDept_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtDesigI_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtEmpCode_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtEmpCode_LostFocus()
  txtEmpCode.Text = Trim(UCase(txtEmpCode.Text))
  Call clearInputData
End Sub
Private Sub txtEmpCodeI_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtEmpName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtFName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtFName_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtGrossI_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtHRentI_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtIncrDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtIncrDate_LostFocus()
  If Len(txtIncrDate) = 0 Then Exit Sub
  txtIncrDate.Text = FormatDate(txtIncrDate)
End Sub
Private Sub txtMedicalI_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtMName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtMName_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtNID_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtNID_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtNName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtNName_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtPhone_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtPhone_KeyPress(KeyAscii As Integer)
  Call CurrFunc(KeyAscii)
End Sub
Private Sub txtRelation_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtRelation_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtSName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtSName_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtSPAllowI_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtSubsI_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtValueI_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Sub clearInputData()

  txtEmpCode.Tag = "N": txtEmpName.Text = "": txtJoinDate.Text = ""
  txtDept.Text = "": txtSubDept.Text = "": txtdesig.Text = ""
  txtFName.Text = "": txtMName.Text = "": txtMStatus.Text = ""
  txtSName.Text = "": txtOpenRate.Text = "": txtCurrRate.Text = ""
  txtBirthDate.Text = "": txtNName.Text = "": txtNName.Tag = ""
  txtRelation.Text = "": txtPhone.Text = "": txtPreAdd.Text = "": txtPerAdd.Text = ""
  txtVillage.Text = "": txtPO.Text = "": txtThana.Text = "": txtDist.Text = ""
  txtReligion.Text = "": txtEdu.Text = "": txtExper.Text = "": txtNID.Text = ""
  txtBGroup.Text = "": txtHeight.Text = "" '': txtOpenDate.Text = ""
  FlexLeave.Rows = 1: flexEL.Rows = 1: FlexIncr.Rows = 1: boEdit = False

End Sub
