VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmOTRequisitionEntry 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9542
   ClientLeft      =   1859
   ClientTop       =   1924
   ClientWidth     =   8983
   ControlBox      =   0   'False
   Icon            =   "frmOTRequisitionEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9542
   ScaleWidth      =   8983
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame framF 
      Caption         =   "Find OT Requisition"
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
      Height          =   1235
      Left            =   286
      TabIndex        =   67
      Top             =   4433
      Visible         =   0   'False
      Width           =   7306
      Begin VB.CommandButton cmdShow 
         Caption         =   "Show in Grid"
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
         Left            =   5798
         TabIndex        =   21
         ToolTipText     =   "Show Data in Grid"
         Top             =   884
         Width           =   1352
      End
      Begin VB.ComboBox cboSubDeptF 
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
         Left            =   1846
         Sorted          =   -1  'True
         TabIndex        =   16
         Top             =   884
         Width           =   3601
      End
      Begin VB.ComboBox cboDeptF 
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
         Left            =   130
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   494
         Width           =   3081
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H80000016&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   572
         Left            =   3250
         TabIndex        =   71
         Tag             =   "W"
         Top             =   260
         Width           =   3874
         Begin VB.TextBox txtDateTo 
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
            Height          =   273
            Left            =   2548
            TabIndex        =   20
            Top             =   312
            Width           =   1352
         End
         Begin VB.TextBox txtDateFr 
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
            Height          =   273
            Left            =   832
            TabIndex        =   19
            Top             =   312
            Width           =   1352
         End
         Begin VB.OptionButton optFrom 
            BackColor       =   &H80000016&
            Caption         =   "From "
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
            Left            =   91
            TabIndex        =   18
            Top             =   286
            Width           =   806
         End
         Begin VB.OptionButton optToday 
            BackColor       =   &H80000016&
            Caption         =   "Todays OT Requsition"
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
            Left            =   91
            TabIndex        =   17
            Top             =   0
            Value           =   -1  'True
            Width           =   2132
         End
         Begin VB.Label Label24 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000016&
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
            Height          =   208
            Left            =   2210
            TabIndex        =   72
            Top             =   312
            Width           =   325
         End
      End
      Begin VB.Label Label22 
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         ForeColor       =   &H80000008&
         Height          =   624
         Left            =   3224
         TabIndex        =   70
         Top             =   234
         Width           =   3926
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Sub Department"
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
         TabIndex        =   69
         Top             =   884
         Width           =   1651
      End
      Begin VB.Label Label20 
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Department"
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
         Height          =   234
         Left            =   130
         TabIndex        =   68
         Top             =   234
         Width           =   3107
      End
   End
   Begin VB.Frame framOT 
      Caption         =   "Set OT Time"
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
      Height          =   702
      Left            =   286
      TabIndex        =   29
      Tag             =   "W"
      Top             =   624
      Width           =   8424
      Begin VB.TextBox txtOT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   10.19
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   338
         Left            =   7280
         Locked          =   -1  'True
         TabIndex        =   34
         Top             =   234
         Width           =   1014
      End
      Begin VB.TextBox txtTimeTo 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   10.19
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   338
         Left            =   5330
         TabIndex        =   2
         Top             =   234
         Width           =   962
      End
      Begin VB.TextBox txtTimeFr 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   10.19
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   338
         Left            =   3926
         TabIndex        =   1
         Top             =   234
         Width           =   962
      End
      Begin VB.TextBox txtDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   10.19
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   338
         Left            =   1222
         Locked          =   -1  'True
         TabIndex        =   0
         Top             =   234
         Width           =   1560
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "OT Hrs."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   10.19
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   312
         Left            =   6266
         TabIndex        =   33
         Top             =   247
         Width           =   1040
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "To"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   10.19
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   312
         Left            =   4862
         TabIndex        =   32
         Top             =   247
         Width           =   494
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Time From"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   10.19
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   312
         Left            =   2756
         TabIndex        =   31
         Top             =   247
         Width           =   1196
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "OT Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   10.19
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   312
         Left            =   130
         TabIndex        =   30
         Top             =   247
         Width           =   1118
      End
   End
   Begin VB.Frame Frame5 
      Height          =   1027
      Left            =   7566
      TabIndex        =   65
      Top             =   1313
      Width           =   1138
      Begin VB.CommandButton cmdFind 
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
         Height          =   312
         Left            =   52
         TabIndex        =   14
         ToolTipText     =   "Find OT Requisition"
         Top             =   130
         Width           =   962
      End
      Begin VB.Label Label19 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Todays OT Request"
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
         Height          =   416
         Left            =   78
         TabIndex        =   66
         Top             =   520
         Width           =   949
      End
   End
   Begin VB.Frame framF1 
      Height          =   1716
      Left            =   286
      TabIndex        =   77
      Top             =   5616
      Visible         =   0   'False
      Width           =   8424
      Begin MSFlexGridLib.MSFlexGrid flexFind 
         Height          =   6526
         Left            =   26
         TabIndex        =   78
         Top             =   104
         Width           =   8723
         _ExtentX        =   15384
         _ExtentY        =   11502
         _Version        =   393216
         Rows            =   1
         Cols            =   11
         FixedCols       =   0
         RowHeightMin    =   300
         BackColor       =   -2147483626
         ForeColor       =   12582912
         BackColorFixed  =   -2147483632
         ForeColorFixed  =   16776960
         BackColorSel    =   -2147483642
         ForeColorSel    =   -2147483628
         BackColorBkg    =   -2147483633
         GridColor       =   -2147483630
         GridColorFixed  =   -2147483630
         Redraw          =   -1  'True
         AllowBigSelection=   -1  'True
         ScrollBars      =   2
         SelectionMode   =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.8302
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      BorderStyle     =   0  'None
      Height          =   650
      Left            =   5902
      TabIndex        =   27
      Top             =   8892
      Width           =   2184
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
         Left            =   1170
         TabIndex        =   23
         ToolTipText     =   "Form Close"
         Top             =   130
         Width           =   1014
      End
      Begin VB.CommandButton cmdRefresh 
         BackColor       =   &H00C0C000&
         Caption         =   " &Refresh"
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
         Left            =   0
         TabIndex        =   22
         ToolTipText     =   "Refresh"
         Top             =   130
         UseMaskColor    =   -1  'True
         Width           =   1014
      End
   End
   Begin VB.Frame framS 
      BackColor       =   &H8000000D&
      BorderStyle     =   0  'None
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
      Height          =   650
      Left            =   598
      TabIndex        =   26
      Top             =   8892
      Width           =   4524
      Begin VB.CommandButton cmdSave 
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
         Left            =   3445
         TabIndex        =   10
         ToolTipText     =   "Save"
         Top             =   130
         Width           =   1014
      End
      Begin VB.CommandButton cmdDelete 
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
         Left            =   39
         TabIndex        =   13
         ToolTipText     =   "Delete"
         Top             =   130
         Width           =   988
      End
      Begin VB.CommandButton cmdPreview 
         Caption         =   "&Preview"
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
         Left            =   2327
         TabIndex        =   11
         ToolTipText     =   "Preview"
         Top             =   130
         Width           =   988
      End
      Begin VB.CommandButton cmdPrint 
         BackColor       =   &H00C0C000&
         Caption         =   "Summary"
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
         Left            =   1157
         TabIndex        =   12
         ToolTipText     =   "Print"
         Top             =   130
         UseMaskColor    =   -1  'True
         Width           =   1040
      End
   End
   Begin VB.Frame framEmp 
      Caption         =   "Select Present Employee"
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
      Height          =   6721
      Left            =   286
      TabIndex        =   35
      Tag             =   "W"
      Top             =   1300
      Width           =   8424
      Begin VB.Frame Frame3 
         BackColor       =   &H80000016&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   208
         Left            =   1118
         TabIndex        =   73
         Tag             =   "W"
         Top             =   234
         Width           =   1924
         Begin VB.OptionButton optStaff 
            BackColor       =   &H80000016&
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
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   1157
            TabIndex        =   75
            Top             =   0
            Width           =   832
         End
         Begin VB.OptionButton optWorker 
            BackColor       =   &H80000016&
            Caption         =   "Worker"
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
            Left            =   143
            TabIndex        =   74
            Top             =   0
            Value           =   -1  'True
            Width           =   962
         End
      End
      Begin VB.CommandButton cmdReAll 
         Caption         =   "Remove All"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   520
         Left            =   7462
         TabIndex        =   64
         ToolTipText     =   "Remove All Data from Grid"
         Top             =   3120
         Width           =   806
      End
      Begin VB.CommandButton cmdSelectN 
         Caption         =   "Select All (No)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   520
         Left            =   7462
         TabIndex        =   60
         ToolTipText     =   "Deselect All Employee"
         Top             =   2470
         Width           =   806
      End
      Begin VB.CommandButton cmdSelectY 
         Caption         =   "Select All (Yes)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   520
         Left            =   7462
         TabIndex        =   59
         ToolTipText     =   "Select All Employee"
         Top             =   1846
         Width           =   806
      End
      Begin VB.ComboBox cboShift 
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
         Left            =   5304
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   156
         Width           =   1859
      End
      Begin VB.Frame FrameCategory 
         BackColor       =   &H80000016&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   234
         Left            =   1586
         TabIndex        =   38
         Tag             =   "W"
         Top             =   520
         Width           =   5460
         Begin VB.OptionButton optEmpCode 
            BackColor       =   &H80000016&
            Caption         =   "Particular Emp."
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
            Left            =   3718
            TabIndex        =   41
            Top             =   0
            Width           =   1664
         End
         Begin VB.OptionButton optDept 
            BackColor       =   &H80000016&
            Caption         =   "Dept"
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
            Left            =   91
            TabIndex        =   40
            Top             =   0
            Visible         =   0   'False
            Width           =   754
         End
         Begin VB.OptionButton optSubDept 
            BackColor       =   &H80000016&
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
            ForeColor       =   &H00800080&
            Height          =   255
            Left            =   1157
            TabIndex        =   39
            Top             =   0
            Value           =   -1  'True
            Width           =   2210
         End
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
         Height          =   286
         Left            =   5330
         TabIndex        =   6
         Top             =   832
         Width           =   1833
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
         Height          =   286
         Left            =   2756
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   832
         Width           =   2535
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
         Left            =   130
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   832
         Width           =   2587
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "  Add    to Grid"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   520
         Left            =   7462
         TabIndex        =   7
         ToolTipText     =   "Add Data to Grid"
         Top             =   1196
         Width           =   806
      End
      Begin MSFlexGridLib.MSFlexGrid flexEmp 
         Height          =   5681
         Left            =   104
         TabIndex        =   42
         Top             =   1170
         Width           =   7566
         _ExtentX        =   13347
         _ExtentY        =   10016
         _Version        =   393216
         Rows            =   1
         Cols            =   10
         FixedCols       =   0
         RowHeightMin    =   300
         BackColor       =   -2147483626
         ForeColor       =   12582912
         BackColorFixed  =   -2147483632
         ForeColorFixed  =   16776960
         BackColorSel    =   -2147483642
         ForeColorSel    =   -2147483628
         BackColorBkg    =   -2147483633
         GridColor       =   -2147483630
         GridColorFixed  =   -2147483630
         Redraw          =   -1  'True
         AllowBigSelection=   -1  'True
         ScrollBars      =   2
         SelectionMode   =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.8302
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label23 
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
         Caption         =   "Category : "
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
         Height          =   208
         Left            =   260
         TabIndex        =   76
         Top             =   260
         Width           =   845
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
         Caption         =   "Department "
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
         Height          =   208
         Left            =   260
         TabIndex        =   61
         Top             =   520
         Width           =   1105
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Select Shift Name"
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
         Left            =   3692
         TabIndex        =   43
         Top             =   156
         Width           =   1599
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         ForeColor       =   &H80000008&
         Height          =   286
         Left            =   130
         TabIndex        =   37
         Top             =   494
         Width           =   7020
      End
      Begin VB.Label Label30 
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         ForeColor       =   &H80000008&
         Height          =   312
         Left            =   130
         TabIndex        =   36
         Top             =   208
         Width           =   2977
      End
   End
   Begin VB.Frame framTotal 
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
      Height          =   936
      Left            =   286
      TabIndex        =   44
      Tag             =   "W"
      Top             =   7904
      Width           =   8424
      Begin VB.TextBox txtTST 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         Height          =   273
         Left            =   7904
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   80
         Top             =   208
         Width           =   390
      End
      Begin VB.TextBox txtReason 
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
         Height          =   273
         Left            =   4992
         MaxLength       =   50
         TabIndex        =   9
         Top             =   572
         Width           =   3302
      End
      Begin VB.TextBox txtPFRef 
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
         Height          =   273
         Left            =   1014
         MaxLength       =   50
         TabIndex        =   8
         Top             =   572
         Width           =   2886
      End
      Begin VB.TextBox txtTQC 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         Height          =   273
         Left            =   7020
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   58
         Top             =   221
         Width           =   390
      End
      Begin VB.TextBox txtTSrOpt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         Height          =   273
         Left            =   6136
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   57
         Top             =   221
         Width           =   390
      End
      Begin VB.TextBox txtTOpt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         Height          =   273
         Left            =   4966
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   53
         Top             =   221
         Width           =   390
      End
      Begin VB.TextBox txtTJrOpt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         Height          =   273
         Left            =   3042
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   52
         Top             =   221
         Width           =   468
      End
      Begin VB.TextBox txtTHelper 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         Height          =   273
         Left            =   1820
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   51
         Top             =   221
         Width           =   468
      End
      Begin VB.TextBox txtTEmp 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         Height          =   273
         Left            =   676
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   50
         Top             =   221
         Width           =   520
      End
      Begin VB.TextBox txtTIroner 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000016&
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
         Height          =   273
         Left            =   4134
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   45
         Top             =   221
         Width           =   390
      End
      Begin VB.Label Label25 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   234
         Left            =   7384
         TabIndex        =   79
         Top             =   234
         Width           =   546
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Reason For"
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
         Height          =   234
         Left            =   3874
         TabIndex        =   63
         Top             =   598
         Width           =   1144
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "PF Ref. #"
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
         Height          =   234
         Left            =   78
         TabIndex        =   62
         Top             =   598
         Width           =   962
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Q.C."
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
         Height          =   234
         Left            =   6500
         TabIndex        =   56
         Top             =   247
         Width           =   546
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Ironer"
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
         Height          =   234
         Left            =   3484
         TabIndex        =   55
         Top             =   247
         Width           =   676
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Helper"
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
         Height          =   234
         Left            =   1170
         TabIndex        =   54
         Top             =   247
         Width           =   676
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Total"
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
         Height          =   234
         Left            =   78
         TabIndex        =   49
         Top             =   247
         Width           =   624
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "SR. Opt."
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
         Height          =   234
         Left            =   5330
         TabIndex        =   48
         Top             =   247
         Width           =   832
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Opt."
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
         Height          =   234
         Left            =   4498
         TabIndex        =   47
         Top             =   247
         Width           =   494
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Caption         =   "JR. Opt."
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
         Height          =   234
         Left            =   2262
         TabIndex        =   46
         Top             =   247
         Width           =   806
      End
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   689
      Index           =   0
      Left            =   0
      TabIndex        =   28
      Top             =   8892
      Width           =   9035
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "Daily OT Requisition Entry"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   18.34
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   416
      Index           =   1
      Left            =   26
      TabIndex        =   25
      Top             =   78
      Width           =   8879
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   611
      Index           =   1
      Left            =   0
      TabIndex        =   24
      Top             =   0
      Width           =   9009
   End
End
Attribute VB_Name = "frmOTRequisitionEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim bytSLNo As Byte

Private Sub cboDept_Click()
  cboEmpCode.Clear
  cboSubDept.Clear
  If Len(cboDept) = 0 Then Exit Sub
  Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboDeptF_Click()
  If Len(cboDeptF) = 0 Then Exit Sub
  Call SubDeptName(cboSubDeptF, cboDeptF)
End Sub

Private Sub cboDeptF_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub cboshift_click()
  cboShift.Tag = ""
  flexEmp.Rows = 1
  If Len(cboShift) = 0 Then Exit Sub
  cboShift.Tag = cboShift.ItemData(cboShift.ListIndex)
End Sub

Private Sub cboSubDept_Click()

If Len(cboSubDept) = 0 Then Exit Sub
cboEmpCode.Clear

On Error GoTo ErrorX

Screen.MousePointer = vbHourglass
Set r = New ADODB.Recordset

StrRecord = "SELECT EmployeeCode,Name FROM Employee_Information WHERE ComID=" & CompanyID & " AND Department='" & cboDept.Text & "'" _
          & " AND [Section]='" & cboSubDept.Text & "' AND MLeave = 0 AND MLeft = 0"

If optWorker.Value = True Then StrRecord = StrRecord + " AND WStatus = 'W' ORDER BY EmployeeCode;"

If optStaff.Value = True Then StrRecord = StrRecord + " AND WStatus = 'F' ORDER BY EmployeeCode;"

r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    cboEmpCode.AddItem r![EmployeeCode]
    r.MoveNext
  Loop
End If
r.Close

ErrorX:
If Err.Number <> 0 Then MsgBox Err.Description, vbCritical, cnstMsgErDB

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub

Private Sub cboSubDeptF_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub cboSubDeptF_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub cmdAdd_Click()

Dim strSrvTime As String, strEmpCode As String

If Len(txtDate) = 0 Then
  MsgBox "Enter OT Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If CDate(txtOT.Text) < "01:00" Or (Right(txtOT.Text, 2) <> "00" And Right(txtOT.Text, 2) <> "30") Then
  MsgBox "Invalid OT Hours", vbInformation, cnstMsgInfo
  txtOT.SetFocus
  Exit Sub
End If
If Len(cboShift) = 0 Then
  MsgBox "Select Shift Name", vbInformation, cnstMsgInfo
  cboShift.SetFocus
  Exit Sub
End If

If optEmpCode.Value = True Then
  If Len(cboEmpCode) = 0 Then
    MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
    cboEmpCode.SetFocus
    Exit Sub
  End If
  
  With flexEmp
    If .Rows > 1 Then
      For intI = 1 To .Rows - 1
        .row = intI
        .col = 0:  strEmpCode = .Text
      
        If strEmpCode = cboEmpCode.Text Then
          MsgBox "This employee already added to Grid.", vbInformation, cnstMsgInfo
          cboEmpCode.SetFocus
          Exit Sub
        End If
      Next intI
    End If
  End With
End If

If Len(cboSubDept) = 0 And Len(cboEmpCode) = 0 Then
  MsgBox "Select Sub Department", vbInformation, cnstMsgInfo
  cboSubDept.SetFocus
  Exit Sub
End If

On Error GoTo ErrorX

Set r = New ADODB.Recordset
StrRecord = "SELECT GETDATE() AS srvTime;"
r.Open StrRecord, MainConn, adOpenStatic
''If r.RecordCount > 0 Then strSrvTime = Format(r![srvTime], "DD-MMM-YYYY HH:NN:SS") ''Format(r![srvTime], "DD-MMM-YYYY")
If r.RecordCount > 0 Then strSrvTime = Format(r![srvTime], "HH:NN")
r.Close

''MsgBox strSrvTime
''MsgBox DateDiff("n", CDate(strSrvTime), CDate(txtTimeFr.Text))

If DateDiff("n", CDate(strSrvTime), CDate(txtTimeFr.Text)) <= 60 Then
  MsgBox "OT Request Time already Expired", vbCritical, cnstMsgInfo
  ''txtTimeFr.SetFocus
  ''Exit Sub
End If
If DateDiff("n", CDate(strSrvTime), CDate(txtTimeFr.Text)) > 240 Then
  MsgBox "OT Request Time too Early", vbCritical, cnstMsgInfo
  ''txtTimeFr.SetFocus
  ''Exit Sub
End If

Screen.MousePointer = vbHourglass

If optEmpCode.Value = False Then flexEmp.Rows = 1

StrRecord = "SELECT * FROM (SELECT A.ComID,A.EmployeeCode,A.Name,A.Designation,A.DesigAddi,A.WStatus,A.Department,A.Section,B.DailyDate,B.EmpStatus,B.TimeIn," _
          & " CASE WHEN C.ShiftID IS NULL THEN A.ShiftID ELSE C.ShiftID END AS ShiftID,D.TotalOTHrs FROM Employee_Information A INNER JOIN Emp_Daily_Attendance B ON A.ComID = B.ComID" _
          & " AND A.EmployeeCode = B.EmpCode LEFT JOIN (SELECT A.EmployeeCode,B.DailyDate,B.ShiftID FROM Employee_Information A INNER JOIN Emp_Transfer_Shift B" _
          & " ON A.ComID = B.ComID AND A.EmployeeCode = B.EmpCode) C ON B.EmpCode = C.EmployeeCode AND B.DailyDate = C.DailyDate LEFT JOIN View_Emp_Monthly_OT D" _
          & " ON B.EmpCode = D.EmpCode AND MONTH(B.DailyDate) = D.dtMonth AND YEAR(B.DailyDate) = D.dtYear) A WHERE DailyDate = '" & Format(txtDate.Text, cnstDtFrmtD) & "'" _
          & " AND ShiftID = " & cboShift.Tag & " AND Department = '" & cboDept.Text & "' AND Section = '" & cboSubDept.Text & "'"

If optWorker.Value = True Then StrRecord = StrRecord + " AND WStatus = 'W'"

If optStaff.Value = True Then StrRecord = StrRecord + " AND WStatus = 'F'"

If optEmpCode.Value = True Then StrRecord = StrRecord + " AND EmployeeCode = '" & cboEmpCode.Text & "'"

StrRecord = StrRecord + " ORDER BY EmployeeCode;"

r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount > 0 Then

  With flexEmp
    .Redraw = False
    Do Until r.EOF
      .Rows = .Rows + 1
      .row = .Rows - 1
      .col = 0:  .Text = r![EmployeeCode]
      .col = 1:  .Text = r![Name]
      .col = 2:  .Text = r![Designation]
      .col = 3:  If optStaff.Value = True Then .Text = "0.00" Else .Text = Format(Round(r![TotalOTHrs]), "##0.00")
      .col = 4:  .Text = cboShift.Text
      .col = 5:  .Text = Format(r![TimeIn], "HH:mm")
      .col = 6:  .Text = txtTimeFr.Text
      .col = 7:  If optEmpCode.Value = True Then .Text = "Yes" Else .Text = "No"
      ''IIf(Round(r![TotalOTHrs] + CSng(txtOT.Tag)) < 73, "Yes", "No")
      .col = 8:  .Text = r![DesigAddi]
      .col = 9:  .Text = r![ShiftID]
      r.MoveNext
    Loop
    .Redraw = True
  End With

Else
  MsgBox "No Employee Found OR Employee not Present.", vbInformation, cnstMsgInfo
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

strEmpCode = ""
cboEmpCode.Text = ""
cboEmpCode.Tag = ""
cboEmpCode.SetFocus

Call calculateGridTotal

ErrorX:
If Err.Number <> 0 Then MsgBox Err.Description, vbCritical, cnstMsgErDB

Screen.MousePointer = vbDefault
Set r = Nothing

End Sub

Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbInformation + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub

Private Sub cmdDelete_Click()

If CDate(txtDate.Text) <> Date Then
  MsgBox "Invalid OT Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If

If bytSLNo = 0 Then
  MsgBox "No Data found to Delete", vbInformation, cnstMsgInfo
  Exit Sub
End If

If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn

MainConn.BeginTrans

MainComm.CommandText = "DELETE FROM Emp_Daily_OT_Requisition WHERE DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "' AND ReqSLNo = " & bytSLNo & ";"
MainComm.Execute

MainConn.CommitTrans
    
ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If

MsgBox "Successfully Deleted", vbInformation, cnstMsgInfo

flexEmp.Rows = 1
txtTEmp.Text = "0":  txtTHelper.Text = "0":  txtTJrOpt.Text = "0"
txtTIroner.Text = "0":  txtTOpt.Text = "0":  txtTSrOpt.Text = "0"
txtTQC.Text = "0": txtPFRef.Text = "": txtReason.Text = ""

cmdDelete.Enabled = False
cmdPrint.Enabled = False
cmdPreview.Enabled = False
cmdSave.Caption = "&Save"
bytSLNo = 0

Screen.MousePointer = vbDefault

End Sub

Private Sub cmdFind_Click()

On Error GoTo ErrorX
Screen.MousePointer = vbHourglass

If cmdFind.Caption = "Find" Then
  EnableFrame framOT, False
  EnableFrame framEmp, False
  EnableFrame framTotal, False
  EnableFrame framS, False
  EnableFrame framF, True
  EnableFrame framF1, True
  framF.Top = 1310
  framF.Left = framEmp.Left
  framF.Visible = True
  framF1.Top = 2444
  framF1.Left = framEmp.Left
  framF1.Height = 6395
  framF1.Visible = True
  
  txtDateFr.Text = Format(Date - 3, cnstDtFrmtI)
  txtDateTo.Text = Format(Date, cnstDtFrmtI)
  optToday.Value = True
  flexFind.Rows = 1
  txtTimeFr.Text = ""
  txtTimeTo.Text = ""
  txtOT.Text = "00:00"
  cboDept.Enabled = True
  cboSubDept.Enabled = True
  cmdFind.Caption = "Cancel"
  
  StrRecord = "SELECT Department,Section,DailyDate,ShiftName,PlanOT,OTStart,OTEnd,SUM(TWorker) AS TWorker,SUM(TotalOT) AS TotalOT,SUM(TStaff) AS TStaff,ShiftID,ReqSLNo" _
            & " FROM (SELECT B.Department,B.Section,A.DailyDate,A.ShiftName,A.PlanOT,A.OTStart,A.OTEnd,CASE WHEN B.WStatus = 'W' THEN COUNT(A.EmpCode) ELSE 0 END AS TWorker," _
            & " CASE WHEN B.WStatus = 'W' THEN SUM(A.PlanOT) ELSE 0 END AS TotalOT,CASE WHEN B.WStatus = 'F' THEN COUNT(A.EmpCode) ELSE 0 END AS TStaff,A.ShiftID,A.ReqSLNo" _
            & " FROM Emp_Daily_OT_Requisition A INNER JOIN Employee_Information B ON A.EmpCode = B.EmployeeCode WHERE A.DailyDate = '" & Format(Date, cnstDtFrmtI) & "'" _
            & " GROUP BY B.Department,B.Section,A.DailyDate,A.ShiftName,A.PlanOT,A.OTStart,A.OTEnd,B.WStatus,A.ShiftID,A.ReqSLNo)" _
            & " A GROUP BY Department,Section,DailyDate,ShiftName,PlanOT,OTStart,OTEnd,ShiftID,ReqSLNo ORDER BY Department,Section,DailyDate,ShiftName;"
  Set r = New ADODB.Recordset
  r.Open StrRecord, MainConn, adOpenStatic
  If r.RecordCount > 0 Then
    With flexFind
      .Redraw = False
      Do Until r.EOF
        .Rows = .Rows + 1
        .row = .Rows - 1
        .col = 0:  .Text = r![Department]
        .col = 1:  .Text = r![Section]
        .col = 2:  .Text = Format(r![DailyDate], cnstDtFrmtI)
        .col = 3:  .Text = r![ShiftName]
        .col = 4:  .Text = Format(r![PlanOT], "##0.00")
        .col = 5:  .Text = Format(r![OTStart], "HH:mm")
        .col = 6:  .Text = Format(r![OTEnd], "HH:mm")
        .col = 7:  .Text = r![TWorker]
        .col = 8:  .Text = r![TStaff]
        .col = 9:  .Text = Format(r![TotalOT], "##0.00")
        .col = 10:  .Text = r![ReqSLNo]
        r.MoveNext
      Loop
      .Redraw = True
    End With
  End If
  r.Close
  Set r = Nothing

Else
  EnableFrame framOT, True
  EnableFrame framEmp, True
  EnableFrame framTotal, True
  EnableFrame framS, True
  cmdShow.Caption = "Find"
  EnableFrame framF, False
  EnableFrame framF1, False
  txtDateFr.Text = ""
  txtDateTo.Text = ""
  cboDeptF.ListIndex = -1
  cboSubDept.ListIndex = -1
  framF.Visible = False
  framF1.Visible = False
  cmdFind.Caption = "Find"
End If

flexEmp.Rows = 1

ErrorX:
If Err.Number <> 0 Then MsgBox Err.Description, vbCritical, cnstMsgErDB

Screen.MousePointer = vbDefault

End Sub

Private Sub cmdPreview_Click()

If bytSLNo = 0 Then
  MsgBox "No Data found to Preview", vbInformation, cnstMsgInfo
  Exit Sub
End If

On Error GoTo ErrorX
Screen.MousePointer = vbHourglass

Set Report = Appl.OpenReport(ReportPath & "rptEmpDailyOTRequisition.rpt")

Report.FormulaFields.GetItemByName("FromTo").Text = "'" & txtDate.Text & "'"
Report.FormulaFields.GetItemByName("OTHrs").Text = "'" & "Plan OT : " & txtOT.Tag & " Hrs. (OT Time From " & txtTimeFr.Text & " To " & txtTimeTo.Text & ") " & "'"

Set r = New ADODB.Recordset
StrRecord = "SELECT * FROM View_Emp_Daily_OT_Requisition WHERE DailyDate = '" & Format(txtDate.Text, cnstDtFrmtI) & "' AND ReqSLNo = " & bytSLNo & " ORDER BY EmpCode;"
r.Open StrRecord, MainConn, adOpenStatic
Report.DiscardSavedData
Report.Database.SetDataSource r

frmMainReport.CRVIEWER.Refresh
frmMainReport.CRVIEWER.ReportSource = Report
frmMainReport.CRVIEWER.ViewReport
frmMainReport.CRVIEWER.Zoom (100)
frmMainReport.Show 1
r.Close

ErrorX:
If Err.Number <> 0 Then MsgBox Err.Description, vbCritical, cnstMsgErDB

Screen.MousePointer = vbDefault
Set r = Nothing

End Sub

Private Sub cmdPrint_Click()

If Len(txtDate) = 0 Then
  MsgBox "Enter OT Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If

On Error GoTo ErrorX
Screen.MousePointer = vbHourglass

Set Report = Appl.OpenReport(ReportPath & "rptEmpDailyOTReq_Summary.rpt")

Report.FormulaFields.GetItemByName("FromTo").Text = "'" & txtDate.Text & "'"

Set r = New ADODB.Recordset
StrRecord = "SELECT DailyDate,Department,Section,ShiftName,OTStart,OTEnd,PlanOT,SUM(Helper) AS Helper,SUM(JrOpt) AS JrOpt,SUM(Ironer) AS Ironer,SUM(Opt) AS Opt," _
          & " SUM(SrOpt) AS SrOpt,SUM(QC) AS QC,SUM(Staff) AS Staff,SUM(PlanOT) AS TotalOT,ReqSLNo,CompName FROM View_Emp_Daily_OT_Requisition" _
          & " WHERE DailyDate = '" & Format(txtDate.Text, cnstDtFrmtI) & "' GROUP BY DailyDate,Department,Section,ShiftName,OTStart,OTEnd,PlanOT,ReqSLNo,CompName ORDER BY Department,Section,ShiftName;"
r.Open StrRecord, MainConn, adOpenStatic
Report.DiscardSavedData
Report.Database.SetDataSource r

frmMainReport.CRVIEWER.Refresh
frmMainReport.CRVIEWER.ReportSource = Report
frmMainReport.CRVIEWER.ViewReport
frmMainReport.CRVIEWER.Zoom (100)
frmMainReport.Show 1
r.Close

ErrorX:
If Err.Number <> 0 Then MsgBox Err.Description, vbCritical, cnstMsgErDB

Screen.MousePointer = vbDefault
Set r = Nothing

End Sub

Private Sub cmdReAll_Click()
  If MsgBox("Are you sure to Remove All Data from Grid?", vbInformation + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

  flexEmp.Rows = 1
  txtTEmp.Text = "0":  txtTHelper.Text = "0":  txtTJrOpt.Text = "0"
  txtTIroner.Text = "0":  txtTOpt.Text = "0":  txtTSrOpt.Text = "0"
  txtTQC.Text = "0"
End Sub

Private Sub cmdRefresh_Click()
  
  EnableFrame framOT, True
  EnableFrame framEmp, True
  EnableFrame framTotal, True
  EnableFrame framS, True
  cmdDelete.Enabled = False
  cmdPrint.Enabled = False
  cmdPreview.Enabled = False
  cmdShow.Caption = "Find"
  EnableFrame framF, False
  EnableFrame framF1, False
  txtDateFr.Text = ""
  txtDateTo.Text = ""
  cboDeptF.ListIndex = -1
  cboSubDept.ListIndex = -1
  framF.Visible = False
  framF1.Visible = False
  cmdFind.Caption = "Find"
  flexEmp.Rows = 1
  bytSLNo = 0
  cmdSave.Caption = "&Save"
  txtDate.Text = Format(Date, cnstDtFrmtI)
  txtOT.Text = "00:00"
  txtTimeFr.Text = ""
  txtTimeTo.Text = ""
  cboShift.ListIndex = -1
  txtTEmp.Text = "0":  txtTHelper.Text = "0":  txtTJrOpt.Text = "0"
  txtTIroner.Text = "0":  txtTOpt.Text = "0":  txtTSrOpt.Text = "0"
  txtTQC.Text = "0": txtPFRef.Text = "": txtReason.Text = ""

End Sub

Private Sub cmdSave_Click()

Dim strSrvTime As String, sngTotalOT As Single, intReqSL As Integer
Dim strEmpCode As String, strTimeIn As String, strDesig As String

If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
  MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
  Exit Sub
End If

If Len(txtDate) = 0 Then
  MsgBox "Enter OT Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If CDate(txtDate.Text) <> Date Then
  MsgBox "Invalid OT Date", vbInformation, cnstMsgInfo
  txtDate.SetFocus
  Exit Sub
End If
If txtOT.Text = "00:00" Then
  MsgBox "Invalid OT Hours", vbInformation, cnstMsgInfo
  txtTimeFr.SetFocus
  Exit Sub
End If
If CDate(txtOT.Text) < "01:00" Or (Right(txtOT.Text, 2) <> "00" And Right(txtOT.Text, 2) <> "30") Then
  MsgBox "Invalid OT Hours", vbInformation, cnstMsgInfo
  Exit Sub
End If
If Len(cboShift) = 0 Then
  MsgBox "Select Shift Name", vbInformation, cnstMsgInfo
  cboShift.SetFocus
  Exit Sub
End If
If flexEmp.Rows = 1 Then
  MsgBox "Employee not found in Grid to Save", vbInformation, cnstMsgInfo
  Exit Sub
End If

Set r = New ADODB.Recordset
StrRecord = "SELECT GETDATE() AS srvTime;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount > 0 Then strSrvTime = Format(r![srvTime], "HH:NN")
r.Close

If DateDiff("n", CDate(strSrvTime), CDate(txtTimeFr.Text)) <= 30 Then
  MsgBox "OT Request Time already Expired", vbCritical, cnstMsgInfo
  ''txtTimeFr.SetFocus
  ''Exit Sub
End If
If DateDiff("n", CDate(strSrvTime), CDate(txtTimeFr.Text)) > 240 Then
  MsgBox "OT Request Time too Early", vbCritical, cnstMsgInfo
  ''txtTimeFr.SetFocus
  ''Exit Sub
End If

With flexEmp
  For intI = 1 To .Rows - 1
    .row = intI
    .col = 3:  sngTotalOT = .Text
    .col = 7
    If .Text = "Yes" Then .Text = IIf(Round(sngTotalOT + CSng(txtOT.Tag)) < 73, "Yes", "No")
  Next intI
End With

Call Validity(txtDate, True)
If VAREXIT = 1 Then Exit Sub
If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

If bytSLNo = 0 Then

  intReqSL = 1
  StrRecord = "SELECT ISNULL(MAX(ReqSLNo),0) AS ReqSLNo FROM Emp_Daily_OT_Requisition WHERE DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "';"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.RecordCount > 0 Then intReqSL = r![ReqSLNo] + 1
  r.Close

Else
  
  StrRecord = "SELECT DISTINCT PlanOT,OTStart,OTEnd,ShiftID,ShiftName FROM Emp_Daily_OT_Requisition WHERE DailyDate = '" & Format(txtDate.Text, cnstDtFrmtI) & "' AND ReqSLNo = " & bytSLNo & ";"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.RecordCount = 0 Then
    txtTimeFr.Text = Format(r![OTStart], "HH:mm")
    txtTimeTo.Text = Format(r![OTEnd], "HH:mm")
    txtOT.Text = Format(CDate(Format(r![OTStart], "HH:mm")) - CDate(Format(r![OTEnd], "HH:mm")), "HH:mm")
    txtOT.Tag = r![PlanOT]
    txtOT.ToolTipText = txtOT.Tag
    cboShift.Text = r![ShiftName]
  End If
  r.Close
  
  intReqSL = bytSLNo
  MainComm.CommandText = "DELETE FROM Emp_Daily_OT_Requisition WHERE DailyDate = '" & Format(txtDate.Text, cnstDtFrmtQ) & "' AND ReqSLNo = " & bytSLNo & ";"
  MainComm.Execute
End If

With flexEmp
  For intI = 1 To .Rows - 1
    .row = intI
    .col = 7
    If .Text = "Yes" Then
      .col = 0:  strEmpCode = .Text
      .col = 2:  strDesig = .Text
      .col = 3:  sngTotalOT = CSng(.Text)
      .col = 5:  strTimeIn = .Text
    
      MainComm.CommandText = "INSERT INTO Emp_Daily_OT_Requisition(ComID,DailyDate,EmpCode,TotalOT,TimeIn,PlanOT,OTStart,OTEnd,TimeOut,DoneOT,ShiftID,ShiftName,Designation,PFNo,Reason,ReqSLNo,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime)" _
            & " VALUES(" & CompanyID & ",'" & Format(txtDate.Text, cnstDtFrmtQ) & "','" & strEmpCode & "'," & sngTotalOT & ",'" & Format(strTimeIn, "HH:mm") & "'," & CSng(txtOT.Tag) & ",'" & Format(txtTimeFr.Text, "HH:mm") & "','" & Format(txtTimeTo.Text, "HH:mm") & "'," _
            & " '00:00','00:00'," & cboShift.Tag & ",'" & cboShift.Text & "','" & strDesig & "','" & txtPFRef.Text & "','" & txtReason.Text & "'," & intReqSL & ",0,'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "','" & strSrvTime & "');"
      MainComm.Execute
    End If
  Next intI
End With

MainConn.CommitTrans
    
ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If

MsgBox "Successfully Updated", vbInformation, cnstMsgQ

flexEmp.Rows = 1
txtTEmp.Text = "0":  txtTHelper.Text = "0":  txtTJrOpt.Text = "0"
txtTIroner.Text = "0":  txtTOpt.Text = "0":  txtTSrOpt.Text = "0"
txtTQC.Text = "0": txtPFRef.Text = "": txtReason.Text = ""

If bytSLNo > 0 Then
  cmdDelete.Enabled = False
  cmdPrint.Enabled = False
  cmdPreview.Enabled = False
  cmdSave.Caption = "&Save"
  bytSLNo = 0
End If

Screen.MousePointer = vbDefault
Set r = Nothing

End Sub

Private Sub cmdSelectN_Click()
  If MsgBox("Are you sure to Select All 'No'?", vbInformation + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  
  With flexEmp
    If .Rows > 1 Then
      For intI = 1 To .Rows - 1
        .row = intI
        .col = 7
        .Text = "No"
      Next intI
    End If
  End With
End Sub

Private Sub cmdSelectY_Click()
  
  If MsgBox("Are you sure to Select All 'Yes'?", vbInformation + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  
  With flexEmp
    If .Rows > 1 Then
      For intI = 1 To .Rows - 1
        .row = intI
        .col = 7
        .Text = "Yes"
      Next intI
    End If
  End With
End Sub

Private Sub cmdShow_Click()

If optFrom.Value = True Then
  If Len(txtDateFr) = 0 Then
    MsgBox "Enter From Date", vbInformation, cnstMsgInfo
    txtDateFr.SetFocus
    Exit Sub
  End If
  If Len(txtDateTo) = 0 Then
    MsgBox "Enter To Date", vbInformation, cnstMsgInfo
    txtDateTo.SetFocus
    Exit Sub
  End If
End If

flexFind.Rows = 1

On Error GoTo ErrorX
Screen.MousePointer = vbHourglass

StrRecord = "SELECT Department,Section,DailyDate,ShiftName,PlanOT,OTStart,OTEnd,SUM(TWorker) AS TWorker,SUM(TotalOT) AS TotalOT,SUM(TStaff) AS TStaff,ShiftID,ReqSLNo" _
            & " FROM (SELECT B.Department,B.Section,A.DailyDate,A.ShiftName,A.PlanOT,A.OTStart,A.OTEnd,CASE WHEN B.WStatus = 'W' THEN COUNT(A.EmpCode) ELSE 0 END AS TWorker," _
            & " CASE WHEN B.WStatus = 'W' THEN SUM(A.PlanOT) ELSE 0 END AS TotalOT,CASE WHEN B.WStatus = 'F' THEN COUNT(A.EmpCode) ELSE 0 END AS TStaff,A.ShiftID,A.ReqSLNo" _
            & " FROM Emp_Daily_OT_Requisition A INNER JOIN Employee_Information B ON A.EmpCode = B.EmployeeCode"

If optToday.Value = True Then StrRecord = StrRecord + " WHERE A.DailyDate = '" & Format(Date, cnstDtFrmtI) & "'"

If optFrom.Value = True Then StrRecord = StrRecord + " WHERE A.DailyDate BETWEEN '" & Format(txtDateFr.Text, cnstDtFrmtI) & "' AND '" & Format(txtDateTo.Text, cnstDtFrmtI) & "'"

If Len(cboDeptF) > 0 Then StrRecord = StrRecord + " AND B.Department = '" & cboDeptF.Text & "'"

If Len(cboSubDeptF) > 0 Then StrRecord = StrRecord + " AND B.Section = '" & cboSubDeptF.Text & "'"

StrRecord = StrRecord + " GROUP BY B.Department,B.Section,A.DailyDate,A.ShiftName,A.PlanOT,A.OTStart,A.OTEnd,B.WStatus,A.ShiftID,A.ReqSLNo)" _
                      & " A GROUP BY Department,Section,DailyDate,ShiftName,PlanOT,OTStart,OTEnd,ShiftID,ReqSLNo ORDER BY Department,Section,DailyDate,ShiftName;"

Set r = New ADODB.Recordset
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "No OT Requisition Found", vbInformation, cnstMsgInfo
Else
  With flexFind
    .Redraw = False
    Do Until r.EOF
      .Rows = .Rows + 1
      .row = .Rows - 1
      .col = 0:  .Text = r![Department]
      .col = 1:  .Text = r![Section]
      .col = 2:  .Text = Format(r![DailyDate], cnstDtFrmtI)
      .col = 3:  .Text = r![ShiftName]
      .col = 4:  .Text = Format(r![PlanOT], "##0.00")
      .col = 5:  .Text = Format(r![OTStart], "HH:mm")
      .col = 6:  .Text = Format(r![OTEnd], "HH:mm")
      .col = 7:  .Text = r![TWorker]
      .col = 8:  .Text = r![TStaff]
      .col = 9:  .Text = Format(r![TotalOT], "##0.00")
      .col = 10:  .Text = r![ReqSLNo]
      r.MoveNext
    Loop
    .Redraw = True
  End With
End If
r.Close

ErrorX:
If Err.Number <> 0 Then MsgBox Err.Description, vbCritical, cnstMsgErDB

Screen.MousePointer = vbDefault
Set r = Nothing

End Sub

Private Sub flexEmp_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then
    With flexEmp
      If .RowSel = 0 Then Exit Sub
      .col = 7
      If .Text = "Yes" Then .Text = "No" Else .Text = "Yes"
    End With
  End If
  
  If KeyCode = vbKeyDelete Then
    With flexEmp
      If .RowSel = 0 Then
        Beep
      Else
        If MsgBox("Are you sure to Delete", vbYesNo + vbQuestion + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
        If (.RowSel = 1) And (.Rows = 2) Then .Rows = 1 Else .RemoveItem .RowSel
        .row = 0
      End If
    End With
    Call calculateGridTotal
  End If
End Sub

Private Sub flexFind_DblClick()

bytSLNo = 0
If flexFind.RowSel = 0 Then Exit Sub

Screen.MousePointer = vbHourglass

With flexFind
  .col = 2:   txtDate.Text = .Text
  .col = 10:  bytSLNo = .Text
End With

flexEmp.Rows = 1

On Error GoTo ErrorX

Set R1 = New ADODB.Recordset
StrRecord = "SELECT A.*,B.Name,B.Department,B.Section,B.DesigAddi FROM Emp_Daily_OT_Requisition A INNER JOIN Employee_Information B ON A.EmpCode = B.EmployeeCode" _
          & " WHERE DailyDate = '" & Format(txtDate.Text, cnstDtFrmtI) & "' AND ReqSLNo = " & bytSLNo & " ORDER BY EmpCode;"
R1.Open StrRecord, MainConn, adOpenStatic
If R1.RecordCount = 0 Then
  MsgBox "No OT Requisition Details Found", vbInformation, cnstMsgInfo

Else
  cboDept.Text = R1![Department]
  cboSubDept.Text = R1![Section]
  txtTimeFr.Text = Format(R1![OTStart], "HH:mm")
  txtTimeTo.Text = Format(R1![OTEnd], "HH:mm")
  txtOT.Text = Format(CDate(Format(R1![OTStart], "HH:mm")) - CDate(Format(R1![OTEnd], "HH:mm")), "HH:mm")
  txtOT.Tag = R1![PlanOT]
  txtOT.ToolTipText = txtOT.Tag
  cboShift.Text = R1![ShiftName]
  txtPFRef.Text = R1![PFNo]
  txtReason.Text = R1![Reason]
  
  With flexEmp
    .Redraw = False
    Do Until R1.EOF
      .Rows = .Rows + 1
      .row = .Rows - 1
      .col = 0:  .Text = R1![empcode]
      .col = 1:  .Text = R1![Name]
      .col = 2:  .Text = R1![Designation]
      .col = 3:  .Text = Format(Round(R1![TotalOT]), "##0.00")
      .col = 4:  .Text = R1![ShiftName]
      .col = 5:  .Text = Format(R1![TimeIn], "HH:mm")
      .col = 6:  .Text = txtTimeFr.Text
      .col = 7:  .Text = "Yes"
      .col = 8:  .Text = R1![DesigAddi]
      .col = 9:  .Text = R1![ShiftID]
      R1.MoveNext
    Loop
    .Redraw = True
  End With
  cmdSave.Caption = "&Update"
  Call calculateGridTotal
End If
R1.Close

EnableFrame framOT, True
EnableFrame framEmp, True
EnableFrame framTotal, True
EnableFrame framS, True
cmdDelete.Enabled = True
cmdPrint.Enabled = True
cmdPreview.Enabled = True
EnableFrame framF, False
EnableFrame framF1, False
txtDateFr.Text = ""
txtDateTo.Text = ""
cboDeptF.ListIndex = -1
cboSubDept.ListIndex = -1
framF.Visible = False
framF1.Visible = False
cmdFind.Caption = "Find"

ErrorX:
If Err.Number <> 0 Then MsgBox Err.Description, vbCritical, cnstMsgErDB

Screen.MousePointer = vbDefault
Set R1 = Nothing

End Sub

Private Sub flexFind_KeyDown(KeyCode As Integer, Shift As Integer)

  If KeyCode = 13 Then Call flexFind_DblClick

End Sub

Private Sub Form_Load()

Screen.MousePointer = vbHourglass

Call prcMakeCenter(Me)
MDIfrmMain.lblCaption.Caption = "Daily OT Requisition Entry"

Call DeptName(cboDept)
Call DeptName(cboDeptF)
txtDate.Text = Format(Date, cnstDtFrmtI)
txtOT.Text = "00:00"
bytSLNo = 0

Call AddShiftName(cboShift)

With flexEmp
    .ColAlignment(0) = flexAlignLeftCenter
    .ColAlignment(1) = flexAlignLeftCenter
    .ColAlignment(2) = flexAlignLeftCenter
    .ColAlignment(3) = flexAlignCenterCenter
    .ColAlignment(4) = flexAlignLeftCenter
    .ColAlignment(5) = flexAlignCenterCenter
    .ColAlignment(6) = flexAlignCenterCenter
    .ColAlignment(7) = flexAlignCenterCenter
    .ColAlignment(8) = flexAlignRightCenter
    .ColAlignment(9) = flexAlignRightCenter
    .ColWidth(0) = 900
    .ColWidth(1) = 2000
    .ColWidth(2) = 1500
    .ColWidth(3) = 700
    .ColWidth(4) = 0
    .ColWidth(5) = 750
    .ColWidth(6) = 750
    .ColWidth(7) = 600
    .ColWidth(8) = 0
    .ColWidth(9) = 0
    .row = 0
    .col = 0:  .Text = "Emp.Code"
    .col = 1:  .Text = "Name"
    .col = 2:  .Text = "Designation"
    .col = 3:  .Text = "TotalOT"
    .col = 4:  .Text = "Shift"
    .col = 5:  .Text = "TimeIn"
    .col = 6:  .Text = "OTStart"
    .col = 7:  .Text = "Select"
    .col = 8:  .Text = "DesigAddi"
    .col = 9:  .Text = "ShiftID"
End With

With flexFind
    .ColAlignment(0) = flexAlignLeftCenter
    .ColAlignment(1) = flexAlignLeftCenter
    .ColAlignment(2) = flexAlignCenterCenter
    .ColAlignment(3) = flexAlignCenterCenter
    .ColAlignment(4) = flexAlignCenterCenter
    .ColAlignment(5) = flexAlignCenterCenter
    .ColAlignment(6) = flexAlignCenterCenter
    .ColAlignment(7) = flexAlignCenterCenter
    .ColAlignment(8) = flexAlignCenterCenter
    .ColAlignment(9) = flexAlignCenterCenter
    .ColAlignment(10) = flexAlignRightCenter
    .ColWidth(0) = 1300
    .ColWidth(1) = 1300
    .ColWidth(2) = 1050
    .ColWidth(3) = 1000
    .ColWidth(4) = 650
    .ColWidth(5) = 700
    .ColWidth(6) = 650
    .ColWidth(7) = 650
    .ColWidth(8) = 550
    .ColWidth(9) = 600
    .ColWidth(10) = 0
    .row = 0
    .col = 0:  .Text = "Department"
    .col = 1:  .Text = "Section"
    .col = 2:  .Text = "Date"
    .col = 3:  .Text = "Shift"
    .col = 4:  .Text = "PlanOT"
    .col = 5:  .Text = "OTStart"
    .col = 6:  .Text = "OTEnd"
    .col = 7:  .Text = "Worker"
    .col = 8:  .Text = "Staff"
    .col = 9:  .Text = "OTHrs"
    .col = 10:  .Text = "ReqSLNo"
End With

Screen.MousePointer = vbDefault
If strUserName = "PACIFIC" Then cmdDelete.Visible = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmOTRequisitionEntry = Nothing
End Sub

Private Sub optEmpCode_Click()
  flexEmp.Rows = 1
End Sub

Private Sub txtDate_GotFocus()
  Call txtGotFocus(txtDate)
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
  Call DateFunc(KeyAscii)
End Sub

Private Sub txtDate_LostFocus()
  If Len(txtDate) = 0 Then Exit Sub
  txtDate.Text = FormatDate(txtDate)
End Sub

Private Sub txtDateFr_GotFocus()
  Call txtGotFocus(txtDateFr)
End Sub

Private Sub txtDateFr_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDateFr_KeyPress(KeyAscii As Integer)
  Call DateFunc(KeyAscii)
End Sub

Private Sub txtDateFr_LostFocus()
  If Len(txtDateFr) = 0 Then Exit Sub
  txtDateFr.Text = FormatDate(txtDateFr)
End Sub

Private Sub txtDateTo_GotFocus()
  Call txtGotFocus(txtDateTo)
End Sub

Private Sub txtDateTo_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtDateTo_KeyPress(KeyAscii As Integer)
  Call DateFunc(KeyAscii)
End Sub

Private Sub txtDateTo_LostFocus()
  If Len(txtDateTo) = 0 Then Exit Sub
  txtDateTo.Text = FormatDate(txtDateTo)
End Sub

Private Sub txtPFRef_GotFocus()
  Call txtGotFocus(txtPFRef)
End Sub

Private Sub txtPFRef_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtPFRef_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtReason_GotFocus()
  Call txtGotFocus(txtReason)
End Sub

Private Sub txtReason_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtReason_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtTimeFr_GotFocus()
  Call txtGotFocus(txtTimeFr)
End Sub

Private Sub txtTimeFr_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtTimeFr_KeyPress(KeyAscii As Integer)
  Call DateFunc(KeyAscii)
End Sub

Private Sub txtTimeFr_LostFocus()
  txtOT.Text = "00:00"
  txtOT.Tag = "0"
  If bytSLNo = 0 Then flexEmp.Rows = 1
  If Len(txtTimeFr) = 0 Then Exit Sub
  txtTimeFr.Text = frmtTime(txtTimeFr)
  If ValidDate = False Then Exit Sub
  
  If Len(txtTimeTo) = 0 Then Exit Sub
  If CDate(txtTimeFr.Text) > CDate(txtTimeTo.Text) Then Exit Sub
  
  If txtTimeFr.Text <> "00:00" Then
    txtOT.Text = Format(CDate(Format(txtTimeTo.Text, "HH:mm")) - CDate(Format(txtTimeFr.Text, "HH:mm")), "HH:mm")
    ''txtOT.Tag = Format(CSng(DatePart(HH, CDate(txtOT.Text)) + CSng(DatePart(n, CDate(txtOT.Text)) / 60)), "##0.00")
    txtOT.Tag = Format(CSng(Left(txtOT.Text, 2) + CSng(Right(txtOT.Text, 2) / 60)), "##0.00")
    txtOT.ToolTipText = txtOT.Tag
  End If
End Sub

Private Sub txtTimeTo_GotFocus()
  Call txtGotFocus(txtTimeTo)
End Sub

Private Sub txtTimeTo_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub

Private Sub txtTimeTo_KeyPress(KeyAscii As Integer)
  Call DateFunc(KeyAscii)
End Sub

Private Sub txtTimeTo_LostFocus()
  txtOT.Text = "00:00"
  txtOT.Tag = "0"
  If bytSLNo = 0 Then flexEmp.Rows = 1
  If Len(txtTimeTo) = 0 Then Exit Sub
  txtTimeTo.Text = frmtTime(txtTimeTo)
  If ValidDate = False Then Exit Sub
  
  If Len(txtTimeFr) = 0 Then Exit Sub
  If CDate(txtTimeTo.Text) < CDate(txtTimeFr.Text) Then Exit Sub
  
  If txtTimeFr.Text <> "00:00" Then
    txtOT.Text = Format(CDate(Format(txtTimeTo.Text, "HH:mm")) - CDate(Format(txtTimeFr.Text, "HH:mm")), "HH:mm")
    ''txtOT.Tag = Format(CSng(DatePart(HH, CDate(txtOT.Text)) + CSng(DatePart(n, CDate(txtOT.Text)) / 60)), "##0.00")
    txtOT.Tag = Format(CSng(Left(txtOT.Text, 2) + CSng(Right(txtOT.Text, 2) / 60)), "##0.00")
    txtOT.ToolTipText = txtOT.Tag
  End If
End Sub

Sub calculateGridTotal()
  
  Dim TEmp As Integer, THelper As Integer, TJrOpt As Integer, strDesig As String
  Dim TIroner As Integer, TOpt As Integer, TSrOpt As Integer, TQc As Integer, TST As Integer
  
  TEmp = 0: THelper = 0: TJrOpt = 0: TIroner = 0: TOpt = 0: TSrOpt = 0: TQc = 0: TST = 0
  
  With flexEmp
    If .Rows > 1 Then
      For intI = 1 To .Rows - 1
      .row = intI
      .col = 2:  strDesig = .Text
      
      .col = 8:  TEmp = TEmp + 1
      If .Text = "HELPER" Then THelper = THelper + 1
      If .Text = "JR.OPERATOR" And strDesig <> "IRONER" Then TJrOpt = TJrOpt + 1
      If .Text = "JR.OPERATOR" And strDesig = "IRONER" Then TIroner = TIroner + 1
      If .Text = "OPERATOR" Then TOpt = TOpt + 1
      If .Text = "SR.OPERATOR" Then TSrOpt = TSrOpt + 1
      If .Text = "Q.C." Then TQc = TQc + 1
      If .Text = "STAFF" Then TST = TST + 1
      
      Next intI
    End If
  End With
  
  txtTEmp.Text = TEmp:  txtTHelper.Text = THelper:  txtTJrOpt.Text = TJrOpt
  txtTIroner.Text = TIroner:  txtTOpt.Text = TOpt:  txtTSrOpt.Text = TSrOpt
  txtTQC.Text = TQc:  txtTST.Text = TST

End Sub

