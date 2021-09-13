VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMatLeaveBenifitEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8268
   ClientLeft      =   2509
   ClientTop       =   1677
   ClientWidth     =   7228
   ControlBox      =   0   'False
   Icon            =   "frmMatLeaveBenifitEntry.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8268
   ScaleWidth      =   7228
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox Check1 
      Caption         =   "Use Current Salary"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   465
      Left            =   5700
      TabIndex        =   63
      Top             =   1380
      Width           =   1335
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   1275
      Left            =   30
      TabIndex        =   62
      Top             =   8310
      Width           =   7125
      _ExtentX        =   12556
      _ExtentY        =   2252
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      HoverSelection  =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Denomination"
      Height          =   375
      Left            =   5760
      TabIndex        =   60
      Top             =   6120
      Visible         =   0   'False
      Width           =   1305
   End
   Begin VB.TextBox txtStatus 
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
      Left            =   1380
      MaxLength       =   4
      TabIndex        =   59
      Top             =   2310
      Visible         =   0   'False
      Width           =   915
   End
   Begin VB.TextBox txtDeduc 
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
      Left            =   1710
      TabIndex        =   15
      Text            =   "0.00"
      Top             =   5400
      Width           =   1305
   End
   Begin VB.Frame Frame2 
      Caption         =   "Post-natal Period"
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
      Height          =   885
      Left            =   180
      TabIndex        =   53
      Top             =   4020
      Width           =   5415
      Begin VB.TextBox txtPostDay 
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
         Left            =   2910
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   480
         Width           =   825
      End
      Begin VB.TextBox txtPostFrom 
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
         Left            =   150
         TabIndex        =   10
         Top             =   480
         Width           =   1305
      End
      Begin VB.TextBox txtPostTo 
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
         Left            =   1530
         TabIndex        =   11
         Top             =   480
         Width           =   1305
      End
      Begin VB.TextBox txtPostAmount 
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
         Left            =   3810
         Locked          =   -1  'True
         TabIndex        =   13
         Text            =   "0.00"
         Top             =   480
         Width           =   1425
      End
      Begin VB.Label Label32 
         Caption         =   "Days"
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
         Left            =   2910
         TabIndex        =   57
         Top             =   240
         Width           =   585
      End
      Begin VB.Label Label30 
         Caption         =   "From Date"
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
         Left            =   150
         TabIndex        =   56
         Top             =   240
         Width           =   945
      End
      Begin VB.Label Label4 
         Caption         =   "To Date"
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
         Left            =   1530
         TabIndex        =   55
         Top             =   240
         Width           =   765
      End
      Begin VB.Label Label3 
         Caption         =   "Amount"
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
         Left            =   3810
         TabIndex        =   54
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Pre-natal Period"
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
      Height          =   885
      Left            =   180
      TabIndex        =   48
      Top             =   3120
      Width           =   5415
      Begin VB.TextBox txtPreAmount 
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
         Left            =   3810
         Locked          =   -1  'True
         TabIndex        =   9
         Text            =   "0.00"
         Top             =   480
         Width           =   1425
      End
      Begin VB.TextBox txtPreTo 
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
         Left            =   1530
         TabIndex        =   7
         Top             =   480
         Width           =   1305
      End
      Begin VB.TextBox txtPreFrom 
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
         Left            =   150
         TabIndex        =   6
         Top             =   480
         Width           =   1305
      End
      Begin VB.TextBox txtPreDay 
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
         Left            =   2910
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   480
         Width           =   825
      End
      Begin VB.Label Label10 
         Caption         =   "Amount"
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
         Left            =   3840
         TabIndex        =   52
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label28 
         Caption         =   "To Date"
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
         Left            =   1530
         TabIndex        =   51
         Top             =   240
         Width           =   765
      End
      Begin VB.Label Label27 
         Caption         =   "From Date"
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
         Left            =   150
         TabIndex        =   50
         Top             =   240
         Width           =   945
      End
      Begin VB.Label Label14 
         Caption         =   "Days"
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
         Left            =   2940
         TabIndex        =   49
         Top             =   240
         Width           =   855
      End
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
      Height          =   615
      Left            =   1320
      MaxLength       =   255
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   20
      Top             =   6510
      Width           =   4275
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
      ForeColor       =   &H00800080&
      Height          =   315
      Left            =   3090
      Locked          =   -1  'True
      TabIndex        =   16
      Text            =   "0.00"
      Top             =   5400
      Width           =   1485
   End
   Begin VB.TextBox txtYear 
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
      Left            =   2700
      MaxLength       =   4
      TabIndex        =   4
      Top             =   2700
      Width           =   915
   End
   Begin VB.TextBox txtPayDate 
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
      Left            =   4650
      TabIndex        =   17
      Top             =   5400
      Width           =   1725
   End
   Begin VB.TextBox txtMemoDate 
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
      Left            =   3390
      TabIndex        =   19
      Top             =   6120
      Width           =   2205
   End
   Begin VB.TextBox txtMemoNo 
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
      MaxLength       =   50
      TabIndex        =   18
      Top             =   6120
      Width           =   3135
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
      Left            =   5700
      Locked          =   -1  'True
      TabIndex        =   25
      Top             =   2310
      Width           =   1335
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
      Left            =   5820
      TabIndex        =   24
      ToolTipText     =   "Delete Record"
      Top             =   4560
      Width           =   1215
   End
   Begin VB.CommandButton cmdRecall 
      BackColor       =   &H00C0C000&
      Caption         =   "&Recall"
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
      Left            =   5820
      TabIndex        =   23
      ToolTipText     =   "Recall Record"
      Top             =   4140
      Width           =   1215
   End
   Begin VB.TextBox txtRateDay 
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
      Left            =   5700
      Locked          =   -1  'True
      TabIndex        =   27
      Text            =   "0.00"
      Top             =   3660
      Width           =   1335
   End
   Begin VB.TextBox txtOthers 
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
      TabIndex        =   14
      Text            =   "0.00"
      Top             =   5400
      Width           =   1455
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
      Left            =   3600
      TabIndex        =   22
      ToolTipText     =   "Form Close"
      Top             =   7680
      Width           =   1215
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
      Left            =   1680
      TabIndex        =   21
      ToolTipText     =   "Save Record"
      Top             =   7680
      Width           =   1815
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
      Left            =   2700
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   3
      Top             =   2310
      Width           =   2895
   End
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
      Height          =   315
      Left            =   3660
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2700
      Width           =   1935
   End
   Begin VB.TextBox txtRatePay 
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
      Left            =   5700
      Locked          =   -1  'True
      TabIndex        =   26
      Top             =   3000
      Width           =   1335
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
      Left            =   2700
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1155
      Width           =   2895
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
      Left            =   2700
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1545
      Width           =   2895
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
      Left            =   2700
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1920
      Width           =   2895
   End
   Begin VB.Label Label19 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   66
      Top             =   7320
      Width           =   7335
   End
   Begin VB.Label Label18 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Mat. Leave Benefit Entry"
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
      Left            =   225
      TabIndex        =   65
      Top             =   240
      Width           =   3645
   End
   Begin VB.Label Label16 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   64
      Top             =   0
      Width           =   7335
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   45
      Left            =   -30
      TabIndex        =   61
      Top             =   7290
      Width           =   7215
   End
   Begin VB.Label Label1 
      Caption         =   "Deduction"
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
      Left            =   1710
      TabIndex        =   58
      Top             =   5130
      Width           =   1335
   End
   Begin VB.Label Label24 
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
      Height          =   255
      Left            =   180
      TabIndex        =   47
      Top             =   6510
      Width           =   855
   End
   Begin VB.Label Label23 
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
      Left            =   1080
      TabIndex        =   46
      Top             =   6510
      Width           =   255
   End
   Begin VB.Label Label22 
      Caption         =   "Net Amount"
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
      Left            =   3090
      TabIndex        =   45
      Top             =   5130
      Width           =   1305
   End
   Begin VB.Label Label2 
      Caption         =   "Date of Payment"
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
      Left            =   4680
      TabIndex        =   44
      Top             =   5130
      Width           =   1485
   End
   Begin VB.Label Label20 
      Caption         =   "HRD Memo Date"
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
      Left            =   3390
      TabIndex        =   43
      Top             =   5850
      Width           =   1425
   End
   Begin VB.Label Label15 
      Caption         =   "HRD Memo No"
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
      Left            =   180
      TabIndex        =   42
      Top             =   5850
      Width           =   1245
   End
   Begin VB.Label Label12 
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
      Height          =   255
      Left            =   5700
      TabIndex        =   41
      Top             =   2070
      Width           =   1065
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
      Height          =   255
      Left            =   2460
      TabIndex        =   40
      Top             =   2310
      Width           =   255
   End
   Begin VB.Label Label7 
      Caption         =   "Rate per Day"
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
      Left            =   5700
      TabIndex        =   39
      Top             =   3420
      Width           =   1335
   End
   Begin VB.Label Label6 
      Caption         =   "Others (If any)"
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
      Left            =   180
      TabIndex        =   38
      Top             =   5130
      Width           =   1335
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
      Height          =   255
      Left            =   180
      TabIndex        =   37
      Top             =   1920
      Width           =   1395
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
      Left            =   2460
      TabIndex        =   36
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   180
      TabIndex        =   35
      Top             =   2310
      Width           =   585
   End
   Begin VB.Label Label29 
      Caption         =   "Selected Month"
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
      TabIndex        =   34
      Top             =   2700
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
      Index           =   0
      Left            =   2460
      TabIndex        =   33
      Top             =   2700
      Width           =   255
   End
   Begin VB.Label Label31 
      Caption         =   "Basic of Month"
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
      Left            =   5700
      TabIndex        =   32
      Top             =   2760
      Width           =   1305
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
      Height          =   255
      Left            =   2460
      TabIndex        =   31
      Top             =   1545
      Width           =   255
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
      Height          =   255
      Left            =   180
      TabIndex        =   30
      Top             =   1545
      Width           =   1485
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   180
      TabIndex        =   29
      Top             =   1155
      Width           =   1155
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
      Left            =   2460
      TabIndex        =   28
      Top             =   1155
      Width           =   255
   End
End
Attribute VB_Name = "frmMatLeaveBenifitEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim li As ListItem
    
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cboSubDept.SetFocus
End Sub

Private Sub cboEmpCode_Click()
    If Len(cboEmpCode) = 0 Then Exit Sub
    Set r = New ADODB.Recordset
        StrRecord = "SELECT Name,JoiningDate,WStatus FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "'));"
        r.Open StrRecord, MainConn, adOpenStatic
        
        If r.EOF = False And r.BOF = False Then
            txtEmpName.Text = " " & r![Name]
            txtJoinDate.Text = Format(r![JoiningDate], cnstDtFrmtI)
            txtStatus.Text = r![WSTATUS]
        End If
        r.Close
    Set r = Nothing
    cboMonthName_Click
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtYear.SetFocus
End Sub

Private Sub cboMonthName_Click()
    Dim DayInMonth As Integer
    DayInMonth = fncTotalDay(cboMonthName.ListIndex + 1)
    
    Dim varNullDate
    
    If Len(cboMonthName) = 0 Then Exit Sub
    Set R1 = New ADODB.Recordset
    StrRecord = "SELECT Basic AS BasicPay FROM Salary_And_Wages WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "')" _
        & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & txtYear.Text & "'));"
    R1.Open StrRecord, MainConn, adOpenStatic
    
    txtRatePay.Text = "0.00"
    txtRateDay.Text = "0.00"
    If R1.EOF = False And R1.BOF = False Then
        txtRatePay.Text = Format(R1![BasicPay], "##,##0.00")
        txtRateDay.Text = Format(R1![BasicPay] / DayInMonth, "##0.00")
    End If
    R1.Close
  
    StrRecord = "SELECT * FROM Mat_Leave_Benifit WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode & "') AND (Month='" & cboMonthName.Text & "')" _
        & " AND (Year='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
    R1.Open StrRecord, MainConn, adOpenStatic
  
    If R1.EOF = False And R1.BOF = False Then
        txtPreFrom.Text = IIf(Format(R1![PreFrom], cnstDtFrmtI) = "Dec-30-1999", "", Format(R1![PreFrom], cnstDtFrmtI))
        txtPreTo.Text = IIf(Format(R1![PreTo], cnstDtFrmtI) = "Dec-30-1999", "", Format(R1![PreTo], cnstDtFrmtI))
        txtPreDay.Text = R1![PreDay]
        txtPreAmount.Text = Format(R1![PreAmount], "##,##0.00")
        txtPostFrom.Text = IIf(Format(R1![PostFrom], cnstDtFrmtI) = "Dec-30-1999", "", Format(R1![PostFrom], cnstDtFrmtI))
        txtPostTo.Text = IIf(Format(R1![PostTo], cnstDtFrmtI) = "Dec-30-1999", "", Format(R1![PostTo], cnstDtFrmtI))
        txtPostDay.Text = R1![PostDay]
        txtPostAmount.Text = Format(R1![PostAmount], "##,##0.00")
        txtOthers.Text = Format(R1![OTHERS], "##,##0.00")
        txtMemoNo.Text = R1![MemoNo]
        txtMemoDate.Text = Format(R1![MemoDate], cnstDtFrmtI)
        txtPayDate.Text = Format(R1![PayDate], cnstDtFrmtI)
        txtRemarks.Text = Format(R1![Remarks], cnstDtFrmtI)
        txtTotal.Text = Format(CCur(txtPreAmount.Text) + CCur(txtPostAmount.Text) + CCur(txtOthers.Text) - CCur(txtDeduc.Text), "##,##0.00")
    Else
        txtPreFrom.Text = ""
        txtPreTo.Text = ""
        txtPreDay.Text = ""
        txtPreAmount.Text = "0.00"
        txtPostFrom.Text = ""
        txtPostTo.Text = ""
        txtPostDay.Text = ""
        txtPostAmount.Text = "0.00"
        txtOthers.Text = "0.00"
        txtDeduc.Text = "0.00"
        txtTotal.Text = "0.00"
    End If
    R1.Close
    Set R1 = Nothing
End Sub

Private Sub cboMonthName_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then txtPreFrom.SetFocus
End Sub

Private Sub cboSubDept_Click()
    If Len(cboSubDept) = 0 Then Exit Sub
    If boJRMgt = True And boSRMgt = True Then
        Call empcode(cboEmpCode, cboDept.Text, cboSubDept.Text, "")
    ElseIf boJRMgt = True Then
        Call empcode(cboEmpCode, cboDept.Text, cboSubDept.Text, "J")
    Else
        If Mid(cboDept.Text, 1, 5) = "STAFF" Then
            Call empcode(cboEmpCode, cboDept.Text, cboSubDept.Text, "F")
        Else
            Call empcode(cboEmpCode, cboDept.Text, cboSubDept.Text, "W")
        End If
    End If
End Sub

Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cboEmpCode.SetFocus
End Sub

Private Sub Check1_Click()
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    
    If Len(cboMonthName) = 0 Then
        MsgBox "Select Month of Payment", vbInformation, cnstMsgInfo
        cboMonthName.SetFocus
    Exit Sub
    End If

    If Check1.Value = 1 Then
        Dim DayInMonth As Integer
        DayInMonth = fncTotalDay(Month(Date), Year(Date))
        
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500
        Set r = New Recordset
        
        StrRecord = "SELECT CurrRate, Wstatus FROM Employee_Information WHERE ComID=" & CompanyID & " and EmployeeCode = '" & cboEmpCode.Text & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            If r("Wstatus").Value = "W" Or r("Wstatus").Value = "F" Then
                txtRatePay.Text = FormatNumber(Round((r("Currrate").Value / 100) * 60, 0), 2)
                txtRateDay.Text = FormatNumber((CDbl(txtRatePay.Text) / DayInMonth), 2)
            Else
                txtRatePay.Text = FormatNumber(Round((r("Currrate").Value / 100) * 50, 0), 2)
                txtRateDay.Text = FormatNumber((CDbl(txtRatePay.Text) / DayInMonth), 2)
            End If
        End If
        r.Close
        Set r = Nothing
    Else
        Call cboMonthName_Click
    End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If
    
    If Len(cboMonthName) = 0 Then
        MsgBox "Select Month of Payment", vbInformation, cnstMsgInfo
        cboMonthName.SetFocus
    Exit Sub
    End If
    
    If MsgBox("Are you sure to Delete this record", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500

    MainConn.BeginTrans
        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Mat_Leave_Benifit WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "')" _
              & " AND (Month='" & cboMonthName.Text & "') AND (Year='" & txtYear.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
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

    txtEmpName.Text = ""
    txtJoinDate.Text = ""
    txtRatePay.Text = "0.00"
    txtRateDay.Text = "0.00"
    txtPreFrom.Text = ""
    txtPreTo.Text = ""
    txtPreDay.Text = ""
    txtPreAmount.Text = "0.00"
    txtPostFrom.Text = ""
    txtPostTo.Text = ""
    txtPostDay.Text = ""
    txtPostAmount.Text = "0.00"
    txtOthers.Text = "0.00"
    txtDeduc.Text = "0.00"
    txtPayDate.Text = ""
    txtMemoNo.Text = ""
    txtMemoDate.Text = ""
    
    cboEmpCode.SetFocus
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdSave_Click()
    Dim dblTotal As Double
    Dim V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One As Byte

    If Len(cboMonthName) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonthName.SetFocus
    Exit Sub
    End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If

    If CCur(txtTotal.Text) = 0 Then
        MsgBox "Net Amount must be grater than '0'", vbCritical, cnstMsgInfo
    Exit Sub
    End If

    If Len(txtPayDate) = 0 Then
        MsgBox "Enter Date of Payment", vbInformation, cnstMsgInfo
        txtPayDate.SetFocus
    Exit Sub
    End If
    If Len(txtMemoDate) = 0 Then
        MsgBox "Enter HRD Memo Date", vbInformation, cnstMsgInfo
        txtMemoDate.SetFocus
    Exit Sub
    End If

    If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    Set r = New ADODB.Recordset
        StrRecord = "SELECT MemoNo,PayDate FROM Mat_Leave_Benifit WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode & "') AND (ChkPay=1));"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            If r.RecordCount = 1 Then
                If MsgBox("This Employee already enjoy Maternity Leave Benefit." + vbCrLf + "HRD Memo No: " + r![MemoNo] + " Payment Date : " + CStr(Format(r![PayDate], cnstDtFrmtI)) + vbCrLf + "Do you want to add more record?", vbQuestion + vbYesNo, cnstMsgInfo) = vbNo Then Exit Sub
            ElseIf r.RecordCount = 2 Then
            End If
        End If
        r.Close

''      If Len(txtPreFrom) = 0 Then txtPreFrom.Text = "0"
''      If Len(txtPreTo) = 0 Then txtPreTo.Text = "0"
        If Len(txtPreDay) = 0 Then txtPreDay.Text = "0"
        If Len(txtPreAmount) = 0 Then txtPreAmount.Text = "0"

''      If Len(txtPostFrom) = 0 Then txtPostFrom.Text = "0"
''      If Len(txtPostTo) = 0 Then txtPostTo.Text = "0"
        If Len(txtPostDay) = 0 Then txtPostDay.Text = "0"
        If Len(txtPostAmount) = 0 Then txtPostAmount.Text = "0"

        dblTotal = CCur(txtTotal.Text) - cnstStamp
        NoteCountingMat dblTotal, V_FiveH, V_OneH, V_Fifty, V_Twenty, V_Ten, V_Five, V_Two, V_One

        On Error GoTo ErrorHandler
        Screen.MousePointer = vbHourglass
            Set MainComm = New ADODB.Command
            MainComm.ActiveConnection = MainConn
            MainComm.CommandTimeout = 500

            MainConn.BeginTrans
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Mat_Leave_Benifit VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonthName.Text & "','" & txtYear.Text & "'," & CSng(txtPreDay.Text) & "," _
                    & " " & CSng(txtPreAmount.Text) & "," & CSng(txtPostDay.Text) & "," & CSng(txtPostAmount.Text) & "," & CInt(txtTotal.Text) & ",'" & cboDept.Text & "','" & cboSubDept.Text & "'," _
                    & " " & V_OneT & "," & V_FiveH & "," & V_OneH & "," & V_Fifty & "," & V_Twenty & "," & V_Ten & "," & V_Five & "," & V_Two & "," & V_One & ",'" & Format(txtPayDate.Text, cnstDtFrmtQ) & "', 1," _
                    & " " & CSng(txtOthers.Text) & ",'" & txtMemoNo.Text & "','" & Format(txtMemoDate.Text, cnstDtFrmtQ) & "','" & txtRemarks.Text & "','" & Format(txtPreFrom.Text, cnstDtFrmtQ) & "'," _
                    & " '" & Format(txtPreTo.Text, cnstDtFrmtQ) & "','" & Format(txtPostFrom.Text, cnstDtFrmtQ) & "','" & Format(txtPostTo.Text, cnstDtFrmtQ) & "'," & CSng(txtDeduc.Text) & ");"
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

    txtEmpName.Text = ""
    txtJoinDate.Text = ""
    txtRatePay.Text = "0.00"
    txtRateDay.Text = "0.00"
    txtPreFrom.Text = ""
    txtPreTo.Text = ""
    txtPreDay.Text = ""
    txtPreAmount.Text = "0.00"
    txtPostFrom.Text = ""
    txtPostTo.Text = ""
    txtPostDay.Text = ""
    txtPostAmount.Text = "0.00"
    txtTotal.Text = "0.00"
    txtOthers.Text = "0.00"
    txtDeduc.Text = "0.00"
    txtRemarks.Text = ""

    cboEmpCode.SetFocus
    Screen.MousePointer = vbDefault
Set r = Nothing
End Sub

Private Sub cmdRecall_Click()
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If

    If MsgBox("Are you sure to Recall this Employee", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            MainComm.CommandText = "SET NOCOUNT ON UPDATE Mat_Leave_Benifit SET ChkPay=0 WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode.Text & "') AND (ChkPay=1));"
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

    txtEmpName.Text = ""
    txtJoinDate.Text = ""
    txtRatePay.Text = "0.00"
    txtRateDay.Text = "0.00"
    txtPreFrom.Text = ""
    txtPreTo.Text = ""
    txtPreDay.Text = ""
    txtPreAmount.Text = "0.00"
    txtPostFrom.Text = ""
    txtPostTo.Text = ""
    txtPostDay.Text = ""
    txtPostAmount.Text = "0.00"
    txtOthers.Text = "0.00"
    txtDeduc.Text = "0.00"
    txtMemoNo.Text = ""
    txtMemoDate.Text = ""
    txtPayDate.Text = ""
    txtRemarks.Text = ""
    
    cboEmpCode.SetFocus
    Screen.MousePointer = vbDefault
End Sub

Private Sub Command1_Click()
    Dim bytFiveH As Byte, bytOneH As Byte, bytFifty As Byte, bytTwenty As Byte
    Dim bytTen As Byte, bytFive As Byte, bytTwo As Byte, bytOne As Byte
    Dim curNetPay As Currency, strPayDate As String

    If Len(txtPayDate) = 0 Then
        MsgBox "Enter Date of Payment", vbInformation, cnstMsgInfo
        txtPayDate.SetFocus
    Exit Sub
    End If

    If MsgBox("Are you sure to Auto Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    
    strPayDate = Format(txtPayDate.Text, cnstDtFrmtQ)

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass

        Set r = New ADODB.Recordset
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            StrRecord = "SELECT EmployeeCode,TotalAmount FROM Mat_Leave_Benifit WHERE ((ComID=" & CompanyID & ") AND (PayDate='" & strPayDate & "'));"
            r.Open StrRecord, MainConn, adOpenStatic
            If r.EOF = False And r.BOF = False Then
                Do Until r.EOF
                    If r![TotalAmount] > 0 Then curNetPay = CInt(r![TotalAmount] - cnstStamp) Else curNetPay = 0
                    NoteCountingMat CDbl(curNetPay), bytFiveH, bytOneH, bytFifty, bytTwenty, bytTen, bytFive, bytTwo, bytOne

'                   MainComm.CommandText = "SET NOCOUNT ON UPDATE Mat_Leave_Benifit SET TotalAmount = " & curNetPay & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & r![EmployeeCode] & "')" _
'                     & " AND (PayDate='" & strPayDate & "'));"
    
                    MainComm.CommandText = "SET NOCOUNT ON UPDATE Mat_Leave_Benifit SET FiveH=" & bytFiveH & ",OneH=" & bytOneH & ",Fifty=" & bytFifty & ",Twenty=" & bytTwenty & "," _
                        & " Ten=" & bytTen & ",Five=" & bytFive & ",Two=" & bytTwo & ",One=" & bytOne & " WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & r![EmployeeCode] & "')" _
                        & " AND (PayDate='" & strPayDate & "'));"
                    MainComm.Execute
                r.MoveNext
                Loop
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
       
    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub

Private Sub Form_Load()
    Call prcMakeCenter(Me)
'   Me.Top = 1740
'   Me.Left = 2460
  
    Call DeptName(cboDept)
    Call prcMonthName(cboMonthName)
    cboMonthName.Text = UCase(Format(Date, "MMMM"))
    
    Call prcLoadDataIntoListview
    
    MDIfrmMain.lblCaption.Caption = "Maternity Leave Benefit Entry"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MDIfrmMain.lblCaption.Caption = ""
    Set frmMatLeaveBenifitEntry = Nothing
End Sub

Private Sub txtDeduc_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtDeduc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtPayDate.SetFocus
End Sub

Private Sub txtDeduc_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtDeduc_LostFocus()
    If Len(txtDeduc) = 0 Then txtDeduc = "0.00"
    On Error Resume Next
    txtTotal.Text = Format(CCur(txtPreAmount.Text) + CCur(txtPostAmount.Text) + CCur(txtOthers.Text) - CCur(txtDeduc.Text), "##,##0.00")
End Sub

Private Sub txtEmpName_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtJoinDate_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtMemoDate_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtMemoDate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtRemarks.SetFocus
End Sub

Private Sub txtMemoDate_KeyPress(KeyAscii As Integer)
    DateFunc KeyAscii
End Sub

Private Sub txtMemoDate_LostFocus()
    txtMemoDate.Text = FormatDate(txtMemoDate)
End Sub

Private Sub txtMemoNo_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtMemoNo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtMemoDate.SetFocus
End Sub

Private Sub txtMemoNo_KeyPress(KeyAscii As Integer)
    SingleCodeFunc KeyAscii
End Sub

Private Sub txtMemoNo_LostFocus()
    txtMemoNo.Text = Trim(UCase(txtMemoNo.Text))
End Sub

Private Sub txtOTHERS_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtOTHERS_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtDeduc.SetFocus
End Sub

Private Sub txtOTHERS_KeyPress(KeyAscii As Integer)
    Call CurrFunc(KeyAscii)
End Sub

Private Sub txtOTHERS_LostFocus()
On Error Resume Next
    If Len(txtOthers) = 0 Then txtOthers = "0.00"
    txtTotal.Text = Format(CCur(txtPreAmount.Text) + CCur(txtPostAmount.Text) + CCur(txtOthers.Text) - CCur(txtDeduc.Text), "##,##0.00")
End Sub

Private Sub txtPayDate_GotFocus()
    Call fncGotFocus(txtPayDate)
End Sub

Private Sub txtPayDate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtMemoNo.SetFocus
End Sub

Private Sub txtPayDate_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtPayDate_LostFocus()
    txtPayDate.Text = FormatDate(txtPayDate)
End Sub

Private Sub txtPostAmount_GotFocus()
    Call fncGotFocus(txtPostAmount)
End Sub

Private Sub txtPostDay_GotFocus()
    Call fncGotFocus(txtPostDay)
End Sub

Private Sub txtPostFrom_GotFocus()
    Call fncGotFocus(txtPostFrom)
End Sub

Private Sub txtPostFrom_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtPostTo.SetFocus
End Sub

Private Sub txtPostFrom_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtPostFrom_LostFocus()
On Error Resume Next
    txtPostDay.Text = "0.00"
    txtPostAmount.Text = "0.00"
    
    txtPostFrom.Text = FormatDate(txtPostFrom)
    'txtPostDay.Text = CInt(DateDiff("D", CDate(txtPostFrom.Text), CDate(txtPostTo.Text)) + 1)
End Sub

Private Sub txtPostTo_GotFocus()
    Call fncGotFocus(txtPostTo)
End Sub

Private Sub txtPostTo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtOthers.SetFocus
End Sub

Private Sub txtPostTo_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtPostTo_LostFocus()
On Error Resume Next
    txtPostDay.Text = "0.00"
    txtPostAmount.Text = "0.00"
        
    If Len(txtPostTo.Text) = 0 Then Exit Sub
    
    txtPostTo.Text = FormatDate(txtPostTo)
    txtPostDay.Text = CInt(DateDiff("D", CDate(txtPostFrom.Text), CDate(txtPostTo.Text)) + 1)
    
    txtPostAmount.Text = Format(CInt(CSng(txtRateDay.Text) * CSng(txtPostDay.Text)), "##0.00")
    txtTotal.Text = Format(CCur(txtPreAmount.Text) + CCur(txtPostAmount.Text) + CCur(txtOthers.Text) - CCur(txtDeduc.Text), "##0.00")
End Sub

Private Sub txtPreAmount_GotFocus()
    Call fncGotFocus(txtPreAmount)
End Sub

Private Sub txtPreDay_GotFocus()
    Call fncGotFocus(txtPreDay)
End Sub

Private Sub txtPreFrom_GotFocus()
    Call fncGotFocus(txtPreFrom)
End Sub

Private Sub txtPreFrom_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtPreTo.SetFocus
End Sub

Private Sub txtPreFrom_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtPreFrom_LostFocus()
On Error Resume Next
    txtPreDay.Text = "0.00"
    txtPreAmount.Text = "0.00"
    
    If Len(txtPreFrom.Text) = 0 Then Exit Sub
    txtPreFrom.Text = FormatDate(txtPreFrom)
'    txtPreDay.Text = CInt(DateDiff("D", CDate(txtPreFrom.Text), CDate(txtPreTo.Text)) + 1)
End Sub

Private Sub txtPreTo_GotFocus()
    Call fncGotFocus(txtPreTo)
End Sub

Private Sub txtPreTo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtPostFrom.SetFocus
End Sub

Private Sub txtPreTo_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtPreTo_LostFocus()
On Error Resume Next
    
    txtPreDay.Text = "0.00"
    txtPreAmount.Text = "0.00"
    
    If Len(txtPreTo.Text) = 0 Then Exit Sub
    
    txtPreTo.Text = FormatDate(txtPreTo)
    txtPreDay.Text = CInt(DateDiff("D", CDate(txtPreFrom.Text), CDate(txtPreTo.Text)) + 1)
    
    txtPreAmount.Text = Format(CInt(CSng(txtRateDay.Text) * CSng(txtPreDay.Text)), "##0.00")
    txtTotal.Text = Format(CCur(txtPreAmount.Text) + CCur(txtPostAmount.Text) + CCur(txtOthers.Text) - CCur(txtDeduc.Text), "##0.00")
End Sub

Private Sub txtRateDay_GotFocus()
    Call fncGotFocus(txtRateDay)
End Sub

Private Sub txtRatePay_GotFocus()
    Call fncGotFocus(txtRatePay)
End Sub

Private Sub txtRemarks_GotFocus()
    Call fncGotFocus(txtRemarks)
End Sub

Private Sub txtRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cmdSave.SetFocus
End Sub

Private Sub txtRemarks_KeyPress(KeyAscii As Integer)
    Call SingleCodeFunc(KeyAscii)
End Sub

Private Sub txtRemarks_LostFocus()
    txtRemarks.Text = Trim(UCase(txtRemarks.Text))
End Sub

Private Sub txtYear_GotFocus()
    Call fncGotFocus(txtYear)
End Sub

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cboMonthName.SetFocus
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub

Private Sub txtYear_LostFocus()
    If Len(txtYear) = 0 Then Exit Sub
    txtYear.Text = Trim(txtYear.Text)
    
''    If CInt(txtYear.Text) < 2001 Or CInt(txtYear.Text) > 2015 Then
''        MsgBox "Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''        txtYear.SetFocus
''    End If
End Sub

Private Sub prcLoadDataIntoListview()
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
    Dim rs As Recordset
    
    Mysql = "Select PayDate AS 'Payment Date', PreDay AS 'Pre-Natal Day', PreAmount AS 'Pre-Natal Amount', PostDay  AS 'Post-Natal Day', PostAmount AS 'Post-Natal Amount', TotalAmount As 'Total Amount', ChkPay From Mat_Leave_Benifit Order By PayDate"
    MainComm.CommandText = Mysql
    Set rs = MainComm.Execute
    
    Call LoadListViewFromRecordset(ListView1, rs)
    Call ListViewAdjustColumnWidth(ListView1, True)
    
    Set r = Nothing
    Set MainComm = Nothing
End Sub

Private Sub LoadListViewFromRecordset(LV As ListView, rs As ADODB.Recordset)
    Dim fld As ADODB.Field, alignment As Integer
    Dim recCount As Long, i As Long, fldName As String
    Dim li As ListItem
    
    ' Clear the contents of the ListView control.
    LV.ListItems.Clear
    LV.ColumnHeaders.Clear
    
    ' Create the ColumnHeader collection.
    For Each fld In rs.Fields
        ' Filter out undesired field types.
        Select Case fld.Type
            Case adBoolean, adCurrency, adDate, adDecimal, adDouble
                alignment = lvwColumnRight
            Case adInteger, adNumeric, adSingle, adSmallInt, adVarNumeric
                alignment = lvwColumnRight
            Case adBSTR, adChar, adVarChar, adVariant
                alignment = lvwColumnLeft
            Case Else
                alignment = -1      ' This means "Unsupported field type".
        End Select
        
        ' If field type is OK, create a column with the correct alignment.
        If alignment <> -1 Then
            ' The first column must be left-aligned.
            If LV.ColumnHeaders.Count = 0 Then alignment = lvwColumnLeft
            LV.ColumnHeaders.Add , , fld.Name, fld.DefinedSize * 200, alignment
        End If
    Next
    
    ' Exit if there are no fields that can be shown.
    If LV.ColumnHeaders.Count = 0 Then Exit Sub

    ' Add all the records in the recordset.
    rs.MoveFirst
    Do Until rs.EOF
        ' Add the main ListItem object.
        fldName = LV.ColumnHeaders(1).Text
        Set li = LV.ListItems.Add(, , rs.Fields(fldName) & "")
        ' Add all subsequent ListSubItem objects.
        For i = 1 To LV.ColumnHeaders.Count
            fldName = LV.ColumnHeaders(i)
            li.ListSubItems.Add , , rs.Fields(fldName) & ""
        Next
        rs.MoveNext
    Loop
End Sub

Sub ListViewAdjustColumnWidth(LV As ListView, Optional AccountForHeaders As Boolean)
    Dim row As Long, col As Long
    Dim width As Single, maxWidth As Single
    Dim saveFont As StdFont, saveScaleMode As Integer, cellText As String
    
    ' Exit if there aren't any items.
    If LV.ListItems.Count = 0 Then Exit Sub
    
    ' Save the font used by the parent form, and enforce ListView's
    ' font. (We need this in order to use the form's TextWidth
    ' method.)
    Set saveFont = LV.Parent.Font
    Set LV.Parent.Font = LV.Font
    ' Enforce ScaleMode = vbTwips for the parent.
    saveScaleMode = LV.Parent.ScaleMode
    LV.Parent.ScaleMode = vbTwips
    
    For col = 1 To LV.ColumnHeaders.Count
        maxWidth = 0
        If AccountForHeaders Then
            maxWidth = LV.Parent.TextWidth(LV.ColumnHeaders(col).Text) + 200
        End If
        For row = 1 To LV.ListItems.Count
            ' Retrieve the text string from ListItems or ListSubItems.
            If col = 1 Then
                cellText = LV.ListItems(row).Text
            Else
                cellText = LV.ListItems(row).ListSubItems(col - 1).Text
            End If
            ' Calculate its width, and account for margins.
            ' Note: doesn't account for multiple-line text fields.
            width = LV.Parent.TextWidth(cellText) + 200
            ' Update maxWidth if we've found a larger string.
            If width > maxWidth Then maxWidth = width
        Next
        ' Change the column's width.
        LV.ColumnHeaders(col).width = maxWidth
    Next
    ' Restore parent form's properties.
    Set LV.Parent.Font = saveFont
    LV.Parent.ScaleMode = saveScaleMode
End Sub



