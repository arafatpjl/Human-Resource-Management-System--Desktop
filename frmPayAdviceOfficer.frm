VERSION 5.00
Begin VB.Form frmPayAdviceOfficer 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8840
   ClientLeft      =   2639
   ClientTop       =   1820
   ClientWidth     =   7241
   ControlBox      =   0   'False
   Icon            =   "frmPayAdviceOfficer.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8840
   ScaleWidth      =   7241
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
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
      Left            =   2070
      TabIndex        =   71
      Top             =   990
      Width           =   3195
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
         Left            =   120
         TabIndex        =   74
         Top             =   240
         Value           =   -1  'True
         Width           =   735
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
         Left            =   2070
         TabIndex        =   73
         Top             =   240
         Width           =   1005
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
         Left            =   960
         TabIndex        =   72
         Top             =   240
         Width           =   1035
      End
   End
   Begin VB.TextBox txtRemarks 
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
      Left            =   2070
      MaxLength       =   50
      TabIndex        =   12
      Top             =   7470
      Width           =   4995
   End
   Begin VB.TextBox txtExtPer 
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
      Left            =   2070
      TabIndex        =   7
      Top             =   5520
      Width           =   1785
   End
   Begin VB.TextBox txtExtDay 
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
      Left            =   2070
      TabIndex        =   6
      Top             =   5130
      Width           =   1785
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
      Left            =   2070
      TabIndex        =   8
      Top             =   5910
      Width           =   1785
   End
   Begin VB.CommandButton cmdOT 
      BackColor       =   &H00C0C000&
      Caption         =   "&E"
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
      Left            =   7470
      TabIndex        =   62
      ToolTipText     =   "Click for Form Close"
      Top             =   1110
      Width           =   315
   End
   Begin VB.ComboBox cboLineNo 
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
      Left            =   2070
      Sorted          =   -1  'True
      TabIndex        =   11
      Text            =   "cboLineNo"
      Top             =   7080
      Width           =   1785
   End
   Begin VB.ComboBox cboTransD 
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
      Left            =   2070
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   6300
      Width           =   1785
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
      Left            =   2070
      TabIndex        =   10
      Top             =   6690
      Width           =   1785
   End
   Begin VB.TextBox txtAbsPer 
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
      Left            =   2070
      TabIndex        =   5
      Top             =   4740
      Width           =   1785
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
      Left            =   2070
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   27
      Top             =   3960
      Width           =   3195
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
      Left            =   2070
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   26
      Top             =   3570
      Width           =   3195
   End
   Begin VB.Frame Frame2 
      Caption         =   "Leave"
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
      Height          =   2865
      Left            =   4020
      TabIndex        =   40
      Top             =   4440
      Width           =   3045
      Begin VB.TextBox txtLVDay 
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
         Left            =   2010
         Locked          =   -1  'True
         TabIndex        =   19
         Top             =   2340
         Width           =   855
      End
      Begin VB.TextBox txtSLDay 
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
         Left            =   2010
         TabIndex        =   18
         Top             =   1905
         Width           =   855
      End
      Begin VB.TextBox txtSLPer 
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
         Left            =   150
         TabIndex        =   17
         Top             =   1905
         Width           =   1755
      End
      Begin VB.TextBox txtELDay 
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
         Left            =   2010
         TabIndex        =   16
         Top             =   1245
         Width           =   855
      End
      Begin VB.TextBox txtELPer 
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
         Left            =   150
         TabIndex        =   15
         Top             =   1245
         Width           =   1755
      End
      Begin VB.TextBox txtCLDay 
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
         Left            =   2010
         TabIndex        =   14
         Top             =   585
         Width           =   855
      End
      Begin VB.TextBox txtCLPer 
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
         Left            =   150
         TabIndex        =   13
         Top             =   585
         Width           =   1755
      End
      Begin VB.Label Label22 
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
         Left            =   1740
         TabIndex        =   59
         Top             =   2340
         Width           =   255
      End
      Begin VB.Label Label21 
         Caption         =   "Total Leave Days"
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
         Left            =   150
         TabIndex        =   58
         Top             =   2340
         Width           =   1545
      End
      Begin VB.Label Label20 
         Caption         =   "Day"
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
         Left            =   2010
         TabIndex        =   57
         Top             =   1650
         Width           =   435
      End
      Begin VB.Label Label19 
         Caption         =   "SL Period :"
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
         Left            =   150
         TabIndex        =   56
         Top             =   1650
         Width           =   915
      End
      Begin VB.Label Label15 
         Caption         =   "Day"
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
         Left            =   2010
         TabIndex        =   55
         Top             =   990
         Width           =   435
      End
      Begin VB.Label Label14 
         Caption         =   "EL Period :"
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
         Left            =   150
         TabIndex        =   54
         Top             =   990
         Width           =   915
      End
      Begin VB.Label Label12 
         Caption         =   "Day"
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
         Left            =   2010
         TabIndex        =   53
         Top             =   330
         Width           =   405
      End
      Begin VB.Label Label10 
         Caption         =   "CL Period :"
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
         Left            =   150
         TabIndex        =   52
         Top             =   330
         Width           =   915
      End
   End
   Begin VB.Frame Frame4 
      Height          =   2505
      Left            =   5520
      TabIndex        =   41
      Top             =   1680
      Width           =   1545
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
         Left            =   210
         TabIndex        =   24
         Top             =   1980
         Width           =   1125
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
         Left            =   210
         TabIndex        =   23
         Top             =   1560
         Width           =   1125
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
         Left            =   210
         TabIndex        =   22
         ToolTipText     =   "Delete Record"
         Top             =   1080
         Width           =   1125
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
         Left            =   210
         TabIndex        =   21
         ToolTipText     =   "Click for Form Close"
         Top             =   660
         Width           =   1125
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
         Left            =   210
         TabIndex        =   20
         ToolTipText     =   "Click for Save Record"
         Top             =   240
         Width           =   1125
      End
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
      Left            =   2070
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2400
      Width           =   3195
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
      Left            =   2070
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2010
      Width           =   3195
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
      ItemData        =   "frmPayAdviceOfficer.frx":0442
      Left            =   2070
      List            =   "frmPayAdviceOfficer.frx":0444
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1620
      Width           =   3195
   End
   Begin VB.TextBox txtAbsDay 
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
      Left            =   2070
      TabIndex        =   4
      Top             =   4350
      Width           =   1785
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
      Left            =   2070
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2790
      Width           =   3195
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
      Left            =   2070
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   25
      Top             =   3180
      Width           =   3195
   End
   Begin VB.Label Label34 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Pay Advice"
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
      Left            =   270
      TabIndex        =   77
      Top             =   240
      Width           =   1650
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   975
      Index           =   2
      Left            =   0
      TabIndex        =   76
      Top             =   7920
      Width           =   8895
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      Height          =   855
      Index           =   1
      Left            =   0
      TabIndex        =   75
      Top             =   0
      Width           =   9135
   End
   Begin VB.Label Label33 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   150
      TabIndex        =   70
      Top             =   7470
      Width           =   855
   End
   Begin VB.Label Label32 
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
      Left            =   1830
      TabIndex        =   69
      Top             =   7470
      Width           =   255
   End
   Begin VB.Label Label31 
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
      Left            =   150
      TabIndex        =   68
      Top             =   5520
      Width           =   1605
   End
   Begin VB.Label Label30 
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
      Left            =   1830
      TabIndex        =   67
      Top             =   5520
      Width           =   255
   End
   Begin VB.Label Label28 
      Caption         =   "Extra Work Days"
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
      Left            =   150
      TabIndex        =   66
      Top             =   5130
      Width           =   1545
   End
   Begin VB.Label Label27 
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
      Left            =   1830
      TabIndex        =   65
      Top             =   5130
      Width           =   255
   End
   Begin VB.Label Label18 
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
      Left            =   150
      TabIndex        =   64
      Top             =   5910
      Width           =   1605
   End
   Begin VB.Label Label16 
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
      Left            =   1830
      TabIndex        =   63
      Top             =   5910
      Width           =   255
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1830
      TabIndex        =   61
      Top             =   7080
      Width           =   255
   End
   Begin VB.Label Label24 
      Caption         =   "Section/Line No."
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
      Left            =   150
      TabIndex        =   60
      Top             =   7080
      Width           =   1455
   End
   Begin VB.Label Label8 
      Caption         =   "Transport Deduct."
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
      Left            =   150
      TabIndex        =   51
      Top             =   6300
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
      Left            =   1830
      TabIndex        =   50
      Top             =   6300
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
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   1830
      TabIndex        =   49
      Top             =   6690
      Width           =   255
   End
   Begin VB.Label Label5 
      Caption         =   "Total Attend. Days"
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
      Left            =   150
      TabIndex        =   48
      Top             =   6690
      Width           =   1635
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
      Left            =   1830
      TabIndex        =   47
      Top             =   4740
      Width           =   255
   End
   Begin VB.Label Label3 
      Caption         =   "Absent Period"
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
      Left            =   150
      TabIndex        =   46
      Top             =   4740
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
      Index           =   4
      Left            =   1830
      TabIndex        =   45
      Top             =   3960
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
      Left            =   150
      TabIndex        =   44
      Top             =   3960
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
      Left            =   1830
      TabIndex        =   43
      Top             =   3570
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
      Left            =   150
      TabIndex        =   42
      Top             =   3570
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1830
      TabIndex        =   39
      Top             =   2400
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   150
      TabIndex        =   38
      Top             =   2400
      Width           =   1455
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
      Left            =   150
      TabIndex        =   37
      Top             =   2010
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
      Index           =   2
      Left            =   1830
      TabIndex        =   36
      Top             =   2010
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
      Index           =   0
      Left            =   1830
      TabIndex        =   35
      Top             =   1620
      Width           =   255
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
      Left            =   150
      TabIndex        =   34
      Top             =   1620
      Width           =   1245
   End
   Begin VB.Label Label26 
      Caption         =   "Pure Absent Days"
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
      Left            =   150
      TabIndex        =   33
      Top             =   4350
      Width           =   1575
   End
   Begin VB.Label Label25 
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
      Left            =   1830
      TabIndex        =   32
      Top             =   4350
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
      Left            =   150
      TabIndex        =   31
      Top             =   3180
      Width           =   525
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
      Left            =   1830
      TabIndex        =   30
      Top             =   3180
      Width           =   255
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
      Left            =   1830
      TabIndex        =   29
      Top             =   2790
      Width           =   255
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
      Left            =   150
      TabIndex        =   28
      Top             =   2790
      Width           =   1335
   End
End
Attribute VB_Name = "frmPayAdviceOfficer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboEmpCode_Click()
If Len(cboEmpCode) = 0 Then Exit Sub

Dim strMonth As String, strYear As String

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

txtAbsDay.Text = "0"
txtAbsPer.Text = ""
txtExtDay.Text = "0"
txtExtPer.Text = ""
txtTiffDay.Text = "0"
cboTransD.ListIndex = 0
cboLineNo.Text = cboSubDept.Text
txtPayDay.Text = "0"
txtCLPer.Text = ""
txtCLDay.Text = "0"
txtELPer.Text = ""
txtELDay.Text = "0"
txtSLPer.Text = ""
txtSLDay.Text = "0"
txtLVDay.Text = "0"
txtRemarks.Text = ""
cmdSave.Caption = "&Save"
cmdDelete.Enabled = False

'StrRecord = "SELECT * FROM Pay_Advice_Officer WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
          & " AND (Month='" & cboMonth.Text & "') AND (Year='" & PeriodYear & "') AND (Dept='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
StrRecord = "SELECT * FROM Pay_Advice_Officer WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
          & " AND (Month='" & cboMonth.Text & "') AND (Year='" & PeriodYear & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtAbsDay.Text = r![AbsDay]
  txtAbsPer.Text = r![AbsPeriod]
  txtExtDay.Text = r![ExtDay]
  txtExtPer.Text = IIf(IsNull(r![ExtPeriod]), "", r![ExtPeriod])
  txtTiffDay.Text = r![TiffinDay]
  If r![TransD] = 1 Then cboTransD.ListIndex = 1 Else cboTransD.ListIndex = 0
  txtPayDay.Text = r![AttDay]
  cboLineNo.Text = r![Section]
  txtCLPer.Text = r![CLPeriod]
  txtCLDay.Text = r![CLDay]
  txtELPer.Text = r![ELPeriod]
  txtELDay.Text = r![ELDay]
  txtSLPer.Text = r![SLPeriod]
  txtSLDay.Text = r![MLDay]
  txtLVDay.Text = r![CLDay] + r![ELDay] + r![MLDay]
  txtRemarks.Text = r![Remarks]
  cmdSave.Caption = "&Update"
  cmdDelete.Enabled = True
End If
r.Close

If cmdSave.Caption = "&Save" Then
  strMonth = FindPrevMonth(cboMonth.Text)
  strYear = PeriodYear
  If Left(cboMonth, 3) = "JAN" Then strYear = CStr(CInt(strYear) - 1)

  StrRecord = "SELECT TransportD FROM Salary_And_Wages WHERE ((Month='" & strMonth & "') AND (Year='" & strYear & "')" _
            & " AND (EmployeeCode='" & cboEmpCode.Text & "') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "') AND (ComID=" & CompanyID & "));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    If r![TransportD] > 0 Then cboTransD.ListIndex = 1
  End If
  r.Close
End If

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
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboLineNo_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboMonth_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_Click()
'  cboEmpCode.Clear
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub cboSubDept_LostFocus()
  On Error GoTo Err
  If Len(cboSubDept) = 0 Then Exit Sub
  cboEmpCode.Clear
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  If optStaff.Value = True Then
    If Mid(cboDept.Text, 1, 5) = "STAFF" Then
        StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
            & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = 'F'));"
    End If
  ElseIf optJrMgt.Value = True Then
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = 'J'));"
  ElseIf optSrMgt.Value = True Then
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave = 0) AND (MLeft = 0) AND (WStatus = 'S'));"
  End If
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
      cboEmpCode.AddItem r![EmployeeCode]
      r.MoveNext
    Loop
  End If
  r.Close

Err:
If Err.Number <> 0 Then
    MsgBox "Select Depatment Name", vbCritical, App.Title
'  MsgBox Err.Description, vbCritical, cnstMsgErDB
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If
 Screen.MousePointer = vbDefault
  Set r = Nothing
End Sub
Private Sub cboTransD_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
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
  MsgBox "Select Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode & "')" _
          & " AND (EntryStatus='A')AND (Month='" & cboMonth.Text & "') AND (Year='" & PeriodYear & "') AND (EntryStatus='A') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "Pay Advice already Adjusted with Salary", vbInformation, cnstMsgInfo
  Exit Sub
End If
r.Close

If MsgBox("Are you sure to Delete", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans
DeleteRow = 1

If cboTransD.Text = "NILL" Then bytTransD = 0 Else bytTransD = 1

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Pay_Advice_Officer_DelEdit(ComID,EmpCode,[Month],[Year],AttDay,TiffinDay,ExtDay,AbsDay,TransD,CLDay,MLDay,ELDay,Dept,SubDept," _
        & " Section,AbsPeriod,ExtPeriod,CLPeriod,ELPeriod,SLPeriod,Remarks,DeleteRow,UserID,IDNo,EntryDate,EntryTime)VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonth.Text & "','" & PeriodYear & "'," _
        & " " & CSng(txtPayDay.Text) & "," & CSng(txtTiffDay.Text) & "," & CSng(txtExtDay.Text) & "," & CSng(txtAbsDay.Text) & ", " & bytTransD & " ," & CSng(txtCLDay.Text) & "," _
        & " " & CSng(txtSLDay.Text) & "," & CSng(txtELDay.Text) & ",'" & cboDept.Text & "','" & cboSubDept.Text & "','" & cboLineNo.Text & "','" & txtAbsPer.Text & "'," _
        & " '" & txtExtPer.Text & "','" & txtCLPer.Text & "','" & txtELPer.Text & "','" & txtSLPer.Text & "','" & txtRemarks.Text & "'," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"

MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Pay_Advice_Officer WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
      & " AND (Month='" & cboMonth.Text & "') AND (Year='" & PeriodYear & "'));"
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

MsgBox "Successfully Deleted", vbInformation, cnstMsgInfo

txtName.Text = ""
txtdesig.Text = ""
txtJoinDate.Text = ""
txtAbsDay.Text = "0"
txtAbsPer.Text = ""
txtExtDay.Text = "0"
txtExtPer.Text = ""
txtTiffDay.Text = "0"
cboTransD.ListIndex = 0
cboLineNo.ListIndex = -1
txtPayDay.Text = "0"
txtCLPer.Text = ""
txtCLDay.Text = "0"
txtELPer.Text = ""
txtELDay.Text = "0"
txtSLPer.Text = ""
txtSLDay.Text = "0"
txtLVDay.Text = "0"
txtRemarks.Text = ""
cboEmpCode.SetFocus
cmdSave.Caption = "&Save"
cmdDelete.Enabled = False
Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdOT_Click()
  If boRptBuyer = True Then Exit Sub
  Unload Me
  frmPayAdvOfficerOT.Show 1
End Sub
Private Sub cmdPreview_Click()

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

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Pay_Advice(EmpCode,EmpName,JoinDate,Desig,[Month],[Year],AttDay,AbsDay,TransD,CLDay,MLDay,ELDay,Dept,SubDept,[Section],AbsPeriod,ExtPeriod,CLPeriod,ELPeriod,SLPeriod,Remarks)" _
      & " SELECT Pay_Advice_Officer.EmpCode,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Designation,Pay_Advice_Officer.Month,Pay_Advice_Officer.Year,Pay_Advice_Officer.AttDay," _
      & " Pay_Advice_Officer.AbsDay,Pay_Advice_Officer.TransD,Pay_Advice_Officer.CLDay,Pay_Advice_Officer.MLDay,Pay_Advice_Officer.ELDay,Pay_Advice_Officer.Dept,Pay_Advice_Officer.SubDept,Pay_Advice_Officer.Section," _
      & " Pay_Advice_Officer.AbsPeriod,Pay_Advice_Officer.ExtPeriod,Pay_Advice_Officer.CLPeriod,Pay_Advice_Officer.ELPeriod,Pay_Advice_Officer.SLPeriod,Pay_Advice_Officer.Remarks FROM Pay_Advice_Officer" _
      & " INNER JOIN Employee_Information ON (Pay_Advice_Officer.ComID = Employee_Information.ComID) AND (Pay_Advice_Officer.EmpCode = Employee_Information.EmployeeCode) WHERE (((Pay_Advice_Officer.Month)='" & cboMonth.Text & "')" _
      & " AND ((Pay_Advice_Officer.Year)='" & PeriodYear & "') AND ((Pay_Advice_Officer.Dept)='" & cboDept.Text & "') AND ((Pay_Advice_Officer.ComID)=" & CompanyID & "));"
MainComm.Execute

StrRecord = "SELECT Dept FROM Temp_Pay_Advice GROUP BY Dept;"
r.Open StrRecord, MainConn, adOpenStatic
If r.RecordCount = 0 Then
  MsgBox "Record not found", vbCritical, cnstMsgInfo
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Exit Sub
End If
r.Close

If Len(cboSubDept) > 0 Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Pay_Advice WHERE SubDept<>'" & cboSubDept.Text & "';"
  MainComm.Execute
End If
If Len(cboLineNo) > 0 Then
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Pay_Advice WHERE Section<>'" & cboLineNo.Text & "';"
  MainComm.Execute
End If

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Pay_Advice SET TransD='YES' WHERE TransD='1';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Pay_Advice SET TransD='NILL' WHERE TransD='0';"
MainComm.Execute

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

CrystalReport1.ReportFileName = ReportPath + "pay advice.rpt"
CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdSave_Click()
Dim bytTransD As Byte

        If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
                    MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
                Exit Sub
        End If
If Len(cboMonth) = 0 Then
  MsgBox "Select Month", vbInformation, cnstMsgInfo
  cboMonth.SetFocus
  Exit Sub
End If
If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If
If CSng(txtPayDay.Text) <= 0 Then
  MsgBox "Invalid Payable Day", vbCritical, cnstMsgInfo
  txtPayDay.SetFocus
  Exit Sub
End If
If Len(cboLineNo) = 0 Then
  MsgBox "Enter Section/Line No.", vbInformation, cnstMsgInfo
  cboLineNo.SetFocus
  Exit Sub
End If

Set r = New ADODB.Recordset
If cmdSave.Caption = "&Save" Then
  StrRecord = "SELECT EmpCode FROM Pay_Advice_Officer WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "')" _
            & " AND (Month='" & cboMonth.Text & "') AND (Year='" & PeriodYear & "') AND (Dept='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    MsgBox "Pay Advice already Updated", vbInformation, cnstMsgInfo
    cboEmpCode.SetFocus
    Exit Sub
  End If
  r.Close
  If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

Else
  StrRecord = "SELECT EmployeeCode FROM Salary_And_Wages WHERE ((ComID=" & CompanyID & ") AND (EmployeeCode='" & cboEmpCode & "')" _
            & " AND (Month='" & cboMonth.Text & "') AND (Year='" & PeriodYear & "') AND (EntryStatus='A') AND (DeptName='" & cboDept.Text & "') AND (SubDeptName='" & cboSubDept.Text & "'));"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    MsgBox "Pay Advice already Adjusted with Salary", vbInformation, cnstMsgInfo
    Exit Sub
  End If
  r.Close
  If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
End If

If cboTransD.Text = "NILL" Then bytTransD = 0 Else bytTransD = 1

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

If cmdSave.Caption = "&Save" Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Pay_Advice_Officer(ComID,EmpCode,[Month],[Year],AttDay,TiffinDay,ExtDay,AbsDay,TransD,CLDay,MLDay,ELDay,Dept,SubDept," _
        & " Section,AbsPeriod,ExtPeriod,CLPeriod,ELPeriod,SLPeriod,Remarks,DeleteRow,UserID,IDNo,EntryDate,EntryTime)VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonth.Text & "','" & PeriodYear & "'," _
        & " " & CSng(txtPayDay.Text) & "," & CSng(txtTiffDay.Text) & "," & CSng(txtExtDay.Text) & "," & CSng(txtAbsDay.Text) & "," & bytTransD & "," & CSng(txtCLDay.Text) & "," _
        & " " & CSng(txtSLDay.Text) & "," & CSng(txtELDay.Text) & ",'" & cboDept.Text & "','" & cboSubDept.Text & "','" & cboLineNo.Text & "','" & txtAbsPer.Text & "'," _
        & " '" & txtExtPer.Text & "','" & txtCLPer.Text & "','" & txtELPer.Text & "','" & txtSLPer.Text & "','" & txtRemarks.Text & "',0," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
MainComm.Execute
Else
DeleteRow = 2

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Pay_Advice_Officer_DelEdit(ComID,EmpCode,[Month],[Year],AttDay,TiffinDay,ExtDay,AbsDay,TransD,CLDay,MLDay,ELDay,Dept,SubDept," _
        & " Section,AbsPeriod,ExtPeriod,CLPeriod,ELPeriod,SLPeriod,Remarks,DeleteRow,UserID,IDNo,EntryDate,EntryTime)VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & cboMonth.Text & "','" & PeriodYear & "'," _
        & " " & CSng(txtPayDay.Text) & "," & CSng(txtTiffDay.Text) & "," & CSng(txtExtDay.Text) & "," & CSng(txtAbsDay.Text) & "," & bytTransD & "," & CSng(txtCLDay.Text) & "," _
        & " " & CSng(txtSLDay.Text) & "," & CSng(txtELDay.Text) & ",'" & cboDept.Text & "','" & cboSubDept.Text & "','" & cboLineNo.Text & "','" & txtAbsPer.Text & "'," _
        & " '" & txtExtPer.Text & "','" & txtCLPer.Text & "','" & txtELPer.Text & "','" & txtSLPer.Text & "','" & txtRemarks.Text & "'," & DeleteRow & "," & bytUserID & "," & getComVolID & ",'" & Date & "',GETDATE());"
MainComm.Execute

  MainComm.CommandText = "SET NOCOUNT ON UPDATE Pay_Advice_Officer SET AttDay=" & CSng(txtPayDay.Text) & ",AbsDay=" & CSng(txtAbsDay.Text) & ",ExtDay=" & CSng(txtExtDay.Text) & "," _
        & " TiffinDay=" & CSng(txtTiffDay.Text) & ",TransD=" & bytTransD & ",CLDay=" & CSng(txtCLDay.Text) & ",MLDay=" & CSng(txtSLDay.Text) & ",ELDay=" & CSng(txtELDay.Text) & "," _
        & " Section='" & cboLineNo.Text & "',AbsPeriod='" & txtAbsPer.Text & "',ExtPeriod='" & txtExtPer.Text & "',CLPeriod='" & txtCLPer.Text & "',ELPeriod='" & txtELPer.Text & "'," _
        & " SLPeriod='" & txtSLPer.Text & "',Remarks='" & txtRemarks.Text & "',DeleteRow=" & DeleteRow & ",UserID=" & bytUserID & ",IDNo=" & getComVolID & ",EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ((ComID=" & CompanyID & ") AND (EmpCode='" & cboEmpCode & "') AND (Month='" & cboMonth.Text & "')" _
        & " AND (Year='" & PeriodYear & "') AND (Dept='" & cboDept.Text & "') AND (SubDept='" & cboSubDept.Text & "'));"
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
       
txtName.Text = ""
txtdesig.Text = ""
txtJoinDate.Text = ""
txtAbsDay.Text = "0"
txtAbsPer.Text = ""
txtExtDay.Text = "0"
txtExtPer.Text = ""
txtTiffDay.Text = "0"
cboTransD.ListIndex = 0
txtPayDay.Text = "0"
txtCLPer.Text = ""
txtCLDay.Text = "0"
txtELPer.Text = ""
txtELDay.Text = "0"
txtSLPer.Text = ""
txtSLDay.Text = "0"
txtLVDay.Text = "0"
txtRemarks.Text = ""
cboEmpCode.SetFocus
If cmdSave.Caption = "&Update" Then
  cmdSave.Caption = "&Save"
  cmdDelete.Enabled = False
End If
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

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Pay_Advice([Year],[Month],Dept,SubDept,TiffinDay,AttDay,AbsDay,ExtDay,ELDay,CLDay,MLDay)" _
      & " SELECT [Year],[Month],Dept,SubDept,Count(EmpCode) AS TotalEmp,Sum(AttDay) AS TAttDay,Sum(AbsDay) AS TAbsDay," _
      & " Sum(TransD) AS TTransD,Sum(ELDay) AS TELDay,Sum(CLDay) AS TCLDay,Sum(MLDay) AS TMLDay From Pay_Advice_Officer" _
      & " Where ComID=" & CompanyID & " GROUP BY [Year],[Month],Dept,SubDept HAVING (([Year]='" & PeriodYear & "')" _
      & " AND ([Month]='" & cboMonth.Text & "') AND (Dept='" & cboDept.Text & "'));"
MainComm.Execute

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

CrystalReport1.ReportFileName = ReportPath + "pay adv summary.rpt"
CrystalReport1.PrintReport

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub Form_Load()
  Top = (MDIfrmMain.Height - Height) / 2 + 600
  Left = (MDIfrmMain.width - width) / 2
  
  MDIfrmMain.lblCaption.Caption = "Monthly Pay Advice for Staff && Officers"
  
      Set r = New ADODB.Recordset
    StrRecord = "SELECT DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![DelStatus] = 1 Then
    cmdDelete.Enabled = True
    Else
    cmdDelete.Enabled = False
    End If
   r.Close
  prcMonthName cboMonth
  DeptName cboDept
  
  
  
'  Set r = New ADODB.Recordset
'  StrRecord = "SELECT SubDeptName FROM Sub_Dept_Name WHERE ComID=" & CompanyID & " GROUP BY SubDeptName;"
'  r.Open StrRecord, MainConn, adOpenStatic
'  If r.EOF = False And r.BOF = False Then
'    Do Until r.EOF
'      cboLineNo.AddItem r![SubDeptName]
'      r.MoveNext
'    Loop
'  End If
'  r.Close
'  Set r = Nothing
  cboTransD.AddItem "NILL"
  cboTransD.AddItem "YES"
  cboTransD.ListIndex = 0
  ' prcConReport CrystalReport1
'  If boSRMgt = False And CompanyID = 1 Then
'    optJrMgt.Enabled = False
'    optSrMgt.Enabled = False
'    optJrMgt.Value = False
'  ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'        optJrMgt.Value = False
'    ElseIf boSRMgt = False And CompanyID = 3 Then
'    optJrMgt.Enabled = False
'    optSrMgt.Enabled = False
'    optJrMgt.Value = False
'  End If
    Set r = New ADODB.Recordset
    StrRecord = "SELECT JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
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
End Sub
Private Sub Form_Unload(Cancel As Integer)
  MDIfrmMain.lblCaption.Caption = ""
  Set frmPayAdviceOfficer = Nothing
End Sub

Private Sub txtAbsDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtAbsDay_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtAbsDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtAbsDay_LostFocus()
  If Len(txtAbsDay) = 0 Then txtAbsDay.Text = "0"
End Sub
Private Sub txtAbsPer_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtAbsPer_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtAbsPer_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtAbsPer_LostFocus()
  txtAbsPer.Text = Trim(UCase(txtAbsPer.Text))
End Sub
Private Sub txtCLDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtCLDay_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtCLDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtCLDay_LostFocus()
  If Len(txtCLDay) = 0 Then txtCLDay.Text = "0"
  On Error Resume Next
  txtLVDay.Text = CSng(txtCLDay.Text) + CSng(txtELDay.Text) + CSng(txtSLDay.Text)
End Sub
Private Sub txtCLPer_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtCLPer_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtCLPer_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtCLPer_LostFocus()
  txtCLPer.Text = Trim(UCase(txtCLPer.Text))
End Sub
Private Sub txtDesig_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtELDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtELDay_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtELDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtELDay_LostFocus()
  If Len(txtELDay) = 0 Then txtELDay.Text = "0"
  On Error Resume Next
  txtLVDay.Text = CSng(txtCLDay.Text) + CSng(txtELDay.Text) + CSng(txtSLDay.Text)
End Sub
Private Sub txtELPer_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtELPer_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtELPer_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtELPer_LostFocus()
  txtELPer.Text = Trim(UCase(txtELPer.Text))
End Sub
Private Sub txtExtDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtExtDay_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtExtDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtExtDay_LostFocus()
  If Len(txtExtDay) = 0 Then txtExtDay.Text = "0"
End Sub
Private Sub txtExtPer_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtExtPer_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtExtPer_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtExtPer_LostFocus()
  txtExtPer.Text = Trim(UCase(txtExtPer.Text))
End Sub
Private Sub txtJoinDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtLVDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtLVDay_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtName_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtPayDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtPayDay_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtPayDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtPayDay_LostFocus()
  If Len(txtPayDay) = 0 Then txtPayDay.Text = "0"
End Sub
Private Sub txtRemarks_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtRemarks_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtRemarks_LostFocus()
  txtRemarks.Text = Trim(UCase(txtRemarks.Text))
End Sub
Private Sub txtSLDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtSLDay_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtSLDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtSLDay_LostFocus()
  If Len(txtSLDay) = 0 Then txtSLDay.Text = "0"
  On Error Resume Next
  txtLVDay.Text = CSng(txtCLDay.Text) + CSng(txtELDay.Text) + CSng(txtSLDay.Text)
End Sub
Private Sub txtSLPer_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtSLPer_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtSLPer_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtSLPer_LostFocus()
  txtSLPer.Text = Trim(UCase(txtSLPer.Text))
End Sub
Private Sub txtTiffDay_GotFocus()
  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTiffDay_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
Private Sub txtTiffDay_KeyPress(KeyAscii As Integer)
  CurrFunc KeyAscii
End Sub
Private Sub txtTiffDay_LostFocus()
  If Len(txtTiffDay) = 0 Then txtTiffDay.Text = "0"
End Sub
