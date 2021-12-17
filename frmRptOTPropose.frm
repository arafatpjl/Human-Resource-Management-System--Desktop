VERSION 5.00
Begin VB.Form frmRptOTPropose 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8490
   ClientLeft      =   3210
   ClientTop       =   2370
   ClientWidth     =   7200
   ControlBox      =   0   'False
   Icon            =   "frmRptOTPropose.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   7200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame5 
      Caption         =   "OT Info"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   2175
      Left            =   5400
      TabIndex        =   43
      Top             =   980
      Width           =   1695
      Begin VB.TextBox txtFrTime 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   480
         TabIndex        =   46
         ToolTipText     =   "Type Employee Code"
         Top             =   720
         Width           =   1000
      End
      Begin VB.TextBox txtToTime 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   480
         TabIndex        =   44
         ToolTipText     =   "Type Employee Code"
         Top             =   1560
         Width           =   1000
      End
      Begin VB.Label Label17 
         Caption         =   "From Time :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   47
         Top             =   345
         Width           =   1095
      End
      Begin VB.Label Label16 
         Caption         =   "To Time :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   45
         Top             =   1200
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   4200
      TabIndex        =   42
      Top             =   7800
      Width           =   1215
   End
   Begin VB.Frame Frame4 
      Caption         =   "Author's Info"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   1215
      Left            =   240
      TabIndex        =   35
      Top             =   3240
      Width           =   6855
      Begin VB.TextBox txtDeptHead 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3360
         TabIndex        =   41
         ToolTipText     =   "Type Employee Code"
         Top             =   255
         Width           =   3315
      End
      Begin VB.ComboBox CboDeptCode 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2000
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   39
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtSecHead 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3360
         TabIndex        =   38
         ToolTipText     =   "Type Employee Code"
         Top             =   720
         Width           =   3315
      End
      Begin VB.ComboBox CboSecHead 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2000
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   36
         Top             =   700
         Width           =   1215
      End
      Begin VB.Label Label15 
         Caption         =   "Head of Department :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   70
         TabIndex        =   40
         Top             =   255
         Width           =   1815
      End
      Begin VB.Label Label14 
         Caption         =   "Head of Section          :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   70
         TabIndex        =   37
         Top             =   720
         Width           =   1815
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Comments"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004080&
      Height          =   2085
      Left            =   240
      TabIndex        =   28
      Top             =   5400
      Width           =   6855
      Begin VB.TextBox txtRemarks 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   1440
         MultiLine       =   -1  'True
         TabIndex        =   33
         ToolTipText     =   "Type Employee Code"
         Top             =   1440
         Width           =   5295
      End
      Begin VB.TextBox txtMerchandiser 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   1440
         MultiLine       =   -1  'True
         TabIndex        =   31
         ToolTipText     =   "Type Employee Code"
         Top             =   815
         Width           =   5295
      End
      Begin VB.TextBox txtReason 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   1440
         MultiLine       =   -1  'True
         TabIndex        =   29
         ToolTipText     =   "Type Employee Code"
         Top             =   200
         Width           =   5295
      End
      Begin VB.Label Label13 
         Caption         =   "Remarks          :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   34
         Top             =   1560
         Width           =   1335
      End
      Begin VB.Label Label12 
         Caption         =   "Comments of Merchandiser :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   120
         TabIndex        =   32
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label Label11 
         Caption         =   "Reason for OT :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Required Manpower"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808000&
      Height          =   735
      Left            =   240
      TabIndex        =   21
      Top             =   4560
      Width           =   6855
      Begin VB.TextBox TxtJr 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5640
         TabIndex        =   26
         Text            =   "0"
         ToolTipText     =   "Type Employee Code"
         Top             =   270
         Width           =   900
      End
      Begin VB.TextBox TxtStaff 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2955
         TabIndex        =   24
         Text            =   "0"
         ToolTipText     =   "Type Employee Code"
         Top             =   270
         Width           =   900
      End
      Begin VB.TextBox TxtWorker 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   930
         TabIndex        =   22
         Text            =   "0"
         ToolTipText     =   "Type Employee Code"
         Top             =   270
         Width           =   900
      End
      Begin VB.Label Label10 
         Caption         =   "Management :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4200
         TabIndex        =   27
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Staff :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2280
         TabIndex        =   25
         Top             =   300
         Width           =   615
      End
      Begin VB.Label Label8 
         Caption         =   "Worker :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   300
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Height          =   2175
      Left            =   240
      TabIndex        =   5
      Top             =   980
      Width           =   5055
      Begin VB.ComboBox CboPFNO 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
         TabIndex        =   18
         Top             =   1755
         Width           =   2775
      End
      Begin VB.TextBox txtFrom 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2160
         TabIndex        =   15
         ToolTipText     =   "Type Employee Code"
         Top             =   200
         Width           =   2775
      End
      Begin VB.ComboBox cboDept 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
         TabIndex        =   8
         Top             =   570
         Width           =   2775
      End
      Begin VB.ComboBox cboSubDept 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
         TabIndex        =   7
         Top             =   975
         Width           =   2775
      End
      Begin VB.ComboBox cboBuyer 
         BackColor       =   &H8000000E&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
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
         TabIndex        =   6
         Top             =   1365
         Width           =   2775
      End
      Begin VB.Label Label7 
         Caption         =   "PF No"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   1755
         Width           =   1455
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   3
         Left            =   1920
         TabIndex        =   19
         Top             =   1755
         Width           =   255
      End
      Begin VB.Label lblFrom1 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   2
         Left            =   1920
         TabIndex        =   17
         Top             =   200
         Width           =   255
      End
      Begin VB.Label Label1 
         Caption         =   "Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   16
         Top             =   200
         Width           =   1575
      End
      Begin VB.Label lblDept 
         Caption         =   "Department"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   570
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   1920
         TabIndex        =   13
         Top             =   570
         Width           =   255
      End
      Begin VB.Label lblSubDept 
         Caption         =   "Sub Department"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   975
         Width           =   1455
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   1920
         TabIndex        =   11
         Top             =   975
         Width           =   255
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   2
         Left            =   1920
         TabIndex        =   10
         Top             =   1365
         Width           =   255
      End
      Begin VB.Label Label2 
         Caption         =   "Buyer"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   1365
         Width           =   1455
      End
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Generate &Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2280
      TabIndex        =   0
      Top             =   7800
      Width           =   1695
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00C0C000&
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   5760
      TabIndex        =   1
      Top             =   7800
      Width           =   1215
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   4
      Top             =   7560
      Width           =   7215
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "OT Propose Report"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   360
      Left            =   165
      TabIndex        =   3
      Top             =   240
      Width           =   3045
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   7215
   End
End
Attribute VB_Name = "frmRptOTPropose"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboBuyer_Click()
    CboPFNO.Clear
    Set r = New ADODB.Recordset
    StrRecord = "SELECT New_PFNo.PFNo  FROM New_Buyer INNER JOIN New_PFNo ON New_Buyer.BuyerID = New_PFNo.BuyerID  Where New_Buyer.MainBuyerName='" & cboBuyer.Text & "' AND New_PFNo.SIGN=1  ORDER BY CAST(SUBSTRING(New_PFNo.PFNo, 4, 8) AS INTEGER);"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount > 0 Then
        Do Until r.EOF
            CboPFNO.AddItem r![PFNo]
        r.MoveNext
        Loop
    End If
    r.Close
  Set r = Nothing
End Sub

Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
  
      CboDeptCode.Clear
      CboSecHead.Clear
    Set r = New ADODB.Recordset
    StrRecord = "SELECT EMPLOYEECODE FROM EMPLOYEE_INFORMATION Where DEPARTMENT='" & cboDept.Text & "' AND WSTATUS IN ('J','S')  ORDER BY WSTATUS DESC, EMPLOYEECODE;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount > 0 Then
        Do Until r.EOF
            CboDeptCode.AddItem r![EmployeeCode]
            CboSecHead.AddItem r![EmployeeCode]
        r.MoveNext
        Loop
    End If
    r.Close
  Set r = Nothing
End Sub

Private Sub chkLeft_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub CboDeptCode_Click()
        Set r = New ADODB.Recordset
    StrRecord = "SELECT LTRIM(NAME) AS NAME FROM EMPLOYEE_INFORMATION Where EMPLOYEECODE='" & CboDeptCode.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount > 0 Then

            txtDeptHead.Text = r![Name]

    End If
    r.Close
  Set r = Nothing
End Sub
Private Sub CboSecHead_Click()
        Set r = New ADODB.Recordset
    StrRecord = "SELECT LTRIM(NAME) AS NAME FROM EMPLOYEE_INFORMATION Where EMPLOYEECODE='" & CboSecHead.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount > 0 Then

            txtSecHead.Text = r![Name]

    End If
    r.Close
  Set r = Nothing
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub
Private Sub cmdPrint_Click()
    If txtFrom.Text = "" Then
        MsgBox "Type Date", vbInformation, cnstMsgInfo
        txtFrom.SetFocus
    Exit Sub
    End If

    If cboDept.Text = "" Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If

    If cboSubDept.Text = "" Then
        MsgBox "Select SubDepartment", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If
    On Error GoTo ErrorHandler
'    Screen.MousePointer = vbHourglass
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM TEMP_ReqExtraOT;"
            MainComm.Execute
    
       
                MainComm.CommandText = "SET NOCOUNT ON INSERT INTO TEMP_ReqExtraOT SELECT     dbo.OTPROPOSAL.ComID, dbo.OTPROPOSAL.Date, dbo.OTPROPOSAL.Department, dbo.OTPROPOSAL.SECTION, dbo.OTPROPOSAL.Buyer, dbo.OTPROPOSAL.PFNO, " _
                      & " dbo.OTPROPOSAL.Worker, dbo.OTPROPOSAL.STAFF, dbo.OTPROPOSAL.JR, dbo.OTPROPOSAL.Reason, dbo.OTPROPOSAL.Comments, dbo.OTPROPOSAL.Remarks, " _
                      & " dbo.OTPROPOSAL.DeptCode, dbo.OTPROPOSAL.SecHead, dbo.OTPROPOSAL.ToTime, dbo.OTPROPOSAL.FrTime, dbo.Company_Information.Name AS COMPANY, " _
                      & " dbo.Employee_Information.Name AS DEPTHEAD, Employee_Information_1.Name " _
                      & " FROM  dbo.OTPROPOSAL INNER JOIN " _
                      & " dbo.Company_Information ON dbo.OTPROPOSAL.ComID = dbo.Company_Information.ID INNER JOIN " _
                      & " dbo.Employee_Information ON dbo.Company_Information.ID = dbo.Employee_Information.ComID AND " _
                      & " dbo.OTPROPOSAL.DeptCode = dbo.Employee_Information.EmployeeCode INNER JOIN " _
                      & " dbo.Employee_Information AS Employee_Information_1 ON dbo.OTPROPOSAL.ComID = Employee_Information_1.ComID AND " _
                      & " dbo.OTPROPOSAL.SecHead = Employee_Information_1.EmployeeCode where OTPROPOSAL.comid=" & CompanyID & " and OTPROPOSAL.Date='" & txtFrom.Text & "' and OTPROPOSAL.Department='" & cboDept.Text & "' and OTPROPOSAL.SECTION='" & cboSubDept.Text & "';"
        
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
    

Set Report = Appl.OpenReport(ReportPath & "\rptReqExtraOT.rpt")

'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

'CrystalReport1.PrintReport

'Screen.MousePointer = vbDefault
End Sub

Private Sub cmdSave_Click()

    If txtFrom.Text = "" Then
        MsgBox "Type Date", vbInformation, cnstMsgInfo
        txtFrom.SetFocus
    Exit Sub
    End If

    If cboDept.Text = "" Then
        MsgBox "Select Department", vbInformation, cnstMsgInfo
        cboDept.SetFocus
    Exit Sub
    End If

    If cboSubDept.Text = "" Then
        MsgBox "Select SubDepartment", vbInformation, cnstMsgInfo
        cboSubDept.SetFocus
    Exit Sub
    End If
    
    If cboBuyer.Text = "" Then
        MsgBox "Select Buyer", vbInformation, cnstMsgInfo
        cboBuyer.SetFocus
    Exit Sub
    End If

    If CboPFNO.Text = "" Then
        MsgBox "Select PF NO", vbInformation, cnstMsgInfo
        CboPFNO.SetFocus
    Exit Sub
    End If
    
     If txtFrTime.Text = "" Then
        MsgBox "You Must Provide Extra OT Start Time", vbInformation, cnstMsgInfo
        txtFrTime.SetFocus
    Exit Sub
    End If
    
    If txtToTime.Text = "" Then
        MsgBox "You Must Provide Extra OT End Time", vbInformation, cnstMsgInfo
        txtToTime.SetFocus
    Exit Sub
    End If
    
    
    If Val(TxtWorker.Text) = 0 And Val(TxtStaff.Text) = 0 And Val(TxtJr.Text) = 0 Then
        MsgBox "You Must Provide Worker/Staff/Jr.Mgt ManPower", vbInformation, cnstMsgInfo
        TxtWorker.SetFocus
    Exit Sub
    End If
    
    If txtReason.Text = "" Then
        MsgBox "You Must Provide Reason For OT", vbInformation, cnstMsgInfo
        txtReason.SetFocus
    Exit Sub
    End If
    
    If CboPFNO.Text = "" Then
        MsgBox "You Must Provide Worker/Staff/Jr.Mgt ManPower", vbInformation, cnstMsgInfo
        TxtWorker.SetFocus
    Exit Sub
    End If
    
    If CboDeptCode.Text = "" Then
        MsgBox "You Must Select Department Head", vbInformation, cnstMsgInfo
        CboDeptCode.SetFocus
    Exit Sub
    End If
    
    If CboSecHead.Text = "" Then
        MsgBox "You Must Select Section Head", vbInformation, cnstMsgInfo
        CboSecHead.SetFocus
    Exit Sub
    End If
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT * from otproposal where comid=" & CompanyID & " and Date='" & txtFrom.Text & "' and Department='" & cboDept.Text & "' and SECTION='" & cboSubDept.Text & "';"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount > 0 Then
        If MsgBox("This Ot Proposal Already Exist. Do You Want To Update it?", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then Exit Sub
    End If
    r.Close
    Set r = Nothing
    
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            MainComm.CommandText = "SET NOCOUNT ON delete from otproposal where comid=" & CompanyID & " and Date='" & txtFrom.Text & "' and Department='" & cboDept.Text & "' and SECTION='" & cboSubDept.Text & "';"
            MainComm.Execute
        
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO OTPROPOSAL (ComID, Date, Department, SECTION, Buyer, PFNO, Worker, STAFF, JR, Reason, Comments, Remarks, DeptCode, SecHead, ToTime, FrTime)" _
                                   & " values (" & CompanyID & ",'" & txtFrom.Text & "','" & cboDept.Text & "','" & cboSubDept.Text & "','" & cboBuyer.Text & "','" & CboPFNO.Text & "'," & TxtWorker.Text & "," & TxtStaff.Text & "," & TxtJr.Text & ",'" & txtReason.Text & "','" & txtMerchandiser.Text & "','" & txtRemarks.Text & "','" & CboDeptCode.Text & "','" & CboSecHead.Text & "','" & txtToTime.Text & "'," & txtFrTime.Text & ");"
            MainComm.Execute
        MainConn.CommitTrans
        MsgBox "OT Proposal Successfully Saved", vbOKOnly, cnstMsgInfo
End Sub

Private Sub Form_Load()
'    Set r = New ADODB.Recordset
'    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
'    r.Open StrRecord, MainConn, adOpenStatic
'    If r![Worker] = 1 Then
'    optWorker.Enabled = True
'    Else
'    optWorker.Enabled = False
'    End If
'    If r![JRmgt] = 1 Then
'    optJrMgt.Enabled = True
'    Else
'    optJrMgt.Enabled = False
'    End If
'    If r![SRmgt] = 1 Then
'    optSrMgt.Enabled = True
'    Else
'    optSrMgt.Enabled = False
'    End If
'    If r![Staff] = 1 Then
'    optStaff.Enabled = True
'    Else
'    optStaff.Enabled = False
'    End If
'   r.Close
   
   addBuyerName cboBuyer
   
    MDIfrmMain.lblCaption.Caption = "Report - OT Proposal"
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"

    Call DeptName(cboDept)
'    Call Designation(cboDesig)
    ' Call prcConReport(CrystalReport1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptRecruitment = Nothing
End Sub

Private Sub optJrMgt_Click()
  FrameCategory.Tag = "J"
  boJRMgt = True
End Sub

Private Sub optSrMgt_Click()
  FrameCategory.Tag = "S"
End Sub

Private Sub optStaff_Click()
  FrameCategory.Tag = "F"
End Sub

Private Sub optWorker_Click()
 FrameCategory.Tag = "W"
End Sub

Private Sub txtFrTime_LostFocus()
    If Len(txtFrTime) = 0 Then Exit Sub
    txtFrTime.Text = frmtTime(txtFrTime)
    strTime = "01-Jan-1900" & " " & txtToTime.Text & ":00"
End Sub

Private Sub txtToTime_LostFocus()
    If Len(txtToTime) = 0 Then Exit Sub
    txtToTime.Text = frmtTime(txtToTime)
    strTime = "01-Jan-1900" & " " & txtToTime.Text & ":00"
End Sub

Private Sub txtFrom_GotFocus()
'  SendKeys "{Home}+{End}"
End Sub
Private Sub txtFrom_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtFrom_LostFocus()
  txtFrom.Text = FormatDate(txtFrom)
End Sub
Private Sub txtTo_GotFocus()
'  SendKeys "{Home}+{End}"
End Sub
Private Sub txtTo_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub
Private Sub txtTo_LostFocus()
  txtTo.Text = FormatDate(txtToTime)
End Sub

Private Sub TxtWorker_LostFocus()
 If Len(TxtWorker) = 0 Then TxtWorker.Text = 0
End Sub
Private Sub TxtStaff_LostFocus()
 If Len(TxtStaff) = 0 Then TxtStaff.Text = 0
End Sub
Private Sub TxtJr_LostFocus()
 If Len(TxtJr) = 0 Then TxtJr.Text = 0
End Sub
