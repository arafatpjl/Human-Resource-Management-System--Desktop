VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmIncrementEntry 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6734
   ClientLeft      =   1885
   ClientTop       =   1950
   ClientWidth     =   7202
   ControlBox      =   0   'False
   Icon            =   "frmIncrementEntry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6734
   ScaleWidth      =   7202
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Left            =   1950
      TabIndex        =   35
      Tag             =   "W"
      Top             =   1080
      Width           =   2535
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
         Left            =   210
         TabIndex        =   39
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optJrMgt 
         Caption         =   "JR. Mgt."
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
         ForeColor       =   &H00004080&
         Height          =   255
         Left            =   2520
         TabIndex        =   38
         Top             =   240
         Width           =   1035
      End
      Begin VB.OptionButton optSrMgt 
         Caption         =   "SR. Mgt."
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
         ForeColor       =   &H00004080&
         Height          =   255
         Left            =   3720
         TabIndex        =   37
         Top             =   240
         Width           =   1035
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
         Left            =   1500
         TabIndex        =   36
         Top             =   240
         Width           =   885
      End
   End
   Begin VB.ComboBox txtDesignation 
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
      Left            =   1950
      Sorted          =   -1  'True
      TabIndex        =   4
      ToolTipText     =   "Designation"
      Top             =   3330
      Width           =   1815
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
      Left            =   1950
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      ToolTipText     =   "Department"
      Top             =   1770
      Width           =   3375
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
      Left            =   1950
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      ToolTipText     =   "Sub Department"
      Top             =   2160
      Width           =   3375
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "&Show History"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   415
      Left            =   5550
      TabIndex        =   28
      Top             =   1770
      Width           =   1455
   End
   Begin VB.TextBox txtOpeningRate 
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
      Left            =   1950
      Locked          =   -1  'True
      TabIndex        =   6
      Top             =   4110
      Width           =   1815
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
      Left            =   1950
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   3720
      Width           =   1815
   End
   Begin VB.TextBox txtAmount 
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
      Left            =   1950
      TabIndex        =   9
      Top             =   5265
      Width           =   1815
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
      Left            =   1950
      TabIndex        =   8
      Top             =   4875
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
      Left            =   1950
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   3
      ToolTipText     =   "Employee Name"
      Top             =   2940
      Width           =   3375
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
      Left            =   1950
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      ToolTipText     =   "Employee Code No."
      Top             =   2550
      Width           =   3375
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
      Left            =   1950
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   4485
      Width           =   1815
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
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
      Height          =   415
      Left            =   2040
      TabIndex        =   10
      Top             =   6120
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
      Height          =   415
      Left            =   3720
      TabIndex        =   11
      Top             =   6120
      Width           =   1455
   End
   Begin MSFlexGridLib.MSFlexGrid FlexGrid1 
      Height          =   2010
      Left            =   3870
      TabIndex        =   33
      Top             =   3630
      Width           =   3135
      _ExtentX        =   5535
      _ExtentY        =   3546
      _Version        =   393216
      Rows            =   1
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Increment Entry"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18.34
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   420
      Left            =   195
      TabIndex        =   42
      Top             =   240
      Width           =   2685
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   41
      Top             =   5760
      Width           =   7215
   End
   Begin VB.Label Label16 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   40
      Top             =   0
      Width           =   7215
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H80000003&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Increment Information"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFF00&
      Height          =   315
      Left            =   3870
      TabIndex        =   34
      Top             =   3330
      Width           =   3135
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
      Left            =   1710
      TabIndex        =   32
      Top             =   1770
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   270
      TabIndex        =   31
      Top             =   1770
      Width           =   1095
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   270
      TabIndex        =   30
      Top             =   2160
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   1710
      TabIndex        =   29
      Top             =   2160
      Width           =   255
   End
   Begin VB.Label Label6 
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
      Height          =   255
      Left            =   270
      TabIndex        =   27
      Top             =   4110
      Width           =   1215
   End
   Begin VB.Label Label5 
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
      Left            =   1710
      TabIndex        =   26
      Top             =   4110
      Width           =   255
   End
   Begin VB.Label Label4 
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
      Left            =   270
      TabIndex        =   25
      Top             =   3720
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
      Index           =   4
      Left            =   1710
      TabIndex        =   24
      Top             =   3720
      Width           =   255
   End
   Begin VB.Label Label2 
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
      Left            =   270
      TabIndex        =   23
      Top             =   3330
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
      Index           =   2
      Left            =   1710
      TabIndex        =   22
      Top             =   3330
      Width           =   255
   End
   Begin VB.Label Label1 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   270
      TabIndex        =   21
      Top             =   5265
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
      Left            =   1710
      TabIndex        =   20
      Top             =   5265
      Width           =   255
   End
   Begin VB.Label Label27 
      Caption         =   "Increment Date"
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
      TabIndex        =   19
      Top             =   4875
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
      Index           =   18
      Left            =   1710
      TabIndex        =   18
      Top             =   4875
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
      Height          =   255
      Left            =   270
      TabIndex        =   17
      Top             =   2550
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
      Height          =   255
      Left            =   1710
      TabIndex        =   16
      Top             =   2550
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
      Left            =   1710
      TabIndex        =   15
      Top             =   2940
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
      Left            =   270
      TabIndex        =   14
      Top             =   2940
      Width           =   495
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
      Height          =   255
      Left            =   1710
      TabIndex        =   13
      Top             =   4485
      Width           =   255
   End
   Begin VB.Label Label31 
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
      Height          =   255
      Left            =   270
      TabIndex        =   12
      Top             =   4485
      Width           =   1095
   End
End
Attribute VB_Name = "frmIncrementEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    If Len(cboDept) = 0 Then Exit Sub
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub cboEmpCode_Click()
    If Len(cboEmpCode) = 0 Then Exit Sub
    Screen.MousePointer = vbHourglass
        Set r = New ADODB.Recordset
        StrRecord = "SELECT Name,JoiningDate,Designation,OpenRate,CurrRate FROM Employee_Information" _
            & " WHERE ComID=" & CompanyID & "AND EmployeeCode='" & cboEmpCode.Text & "';"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            txtEmpName.Text = r![Name]
            txtDesignation.Text = r![Designation]
            txtJoiningDate.Text = Format(r![JoiningDate], cnstDtFrmtI)
            txtOpeningRate.Text = Format(r![OpenRate], "##,##0.00")
            txtRatePay.Text = Format(r![CurrRate], "##,##0.00")
        End If
        r.Close

        FlexGrid1.Rows = 1
        
        StrRecord = "SELECT IncrDate,IncrRate FROM Increment_Information WHERE ComID=" & CompanyID & "AND EmpCode='" & cboEmpCode.Text & "'ORDER BY IncrDate;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            Do Until r.EOF
                With FlexGrid1
                    .Rows = .Rows + 1
                    .row = .Rows - 1
                    
                    .col = 0
                    If r![IncrDate] <> "" Then
                        .Text = Format(r![IncrDate], cnstDtFrmtI)
                    End If
                    .col = 1
                    .Text = Format(r![IncrRate], "##,##0.00")
                End With
            r.MoveNext
            Loop
        End If
        r.Close
        Set r = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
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
    If boJRMgt = True And boSRMgt = True Then
        Call empcode(cboEmpCode, cboDept.Text, cboSubDept.Text, "")
    ElseIf boJRMgt = True Then
        Call empcode(cboEmpCode, cboDept.Text, cboSubDept.Text, "J")
    Else
        Call empcode(cboEmpCode, cboDept.Text, cboSubDept.Text, FrameCategory.Tag)
    End If
End Sub

Private Sub cmdClose_Click()
    If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
    Exit Sub
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Incr_Information;"
        MainComm.Execute

        MainConn.BeginTrans
            MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Incr_Information(EmpCode,Name,JoiningDate,Department,[Section],Designation,IncrDate,IncrRate,ComName,Address,OpenRate,CurrRate)" _
                & " SELECT Increment_Information.EmpCode,Employee_Information.Name,Employee_Information.JoiningDate,Employee_Information.Department,Employee_Information.Section," _
                & " Employee_Information.Designation,Increment_Information.IncrDate,Increment_Information.IncrRate,Company_Information.Name,Company_Information.Address," _
                & " Employee_Information.OpenRate,Employee_Information.CurrRate FROM Company_Information INNER JOIN (Employee_Information INNER JOIN Increment_Information" _
                & " ON (Employee_Information.ComID = Increment_Information.ComID) AND (Employee_Information.EmployeeCode = Increment_Information.EmpCode))" _
                & " ON Company_Information.ID = Employee_Information.ComID WHERE Increment_Information.EmpCode='" & cboEmpCode.Text & "'" _
                & " AND Employee_Information.Department='" & cboDept.Text & "'AND Employee_Information.Section='" & cboSubDept.Text & "'AND Increment_Information.ComID=" & CompanyID & ";"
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
    Set Report = Appl.OpenReport(ReportPath & "Increment Info.rpt")

'    CrystalReport1.ReportFileName = ReportPath + "Increment Info.rpt"
'    CrystalReport1.PrintReport
'Report.DiscardSavedData
'    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1

    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Incr_Information;"
    MainComm.Execute

    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdSave_Click()

    If IsNull(bytUserID) = True And IsNull(getComVolID) = True Then
        MsgBox "You have not sufficient Privilege", vbInformation, cnstMsgInfo
        Exit Sub
    End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Name of Employee", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
        Exit Sub
    End If
    If Len(txtDesignation) = 0 Then
        MsgBox "Select Designation", vbInformation, cnstMsgInfo
        txtDesignation.SetFocus
        Exit Sub
    End If
    If Len(txtDate) = 0 Then
        MsgBox "Type Date of Increment", vbInformation, cnstMsgInfo
        txtDate.SetFocus
        Exit Sub
    End If
    If Len(txtAmount) = 0 Then
        MsgBox "Type Increment Amount", vbInformation, cnstMsgInfo
        txtAmount.SetFocus
        Exit Sub
    End If

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

''  Set r = New Recordset
''  StrRecord = "Select IncrementData From Lock_Data_Editing Where Comid = " & CompanyID & " and LockYear = " & PeriodYear & " and LockMonth = '" & DatePart(MM, txtDate.Text) & "'"
''  MainComm.CommandText = StrRecord
''  Set r = MainComm.Execute
''  If r.EOF = False And r.BOF = False Then
''    If r.Fields(0).Value = 1 Then
''        MsgBox "Increment  already locked of this month.", vbCritical, App.Title
''        cboMonthName.SetFocus
''    Exit Sub
''    End If
''  End If

MainConn.BeginTrans
    MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Increment_Information(ComID,EmpCode,IncrDate,IncrRate,UserName,UserPass,ComputerName,EntryDate,EntryTime) VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & Format(txtDate, cnstDtFrmtQ) & "'," & CCur(txtAmount.Text) & ",'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
    MainComm.Execute

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET CurrRate=CurrRate+" & CCur(txtAmount.Text) & ",Designation='" & txtDesignation.Text & "' WHERE ComID=" & CompanyID & "AND EmployeeCode='" & cboEmpCode.Text & "';"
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

    txtEmpName.Text = ""
    txtJoiningDate.Text = ""
    txtDesignation.ListIndex = -1
    txtOpeningRate.Text = ""
    txtRatePay.Text = ""
    txtAmount.Text = ""
    FlexGrid1.Rows = 1
    cboEmpCode.SetFocus

    Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Increment Entry"
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"

    With FlexGrid1
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
    
        .ColWidth(0) = 1335
        .ColWidth(1) = 1335
    
        .row = 0
        .col = 0
            .Text = "Date"
        .col = 1
            .Text = "Amount"
    End With

    DeptName cboDept
    Designation txtDesignation
    ' prcConReport CrystalReport1
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmIncrementEntry = Nothing
End Sub

Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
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

Private Sub txtAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtAmount_KeyPress(KeyAscii As Integer)
    CurrFunc KeyAscii
End Sub

Private Sub txtAmount_LostFocus()
    txtAmount.Text = Format(txtAmount.Text, "##,##0.00")
End Sub

Private Sub txtdate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtDate_KeyPress(KeyAscii As Integer)
    DateFunc KeyAscii
End Sub

Private Sub txtDate_LostFocus()
    txtDate.Text = FormatDate(txtDate)
End Sub

Private Sub txtDesignation_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub
