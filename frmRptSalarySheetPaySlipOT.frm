VERSION 5.00
Begin VB.Form frmRptSalarySheetPaySlipOT 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7065
   ClientLeft      =   2295
   ClientTop       =   2085
   ClientWidth     =   6135
   ControlBox      =   0   'False
   Icon            =   "frmRptSalarySheetPaySlipOT.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   6135
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkML 
      Caption         =   "ML"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   5520
      TabIndex        =   47
      Top             =   5160
      Width           =   615
   End
   Begin VB.TextBox txtNetAmount 
      Height          =   285
      Left            =   5400
      TabIndex        =   46
      Text            =   "Text1"
      Top             =   5520
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.OptionButton ChkBankForwarding 
      Caption         =   "Bank Forwarding"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   195
      Left            =   2400
      TabIndex        =   45
      Top             =   5880
      Width           =   2055
   End
   Begin VB.OptionButton ChkBankStatement 
      Caption         =   "Bank Statement"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   195
      Left            =   4440
      TabIndex        =   44
      Top             =   5880
      Width           =   2055
   End
   Begin VB.Frame Frame5 
      Height          =   855
      Left            =   120
      TabIndex        =   41
      Top             =   720
      Width           =   6015
      Begin VB.ComboBox cboBankName 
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
         Left            =   1920
         Sorted          =   -1  'True
         TabIndex        =   42
         Top             =   360
         Width           =   3705
      End
      Begin VB.Label Label4 
         Caption         =   "Bank Name:"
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
         Height          =   255
         Left            =   120
         TabIndex        =   43
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.CheckBox chkNetPay 
      Caption         =   "Show Report Without Net pay  = 0"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   2280
      TabIndex        =   40
      Top             =   5520
      Width           =   2865
   End
   Begin VB.CheckBox E 
      Caption         =   "E"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   4920
      TabIndex        =   36
      Top             =   5160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CheckBox B 
      Caption         =   "B"
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   4320
      TabIndex        =   35
      Top             =   5160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox chkAcknowledgement 
      Caption         =   "Acknowledgment Sheet"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   255
      Left            =   120
      TabIndex        =   34
      Top             =   5760
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CheckBox chkPrev 
      Caption         =   "Show Previous Data"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   225
      Left            =   2250
      TabIndex        =   33
      Top             =   5190
      Visible         =   0   'False
      Width           =   1785
   End
   Begin VB.CheckBox chkBenCopy 
      Caption         =   "Beneficiary Copy"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   225
      Left            =   120
      TabIndex        =   32
      Top             =   5490
      Visible         =   0   'False
      Width           =   1545
   End
   Begin VB.CheckBox chkMultiSlip 
      Caption         =   "Show multiple Pay Slip"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   225
      Left            =   120
      TabIndex        =   31
      Top             =   5190
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   1320
      Left            =   3945
      TabIndex        =   26
      Top             =   1650
      Width           =   2070
      Begin VB.OptionButton optPaid 
         Caption         =   "Paid"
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
         Height          =   255
         Left            =   1275
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   960
         Width           =   735
      End
      Begin VB.OptionButton optAll 
         Caption         =   "Without Held Up"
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
         Height          =   255
         Left            =   240
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.OptionButton optHeldUp 
         Caption         =   "Only Held Up"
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
         Height          =   255
         Left            =   240
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   600
         Width           =   1455
      End
      Begin VB.OptionButton optUnPaid 
         Caption         =   "Un Paid"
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
         Height          =   255
         Left            =   240
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   960
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Show Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   735
      Left            =   120
      TabIndex        =   19
      Tag             =   "W"
      Top             =   1650
      Width           =   3855
      Begin VB.OptionButton optJRMgt 
         Caption         =   "JR Mgt."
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
         Height          =   255
         Left            =   240
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   360
         Width           =   1035
      End
      Begin VB.OptionButton optStaff 
         Caption         =   "Staff"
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
         Height          =   255
         Left            =   1470
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   360
         Width           =   825
      End
      Begin VB.OptionButton optWorkForce 
         Caption         =   "Work Force"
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
         Height          =   255
         Left            =   2430
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   720
      Left            =   120
      TabIndex        =   22
      Top             =   2250
      Width           =   3855
      Begin VB.OptionButton optList 
         Caption         =   "List"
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
         Height          =   255
         Left            =   2880
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   280
         Width           =   735
      End
      Begin VB.OptionButton optPaySlip 
         Caption         =   "Pay Slip"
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
         Height          =   255
         Left            =   1800
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   280
         Width           =   975
      End
      Begin VB.OptionButton optSheet 
         Caption         =   "Salary Sheet"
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
         Height          =   255
         Left            =   240
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   280
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.Frame FrameDetails 
      Height          =   2295
      Left            =   120
      TabIndex        =   8
      Top             =   2850
      Width           =   5895
      Begin VB.ComboBox txtFrom 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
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
         TabIndex        =   3
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.ComboBox txtTo 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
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
         Left            =   4200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         ToolTipText     =   "Select Employee Code No."
         Top             =   1800
         Width           =   1455
      End
      Begin VB.CheckBox chkFromTo 
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   1800
         Width           =   255
      End
      Begin VB.ComboBox cboSubDept 
         BackColor       =   &H00FFFFFF&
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
         TabIndex        =   2
         Top             =   1320
         Width           =   3495
      End
      Begin VB.ComboBox cboMonthName 
         BackColor       =   &H00FFFFFF&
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
         Style           =   2  'Dropdown List
         TabIndex        =   0
         ToolTipText     =   "Select Name of Month"
         Top             =   360
         Width           =   3495
      End
      Begin VB.ComboBox cboDept 
         BackColor       =   &H00FFFFFF&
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
         TabIndex        =   1
         Top             =   840
         Width           =   3495
      End
      Begin VB.Label lblTo 
         Alignment       =   2  'Center
         Caption         =   "To"
         Enabled         =   0   'False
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
         Left            =   3600
         TabIndex        =   18
         Top             =   1800
         Width           =   615
      End
      Begin VB.Label lblFrom 
         Caption         =   "From Emp Code  "
         Enabled         =   0   'False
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
         Height          =   255
         Left            =   600
         TabIndex        =   17
         Top             =   1800
         Width           =   1335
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
         Index           =   0
         Left            =   1920
         TabIndex        =   16
         Top             =   1800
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
         Index           =   0
         Left            =   1920
         TabIndex        =   15
         Top             =   1320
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
         Left            =   240
         TabIndex        =   14
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Label29 
         Caption         =   "Name of Month"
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
         Left            =   240
         TabIndex        =   13
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label13 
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
         TabIndex        =   12
         Top             =   360
         Width           =   255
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
         Left            =   240
         TabIndex        =   11
         Top             =   840
         Width           =   1215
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
         TabIndex        =   10
         Top             =   840
         Width           =   255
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
      Height          =   415
      Left            =   4080
      TabIndex        =   5
      Top             =   6390
      Width           =   1935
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
      Height          =   415
      Left            =   2280
      TabIndex        =   6
      Top             =   6390
      Width           =   1695
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   39
      Top             =   6120
      Width           =   6135
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Salary Sheet Pay Slip"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   240
      TabIndex        =   38
      Top             =   240
      Width           =   3135
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   37
      Top             =   -360
      Width           =   6135
   End
End
Attribute VB_Name = "frmRptSalarySheetPaySlipOT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
    Call SubDeptName(cboSubDept, cboDept)
End Sub

Private Sub cboSubDept_Click()
    chkFromTo.Value = 0
End Sub

Private Sub chkFromTo_Click()
    If chkFromTo.Value = vbChecked Then
        If boJRMgt = True Then
        EmpCodeMonthlySalary txtFrom, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
         EmpCodeMonthlySalary txtTo, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "J"
   
        ElseIf optStaff = True Then
         EmpCodeMonthlySalary txtFrom, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
         EmpCodeMonthlySalary txtTo, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "F"
        Else
           EmpCodeMonthlySalary txtFrom, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
         EmpCodeMonthlySalary txtTo, cboDept.Text, cboSubDept.Text, cboMonthName.Text, "W"
       
        End If
        lblFrom.Enabled = True
        txtFrom.Enabled = True
        txtFrom.ListIndex = -1
        lblTo.Enabled = True
        txtTo.Enabled = True
        txtTo.ListIndex = -1
        txtFrom.SetFocus
    Else
        lblFrom.Enabled = False
        txtFrom.ListIndex = -1
        txtFrom.Enabled = False
        lblTo.Enabled = False
        txtTo.ListIndex = -1
        txtTo.Enabled = False
    End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    Dim V_Status As String
    Dim V_TotalPaid As Integer
    Dim V_TotalUnPaid As Integer

    If Len(cboMonthName) = 0 Then
        MsgBox "Select Name of Month", vbInformation, cnstMsgInfo
        cboMonthName.SetFocus
        Exit Sub
    End If
'    If Len(cboDept) = 0 Then
'        MsgBox "Select Name of Department", vbInformation, cnstMsgInfo
'        cboDept.SetFocus
'        Exit Sub
'    End If
    If (Len(txtFrom) <> 0 And Len(txtTo) = 0) Or (Len(txtTo) <> 0 And Len(txtFrom) = 0) Then
        MsgBox "'From Emp Code' or 'To Emp Code' is Empty", vbInformation, cnstMsgInfo
        Exit Sub
    End If

    If optHeldUp.Value = True Then
        V_Status = "EMPLOYEE LIST (HELD UP - OVERTIME) FOR THE MONTH OF"
    ElseIf OptAll.Value = True Then
        V_Status = "EMPLOYEE LIST FOR THE MONTH OF"
    ElseIf optPaid.Value = True Then
        V_Status = "EMPLOYEE LIST (PAID - OVERTIME) FOR THE MONTH OF"
    ElseIf optUnPaid.Value = True Then
        V_Status = "EMPLOYEE LIST (UN PAID - OVERTIME) FOR THE MONTH OF"
    End If
    On Error GoTo ErrorHandler
'    Screen.MousePointer = vbHourglass

        Set MainComm = New ADODB.Command
        Set r = New ADODB.Recordset
        Set R1 = New ADODB.Recordset
    
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

    

        StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages_WithAcc;"
        r.Open StrRecord, MainConn, adOpenStatic
        If r.EOF = False And r.BOF = False Then
            MsgBox "Click the button again, after 10 seconds", vbCritical, "Print Error"
            Screen.MousePointer = vbDefault
        Exit Sub
        End If
        r.Close




'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'-------------------------------------- Query for Salary sheet / list----------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'


Dim Insert_Query As String

StrRecord = ""
 
Insert_Query = "INSERT INTO [Temp_Salary_And_Wages_WithAcc]([Name],[Address],[BankName],[BankAdd],[BankAccNo],[Accno],[Year],[Month],[EmployeeCode],[JoiningDate]" _
                & "    ,[EmpName],[Designation],[DeptName],[SubDeptName],[RatePay],[WorkDays],[AttenDays],[CasLeaveDay],[MedLeaveDay],[EarLeaveDay],[OTHours],[FoodDays]" _
                & "    ,[Basic],[HouseRent],[Medical],[Transport],[SpAllow],[WEarned],[OTPay],[FoodPay],[AttenBonus],[OthersE],[AbsentDay],[AbsAmount],[FracPay],[TransAllow]" _
                & "    ,[DinnerAllow],[FoodAllow],[TransportD],[OthersD],[GrossPayD],[Subs],[Cont],[Loan],[Interest],[FracPayD],[NetPayTK],[OneT],[FiveH],[OneH],[Fifty],[Twenty],[Ten],[Five],[Two],[One],[Wstatus],[Stamp],Paid)"

StrRecord = "SELECT  dbo.Company_Information.Name, dbo.Company_Information.Address, ISNULL(dbo.New_Bank_Name.BankName,'=N/A=') AS BankName,  dbo.New_Bank_Name.BankAdd, " _
                & "     dbo.New_Bank_Account.BankAccNo, dbo.Emp_Account.Accno, dbo.Salary_And_WagesOT.Year, dbo.Salary_And_WagesOT.Month," _
                & "     dbo.Salary_And_WagesOT.EmployeeCode, dbo.Employee_Information.JoiningDate, LTRIM(dbo.Employee_Information.Name) AS EmpName," _
                & "     dbo.Employee_Information.Designation, dbo.Salary_And_WagesOT.DeptName, dbo.Salary_And_WagesOT.SubDeptName, dbo.Salary_And_WagesOT.RatePay," _
                & "     dbo.Salary_And_WagesOT.WorkDays, dbo.Salary_And_WagesOT.AttenDays, dbo.Salary_And_WagesOT.CasLeaveDay," _
                & "     dbo.Salary_And_WagesOT.MedLeaveDay, dbo.Salary_And_WagesOT.EarLeaveDay, dbo.Salary_And_WagesOT.OTHours, dbo.Salary_And_WagesOT.FoodDays," _
                & "     dbo.Salary_And_WagesOT.Basic, dbo.Salary_And_WagesOT.HouseRent, dbo.Salary_And_WagesOT.Medical, dbo.Salary_And_WagesOT.Transport," _
                & "     dbo.Salary_And_WagesOT.SpAllow, dbo.Salary_And_WagesOT.WEarned, dbo.Salary_And_WagesOT.OTPay, dbo.Salary_And_WagesOT.FoodPay," _
                & "     dbo.Salary_And_WagesOT.AttenBonus, dbo.Salary_And_WagesOT.OthersE, dbo.Salary_And_WagesOT.AbsentDay, dbo.Salary_And_WagesOT.AbsAmount," _
                & "     dbo.Salary_And_WagesOT.FracPay, dbo.Salary_And_WagesOT.TransAllow," _
                & "     dbo.Salary_And_WagesOT.DinnerAllow, dbo.Salary_And_WagesOT.FoodAllow, dbo.Salary_And_WagesOT.TransportD, dbo.Salary_And_WagesOT.OthersD," _
                & "     dbo.Salary_And_WagesOT.GrossPayD, dbo.Salary_And_WagesOT.Subs, dbo.Salary_And_WagesOT.Cont, dbo.Salary_And_WagesOT.Loan," _
                & "     dbo.Salary_And_WagesOT.Interest, dbo.Salary_And_WagesOT.FracPayD, dbo.Salary_And_WagesOT.NetPayTK, dbo.Salary_And_WagesOT.OneT," _
                & "     dbo.Salary_And_WagesOT.FiveH, dbo.Salary_And_WagesOT.OneH, dbo.Salary_And_WagesOT.Fifty, dbo.Salary_And_WagesOT.Twenty," _
                & "     dbo.Salary_And_WagesOT.Ten, dbo.Salary_And_WagesOT.Five, dbo.Salary_And_WagesOT.Two, dbo.Salary_And_WagesOT.One," _
                & "     dbo.Salary_And_WagesOT.WSTATUS , dbo.Salary_And_WagesOT.Stamp , dbo.Salary_And_WagesOT.Paid   FROM         dbo.New_Bank_Name INNER JOIN " _
                & "     dbo.Emp_Account ON dbo.New_Bank_Name.BankID = dbo.Emp_Account.BankID INNER JOIN " _
                & "     dbo.New_Bank_Account ON dbo.New_Bank_Name.BankID = dbo.New_Bank_Account.BankID RIGHT OUTER JOIN " _
                & "     dbo.Salary_And_WagesOT INNER JOIN       dbo.Company_Information ON dbo.Company_Information.ID = dbo.Salary_And_WagesOT.ComID INNER JOIN " _
                & "     dbo.Employee_Information ON dbo.Salary_And_WagesOT.EmployeeCode = dbo.Employee_Information.EmployeeCode ON " _
                & "     dbo.Emp_Account.empcode = dbo.Salary_And_WagesOT.EmployeeCode " _
                & "    WHERE Salary_And_WagesOT.ComID=" & CompanyID & " And Salary_And_WagesOT.Wstatus='" & Frame3.Tag & "' AND Salary_And_WagesOT.Year='" & PeriodYear & "'AND Salary_And_WagesOT.Month='" & cboMonthName.Text & "'"
                
                
 
    If cboBankName.Text <> "" Then
     
       If cboBankName.Text = "=N/A=" Then
       
       StrRecord = StrRecord + " AND( dbo.Emp_Account.AccNo  IN (NULL,'','=N/A=') OR  dbo.Emp_Account.AccNo IS NULL OR Left(dbo.Emp_Account.HeldUp,1)='Y')"
        
       Else
       
       StrRecord = StrRecord + " AND dbo.New_Bank_Name.BankName='" & cboBankName.Text & "'"
        
        StrRecord = StrRecord + " AND dbo.Emp_Account.AccNo IS NOT NULL AND dbo.Emp_Account.AccNo<>''"
        
        StrRecord = StrRecord + " AND Left(dbo.Emp_Account.HeldUp,1)='N'"
       
       End If
     
     
     End If
                        
           
      
   If cboDept.Text <> "" Then
     
    StrRecord = StrRecord + " AND Salary_And_WagesOT.DeptName='" & cboDept.Text & "'"
    
     End If
     
       If cboSubDept.Text <> "" Then
     
    StrRecord = StrRecord + " AND Salary_And_WagesOT.SubDeptName='" & cboSubDept.Text & "'"
    
     End If
     
      If chkFromTo = vbChecked Then
     
    StrRecord = StrRecord + " AND Salary_And_WagesOT.EmployeeCode BETWEEN '" & txtFrom.Text & "'AND'" & txtTo.Text & "'"
    
     End If
     
     
     '-- Check ML
     
    If chkShowML = vbChecked Then
    
     StrRecord = StrRecord + " AND Salary_And_WagesOT.EntryStatus='ML'"
    
    Else
    StrRecord = StrRecord + " AND Salary_And_WagesOT.EntryStatus<>'ML'"
     End If
     
     
'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'-------------------------------------- List ----------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'


     '---------------------------------
     
     
If optList.Value = True Then
        
        
        
        
 '................... Check Condition...................................
 
 
        '--- without Held Up ---'
        
        If OptAll.Value = True Then
        
          StrRecord = StrRecord + " AND Salary_And_WagesOT.HeldUp=0 "
        
        End If
        
        
        '--- Only Held Up ---'
        
        
        If optHeldUp.Value = True Then
        
            StrRecord = StrRecord + " AND Salary_And_WagesOT.HeldUp=1"
        
        End If
        
        
        
                
          '---------------- Count Total Paid Employee and Total UnPaid Employee ---------------------'
     
    r.Open StrRecord + " AND Salary_And_WagesOT.Paid=1 ", MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then V_TotalPaid = r.RecordCount
    r.Close
  
    r.Open StrRecord + " AND Salary_And_WagesOT.Paid=0 ", MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then V_TotalUnPaid = r.RecordCount
    r.Close




        '--- Only Paid ---'
        
        
        If optPaid.Value = True Then
        
            StrRecord = StrRecord + " AND Salary_And_WagesOT.Paid=1 "
        
        End If
        
        
        '--- Only Un Paid ---'
        
         
        If optUnPaid.Value = True Then
        
           StrRecord = StrRecord + " AND Salary_And_WagesOT.Paid=0 "
        
        End If
 
 
 
  StrRecord = Insert_Query + StrRecord + " ORDER BY Salary_And_WagesOT.EmployeeCode "
 
   
    MainComm.CommandText = StrRecord
    MainComm.Execute
    

  

    StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages_WithAcc;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.RecordCount = 0 Then
      MsgBox "Record not found", vbCritical, cnstMsgInfo
      Screen.MousePointer = vbDefault
      Exit Sub
    End If
    r.Close



  '---------------- Total Paid Employee and Total UnPaid Employee ---------------------'
  
   
'    StrRecord = " SELECT Count(Temp_Salary_And_Wages_WithAcc.EmployeeCode) AS TotalPaid FROM Temp_Salary_And_Wages_WithAcc WHERE Temp_Salary_And_Wages_WithAcc.Paid=1 ;"
'    r.Open StrRecord, MainConn, adOpenStatic
'    If r.EOF = False And r.BOF = False Then V_TotalPaid = r![TotalPaid]
'    r.Close
'
'
'    StrRecord = " SELECT Count(Temp_Salary_And_Wages_WithAcc.EmployeeCode) AS TotalPaid FROM Temp_Salary_And_Wages_WithAcc WHERE Temp_Salary_And_Wages_WithAcc.Paid=0 ;"
'    r.Open StrRecord, MainConn, adOpenStatic
'    If r.EOF = False And r.BOF = False Then V_TotalUnPaid = r![TotalPaid]
'    r.Close


  
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET Basic=" & V_TotalPaid & ",WEarned=" & V_TotalUnPaid & ";"
    MainComm.Execute

'--------------------------------------------------------------------------------------'
    If boJRMgt = False Then
      MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc WHERE Left(EmployeeCode,2)='JR';"
      MainComm.Execute
    End If

    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET GradeNo='ST';"  'NetPayTK with Stamp
    MainComm.Execute

    StrRecord = "SELECT Name,Address FROM Company_Information WHERE ID=" & CompanyID & ";"
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET Name='" & r![Name] & "',Address='" & r![Address] & "',Status='" & V_Status & "';"
      MainComm.Execute
    End If
    r.Close
  


 If chkNetPay = vbChecked Then
        MainComm.CommandText = "Delete from  Temp_Salary_And_Wages_WithAcc  where NetPayTK=0;"
         MainComm.Execute
  End If
  
  

  '-- Insert data from temp table to record set

 StrRecord = "SELECT Name as ComName,* FROM Temp_Salary_And_Wages_WithAcc"

    r.Open StrRecord, MainConn, adOpenStatic
    
    
 '-- Clear  temp table Temp_Salary_And_Wages_WithAcc
 
 MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc;"
 MainComm.Execute


    '--- set report ----------
    
    If optPaid.Value = True Or optUnPaid.Value = True Then
     Set Report = Appl.OpenReport(ReportPath & "EXTRA\list of un paidOT.rpt")
    
    Else
            Set Report = Appl.OpenReport(ReportPath & "EXTRA\employee listOT.rpt")
    
    End If



  '--- Preview report ----------

    Report.DiscardSavedData

    frmMainReport.CRVIEWER.ReportSource = Report
    Report.Database.SetDataSource r
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1


  '--- Reset Record set ----------
     r.Close
    Set r = Nothing
    Set R1 = Nothing




    Exit Sub
  End If






'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<'
'------------------------------- Salary Sheet / Pay Slip -------------------------------'
'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>'




'------------------------------- Query for  Pay Slip -------------------------------'

      
If optPaySlip.Value = True Then



 '................... Check Condition...................................
              
              

     
      StrRecord = StrRecord + " ORDER BY Salary_And_WagesOT.EmployeeCode ; "
      
      
      
End If

        StrRecord = Insert_Query + StrRecord


MainComm.CommandText = StrRecord
  
  MainConn.BeginTrans
  MainComm.Execute
  
  
  
'--- Check if Record not Found

  StrRecord = "SELECT EmployeeCode FROM Temp_Salary_And_Wages_WithAcc;"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.RecordCount = 0 Then
    MsgBox "Select Proper Category/Record  not found", vbCritical, cnstMsgInfo
    MainConn.RollbackTrans
    Screen.MousePointer = vbDefault
    Exit Sub
  End If
  r.Close


'--- Delete All Junior Managemnet

  If boJRMgt = False Then
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc WHERE Left(EmployeeCode,2)='JR';"
    MainComm.Execute
  End If



'--- Update Doller Rate

  StrRecord = "SELECT Rate FROM Dolllar_Rate_Entry WHERE Month='" & cboMonthName.Text & "'AND Year='" & PeriodYear & "'AND ComID=" & CompanyID & ";"
  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET DollarRate=" & r![Rate] & ";"
    MainComm.Execute
  End If
  r.Close





'-----------NetPayTK  Convert To Words -----------


'
'    StrRecord = "SELECT EmployeeCode,NetPayTK FROM Temp_Salary_And_Wages_WithAcc GROUP BY EmployeeCode,NetPayTK;"
'    r.Open StrRecord, MainConn, adOpenStatic
'    If r.EOF = False And r.BOF = False Then
'     Do Until r.EOF
'       MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Salary_And_Wages_WithAcc SET Status='" & ConvertToWords(r![NetPayTK]) & "' WHERE EmployeeCode='" & r![EmployeeCode] & "';"
'       MainComm.Execute
'       r.MoveNext
'     Loop
'    End If
'    r.Close




'-----------SUM OF NetPayTK AS NetAmount OF  STAFF SALARY FOR Bank Forwarding and Bank Statement-----------

  
    txtNetAmount.Text = "0"
     
    StrRecord = "SELECT SUM(NetPayTK) AS SUMNETPAY FROM Temp_Salary_And_Wages_WithAcc;"
    r.Open StrRecord, MainConn, adOpenStatic
    If IsNull(r![SUMNETPAY]) = True Then
       txtNetAmount.Text = 0
    Else
       txtNetAmount.Text = r![SUMNETPAY]
    End If
    r.Close
    
   

  MainConn.CommitTrans


 If chkNetPay = vbChecked Then
        MainComm.CommandText = "Delete from  Temp_Salary_And_Wages_WithAcc  where NetPayTK=0;"
         MainComm.Execute
  End If



  '-- Insert data from temp table to record set

 StrRecord = "SELECT Name as ComName,* FROM Temp_Salary_And_Wages_WithAcc"
 
    r.Open StrRecord, MainConn, adOpenStatic
    
    
 '-- Clear  temp table Temp_Salary_And_Wages_WithAcc
 
 MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc;"
 MainComm.Execute


ErrorHandler:
If Err.Number <> 0 Then
  MsgBox Err.Description, vbCritical, cnstMsgErDB
  MainConn.RollbackTrans
  Screen.MousePointer = vbDefault
  Err.Number = 0
  Exit Sub
End If






''-----Dim Appl As New CRAXDRT.Application
'    '-----Dim Report As New CRAXDRT.Report
    
    
    If optSheet.Value = True Then
        If optStaff.Value = True Then
        Set Report = Appl.OpenReport(ReportPath & "EXTRA\salary sheet staffOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "EXTRA\salary sheet staffOT.rpt"
        Else
        Set Report = Appl.OpenReport(ReportPath & "EXTRA\salary sheetOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "EXTRA\salary sheetOT.rpt"
        End If
    ElseIf optWorkForce.Value = True And optPaySlip.Value = True Then
        If chkAcknowledgement.Value = 0 Then
            
             If E.Value = 1 Then
             Set Report = Appl.OpenReport(ReportPath & "EXTRA\Pay SlipOT.rpt")

            ElseIf B.Value = 1 Then
             Set Report = Appl.OpenReport(ReportPath & "EXTRA\pay slip BanglaOT.rpt")
             
              ElseIf chkML.Value = 1 Then
             Set Report = Appl.OpenReport(ReportPath & "EXTRA\pay slip for ML Worker_OT.rpt")



 ElseIf ChkBankStatement.Value = True Then
   
       If cboBankName.Text <> "=N/A=" And Len(cboBankName.Text) > 0 Then
         Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptBank_Statement_Worker_New.rpt")
         Report.FormulaFields(8).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
       Else
         Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptBank_Statement_DEM_Worker_New.rpt")
         Report.FormulaFields(8).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
      End If
      

 
    ElseIf ChkBankForwarding.Value = True Then
        
       If cboBankName.Text <> "=N/A=" And Len(cboBankName.Text) > 0 Then
        Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptBank_Forwarding_Worker_New.rpt")
        Report.FormulaFields(7).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
       Else
         Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptBank_Forwarding_DEM_Worker_New.rpt")
         Report.FormulaFields(7).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
      End If
             End If
  
        Else
        Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptSalaryAcknowOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "EXTRA\rptSalaryAcknowOT.rpt"
        End If
    ElseIf optStaff.Value = True And optPaySlip.Value = True And chkMultiSlip.Value = 1 Then
    
    
      If cboBankName.Text = "=N/A=" Then
    '  Set Report = Appl.OpenReport(ReportPath & "pay slip for staff multiP_NA_New.rpt")
    Set Report = Appl.OpenReport(ReportPath & "EXTRA\pay slip for staff multiPOT.rpt")
    Else
      Set Report = Appl.OpenReport(ReportPath & "EXTRA\pay slip for staff multiPOT_A4.rpt")
    End If
    
   ' Set Report = Appl.OpenReport(ReportPath & "EXTRA\pay slip for staff multiPOT.rpt")
    
    If chkML.Value = 1 Then
             Set Report = Appl.OpenReport(ReportPath & "EXTRA\pay slip for ML Worker_OT.rpt")
    End If

        
'        CrystalReport1.ReportFileName = ReportPath + "EXTRA\pay slip for staff multiPOT.rpt"
    
    ElseIf optPaySlip.Value = True Then
        
        If chkBenCopy.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "EXTRA\beneficiary copyOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "EXTRA\beneficiary copyOT.rpt"
        
        ElseIf chkAcknowledgement.Value = 1 Then
            
             If Len(cboDept) <> 0 And Len(cboSubDept) = 0 Then
             Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptSalaryAcknowFOT.rpt")
'             CrystalReport1.ReportFileName = ReportPath + "EXTRA\rptSalaryAcknowFOT.rpt"
             Else
             Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptSalaryAcknowFSINGLEOT.rpt")
'             CrystalReport1.ReportFileName = ReportPath + "EXTRA\rptSalaryAcknowFSINGLEOT.rpt"
             End If



  
   ElseIf ChkBankStatement.Value = True Then
   
       If cboBankName.Text <> "=N/A=" And Len(cboBankName.Text) > 0 Then
         Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptBank_Statement_Worker_New.rpt")
         Report.FormulaFields(8).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
       Else
         Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptBank_Statement_DEM_Worker_New.rpt")
         Report.FormulaFields(8).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
      End If
      

 
    ElseIf ChkBankForwarding.Value = True Then
        
       If cboBankName.Text <> "=N/A=" And Len(cboBankName.Text) > 0 Then
        Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptBank_Forwarding_Worker_New.rpt")
        Report.FormulaFields(7).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
       Else
         Set Report = Appl.OpenReport(ReportPath & "EXTRA\rptBank_Forwarding_DEM_Worker_New.rpt")
         Report.FormulaFields(7).Text = "'" & NumberInWords(txtNetAmount.Text) & "'"
      End If
      
        Else
        Set Report = Appl.OpenReport(ReportPath & "EXTRA\pay slip for staffOT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "EXTRA\pay slip for staffOT.rpt"
        End If
    ElseIf optJrMgt.Value = True And optPaySlip.Value = True Then
        If chkBenCopy.Value = 1 Then
        Set Report = Appl.OpenReport(ReportPath & "EXTRA\beneficiary copy JROT.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "EXTRA\beneficiary copy JROT.rpt"
        Else
        Set Report = Appl.OpenReport(ReportPath & "EXTRA\pay slip for jr.rpt")
'            CrystalReport1.ReportFileName = ReportPath + "EXTRA\pay slip for jr.rpt"
        End If
        
        
          
    End If
    
    
  Report.DiscardSavedData
'frmMainReport.CRVIEWER.Refresh
'frmMainReport.Show 1
frmMainReport.CRVIEWER.ReportSource = Report
Report.Database.SetDataSource r
frmMainReport.CRVIEWER.ViewReport
frmMainReport.Show 1


'    CrystalReport1.PrintReport

    Screen.MousePointer = vbDefault
    Set r = Nothing
    Set R1 = Nothing

    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages_WithAcc;"
    MainComm.Execute
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = "Report - Salary Sheet / Pay Slip"
    If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
    
    Call DeptName(cboDept)
    Call prcMonthName(cboMonthName)
    cboMonthName.Text = UCase(Format(DateAdd("M", -1, Date), "MMMM"))
  
    ' Call prcConReport(CrystalReport1)
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    
    If r![JRmgt] = 1 Then
    optJrMgt.Enabled = True
    Else
    optJrMgt.Enabled = False
    End If
    If r![Staff] = 1 Then
    optStaff.Enabled = True
    Else
    optStaff.Enabled = False
    End If
   r.Close
   
   
   
   
   StrRecord = "SELECT BankName FROM New_Bank_Name WHERE CompID=" & CompanyID & ";"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    cboBankName.AddItem r![BankName]
    r.MoveNext
  Loop
End If
r.Close

End Sub

Private Sub Form_Unload(Cancel As Integer)
    boJRMgt = False
    MDIfrmMain.lblCaption.Caption = ""
    Set frmRptSalarySheetPaySlip = Nothing
End Sub

Private Sub optJrMgt_Click()
    Frame3.Tag = "J"
    chkAcknowledgement.Visible = False
    chkMultiSlip.Visible = False
    If optPaySlip.Value = True Then chkBenCopy.Visible = True
        E.Visible = False
        B.Visible = False
End Sub

Private Sub optList_Click()
    chkMultiSlip.Visible = False
    chkBenCopy.Visible = False
        E.Visible = False
        B.Visible = False
End Sub

Private Sub optPaySlip_Click()
    chkBenCopy.Visible = True
    If optStaff.Value = True Then chkMultiSlip.Visible = True
   
    If optWorkForce.Value = True Or optStaff.Value = True Then
        chkAcknowledgement.Visible = True
        If optWorkForce.Value = True Then
        E.Visible = True
        B.Visible = True
        End If
    End If
End Sub

Private Sub optSheet_Click()
    chkMultiSlip.Visible = False
    chkBenCopy.Visible = False
       E.Visible = False
        B.Visible = False
End Sub

Private Sub optStaff_Click()
    Frame3.Tag = "F"
    If optPaySlip.Value = True Then
        chkMultiSlip.Visible = True
        chkBenCopy.Visible = True
        chkAcknowledgement.Visible = True
        E.Visible = False
        B.Visible = False
    End If
    
End Sub

Private Sub optWorkForce_Click()
    Frame3.Tag = "W"
    chkMultiSlip.Visible = False
    chkBenCopy.Visible = False
    
    If optPaySlip.Value = True Then
        chkAcknowledgement.Visible = True
        E.Visible = True
        B.Visible = True
    End If
    
    
End Sub

Private Sub txtFrom_Click()
    If txtFrom.Text <> "" Then txtTo.Text = txtFrom.Text
End Sub
