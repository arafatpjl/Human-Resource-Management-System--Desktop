VERSION 5.00
Begin VB.Form frmEmpBankAccountNominee 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8749
   ClientLeft      =   2821
   ClientTop       =   3003
   ClientWidth     =   6539
   ControlBox      =   0   'False
   Icon            =   "frmEmpBankAccountNominee.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8749
   ScaleWidth      =   6539
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameCategory 
      Caption         =   "Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.15
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   570
      Left            =   2288
      TabIndex        =   20
      Tag             =   "W"
      Top             =   572
      Width           =   4030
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
         TabIndex        =   27
         Top             =   240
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
         Left            =   1157
         TabIndex        =   23
         Top             =   240
         Width           =   728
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
         ForeColor       =   &H00800080&
         Height          =   255
         Left            =   2964
         TabIndex        =   22
         Top             =   240
         Width           =   1014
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
         Left            =   1911
         TabIndex        =   21
         Top             =   240
         Width           =   988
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
      Height          =   1755
      Left            =   182
      TabIndex        =   24
      Top             =   1027
      Width           =   6136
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
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   2105
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   1326
         Width           =   3755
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
         ForeColor       =   &H00000000&
         Height          =   286
         Left            =   2105
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         ToolTipText     =   "Select Employee Code No."
         Top             =   975
         Width           =   2093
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
         ForeColor       =   &H00000000&
         Height          =   286
         Left            =   2105
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         ToolTipText     =   "Select Sub Department"
         Top             =   624
         Width           =   3755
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
         ForeColor       =   &H00000000&
         Height          =   286
         Left            =   2105
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         ToolTipText     =   "Select Name of Department"
         Top             =   247
         Width           =   3755
      End
      Begin VB.Label Label15 
         Caption         =   "Name of Employee : "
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
         Left            =   247
         TabIndex        =   42
         Top             =   1326
         Width           =   1599
      End
      Begin VB.Label Label1 
         Caption         =   "Employee Code : "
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
         Left            =   247
         TabIndex        =   39
         Top             =   975
         Width           =   1573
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
         Left            =   247
         TabIndex        =   26
         Top             =   624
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
         Left            =   247
         TabIndex        =   25
         Top             =   247
         Width           =   1092
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Details of Nominee "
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
      Height          =   5174
      Left            =   182
      TabIndex        =   19
      Top             =   2795
      Width           =   6135
      Begin VB.TextBox txtBRNo 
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
         Left            =   2548
         MaxLength       =   50
         TabIndex        =   15
         Top             =   4706
         Width           =   3315
      End
      Begin VB.TextBox txtPPNo 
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
         Left            =   2548
         MaxLength       =   50
         TabIndex        =   14
         Top             =   4368
         Width           =   3315
      End
      Begin VB.TextBox txtProfess 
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
         Left            =   2105
         MaxLength       =   50
         TabIndex        =   10
         Top             =   3016
         Width           =   3755
      End
      Begin VB.TextBox txtDateBirth 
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
         Left            =   2105
         MaxLength       =   50
         TabIndex        =   5
         Top             =   624
         Width           =   1911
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   2548
         MaxLength       =   50
         TabIndex        =   13
         Top             =   4030
         Width           =   3315
      End
      Begin VB.TextBox txtPhone 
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
         Left            =   2105
         MaxLength       =   50
         TabIndex        =   11
         Top             =   3354
         Width           =   3755
      End
      Begin VB.TextBox txtRelation 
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
         Left            =   2548
         MaxLength       =   50
         TabIndex        =   12
         Top             =   3692
         Width           =   3315
      End
      Begin VB.TextBox txtPermanentAddress 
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
         Height          =   650
         Left            =   2105
         MaxLength       =   150
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   9
         Top             =   2301
         Width           =   3755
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   2105
         MaxLength       =   50
         TabIndex        =   4
         Top             =   286
         Width           =   3755
      End
      Begin VB.TextBox txtSpouseName 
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
         Left            =   2105
         MaxLength       =   50
         TabIndex        =   8
         Top             =   1963
         Width           =   3755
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   2105
         MaxLength       =   50
         TabIndex        =   7
         Top             =   1625
         Width           =   3755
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   2105
         MaxLength       =   50
         TabIndex        =   6
         Top             =   1300
         Width           =   3755
      End
      Begin VB.TextBox txtPercentage 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Left            =   2105
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   962
         Width           =   1911
      End
      Begin VB.Label Label18 
         Caption         =   "Birth Registration. No. : "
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
         Left            =   247
         TabIndex        =   44
         Top             =   4706
         Width           =   2002
      End
      Begin VB.Label Label17 
         Caption         =   "Passport No. : "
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
         Left            =   247
         TabIndex        =   43
         Top             =   4368
         Width           =   1690
      End
      Begin VB.Label Label2 
         Caption         =   "Profession : "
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
         Left            =   247
         TabIndex        =   41
         Top             =   3016
         Width           =   1456
      End
      Begin VB.Label Label6 
         Caption         =   "Date of Birth : "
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
         Left            =   247
         TabIndex        =   40
         Top             =   624
         Width           =   1248
      End
      Begin VB.Label Label14 
         Caption         =   "National ID Card No. : "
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
         Left            =   247
         TabIndex        =   38
         Top             =   4030
         Width           =   1820
      End
      Begin VB.Label Label13 
         Caption         =   "Phone/Mobile No : "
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
         Left            =   247
         TabIndex        =   37
         Top             =   3354
         Width           =   1638
      End
      Begin VB.Label Label12 
         Caption         =   "Relation With A/C Holder : "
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
         Left            =   247
         TabIndex        =   36
         Top             =   3692
         Width           =   2197
      End
      Begin VB.Label Label11 
         Caption         =   "Permanent Address :  "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   247
         TabIndex        =   35
         Top             =   2301
         Width           =   1695
      End
      Begin VB.Label Label10 
         Caption         =   "Name of Nominee : "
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
         Left            =   247
         TabIndex        =   34
         Top             =   286
         Width           =   1690
      End
      Begin VB.Label Label9 
         Caption         =   "Spouse Name : "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   247
         TabIndex        =   33
         Top             =   1963
         Width           =   1695
      End
      Begin VB.Label Label8 
         Caption         =   "Mother's Name : "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   247
         TabIndex        =   32
         Top             =   1625
         Width           =   1455
      End
      Begin VB.Label Label7 
         Caption         =   "Father's Name : "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   247
         TabIndex        =   31
         Top             =   1300
         Width           =   1815
      End
      Begin VB.Label Label5 
         Caption         =   "Percentage of Share : "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   247
         TabIndex        =   30
         Top             =   962
         Width           =   1815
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
      Height          =   415
      Left            =   4836
      TabIndex        =   17
      Top             =   8190
      Width           =   1215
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
      Height          =   415
      Left            =   2743
      TabIndex        =   16
      Top             =   8190
      Width           =   1455
   End
   Begin VB.Label Label16 
      BackColor       =   &H8000000D&
      Height          =   780
      Left            =   0
      TabIndex        =   45
      Top             =   8034
      Width           =   6591
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Employee Nominee Information "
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
      Left            =   169
      TabIndex        =   28
      Top             =   78
      Width           =   4511
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   507
      Left            =   -13
      TabIndex        =   29
      Top             =   0
      Width           =   6591
   End
End
Attribute VB_Name = "frmEmpBankAccountNominee"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub
Private Sub cboDept_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboEmpCode_Click()

If Len(cboEmpCode) = 0 Then Exit Sub

cboEmpCode.Tag = "N"
txtEmpName.Text = ""
txtName.Text = ""
txtDateBirth.Text = ""
txtPercentage.Text = "100"
txtFatherName.Text = ""
txtMotherName.Text = ""
txtSpouseName.Text = ""
txtPermanentAddress.Text = ""
txtProfess.Text = ""
txtPhone.Text = ""
txtRelation.Text = ""
txtNID.Text = ""
txtPPNo.Text = ""
txtBRNo.Text = ""

Set r = New ADODB.Recordset
StrRecord = "SELECT A.Name AS EmpName,A.NID,B.* FROM Employee_Information A LEFT JOIN tblEmpNominee B ON A.ComID = B.ComID AND A.EmployeeCode = B.EmpCode" _
          & " WHERE A.EmployeeCode = '" & cboEmpCode.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  txtEmpName.Text = r![Empname]
  If Not IsNull(r![Name]) Then
    txtName.Text = r![Name]
    cboEmpCode.Tag = "Y"
  End If
  If Not IsNull(r![BirthDate]) Then
    If r![BirthDate] <> "01-Jan-1900" Then txtDateBirth.Text = Format(r![BirthDate], "DD-MMM-YYYY")
  End If
  ''If Not IsNull(r![Percentage]) Then txtPercentage.Text = r![Percentage]
  If Not IsNull(r![FatherName]) Then txtFatherName.Text = r![FatherName]
  If Not IsNull(r![MotherName]) Then txtMotherName.Text = r![MotherName]
  If Not IsNull(r![SpouseName]) Then txtSpouseName.Text = r![SpouseName]
  If Not IsNull(r![PermanentAddress]) Then txtPermanentAddress.Text = r![PermanentAddress]
  If Not IsNull(r![Profession]) Then txtProfess.Text = r![Profession]
  If Not IsNull(r![Phone]) Then txtPhone.Text = r![Phone]
  If Not IsNull(r![Relation]) Then txtRelation.Text = r![Relation]
  If Not IsNull(r![NID]) Then txtNID.Text = r![NID]
  If Not IsNull(r![PPNo]) Then txtPPNo.Text = r![PPNo]
  If Not IsNull(r![BRNo]) Then txtBRNo.Text = r![BRNo]
End If
r.Close
Set r = Nothing
End Sub
Private Sub cboEmpCode_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboSubDept_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub cboSubDept_LostFocus()

If Len(cboSubDept) = 0 Then Exit Sub

cboEmpCode.Clear
cboEmpCode.Refresh

Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
          & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0)) AND (WStatus='" & FrameCategory.Tag & "');"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  Do Until r.EOF
    cboEmpCode.AddItem r![EmployeeCode]
    r.MoveNext
  Loop
End If
r.Close
Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub
Private Sub cmdSave_Click()

If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If
If Len(txtName) = 0 Then
  MsgBox "Enter Name of Nominee", vbInformation, cnstMsgInfo
  txtName.SetFocus
  Exit Sub
End If
If Len(txtPermanentAddress) = 0 Then
  MsgBox "Enter Nominee Permanent Address", vbInformation, cnstMsgInfo
  txtPermanentAddress.SetFocus
  Exit Sub
End If

If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler

Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

If cboEmpCode.Tag = "Y" Then
  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO tblEmpNominee_DelEdit SELECT * FROM tblEmpNominee WHERE ((EmpCode = '" & cboEmpCode.Text & "') AND (ComID = " & CompanyID & "));"
  MainComm.Execute
  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM tblEmpNominee WHERE ((EmpCode = '" & cboEmpCode.Text & "') AND (ComID = " & CompanyID & "));"
  MainComm.Execute
End If

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO tblEmpNominee(ComID,EmpCode,Name,BirthDate,Percentage,FatherName,MotherName,SpouseName,PermanentAddress,Profession,Phone,Relation,NID,PPNo,BRNo,DeleteRow,UserName,UserPass,ComputerName,EntryDate,EntryTime)" _
      & " VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & UCase(Trim(txtName.Text)) & "','" & txtDateBirth.Text & "','" & txtPercentage.Text & "','" & UCase(Trim(txtFatherName.Text)) & "','" & UCase(Trim(txtMotherName.Text)) & "','" & UCase(Trim(txtSpouseName.Text)) & "'," _
      & " '" & UCase(Trim(txtPermanentAddress.Text)) & "','" & UCase(Trim(txtProfess.Text)) & "','" & UCase(Trim(txtPhone.Text)) & "','" & UCase(Trim(txtRelation.Text)) & "','" & UCase(Trim(txtNID.Text)) & "','" & UCase(Trim(txtPPNo.Text)) & "','" & UCase(Trim(txtBRNo.Text)) & "',0,'" & strUser & "','" & StrPass & "','" & getComName & "','" & Date & "',GETDATE());"
MainComm.Execute

If cboEmpCode.Tag = "Y" Then
  MainComm.CommandText = "SET NOCOUNT ON UPDATE tblEmpNominee SET DeleteRow = 1 WHERE ((EmpCode = '" & cboEmpCode.Text & "') AND (ComID = " & CompanyID & "));"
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

txtEmpName.Text = ""
txtName.Text = ""
txtDateBirth.Text = ""
txtFatherName.Text = ""
txtMotherName.Text = ""
txtSpouseName.Text = ""
txtPermanentAddress.Text = ""
txtProfess.Text = ""
txtPhone.Text = ""
txtRelation.Text = ""
txtNID.Text = ""
txtPPNo.Text = ""
txtBRNo.Text = ""
cboEmpCode.Tag = "N"
cboEmpCode.SetFocus
End Sub
Private Sub Form_Load()
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
  DeptName cboDept
  Set r = New ADODB.Recordset
    StrRecord = "SELECT Worker,JRmgt,SRmgt,Staff FROM Sys_User_Name WHERE UserId='" & bytUserID & "' ;"
    r.Open StrRecord, MainConn, adOpenStatic
    If r![Worker] = 1 Then
    optWorker.Enabled = True
    Else
    optWorker.Enabled = False
    End If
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
  Set r = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmEmpBankAccountNominee = Nothing
End Sub
Private Sub optStaff_Click()
  FrameCategory.Tag = "F"
  cboSubDept.ListIndex = -1
  cboEmpCode.ListIndex = -1
  txtEmpName.Text = ""
  txtName.Text = ""
  txtDateBirth.Text = ""
  txtFatherName.Text = ""
  txtMotherName.Text = ""
  txtSpouseName.Text = ""
  txtPermanentAddress.Text = ""
  txtProfess.Text = ""
  txtPhone.Text = ""
  txtRelation.Text = ""
  txtNID.Text = ""
  txtPPNo.Text = ""
  txtBRNo.Text = ""
End Sub
Private Sub optJrMgt_Click()
  FrameCategory.Tag = "J"
  cboSubDept.ListIndex = -1
  cboEmpCode.ListIndex = -1
  txtEmpName.Text = ""
  txtName.Text = ""
  txtDateBirth.Text = ""
  txtFatherName.Text = ""
  txtMotherName.Text = ""
  txtSpouseName.Text = ""
  txtPermanentAddress.Text = ""
  txtProfess.Text = ""
  txtPhone.Text = ""
  txtRelation.Text = ""
  txtNID.Text = ""
  txtPPNo.Text = ""
  txtBRNo.Text = ""
End Sub
Private Sub optSrMgt_Click()
  FrameCategory.Tag = "S"
End Sub
Private Sub optWorker_Click()
  FrameCategory.Tag = "W"
  cboSubDept.ListIndex = -1
  cboEmpCode.ListIndex = -1
  txtEmpName.Text = ""
  txtName.Text = ""
  txtDateBirth.Text = ""
  txtFatherName.Text = ""
  txtMotherName.Text = ""
  txtSpouseName.Text = ""
  txtPermanentAddress.Text = ""
  txtProfess.Text = ""
  txtPhone.Text = ""
  txtRelation.Text = ""
  txtNID.Text = ""
  txtPPNo.Text = ""
  txtBRNo.Text = ""
End Sub
Private Sub txtBRNo_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtBRNo_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtDateBirth_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtDateBirth_KeyPress(KeyAscii As Integer)
    Call DateFunc(KeyAscii)
End Sub
Private Sub txtDateBirth_LostFocus()
  If Len(txtDateBirth) = 0 Then Exit Sub
  txtDateBirth.Text = FormatDate(txtDateBirth)
End Sub
Private Sub txtEmpName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtFatherName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtFatherName_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtMotherName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtMotherName_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtName_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtNID_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtNID_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtPercentage_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtPercentage_KeyPress(KeyAscii As Integer)
  Call CurrFunc(KeyAscii)
End Sub
Private Sub txtPermanentAddress_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtPermanentAddress_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtPhone_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtPhone_KeyPress(KeyAscii As Integer)
  Call CurrFunc(KeyAscii)
End Sub
Private Sub txtPPNo_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtPPNo_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtProfess_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtProfess_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtRelation_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtRelation_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
Private Sub txtSpouseName_KeyDown(KeyCode As Integer, Shift As Integer)
  Call prcMoveTab(KeyCode)
End Sub
Private Sub txtSpouseName_KeyPress(KeyAscii As Integer)
  Call SingleCodeFunc(KeyAscii)
End Sub
