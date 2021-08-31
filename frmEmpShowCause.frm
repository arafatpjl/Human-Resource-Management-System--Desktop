VERSION 5.00
Begin VB.Form frmEmpShowCause 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8593
   ClientLeft      =   2821
   ClientTop       =   3003
   ClientWidth     =   5434
   ControlBox      =   0   'False
   Icon            =   "frmEmpShowCause.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8593
   ScaleWidth      =   5434
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboEmpCodeEnquiry2 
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
      Left            =   2100
      Sorted          =   -1  'True
      TabIndex        =   37
      Text            =   "cboEmpCodeEnquiry"
      ToolTipText     =   "Select Employee Code No."
      Top             =   6480
      Width           =   1335
   End
   Begin VB.ComboBox cboEmpCodeEnquiry1 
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
      Left            =   2100
      Sorted          =   -1  'True
      TabIndex        =   35
      Text            =   "cboEmpCodeEnquiry"
      ToolTipText     =   "Select Employee Code No."
      Top             =   6120
      Width           =   1335
   End
   Begin VB.CheckBox Chkshowcause 
      Caption         =   "Show Cause"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   480
      TabIndex        =   34
      Top             =   6960
      Width           =   1425
   End
   Begin VB.CheckBox Chkshowcause2 
      Caption         =   "Show Cause 2 (1)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   480
      TabIndex        =   33
      Top             =   7260
      Width           =   1905
   End
   Begin VB.CheckBox Chkshowcause2_2 
      Caption         =   "Show Cause 2 (2)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2760
      TabIndex        =   32
      Top             =   7020
      Width           =   1905
   End
   Begin VB.CheckBox Chkshowcause3 
      Caption         =   "Show Cause 3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.47
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   2760
      TabIndex        =   31
      Top             =   7320
      Width           =   1545
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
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
      Left            =   3660
      TabIndex        =   18
      Top             =   7920
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C000&
      Caption         =   "Preview &Details"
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
      Left            =   1800
      TabIndex        =   15
      Top             =   7920
      Width           =   1725
   End
   Begin VB.CommandButton cmdSave 
      BackColor       =   &H00C0C000&
      Caption         =   "Save"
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
      Left            =   210
      TabIndex        =   25
      Top             =   7920
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      Height          =   1935
      Left            =   360
      TabIndex        =   7
      Top             =   1680
      Width           =   4575
      Begin VB.CheckBox chkLeft 
         Caption         =   "Show Left  && ML Employee"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   225
         Left            =   480
         TabIndex        =   24
         Top             =   1590
         Width           =   2235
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   480
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   9
         ToolTipText     =   "Select Sub Department"
         Top             =   1200
         Width           =   3135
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   480
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   8
         ToolTipText     =   "Select Name of Department"
         Top             =   480
         Width           =   3135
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
         Left            =   480
         TabIndex        =   11
         Top             =   960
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   480
         TabIndex        =   10
         Top             =   240
         Width           =   1095
      End
   End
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
      Left            =   360
      TabIndex        =   1
      Tag             =   "W"
      Top             =   1080
      Width           =   4575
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
         TabIndex        =   13
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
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
         Left            =   1440
         TabIndex        =   4
         Top             =   240
         Width           =   885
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
         Left            =   3480
         TabIndex        =   3
         Top             =   240
         Width           =   1035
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
         Left            =   2400
         TabIndex        =   2
         Top             =   240
         Width           =   1035
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3255
      Left            =   360
      TabIndex        =   0
      Top             =   3600
      Width           =   4815
      Begin VB.TextBox txtAbsentDate 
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
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   2760
         MaxLength       =   12
         TabIndex        =   19
         Top             =   720
         Width           =   1275
      End
      Begin VB.TextBox txtShowCause3Date 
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
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   2760
         MaxLength       =   12
         TabIndex        =   23
         Top             =   2160
         Width           =   1275
      End
      Begin VB.TextBox txtEnquiryDate 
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
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   2760
         MaxLength       =   12
         TabIndex        =   22
         Top             =   1800
         Width           =   1275
      End
      Begin VB.TextBox txtShowCause2Date 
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
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   2760
         MaxLength       =   12
         TabIndex        =   21
         Top             =   1440
         Width           =   1275
      End
      Begin VB.TextBox txtShowCause1Date 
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
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   2760
         MaxLength       =   12
         TabIndex        =   20
         Top             =   1080
         Width           =   1275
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
         ForeColor       =   &H00800080&
         Height          =   315
         Left            =   1740
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         ToolTipText     =   "Select Employee Code No."
         Top             =   240
         Width           =   2415
      End
      Begin VB.Label LabelEnquiry2 
         Caption         =   "Name"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   6.79
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   377
         Left            =   3120
         TabIndex        =   40
         Top             =   2925
         Width           =   3016
      End
      Begin VB.Label LabelEnquiry1 
         Caption         =   "Name"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   6.79
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   260
         Left            =   3120
         TabIndex        =   39
         Top             =   2561
         Width           =   4459
      End
      Begin VB.Label Label12 
         Caption         =   "Enquiry By 2"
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
         Left            =   480
         TabIndex        =   38
         Top             =   2880
         Width           =   1095
      End
      Begin VB.Label Label11 
         Caption         =   "Enquiry By 1"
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
         Left            =   480
         TabIndex        =   36
         Top             =   2520
         Width           =   1095
      End
      Begin VB.Label Label10 
         Caption         =   "Absent  Date : "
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
         Left            =   480
         TabIndex        =   30
         Top             =   720
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "Show Cause 3 Date: "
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
         Left            =   480
         TabIndex        =   29
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label Label8 
         Caption         =   "Enquiry Date : "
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
         Left            =   480
         TabIndex        =   28
         Top             =   1800
         Width           =   1455
      End
      Begin VB.Label Label7 
         Caption         =   "Show Cause 2 Date : "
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
         Left            =   480
         TabIndex        =   27
         Top             =   1440
         Width           =   1815
      End
      Begin VB.Label Label5 
         Caption         =   "Show Cause 1 Date : "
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
         Left            =   480
         TabIndex        =   26
         Top             =   1080
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Emp Code"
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
         Left            =   480
         TabIndex        =   6
         Top             =   240
         Width           =   975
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
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   3
         Left            =   1140
         TabIndex        =   5
         Top             =   240
         Width           =   255
      End
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "EMPLOYEE SHOW CAUSE LETTER"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.23
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   480
      TabIndex        =   16
      Top             =   360
      Width           =   4455
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Height          =   1095
      Left            =   0
      TabIndex        =   14
      Top             =   7560
      Width           =   5895
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   120
      TabIndex        =   17
      Top             =   0
      Width           =   4935
   End
End
Attribute VB_Name = "frmEmpShowCause"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboDept_Click()
  If Len(cboDept) = 0 Then Exit Sub
  SubDeptName cboSubDept, cboDept
End Sub

Private Sub cboEmpCode_LostFocus()

 txtAbsentDate.Text = ""
    txtShowCause1Date.Text = ""
    txtShowCause2Date.Text = ""
    txtEnquiryDate.Text = ""
    txtShowCause3Date.Text = ""
    
    
   

Set r = New ADODB.Recordset
 StrRecord = "SELECT * FROM tblEmpShowCase WHERE EmpCode='" & cboEmpCode.Text & "' ;"
 r.Open StrRecord, MainConn, adOpenStatic
 
 If r.EOF = False And r.BOF = False Then
   
    txtAbsentDate.Text = r![AbsentDate]
    txtShowCause1Date.Text = r![ShowCause1Date]
    txtShowCause2Date.Text = r![ShowCause2Date]
    txtEnquiryDate.Text = r![EnquiryDate]
    txtShowCause3Date.Text = r![ShowCause3Date]
    cboEmpCodeEnquiry1.Text = r![EnquiryBy1]
    cboEmpCodeEnquiry2.Text = r![EnquiryBy2]
 r.Close
   End If

    
End Sub

Private Sub cboEmpCodeEnquiry1_LostFocus()

  
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  
 
    StrRecord = "SELECT Name FROM Employee_Information WHERE EmployeeCode='" & cboEmpCodeEnquiry1.Text & "';"

  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
       LabelEnquiry1.Caption = r![Name]
     
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing



End Sub

Private Sub cboEmpCodeEnquiry2_LostFocus()

  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  
 
    StrRecord = "SELECT Name FROM Employee_Information WHERE EmployeeCode='" & cboEmpCodeEnquiry2.Text & "';"

  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
       LabelEnquiry2.Caption = r![Name]
     
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing
End Sub

Private Sub cboSubDept_LostFocus()
  If Len(cboSubDept) = 0 Then Exit Sub
  cboEmpCode.Clear
  cboEmpCode.Refresh
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  
  If chkLeft.Value = 1 Then
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND ((MLeave = 1) or (MLeft = 1)) AND (WStatus = '" & FrameCategory.Tag & "'));"
  Else
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
              & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0)) AND (WStatus='" & FrameCategory.Tag & "');"
  End If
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

Private Sub cmdAdd_Click()
    Dim strStatus As String

    If Len(cboEmpCode) = 0 Or Len(cboToCode) = 0 Then
      MsgBox "Select Emp Code", vbInformation, cnstMsgInfo
      cboEmpCode.SetFocus
      Exit Sub
    End If

    If cboEmpCode.Text = cboToCode.Text Then
      lstEmpCode.AddItem cboEmpCode.Text
      txtTotal.Text = CStr(lstEmpCode.ListCount)
      Exit Sub
    End If

    Set r = New ADODB.Recordset
    If chkLeft.Value = 1 Then
      StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "') AND ((MLeave = 1) OR (MLeft = 1)) AND (WStatus = '" & FrameCategory.Tag & "'))" _
                & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
    Else
      StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='" & cboDept.Text & "')" _
                & " AND ([Section]='" & cboSubDept.Text & "') AND (MLeave=0) AND (MLeft=0) AND (WStatus = '" & FrameCategory.Tag & "'))" _
                & " GROUP BY EmployeeCode HAVING EmployeeCode Between '" & cboEmpCode.Text & "' And '" & cboToCode.Text & "';"
    End If
    r.Open StrRecord, MainConn, adOpenStatic
    If r.EOF = False And r.BOF = False Then
      Do Until r.EOF
        lstEmpCode.AddItem r![EmployeeCode]
        txtTotal.Text = CStr(lstEmpCode.ListCount)
        r.MoveNext
      Loop
    End If
    r.Close
    Set r = Nothing
End Sub

Private Sub cmdClose_Click()
  If MsgBox("Are you sure to Close", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
  Unload Me
End Sub

Private Sub cmdJoinLetter_Click()

Dim intOpenRate As Integer

If Len(cboEmpCode) = 0 Then
  MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
  cboEmpCode.SetFocus
  Exit Sub
End If

On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
MainComm.Execute


If strStatus = "F" Or strStatus = "W" Then

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,PreAddress,PerAddress,JoiningDate,Department,Section," _
      & " Designation,OpenRate,OpenGrade,ComName,Address) SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName," _
      & " Employee_Information.MothersName,Employee_Information.HusbandName,Employee_Information.PreAddress,Employee_Information.PerAddress,Employee_Information.JoiningDate," _
      & " Employee_Information.Department,Employee_Information.Section,Employee_Information.Designation,Employee_Information.OpenRate,Employee_Information.WStatus," _
      & " Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID" _
      & " WHERE (((Employee_Information.EmployeeCode)='" & cboEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ")) AND ((Employee_Information.WSTATUS)IN ('W','F'));"
MainComm.Execute

ElseIf strStatus = "S" Or strStatus = "J" Then

MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Temp_Emp_Detail_Info(EmpCode,Name,FathersName,MothersName,HusbandName,PreAddress,PerAddress,JoiningDate,Department,Section," _
      & " Designation,OpenRate,OpenGrade,ComName,Address) SELECT Employee_Information.EmployeeCode,Employee_Information.Name,Employee_Information.FathersName," _
      & " Employee_Information.MothersName,Employee_Information.HusbandName,Employee_Information.PreAddress,Employee_Information.PerAddress,Employee_Information.JoiningDate," _
      & " Employee_Information.Department,Employee_Information.Section,Employee_Information.Designation,Employee_Information.OpenRate,Employee_Information.WStatus," _
      & " Company_Information.Name,Company_Information.Address FROM Company_Information INNER JOIN Employee_Information ON Company_Information.ID = Employee_Information.ComID" _
      & " WHERE (((Employee_Information.EmployeeCode)='" & cboEmpCode.Text & "') AND ((Employee_Information.ComID)=" & CompanyID & ")) AND ((Employee_Information.WSTATUS)IN ('S','J'));"
MainComm.Execute




End If








intOpenRate = 0
StrRecord = "SELECT OpenGrade,OpenRate FROM Temp_Emp_Detail_Info;"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  If r![OpenGrade] = "W" Or boJRMgt = True Then intOpenRate = r![OpenRate]
End If
r.Close

MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrBasic=[OpenRate]*" & V_rateBasic / 100 & ",Remarks='" & ConvertToWords(intOpenRate) & "';"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrHRent=[CurrBasic]*" & V_rateHRent / 100 & ",CurrMedical=0,OpenSPAllow=0;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrMedical=150,OpenSPAllow=100 WHERE OpenRate>1499;"
MainComm.Execute
MainComm.CommandText = "SET NOCOUNT ON UPDATE Temp_Emp_Detail_Info SET CurrSPAllow=[OpenRate]-([CurrBasic]+[CurrHRent]+[CurrMedical]+[OpenSPAllow]);"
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
    
If CompanyID = 1 Then
Set Report = Appl.OpenReport(ReportPath & "join letter PJL.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "join letter PJL.rpt"
ElseIf CompanyID = 2 Or CompanyID = 2 = 5 Then
Set Report = Appl.OpenReport(ReportPath & "join letter J2L.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "join letter J2L.rpt"
ElseIf CompanyID = 3 Then
Set Report = Appl.OpenReport(ReportPath & "join letter PAL.rpt")
'  CrystalReport1.ReportFileName = ReportPath + "join letter PAL.rpt"
End If
Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'CrystalReport1.PrintReport

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
MainComm.Execute

Screen.MousePointer = vbDefault
Set r = Nothing
End Sub
Private Sub cmdPrint_Click()


    If optWorker.Value = True Then
        strStatus = "W"
    ElseIf optStaff.Value = True Then
        strStatus = "F"
    ElseIf optJrMgt.Value = True Then
        strStatus = "J"
    ElseIf optSrMgt.Value = True Then
        strStatus = "S"
    End If
    If Len(cboEmpCode) = 0 Then
        MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
        cboEmpCode.SetFocus
        Exit Sub
    End If

    On Error GoTo ErrorHandler
'    Screen.MousePointer = vbHourglass
    
  Set r = New ADODB.Recordset
Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500
    

    

         MainComm.CommandText = " Delete from Temp_Employee_Information_Cause "
          MainComm.Execute
         
          MainComm.CommandText = " Insert into Temp_Employee_Information_Cause SELECT Name, FathersName,HusbandName, Designation,EmployeeCode, Section, PerAddress, PreAddress, ComID FROM   Employee_Information where EmployeeCode ='" & cboEmpCode.Text & "'"
          MainComm.Execute
          
          
         
    
    
    
    
    
ErrorHandler:
    If Err.Number <> 0 Then
        MsgBox Err.Description, vbCritical, cnstMsgErDB

        Screen.MousePointer = vbDefault
        Err.Number = 0
        Exit Sub
    End If
    
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    If Chkshowcause.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "\Report_ShowCause_Bangla_1.rpt")
    ElseIf Chkshowcause2.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "\Report_ShowCause_Bangla_2_1.rpt")
    ElseIf Chkshowcause2_2.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "\Report_ShowCause_Bangla_2_2.rpt")
    ElseIf Chkshowcause3.Value = 1 Then
    Set Report = Appl.OpenReport(ReportPath & "\Report_ShowCause_Bangla_3.rpt")
    Else
    Set Report = Appl.OpenReport(ReportPath & "\emp detail information.rpt")
    End If
    

    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
    
    
'    CrystalReport1.ReportFileName = ReportPath + "emp detail information.rpt"
'    CrystalReport1.PrintReport
    
    MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Employee_Information_Cause;"
    MainComm.Execute

    Screen.MousePointer = vbDefault
    Set r = Nothing
End Sub



Private Sub cmdRemove_Click()
    If lstEmpCode.ListIndex >= 0 Then
        lstEmpCode.RemoveItem (lstEmpCode.ListIndex)
        txtTotal.Text = CStr(lstEmpCode.ListCount)
    End If
End Sub

Private Sub cmdRemoveAll_Click()
    lstEmpCode.Clear
    txtTotal.Text = ""
End Sub


Private Sub cmdShow_Click()
   ' If strUserlogvar <> cnstUserlogvar Then Exit Sub
        optJrMgt.Enabled = True
        optSrMgt.Enabled = True
   
End Sub

Private Sub cmdSave_Click()


  If Len(cboEmpCode) = 0 Then
    MsgBox "Select Employee Code", vbInformation, cnstMsgInfo
    cboEmpCode.SetFocus
    Exit Sub
  End If
  
  
If MsgBox("Are you sure to Save", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

On Error GoTo ErrorHandler


Set MainComm = New ADODB.Command
MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans


  MainComm.CommandText = "SET NOCOUNT ON DELETE FROM tblEmpShowCase WHERE ((EmpCode = '" & cboEmpCode.Text & "') AND (ComId = " & CompanyID & "));"
  MainComm.Execute

  MainComm.CommandText = "SET NOCOUNT ON INSERT INTO tblEmpShowCase(ComId,EmpCode,AbsentDate,ShowCause1Date,ShowCause2Date,EnquiryDate,ShowCause3Date,EnquiryBy1,EnquiryBy2) VALUES(" & CompanyID & ",'" & cboEmpCode.Text & "','" & txtAbsentDate.Text & "','" & txtShowCause1Date.Text & "','" & txtShowCause2Date.Text & "','" & txtEnquiryDate.Text & "','" & txtShowCause3Date.Text & "','" & cboEmpCodeEnquiry1.Text & "','" & cboEmpCodeEnquiry2.Text & "');"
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

MsgBox "Updated Successfully", vbInformation, "Confirmation"
End Sub

Private Sub Form_Load()
  MDIfrmMain.lblCaption.Caption = "Report - Employee Details"
  If boJRMgt = True Then MDIfrmMain.lblCaption.Caption = MDIfrmMain.lblCaption.Caption + " - JR"
  DeptName cboDept
  ' prcConReport CrystalReport1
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

'  If boSRMgt = False And CompanyID = 1 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 7 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    ElseIf boSRMgt = False And CompanyID = 3 Then
'        optJrMgt.Enabled = False
'        optSrMgt.Enabled = False
'    End If


  cboEmpCodeEnquiry1.Clear
  cboEmpCodeEnquiry2.Clear
  
  Screen.MousePointer = vbHourglass
  Set r = New ADODB.Recordset
  
 
    StrRecord = "SELECT EmployeeCode FROM Employee_Information WHERE ((ComID=" & CompanyID & ") AND (Department='HR & ADMIN')" _
              & " AND ([Section]='HR') AND (MLeave=0) AND (MLeft=0)) AND (WStatus IN ('S','J'));"

  r.Open StrRecord, MainConn, adOpenStatic
  If r.EOF = False And r.BOF = False Then
    Do Until r.EOF
       cboEmpCodeEnquiry1.AddItem r![EmployeeCode]
       cboEmpCodeEnquiry2.AddItem r![EmployeeCode]
       
       
       
     
      r.MoveNext
    Loop
  End If
  r.Close
  Screen.MousePointer = vbDefault
  Set r = Nothing
  
 
End Sub
Private Sub Form_Unload(Cancel As Integer)
  boJRMgt = False
  MDIfrmMain.lblCaption.Caption = ""
  Set frmRptEmpDetailInfo = Nothing
End Sub

Private Sub optStaff_Click()
    FrameCategory.Tag = "F"
  
End Sub
Private Sub optJrMgt_Click()
    FrameCategory.Tag = "J"
 
End Sub
Private Sub optSrMgt_Click()
    FrameCategory.Tag = "S"

End Sub
Private Sub optWorker_Click()
    FrameCategory.Tag = "W"
 
End Sub

Private Sub txtAbsentDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub

Private Sub txtShowCause1Date_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


Private Sub txtShowCause2Date_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub



Private Sub txtEnquiryDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub



Private Sub txtShowCause3Date_KeyDown(KeyCode As Integer, Shift As Integer)
    Call prcMoveTab(KeyCode)
End Sub


Private Sub txtAbsentDate_LostFocus()
  If Len(txtAbsentDate) = 0 Then Exit Sub
  txtAbsentDate.Text = FormatDate(txtAbsentDate)
End Sub


Private Sub txtShowCause1Date_LostFocus()
  If Len(txtShowCause1Date) = 0 Then Exit Sub
  txtShowCause1Date.Text = FormatDate(txtShowCause1Date)
End Sub



Private Sub txtShowCause2Date_LostFocus()
  If Len(txtShowCause2Date) = 0 Then Exit Sub
  txtShowCause2Date.Text = FormatDate(txtShowCause2Date)
End Sub


Private Sub txtEnquiryDate_LostFocus()
  If Len(txtEnquiryDate) = 0 Then Exit Sub
  txtEnquiryDate.Text = FormatDate(txtEnquiryDate)
End Sub


Private Sub txtShowCause3Date_LostFocus()
  If Len(txtShowCause3Date) = 0 Then Exit Sub
  txtShowCause3Date.Text = FormatDate(txtShowCause3Date)
End Sub
