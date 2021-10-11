VERSION 5.00
Begin VB.Form frmRecallEmployee 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5720
   ClientLeft      =   1885
   ClientTop       =   1950
   ClientWidth     =   5239
   ControlBox      =   0   'False
   Icon            =   "frmRecallEmployee.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5720
   ScaleWidth      =   5239
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   4185
      Left            =   150
      TabIndex        =   17
      Top             =   690
      Width           =   4935
      Begin VB.TextBox txtDiscDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Height          =   285
         Left            =   2100
         TabIndex        =   10
         Top             =   3360
         Width           =   1845
      End
      Begin VB.TextBox MLDate 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2100
         TabIndex        =   7
         Top             =   2520
         Width           =   1845
      End
      Begin VB.TextBox txtEmpName 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   1020
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   2
         ToolTipText     =   "Employee Name"
         Top             =   780
         Width           =   3705
      End
      Begin VB.TextBox txtJoiningDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         TabIndex        =   4
         Top             =   1620
         Width           =   1845
      End
      Begin VB.TextBox txtDesignation 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         TabIndex        =   3
         Top             =   1200
         Width           =   2655
      End
      Begin VB.Frame Frame7 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   2100
         TabIndex        =   19
         Top             =   2910
         Width           =   1395
         Begin VB.OptionButton optLeftYes 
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
            Height          =   225
            Left            =   0
            TabIndex        =   8
            Top             =   100
            Width           =   615
         End
         Begin VB.OptionButton optLeftNo 
            Caption         =   "No"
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
            Height          =   225
            Left            =   735
            TabIndex        =   9
            Top             =   100
            UseMaskColor    =   -1  'True
            Width           =   615
         End
      End
      Begin VB.Frame Frame6 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   2100
         TabIndex        =   18
         Top             =   2100
         Width           =   1455
         Begin VB.OptionButton optLVNo 
            Caption         =   "No"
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
            Height          =   225
            Left            =   735
            TabIndex        =   6
            Top             =   120
            UseMaskColor    =   -1  'True
            Width           =   615
         End
         Begin VB.OptionButton optLVYes 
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
            Height          =   225
            Left            =   0
            TabIndex        =   5
            Top             =   120
            Width           =   615
         End
      End
      Begin VB.TextBox txtEmpCode 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         MaxLength       =   15
         TabIndex        =   0
         ToolTipText     =   "Employee Code"
         Top             =   360
         Width           =   1845
      End
      Begin VB.CommandButton cmdShow 
         BackColor       =   &H00C0C000&
         Caption         =   "&Show"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   4050
         TabIndex        =   1
         Top             =   330
         Width           =   675
      End
      Begin VB.TextBox txtLeftDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Height          =   285
         Left            =   2100
         TabIndex        =   11
         Top             =   3720
         Width           =   1845
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         Caption         =   "Effecting Date"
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
         TabIndex        =   36
         Top             =   2520
         Width           =   1515
      End
      Begin VB.Label Label14 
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
         Left            =   1800
         TabIndex        =   35
         Top             =   2520
         Width           =   255
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         Caption         =   "Discontinue Date"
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
         TabIndex        =   34
         Top             =   3360
         Width           =   1515
      End
      Begin VB.Label Label10 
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
         Left            =   1800
         TabIndex        =   33
         Top             =   3360
         Width           =   255
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "Finally Left Date"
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
         TabIndex        =   32
         Top             =   3720
         Width           =   1515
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
         Height          =   255
         Left            =   1800
         TabIndex        =   31
         Top             =   3720
         Width           =   255
      End
      Begin VB.Label Label17 
         Caption         =   "Name  : "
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
         TabIndex        =   30
         Top             =   780
         Width           =   675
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
         Left            =   1800
         TabIndex        =   29
         Top             =   360
         Width           =   255
      End
      Begin VB.Label Label9 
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
         Height          =   255
         Left            =   240
         TabIndex        =   28
         Top             =   360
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
         Left            =   1800
         TabIndex        =   27
         Top             =   1215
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
         Left            =   240
         TabIndex        =   26
         Top             =   1215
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
         Index           =   4
         Left            =   1800
         TabIndex        =   25
         Top             =   1635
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
         Left            =   240
         TabIndex        =   24
         Top             =   1635
         Width           =   1335
      End
      Begin VB.Label Label56 
         Caption         =   "Maternity Leave"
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
         Left            =   240
         TabIndex        =   23
         Top             =   2190
         Width           =   1455
      End
      Begin VB.Label Label57 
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
         Left            =   1800
         TabIndex        =   22
         Top             =   2205
         Width           =   255
      End
      Begin VB.Label Label73 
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
         Left            =   1800
         TabIndex        =   21
         Top             =   2985
         Width           =   255
      End
      Begin VB.Label Label74 
         Caption         =   "Finally Left"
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
         Left            =   240
         TabIndex        =   20
         Top             =   2985
         Width           =   1095
      End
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
      Height          =   375
      Left            =   3480
      TabIndex        =   12
      Top             =   5190
      Width           =   1095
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
      Left            =   2040
      TabIndex        =   13
      Top             =   5190
      Width           =   1095
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Height          =   735
      Left            =   -30
      TabIndex        =   16
      Top             =   5010
      Width           =   5295
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Recall Employee from M Leave/Left"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   14.27
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   405
      Left            =   90
      TabIndex        =   15
      Top             =   150
      Width           =   5025
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Height          =   645
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   5295
   End
End
Attribute VB_Name = "frmRecallEmployee"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdShow_Click()
    Call prcBlank
    If Len(txtEmpCode) = 0 Then Exit Sub
    
    Set r = New ADODB.Recordset
    StrRecord = "SELECT Name,Designation,JoiningDate,MLeave,MLeft,LeftDate,MLDate,DiscDate FROM Employee_Information WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
    MainComm.CommandText = StrRecord
    Set r = MainComm.Execute
    If r.EOF = False And r.BOF = False Then
        txtEmpName.Text = r![Name]
        txtDesignation.Text = r![Designation]
        txtJoiningDate.Text = Format(r![JoiningDate], "DD-MMM-YYYY")
        
        If r![MLeave] = True Then optLVYes.Value = True Else optLVNo.Value = True
        If r![MLeft] = True Then optLeftYes.Value = True Else optLeftNo.Value = True
        
        txtLeftDate.Text = IIf(IsNull(r!LeftDate), "", Format(r!LeftDate, "DD-MMM-YYYY"))
        MLDate.Text = IIf(IsNull(r!MLDate), "", Format(r!MLDate, "DD-MMM-YYYY"))
        txtDiscDate.Text = IIf(IsNull(r!DiscDate), "", Format(r!DiscDate, "DD-MMM-YYYY"))
        
    Else
        MsgBox "Record not found", vbInformation, cnstMsgInfo
    End If
    Set r = Nothing
End Sub

Private Sub MLDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub

Private Sub MLDate_LostFocus()
  Call FormatDate(MLDate)
End Sub

Private Sub txtDesignation_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txtDiscDate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtDiscDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub

Private Sub txtDiscDate_LostFocus()
  Call FormatDate(txtDiscDate)
End Sub

Private Sub txtEmpCode_GotFocus()
''    SendKeys "{Home}+{End}"
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
DeleteRow = 2
    If Len(txtEmpCode) = 0 Then
        MsgBox "Type Employee Code.", vbInformation, cnstMsgInfo
        txtEmpCode.SetFocus
    Exit Sub
    End If

    If optLeftYes.Value = True Then
      If Len(txtDiscDate.Text) = 0 Then
          MsgBox "Type Discontinue Date.", vbInformation, cnstMsgInfo
          txtDiscDate.SetFocus
          Exit Sub
        End If
        If Len(txtLeftDate.Text) = 0 Then
          MsgBox "Type Finally Left Date.", vbInformation, cnstMsgInfo
          txtLeftDate.SetFocus
          Exit Sub
        End If
    End If
    If optLVYes.Value = True Then
        If Len(MLDate.Text) = 0 Then
            MsgBox "Type Effecting Date.", vbInformation, cnstMsgInfo
            MLDate.SetFocus
        Exit Sub
        End If
    End If
    
    If MsgBox("Are you sure to Update", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub

    On Error GoTo ErrorHandler
    Screen.MousePointer = vbHourglass
    
    MainConn.BeginTrans
'    If optLVYes.Value = True Then
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeave=1, AttOff='Y', LeftDate = '" & Format(txtLeftDate.Text, cnstDtFrmtQ) & "' WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
'            'MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeave=1, AttOff='Y', LeftDate = null WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
'        ElseIf optLVNo.Value = True Then
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeave=0, AttOff='N', LeftDate = null WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
'        End If
'        MainComm.Execute
'
'        If optLeftYes.Value = True Then
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeft=1,AttOff='Y', LeftDate = '" & Format(txtLeftDate.Text, cnstDtFrmtQ) & "' WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
'        ElseIf optLeftNo.Value = True Then
'            MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeft=0,AttOff='N', LeftDate = Null WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
'        End If
        If optLVYes.Value = True Then
          MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeave=1,AttOff='Y',MLDate='" & Format(MLDate.Text, cnstDtFrmtQ) & "',DeleteRow=" & DeleteRow & ",UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ComID = " & CompanyID & " AND EmployeeCode = '" & txtEmpCode.Text & "';"
          'MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeave=1,AttOff='Y',LeftDate = null WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
        ElseIf optLVNo.Value = True Then
          MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeave=0,AttOff='N',MLDate=null,DeleteRow=" & DeleteRow & ",UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
        End If
        MainComm.Execute

        If optLeftYes.Value = True Then
          MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeft=1,AttOff='Y',LeftDate = '" & Format(txtLeftDate.Text, cnstDtFrmtQ) & "',DiscDate = '" & Format(txtDiscDate.Text, cnstDtFrmtQ) & "',DeleteRow=" & DeleteRow & ",UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
        ElseIf optLeftNo.Value = True Then
          MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET MLeft=0,AttOff='N',LeftDate = Null,DiscDate = Null,DeleteRow=" & DeleteRow & ",UserName='" & strUser & "',UserPass='" & StrPass & "',ComputerName='" & getComName & "',EntryDate='" & Date & "',EntryTime=GETDATE() WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "';"
        End If
        MainComm.Execute
        
        If optLVYes.Value = True Then
          MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Recall_History(Comid,EmpCode,Name,Designation,Joiningdate,MStatus,LStatus,EfDate,UserName,ComName,Entrydate,Entrytime,DiscDate)" _
                & " Select comid,employeecode,name,designation,joiningdate,1,0,'" & Format(MLDate.Text, cnstDtFrmtQ) & "','" & strUser & "','" & getComName & "','" & Date & "',GETDATE(),DiscDate from Employee_Information WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "' ;"
        ElseIf optLVNo.Value = True Then
          MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Recall_History(Comid,EmpCode,Name,Designation,Joiningdate,MStatus,LStatus,EfDate,UserName,ComName,Entrydate,Entrytime,DiscDate)" _
                & " Select comid,employeecode,name,designation,joiningdate,0,0,'" & Format(MLDate.Text, cnstDtFrmtQ) & "','" & strUser & "','" & getComName & "','" & Date & "',GETDATE(),DiscDate from Employee_Information WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "' ;"
        End If
        MainComm.Execute

        If optLeftYes.Value = True Then
          MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Recall_History(Comid,EmpCode,Name,Designation,Joiningdate,MStatus,LStatus,EfDate,UserName,ComName,Entrydate,Entrytime,DiscDate)" _
                & " Select comid,employeecode,name,designation,joiningdate,0,1,'" & Format(txtLeftDate.Text, cnstDtFrmtQ) & "','" & strUser & "','" & getComName & "','" & Date & "',GETDATE(),DiscDate from Employee_Information WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "' ;"
        ElseIf optLeftNo.Value = True Then
          MainComm.CommandText = "SET NOCOUNT ON INSERT INTO Emp_Recall_History(Comid,EmpCode,Name,Designation,Joiningdate,MStatus,LStatus,EfDate,UserName,ComName,Entrydate,Entrytime,DiscDate)" _
                & " Select comid,employeecode,name,designation,joiningdate,0,0,'" & Format(txtLeftDate.Text, cnstDtFrmtQ) & "','" & strUser & "','" & getComName & "','" & Date & "',GETDATE(),DiscDate from Employee_Information WHERE ComID=" & CompanyID & " AND EmployeeCode='" & txtEmpCode.Text & "' ;"
        End If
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

    MsgBox "Successfully Updated", vbInformation, cnstMsgInfo
    Call prcBlank

    txtEmpCode.SetFocus
    Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
    MDIfrmMain.lblCaption.Caption = Me.Caption
    
    Set MainComm = New ADODB.Command
    MainComm.ActiveConnection = MainConn
    MainComm.CommandTimeout = 500
End Sub

'Private Sub Form_Unload(Cancel As Integer)
'  MDIfrmMain.lblCaption.Caption = "Edit Employee Information"
'  Set frmRecallEmployee = Nothing
'End Sub

Private Sub txtEmpCode_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub

Private Sub txtEmpCode_LostFocus()
  txtEmpCode.Text = Trim(UCase(txtEmpCode.Text))
End Sub

Private Sub txtEmpName_GotFocus()
  SendKeys "{Home}+{End}"
End Sub

Private Sub txtJoiningDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub

Private Sub txtLeftDate_GotFocus()
  SendKeys "{Home}+{End}"
End Sub

Private Sub txtLeftDate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtLeftDate_KeyPress(KeyAscii As Integer)
  DateFunc KeyAscii
End Sub

Private Sub txtLeftDate_LostFocus()
  Call FormatDate(txtLeftDate)
End Sub

Private Sub prcBlank()
    txtEmpName.Text = ""
    txtDesignation.Text = ""
    txtJoiningDate.Text = ""
    txtDiscDate.Text = ""
    txtLeftDate.Text = ""
    MLDate.Text = ""
    
    optLVYes.Value = False
    optLVNo.Value = False
    optLeftYes.Value = False
    optLeftNo.Value = False
End Sub
