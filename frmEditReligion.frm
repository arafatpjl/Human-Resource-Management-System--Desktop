VERSION 5.00
Begin VB.Form frmEditReligion 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3705
   ClientLeft      =   6150
   ClientTop       =   1305
   ClientWidth     =   4290
   ControlBox      =   0   'False
   Icon            =   "frmEditReligion.frx":0000
   LinkTopic       =   "frmledgercreate"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3705
   ScaleWidth      =   4290
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C000&
      Caption         =   "&Delete"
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
      Left            =   360
      TabIndex        =   3
      Top             =   3120
      Width           =   1695
   End
   Begin VB.ComboBox cboReligion 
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
      Left            =   360
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1440
      Width           =   3615
   End
   Begin VB.TextBox txtNewName 
      Appearance      =   0  'Flat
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
      Left            =   360
      MaxLength       =   15
      TabIndex        =   1
      Top             =   2280
      Width           =   3615
   End
   Begin VB.CommandButton cmdsave 
      BackColor       =   &H00C0C000&
      Caption         =   "&Update"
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
      Left            =   2160
      TabIndex        =   2
      Top             =   3120
      Width           =   1815
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   8
      Top             =   2760
      Width           =   4335
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "Edit Religion"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   195
      TabIndex        =   7
      Top             =   240
      Width           =   1965
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Height          =   975
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   4335
   End
   Begin VB.Label Label3 
      Caption         =   "Type New Name"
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
      Left            =   360
      TabIndex        =   5
      Top             =   1920
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Select Religion What You want to Modify"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   1080
      Width           =   3495
   End
End
Attribute VB_Name = "frmEditReligion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdDelete_Click()

If cboReligion.Text = "" Then
  MsgBox "Select Name of Religion", vbInformation, cnstMsgInfo
  cboReligion.SetFocus
  Exit Sub
End If

If MsgBox("Are You sure to Delete", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then
  Exit Sub
End If

Set r = New ADODB.Recordset

StrRecord = "SELECT Religion FROM Employee_Information WHERE ComID=" & CompanyID & " AND Religion='" & cboReligion.Text & "';"
r.Open StrRecord, MainConn, adOpenStatic
If r.EOF = False And r.BOF = False Then
  MsgBox "This record cannot be Deleted", vbInformation, cnstMsgInfo
  r.Close
  Exit Sub
End If

Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command

MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Religion WHERE ComID=" & CompanyID & "AND Religion='" & cboReligion.Text & "';"
MainComm.Execute

MainConn.CommitTrans

Screen.MousePointer = vbDefault

MsgBox "Successfully Deleted", vbInformation, cnstMsgInfo

Religion cboReligion
cboReligion.SetFocus

End Sub
Private Sub cmdSave_Click()

If txtNewName.Text = "" Then
  MsgBox "Type New Name of Religion", vbInformation, cnstMsgInfo
  txtNewName.SetFocus
  Exit Sub
End If

If MsgBox("Are You sure to Update", vbQuestion + vbYesNo + vbDefaultButton2, cnstMsgQ) = vbNo Then
  Exit Sub
End If

On Error GoTo ErrorHandler

Screen.MousePointer = vbHourglass

Set MainComm = New ADODB.Command

MainComm.ActiveConnection = MainConn
MainComm.CommandTimeout = 500

MainConn.BeginTrans

MainComm.CommandText = "SET NOCOUNT ON UPDATE Religion SET Religion='" & Trim(txtNewName) & "'" _
           & " WHERE ComID=" & CompanyID & "AND Religion='" & cboReligion.Text & "';"
MainComm.Execute

MainComm.CommandText = "SET NOCOUNT ON UPDATE Employee_Information SET Religion='" & Trim(txtNewName) & "'" _
           & " WHERE ComID=" & CompanyID & "AND Religion='" & cboReligion.Text & "';"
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

Screen.MousePointer = vbDefault

MsgBox "Successfully Updated", vbInformation, cnstMsgInfo

txtNewName.Text = ""
Religion cboReligion
cboReligion.SetFocus

End Sub
Private Sub Form_Load()

Religion cboReligion

End Sub
Private Sub Form_Unload(Cancel As Integer)
  Set frmEditReligion = Nothing
End Sub
Private Sub txtNewName_KeyPress(KeyAscii As Integer)
  SingleCodeFunc KeyAscii
End Sub
Private Sub txtNewName_LostFocus()

Screen.MousePointer = vbHourglass

If txtNewName.Text <> "" Then
  txtNewName.Text = UCase(txtNewName.Text)
    
  Set r = New ADODB.Recordset

  StrRecord = "SELECT Religion FROM Religion WHERE ComID=" & CompanyID & " AND Religion='" & Trim(txtNewName) & "';"

  r.Open StrRecord, MainConn, adOpenStatic
  
  If r.EOF = False And r.BOF = False Then
    MsgBox "Duplicate Name", vbInformation, cnstMsgInfo
    txtNewName.SetFocus
  End If
End If

Screen.MousePointer = vbDefault

End Sub
