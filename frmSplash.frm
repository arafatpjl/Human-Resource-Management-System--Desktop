VERSION 5.00
Begin VB.Form frmSplash 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3302
   ClientLeft      =   221
   ClientTop       =   1378
   ClientWidth     =   7462
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   FillStyle       =   0  'Solid
   ForeColor       =   &H00B37102&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3302
   ScaleWidth      =   7462
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   3405
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   7485
      Begin VB.TextBox txtYear 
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
         IMEMode         =   3  'DISABLE
         Left            =   3240
         MaxLength       =   4
         TabIndex        =   0
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label lblNHTH 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NHT HOLDINGS LTD."
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Left            =   2820
         MouseIcon       =   "frmSplash.frx":0000
         MousePointer    =   99  'Custom
         TabIndex        =   11
         Top             =   2160
         Width           =   1785
      End
      Begin VB.Label lblHUAL 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "H.U. ACCESSORIES LTD."
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Left            =   90
         MouseIcon       =   "frmSplash.frx":030A
         MousePointer    =   99  'Custom
         TabIndex        =   13
         Top             =   2160
         Width           =   2535
      End
      Begin VB.Label lblNHTF 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NHT FASHIONS LTD."
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Left            =   5520
         MouseIcon       =   "frmSplash.frx":0614
         MousePointer    =   99  'Custom
         TabIndex        =   12
         Top             =   2160
         Width           =   1710
      End
      Begin VB.Label lblNorm 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "M/S. NORM OUTFIT & ACCESSORIES LTD."
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Left            =   120
         MouseIcon       =   "frmSplash.frx":091E
         MousePointer    =   99  'Custom
         TabIndex        =   10
         Top             =   2160
         Visible         =   0   'False
         Width           =   2430
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DATA YEAR :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Index           =   2
         Left            =   2040
         TabIndex        =   9
         Top             =   1080
         Width           =   1065
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "EMPLOYEE MANAGEMENT SYSTEM"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   18.34
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   435
         Left            =   780
         TabIndex        =   8
         Top             =   120
         Width           =   5775
      End
      Begin VB.Label lblALL 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ALL COMPANY"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Left            =   5550
         MouseIcon       =   "frmSplash.frx":0C28
         MousePointer    =   99  'Custom
         TabIndex        =   6
         Top             =   1875
         Width           =   1365
      End
      Begin VB.Label lblNZN 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NZN GROUP OF COMPANIES"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Left            =   2790
         MouseIcon       =   "frmSplash.frx":0F32
         MousePointer    =   99  'Custom
         TabIndex        =   5
         Top             =   1875
         Width           =   2385
      End
      Begin VB.Label lblPAL 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PACIFIC ACCESSORIES LTD"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Left            =   150
         MouseIcon       =   "frmSplash.frx":123C
         MousePointer    =   99  'Custom
         TabIndex        =   4
         Top             =   1875
         Width           =   2265
      End
      Begin VB.Label lblUJL 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "UNIVERSAL JEANS LIMITED."
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Left            =   120
         MouseIcon       =   "frmSplash.frx":1546
         MousePointer    =   99  'Custom
         TabIndex        =   3
         Top             =   1515
         Width           =   2340
      End
      Begin VB.Label lblJ2L 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "JEANS 2000 LIMITED."
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Left            =   5550
         MouseIcon       =   "frmSplash.frx":1850
         MousePointer    =   99  'Custom
         TabIndex        =   2
         Top             =   1515
         Width           =   1725
      End
      Begin VB.Label lblPJL 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PACIFIC JEANS LIMITED."
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E26101&
         Height          =   225
         Left            =   2790
         MouseIcon       =   "frmSplash.frx":1B5A
         MousePointer    =   99  'Custom
         TabIndex        =   1
         Top             =   1515
         Width           =   2040
      End
      Begin VB.Line Line4 
         BorderColor     =   &H00E26101&
         BorderWidth     =   3
         X1              =   0
         X2              =   8520
         Y1              =   2520
         Y2              =   2520
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00E26101&
         BorderWidth     =   3
         X1              =   -870
         X2              =   7650
         Y1              =   675
         Y2              =   675
      End
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
NOTESTAFF = 0
txtYear.Text = Format(Date, "YYYY")
Call ConnectDatabase
Set R1 = New ADODB.Recordset
StrRecord = "Select ComId,UJL,J2L,PAL,NORM,NHTH,NHTF,HUAL from sys_Configure_Status Where IDNo='" & getComVolID & "' ;"
R1.Open StrRecord, MainConn, adOpenStatic
If R1.RecordCount > 0 Then
Dim logID As Integer
For i = 1 To 8
    If i = 1 Then
    logID = R1!ComID
    ElseIf i = 2 Then
    logID = R1!UJL
    ElseIf i = 3 Then
    logID = R1!J2L
    ElseIf i = 4 Then
    logID = R1!PAL
    ElseIf i = 5 Then
    logID = R1!NORM
    ElseIf i = 6 Then
    logID = R1!NHTH
    ElseIf i = 7 Then
    logID = R1!NHTF
    ElseIf i = 8 Then
    logID = R1!HUAL
    End If
    
    If logID = 1 Then
        lblPJL.Enabled = True

    ElseIf logID = 3 Then
        lblPAL.Enabled = True

    ElseIf logID = 4 Then
        lblNZN.Enabled = True

    ElseIf logID = 5 Then
        lblJ2L.Enabled = True

    ElseIf logID = 7 Then
        lblUJL.Enabled = True

    ElseIf logID = 8 Then
        lblALL.Enabled = True
    
    ElseIf logID = 21 Then
        lblNorm.Enabled = True
        
    ElseIf logID = 14 Then
        lblNHTH.Enabled = True
        
    ElseIf logID = 13 Then
        lblNHTF.Enabled = True
    
    ElseIf logID = 15 Then
        lblHUAL.Enabled = True
        
End If

Next i
Else
MsgBox "Please Contact Software Vendor..", vbCritical, "ERROR"
Exit Sub
End If

R1.Close
Set R1 = Nothing

End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmSplash = Nothing
End Sub

Private Sub Frame1_DblClick()
    Unload Me
End Sub

Private Sub lblALL_Click()
    PeriodYear = txtYear.Text
    Frame1.Tag = lblALL.Caption
    Call PrcCompanyLogIn
    frmUserLogin.Show
    Unload frmSplash

End Sub

Private Sub lblHUAL_Click()
    PeriodYear = txtYear.Text
    Frame1.Tag = lblHUAL.Caption
    strComNameTxt = Frame1.Tag
    Call PrcCompanyLogIn
    frmUserLogin.Show
    'MDIfrmMain.lblcmp.Caption = "Universal Jeans Ltd."
    Unload frmSplash
End Sub

Private Sub lblJ2L_Click()
    PeriodYear = txtYear.Text
    Frame1.Tag = lblJ2L.Caption
    strComNameTxt = Frame1.Tag
    Call PrcCompanyLogIn
    frmUserLogin.Show
    'MDIfrmMain.lblcmp.Caption = "Jeans 2000 Ltd."
    Unload frmSplash
End Sub

Private Sub lblNHTF_Click()
PeriodYear = txtYear.Text
    Frame1.Tag = lblNHTF.Caption
    strComNameTxt = Frame1.Tag
    Call PrcCompanyLogIn
    frmUserLogin.Show
    'MDIfrmMain.lblcmp.Caption = "Pacific Accessories Ltd."
    Unload frmSplash
End Sub

Private Sub lblNHTH_Click()
PeriodYear = txtYear.Text
    Frame1.Tag = lblNHTH.Caption
    strComNameTxt = Frame1.Tag
    Call PrcCompanyLogIn
    frmUserLogin.Show
    'MDIfrmMain.lblcmp.Caption = "Pacific Accessories Ltd."
    Unload frmSplash
End Sub

Private Sub lblNorm_Click()
 PeriodYear = txtYear.Text
    Frame1.Tag = lblNorm.Caption
    strComNameTxt = Frame1.Tag
    Call PrcCompanyLogIn
    frmUserLogin.Show
    'MDIfrmMain.lblcmp.Caption = "Pacific Accessories Ltd."
    Unload frmSplash
End Sub

Private Sub lblNZN_Click()
     PeriodYear = txtYear.Text
    Frame1.Tag = lblNZN.Caption
    Call PrcCompanyLogIn
    frmUserLogin.Show
    Unload frmSplash
End Sub

Private Sub lblPAL_Click()
    PeriodYear = txtYear.Text
    Frame1.Tag = lblPAL.Caption
    strComNameTxt = Frame1.Tag
    Call PrcCompanyLogIn
    frmUserLogin.Show
    'MDIfrmMain.lblcmp.Caption = "Pacific Accessories Ltd."
    Unload frmSplash
End Sub

Private Sub lblPJL_Click()
    PeriodYear = txtYear.Text
    Frame1.Tag = lblPJL.Caption
    strComNameTxt = Frame1.Tag
    Call PrcCompanyLogIn
    Load frmUserLogin
    frmUserLogin.Refresh
    frmUserLogin.Show
    'MDIfrmMain.lblcmp.Caption = "Pacific Jeans Ltd."
    Unload frmSplash
    
End Sub

Private Sub lblUJL_Click()
    PeriodYear = txtYear.Text
    Frame1.Tag = lblUJL.Caption
    strComNameTxt = Frame1.Tag
    Call PrcCompanyLogIn
    frmUserLogin.Show
    'MDIfrmMain.lblcmp.Caption = "Universal Jeans Ltd."
    Unload frmSplash
End Sub
Public Function PrcCompanyLogIn()
On Error GoTo ErrorHandler
Screen.MousePointer = vbHourglass

Set r = New ADODB.Recordset
StrRecord = "SELECT * FROM Company_Information WHERE Name='" & Frame1.Tag & "';"
r.Open StrRecord, MainConn, adOpenStatic
        WSName = r("ServerName").Value
        WDBName = r("DBName").Value
        WDBPrefix = r("DBPrefix").Value
        StrComName = r("Name").Value
        ReportPath = r("ReportPath").Value
        bytCompID = r("ID").Value
        
        NameBangla = r("NameBangla").Value
        AddressBangla = r("AddressBangla").Value
        
        If r("SignedBy").Value <> "" Then
        SignedBy = r("SignedBy").Value
        End If
          

    isPrimaryDB = False
    Call ConnectDatabase
    MDIfrmMain.lblName.Caption = r("ID").Value
'    frmUserLogin.Show
'    Unload frmSplash
Exit Function
ErrorHandler:
    MsgBox Err.Description, vbCritical, cnstMsgErDB
    Screen.MousePointer = vbDefault
    MainConn.RollbackTrans
r.Close
Set r = Nothing
End Function

Private Sub txtYear_GotFocus()
    Call fncGotFocus(txtYear)
End Sub


Private Sub txtYear_KeyPress(KeyAscii As Integer)
Call DateFunc(KeyAscii)
End Sub

Private Sub txtYear_LostFocus()
    If txtYear.Text = "" Then Exit Sub
    txtYear.Text = Trim(txtYear.Text)
''    If CInt(txtYear.Text) < 2001 Or CInt(txtYear.Text) > 2015 Then
''        MsgBox "Data Year must be between '2001' and '2015'", vbInformation, cnstMsgInfo
''        txtYear.SetFocus
''    End If
End Sub
