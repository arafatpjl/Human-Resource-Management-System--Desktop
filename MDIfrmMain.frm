VERSION 5.00
Begin VB.MDIForm MDIfrmMain 
   BackColor       =   &H00808080&
   Caption         =   "EMS - Employee Management System"
   ClientHeight    =   8346
   ClientLeft      =   4407
   ClientTop       =   1911
   ClientWidth     =   11882
   Icon            =   "MDIfrmMain.frx":0000
   LinkTopic       =   "MDIfrmMain"
   LockControls    =   -1  'True
   Moveable        =   0   'False
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Banner1 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   935
      Left            =   0
      ScaleHeight     =   910
      ScaleWidth      =   11856
      TabIndex        =   0
      Top             =   0
      Width           =   11882
      Begin VB.Timer Timer1 
         Interval        =   1000
         Left            =   10560
         Top             =   240
      End
      Begin VB.Label lblcmp 
         BackColor       =   &H00808080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.58
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   240
         TabIndex        =   8
         Top             =   480
         Width           =   3615
      End
      Begin VB.Label lblPassword 
         Alignment       =   2  'Center
         BackColor       =   &H00808080&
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
         Height          =   375
         Left            =   1440
         TabIndex        =   7
         Top             =   80
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lblName 
         Alignment       =   2  'Center
         BackColor       =   &H00808080&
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
         Height          =   375
         Left            =   1800
         TabIndex        =   6
         Top             =   80
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label lblCompanyName 
         Alignment       =   2  'Center
         BackColor       =   &H00808080&
         Caption         =   "COMPANY NAME"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.27
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFF00&
         Height          =   735
         Left            =   1080
         TabIndex        =   5
         Top             =   75
         Width           =   9015
      End
      Begin VB.Label lblCaption 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   14.27
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   375
         Left            =   1080
         TabIndex        =   4
         Top             =   435
         Width           =   9015
      End
      Begin VB.Label lblNumber 
         Alignment       =   2  'Center
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "  "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.83
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   255
         Left            =   10080
         TabIndex        =   3
         Top             =   75
         Width           =   1335
      End
      Begin VB.Label lblDate 
         Alignment       =   2  'Center
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   255
         Left            =   10080
         TabIndex        =   2
         Top             =   315
         Width           =   1335
      End
      Begin VB.Label lblTime 
         Alignment       =   2  'Center
         BackColor       =   &H00808080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   255
         Left            =   10080
         TabIndex        =   1
         Top             =   555
         Width           =   1335
      End
   End
   Begin VB.Menu mnuLogIn 
      Caption         =   "&Log On   "
      Visible         =   0   'False
   End
   Begin VB.Menu mnucomInfor 
      Caption         =   "&Company Information   "
      Visible         =   0   'False
      Begin VB.Menu mnuNew 
         Caption         =   "New Company"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuNext 
         Caption         =   "-"
      End
      Begin VB.Menu mnuOpen 
         Caption         =   "Open Company"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuDataEntry 
      Caption         =   "   &Data Entry   "
      Begin VB.Menu mnuserverfree 
         Caption         =   "Server Free"
      End
      Begin VB.Menu mnuCreateSubDept 
         Caption         =   "Create Sub Dept."
      End
      Begin VB.Menu mnuCreateBusLine 
         Caption         =   "Create Bus Line"
      End
      Begin VB.Menu mnucreateprocess 
         Caption         =   "Create Process"
      End
      Begin VB.Menu mnuEmpDesignation 
         Caption         =   "Create Designation"
      End
      Begin VB.Menu mnuEmpInformation 
         Caption         =   "New Employee Entry"
      End
      Begin VB.Menu mnuUpdateEmployeePicture 
         Caption         =   "Update Employee Picture"
      End
      Begin VB.Menu mnuPayAdvice 
         Caption         =   "Pay Advice"
      End
      Begin VB.Menu mnumgtlateupdate 
         Caption         =   "Mgt. Late Update"
      End
      Begin VB.Menu mnuEmpBudget 
         Caption         =   "Manpower Budget Entry"
      End
      Begin VB.Menu mnuNext9 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEmpAttendance 
         Caption         =   "Employee Attendance"
         Begin VB.Menu mnuUpdateEmployee 
            Caption         =   "Update Employee"
            Visible         =   0   'False
         End
         Begin VB.Menu DE001 
            Caption         =   "-"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuSetAttendID 
            Caption         =   "Set Attendance ID"
         End
         Begin VB.Menu mnuSetAttendOff 
            Caption         =   "Set Attendance Off"
         End
         Begin VB.Menu mnuSetAttendOn 
            Caption         =   "Set Attendance On"
         End
         Begin VB.Menu mnuEmpInOutEntry 
            Caption         =   "In && Out Time Entry"
         End
         Begin VB.Menu mnuInAndOutTimeEntryC 
            Caption         =   "In and  Out Time Entry C"
         End
         Begin VB.Menu mnuOTReqEntry 
            Caption         =   "OT Requisition Entry"
         End
         Begin VB.Menu mnuEmpLeaveEntry 
            Caption         =   "Emp Leave Entry"
         End
         Begin VB.Menu mnuEmpDayOffEntry 
            Caption         =   "Emp Day Off Entry"
         End
         Begin VB.Menu mnuempabsententry 
            Caption         =   "Employee Absent Entry"
         End
         Begin VB.Menu mnuEmpOffOnEntry 
            Caption         =   "Transfer to Night Shift"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuEmpTransferShift 
            Caption         =   "Transfer to Other Shift"
         End
         Begin VB.Menu mnuDailyTransEntry 
            Caption         =   "Daily Transport Entry"
         End
         Begin VB.Menu mnuDailyDinnerEntry 
            Caption         =   "Daily Lunch/Dinner Entry"
         End
         Begin VB.Menu mnuDailyProssEntry 
            Caption         =   "Daily Process Entry"
         End
         Begin VB.Menu mnuEmpExtOTEntry 
            Caption         =   "Emp Extra OT Entry"
         End
         Begin VB.Menu mnuEmpExtDayEntry 
            Caption         =   "Emp Extra Days Entry"
         End
         Begin VB.Menu mnuDinnerAllowance 
            Caption         =   "Dinner Allowance Entry"
         End
         Begin VB.Menu mnuNext13 
            Caption         =   "-"
         End
         Begin VB.Menu mnumonthlydinner 
            Caption         =   "Monthly Dinner Bill"
         End
         Begin VB.Menu mnuRptMonthlyPross 
            Caption         =   "Monthly Attendance"
         End
         Begin VB.Menu mnuMonthlyAttendanceC 
            Caption         =   "Monthly Attendance C"
         End
         Begin VB.Menu mnuNext10 
            Caption         =   "-"
         End
         Begin VB.Menu mnuRptDailyAttendance 
            Caption         =   "Daily Attend. Report"
         End
         Begin VB.Menu mnuDailyAttendReportC 
            Caption         =   "Daily Attend. ReportC"
         End
         Begin VB.Menu mnuRptEmpJobCard 
            Caption         =   "Employee Job Card"
         End
         Begin VB.Menu mnuRptEmpJobCardC 
            Caption         =   "Employee Job Card C"
         End
      End
      Begin VB.Menu mnuNext4 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMonthlyDEntry 
         Caption         =   "Monthly Data Entry"
         Begin VB.Menu mnuMOfficersEntry 
            Caption         =   "Staff"
         End
         Begin VB.Menu mnuStaffC 
            Caption         =   "Staff C"
         End
         Begin VB.Menu mnuMonthlyEntry 
            Caption         =   "Work Force"
         End
         Begin VB.Menu mnuWorkForceC 
            Caption         =   "Work Force C"
         End
         Begin VB.Menu mnuNext8 
            Caption         =   "-"
         End
         Begin VB.Menu mnuMatLBenifit 
            Caption         =   "Mat Leave Benefit"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMaternityLeaveNew 
            Caption         =   "Maternity Leave New"
         End
         Begin VB.Menu mnuBonusEntry 
            Caption         =   "Festival Bonus"
         End
         Begin VB.Menu mnuBonusEntryNew 
            Caption         =   "Festival Bonus New"
         End
         Begin VB.Menu mnuDE0001 
            Caption         =   "-"
         End
         Begin VB.Menu mnuELPayEntry 
            Caption         =   "Earned Leave Pay"
         End
         Begin VB.Menu mnuAdvanceEntry 
            Caption         =   "Emp. Advance Entry"
         End
      End
      Begin VB.Menu mnuNext36 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPaidEntry 
         Caption         =   "Paid && Unpaid Entry"
         Begin VB.Menu mnuSalaryPaidEntry 
            Caption         =   "Salary"
         End
         Begin VB.Menu mnuAdvanceSalary 
            Caption         =   "Advance Salary"
         End
         Begin VB.Menu mnuBonusPaid 
            Caption         =   "Bonus"
         End
         Begin VB.Menu mnuELPaid 
            Caption         =   "Earned Leave"
         End
         Begin VB.Menu mnuResigReqPaid 
            Caption         =   "Resignation"
         End
         Begin VB.Menu mnuNext11 
            Caption         =   "-"
         End
         Begin VB.Menu mnuAbsentEntry 
            Caption         =   "Absent Entry"
         End
      End
      Begin VB.Menu mnuNext37 
         Caption         =   "-"
      End
      Begin VB.Menu mnuLeftAbsentPay 
         Caption         =   "Left && Absent Payment"
      End
      Begin VB.Menu mnuAccountEntry 
         Caption         =   "Employee Account Entry"
      End
      Begin VB.Menu mnuIncrEntry 
         Caption         =   "Increment Entry"
      End
      Begin VB.Menu mnuIncrementUpdate 
         Caption         =   "Temporary Increment Update"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuTemporaryIncrementReport2 
         Caption         =   "Temporary Increment Report"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuTemporaryIncrementReport 
         Caption         =   "Temporary Adjustment Report"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuadjustment 
         Caption         =   "Temporary Adjustment"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Temporary Increment"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuUpdateDesignation 
         Caption         =   "Update Designation "
         Visible         =   0   'False
      End
      Begin VB.Menu mnuTransEmployee 
         Caption         =   "Transfer Employee"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuEmpPromotion 
         Caption         =   "Employee Promotion Entry"
      End
      Begin VB.Menu mnuEmployeeSearch 
         Caption         =   "Employee Search"
      End
   End
   Begin VB.Menu mnuDataEdit 
      Caption         =   "   Data &Edit   "
      Begin VB.Menu mnuEditSubDept 
         Caption         =   "Edit Sub Department"
      End
      Begin VB.Menu mnuEditEmpInformation 
         Caption         =   "Edit Employee Information"
      End
      Begin VB.Menu mnuNext6 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEditMonthlyEntry 
         Caption         =   "Edit Monthly Data Entry"
         Begin VB.Menu mnuEditOfficers 
            Caption         =   "Staff"
         End
         Begin VB.Menu mnuEditWorkForce 
            Caption         =   "Work Force"
         End
         Begin VB.Menu mnuNext25 
            Caption         =   "-"
         End
         Begin VB.Menu mnuEditBonus 
            Caption         =   "Festival Bonus"
         End
         Begin VB.Menu mnuEditELPay 
            Caption         =   "Earned Leave Pay"
         End
         Begin VB.Menu mnuEditAdvanceEntry 
            Caption         =   "Edit Advance Entry"
         End
      End
      Begin VB.Menu mnuNext48 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEditAbsentPayment 
         Caption         =   "Edit Left && Absent Payment"
      End
      Begin VB.Menu mnuEmpResigEntry 
         Caption         =   "Edit Resignation Entry"
      End
      Begin VB.Menu mnuEditIncrEntry 
         Caption         =   "Edit Increment Entry"
      End
      Begin VB.Menu mnuNext49 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPFMemberEntry 
         Caption         =   "New/Edit Emp PF Member"
      End
      Begin VB.Menu mnuTransferEmp 
         Caption         =   "Transfer Employee"
      End
      Begin VB.Menu mnuRecallEmp 
         Caption         =   "Left / Recall Employee"
      End
   End
   Begin VB.Menu mnuExtra 
      Caption         =   "   &Extra   "
      Begin VB.Menu mnuMProcessNew 
         Caption         =   "M Process New"
      End
      Begin VB.Menu mnuMonthlyProcessOT 
         Caption         =   "Monthly Process OT"
      End
      Begin VB.Menu mnuWorkForceOT 
         Caption         =   "Work Force OT"
      End
      Begin VB.Menu mnuEditWorkForceOT 
         Caption         =   "Edit Work Force OT"
      End
      Begin VB.Menu mnuStaffOT 
         Caption         =   "Staff OT"
      End
      Begin VB.Menu mnuEditStaffOT 
         Caption         =   "Edit Staff OT"
      End
      Begin VB.Menu mnuOTJobCard 
         Caption         =   "OT Job Card"
      End
      Begin VB.Menu mnueditleftabsent 
         Caption         =   "Edit left/Absent/Resignation"
      End
      Begin VB.Menu mnuLeftAbsentPayment 
         Caption         =   "Left /Absent/ Resignation Payment"
      End
      Begin VB.Menu mnuSalaryRelatedReportEx 
         Caption         =   "Salary Related Report"
         Begin VB.Menu mnuSalarySheetPaySlipEx 
            Caption         =   "Salary Sheet Pay Slip"
         End
         Begin VB.Menu mnuAcknowofFundPayPktsEx 
            Caption         =   "Acknow. of Fund Pay Pkts"
         End
         Begin VB.Menu mnuMonthlySalarySummary 
            Caption         =   "Monthly Salary Summary"
         End
         Begin VB.Menu mnuMonthlyUnpaidSummaryEx 
            Caption         =   "Monthly Unpaid Summary"
         End
         Begin VB.Menu mnuCompStatementSalaryEx 
            Caption         =   "Comp. Statement (Salary)"
         End
         Begin VB.Menu mnuEmpAdvanceSalarySummaryEx 
            Caption         =   "Emp Advance Salary Summary"
         End
         Begin VB.Menu mnuAcknowofFundPayPktsAdvanceEx 
            Caption         =   "Acknow. of Fund And Pay Pkts Advance"
         End
         Begin VB.Menu mnuLeftAbsentPaymentOT 
            Caption         =   "Left/Absent/ResignationPayment"
         End
      End
      Begin VB.Menu mnuSalaryAndOT 
         Caption         =   "Salary and OT"
      End
      Begin VB.Menu mnuPaidEntryOT 
         Caption         =   "Paid && Unpaid Entry OT"
      End
   End
   Begin VB.Menu mnuReport 
      Caption         =   "   &Report   "
      Begin VB.Menu mnuRptEmpInformation 
         Caption         =   "Employee Information"
         Begin VB.Menu mnuRptJoinLetter 
            Caption         =   "Joining Letter"
         End
         Begin VB.Menu mnuRptEmpInfoDetail 
            Caption         =   "Particular Details"
         End
         Begin VB.Menu mnuRptLVRegister 
            Caption         =   "Leave Register"
         End
         Begin VB.Menu mnuLeaveSummary 
            Caption         =   "Leave Summary"
         End
         Begin VB.Menu mnurpt001 
            Caption         =   "-"
         End
         Begin VB.Menu mnuFingerPrint 
            Caption         =   "FingerPrint Report"
         End
         Begin VB.Menu mnuNext47 
            Caption         =   "-"
         End
         Begin VB.Menu mnurptEmployeeListARA 
            Caption         =   "Employee List (ARA)"
         End
         Begin VB.Menu mnuEmpListShift 
            Caption         =   "Employee List (Shift)"
         End
         Begin VB.Menu mnurptLeftEmployeeList 
            Caption         =   "Left Employee List"
         End
         Begin VB.Menu mnurptServiceLengthInformation 
            Caption         =   "Service Length Information"
         End
         Begin VB.Menu mnuNext29 
            Caption         =   "-"
         End
         Begin VB.Menu mnurptTransferEmployee 
            Caption         =   "Transfer Employee"
         End
         Begin VB.Menu mnuEmpList 
            Caption         =   "Designation Wise List"
         End
         Begin VB.Menu mnuReligionInformation 
            Caption         =   "Religion Wise List"
         End
         Begin VB.Menu mnuDistrictInformation 
            Caption         =   "District Wise List"
         End
         Begin VB.Menu mnuRptMaleFemaleList 
            Caption         =   "Male/Female Wise List"
         End
         Begin VB.Menu mnuRptDollarRateWiseList 
            Caption         =   "Dollar Rate Wise List"
         End
         Begin VB.Menu mnuRptBloodGroupList 
            Caption         =   "Blood Group List"
         End
         Begin VB.Menu mnuRptProcessList 
            Caption         =   "Process wise List"
         End
         Begin VB.Menu mnuNext12 
            Caption         =   "-"
         End
         Begin VB.Menu mnuRptEmpAbsentList 
            Caption         =   "Monthly Absent/Present List"
         End
         Begin VB.Menu mnuRptEmpLeftList 
            Caption         =   "Monthly Med. Leave/Left List"
         End
         Begin VB.Menu mnurptEmployee001 
            Caption         =   "-"
         End
         Begin VB.Menu mnuOvertimeReport 
            Caption         =   "Overtime Report"
         End
         Begin VB.Menu mnurptEmployeeShiftTimeCheck 
            Caption         =   "Employee Shift Time Check"
         End
         Begin VB.Menu mnuAttendanceSummary 
            Caption         =   "Attendance Summary"
         End
      End
      Begin VB.Menu mnuNext44 
         Caption         =   "-"
      End
      Begin VB.Menu mnurptSalary 
         Caption         =   "Salary Related Report "
         Begin VB.Menu mnuSalarySheet 
            Caption         =   "Salary Sheet && Pay Slip"
         End
         Begin VB.Menu mnurptPayPkts 
            Caption         =   "Acknow. of Fund && Pay Pkts"
         End
         Begin VB.Menu mnurptSalary001 
            Caption         =   "-"
         End
         Begin VB.Menu mnuRptSummary 
            Caption         =   "Monthly Salary Summary"
         End
         Begin VB.Menu mnuRptUnpaidSummary 
            Caption         =   "Monthly Unpaid Summary"
         End
         Begin VB.Menu mnurptYearlySalaryUnpaidSummary 
            Caption         =   "Yearly Salary Unpaid Summary"
         End
         Begin VB.Menu mnuCompStatement 
            Caption         =   "Comp. Statement (Salary)"
         End
         Begin VB.Menu mnurptSalary003 
            Caption         =   "-"
         End
         Begin VB.Menu mnurptAdvanceSalary 
            Caption         =   "Emp. Advance Salary"
         End
         Begin VB.Menu mnuAdvanceSalarySummary 
            Caption         =   "Emp. Advance Salary Summary"
         End
         Begin VB.Menu mnurptPayPktsAdvance 
            Caption         =   "Acknow. of Fund && Pay Pkts Advance"
         End
      End
      Begin VB.Menu mnuSalaryRelatedReportC 
         Caption         =   "Salary Related Report C"
         Begin VB.Menu mnuSalarySheetPaySlipC 
            Caption         =   "Salary Sheet && Pay Slip C"
         End
         Begin VB.Menu mnuAcknowofFundPayPktsC 
            Caption         =   "Acknow. of Fund && Pay Pkts C"
         End
         Begin VB.Menu mnurptSalary002 
            Caption         =   "-"
         End
         Begin VB.Menu mnuMonthlySalarySummaryC 
            Caption         =   "Monthly Salary Summary C"
         End
         Begin VB.Menu mnuMonthlyUnpaidSummaryC 
            Caption         =   "Monthly Unpaid Summary C"
         End
         Begin VB.Menu mnuYearlySalaryUnpaidSummaryC 
            Caption         =   "Yearly Salary Unpaid Summary C"
         End
         Begin VB.Menu mnuCompStatementSalaryC 
            Caption         =   "Comp. Statement (Salary) C"
         End
      End
      Begin VB.Menu mnurptBonus 
         Caption         =   "Bonus Related Report"
         Begin VB.Menu mnuRptBonusSheet 
            Caption         =   "Bonus Sheet && Bonus Slip"
         End
         Begin VB.Menu mnurptBonusAcknowPayPkts 
            Caption         =   "Bonus Acknow. of Fund && Pay Pkts"
         End
         Begin VB.Menu mnurptBonus001 
            Caption         =   "-"
         End
         Begin VB.Menu mnuRptBonusSummary 
            Caption         =   "Festival Bonus Summary"
         End
         Begin VB.Menu mnuRptUnpaidSummaryB 
            Caption         =   "Unpaid Bonus Summary"
         End
         Begin VB.Menu mnuLunchBill 
            Caption         =   "Lunch Bill"
         End
      End
      Begin VB.Menu mnurptIncrement 
         Caption         =   "Increment Related Report"
         Begin VB.Menu mnurptIncrementNew 
            Caption         =   "Increment  [New]"
         End
         Begin VB.Menu mnuDot001 
            Caption         =   "-"
         End
         Begin VB.Menu mnuRptIncreInfoDetail 
            Caption         =   "Increment Info. Details"
         End
         Begin VB.Menu mnuRptIncrSummary 
            Caption         =   "Increment Info. Summary"
         End
         Begin VB.Menu mnuadjustmentnew 
            Caption         =   "Adjustment Report"
         End
      End
      Begin VB.Menu mnurpt0001 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRptELSheet 
         Caption         =   "EL Payment Sheet && Slip"
      End
      Begin VB.Menu mnuRptAdvanceSheet 
         Caption         =   "Emp. Advance Sheet"
      End
      Begin VB.Menu mnuNext23 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRptAttenStatus 
         Caption         =   "Workers Attendance Status"
      End
      Begin VB.Menu mnuNext27 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRecruitmentInformation 
         Caption         =   "Recruitment Information"
      End
      Begin VB.Menu mnurptInsurance 
         Caption         =   "Regular / Left Information"
      End
      Begin VB.Menu mnuRptResigSummary 
         Caption         =   "Resignation Summary"
      End
      Begin VB.Menu mnuNext35 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRptLeftAbsentPay 
         Caption         =   "Left && Absent Payment"
      End
      Begin VB.Menu mnuRptMatLBenifit 
         Caption         =   "Maternity Leave Benefit"
      End
      Begin VB.Menu rptMaternityLeaveBenefitNew 
         Caption         =   "Maternity Leave Benefit [New]"
      End
      Begin VB.Menu mnuRptPFInformation 
         Caption         =   "Employee PF Information"
      End
      Begin VB.Menu mnuDot 
         Caption         =   "-"
      End
      Begin VB.Menu mnubuyerleave 
         Caption         =   "Buyer- Employee Leave summary"
      End
      Begin VB.Menu mnunextforanalysis 
         Caption         =   "-"
      End
      Begin VB.Menu mnuanalysismanpowerNew 
         Caption         =   "Analysis Manpower New"
      End
      Begin VB.Menu mnuanalysismanpower 
         Caption         =   "Analysis Manpower"
      End
      Begin VB.Menu mnuEmpAttendReport 
         Caption         =   "Analysis Attendance Report"
      End
      Begin VB.Menu mnuBusStopage 
         Caption         =   "-"
      End
      Begin VB.Menu mnuBusInfo 
         Caption         =   "Bus Related Information"
         Begin VB.Menu mnuBusStopageSub 
            Caption         =   "Bus Stopage"
         End
         Begin VB.Menu mnurptTransportAvailerList 
            Caption         =   "Transport Availer List"
         End
         Begin VB.Menu frmbussummary 
            Caption         =   "Bus Summary"
         End
      End
      Begin VB.Menu mnuaudit 
         Caption         =   "Audit Report"
      End
      Begin VB.Menu mnuProposeOT 
         Caption         =   "OT Proposal Report"
      End
   End
   Begin VB.Menu mnuTools 
      Caption         =   "   Op&tion   "
      Begin VB.Menu mnuDollarRateEntry 
         Caption         =   "Set US Dollar Rate"
      End
      Begin VB.Menu mnuChangePrincipal 
         Caption         =   "Change Salary Principal"
      End
      Begin VB.Menu mnuNext30 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRPrintError 
         Caption         =   "Remove Print Error"
      End
      Begin VB.Menu mnuNext38 
         Caption         =   "-"
      End
      Begin VB.Menu mnuModifyCompany 
         Caption         =   "Modify Company"
      End
      Begin VB.Menu mnuDeleteCom 
         Caption         =   "Delete Company"
      End
      Begin VB.Menu mnuNext46 
         Caption         =   "-"
      End
      Begin VB.Menu mnuOptLockDataEditing 
         Caption         =   "Lock Data Editing"
      End
      Begin VB.Menu mnuNext001 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCreateUser 
         Caption         =   "Create or Modify User"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuSetupPermission 
         Caption         =   "Setup Permission "
         Begin VB.Menu mnuUserCompany 
            Caption         =   "User -> Company"
         End
         Begin VB.Menu mnuUserMenu 
            Caption         =   "User -> Menu"
         End
         Begin VB.Menu mnuUserDept 
            Caption         =   "User -> Department"
         End
      End
      Begin VB.Menu mnuAttendanceBounsAndFoodRate 
         Caption         =   "Attendance Bonus and Food Rate"
      End
   End
   Begin VB.Menu mnuExit 
      Caption         =   "   E&xit   "
      Begin VB.Menu mnuQuit 
         Caption         =   "Exit EMS"
      End
   End
End
Attribute VB_Name = "MDIfrmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub frmOTPaid_Click()
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        frmOTPaidEntry.Show
    End If
End Sub
Private Sub MDIForm_Load()
    Me.BackColor = RGB(0, 120, 170)
    mnucomInfor.Visible = False
    mnuDataEntry.Visible = False
    mnuDataEdit.Visible = False
    mnuExtra.Visible = False
    mnuReport.Visible = False
'    mnuJRMgt.Visible = False
    mnuTools.Visible = False
'    mnuCloseCompany.Visible = False
'    mnuNext58.Visible = False
    MyRPT = 0
    lblCompanyName.Caption = "EMS-EMPLOYEE MANAGEMENT SYSTEM-" & frmSplash.TxtYear & vbNewLine & StrComName & ""
    'Call prcLabel
    Call Timer1_Timer
End Sub
Private Sub prcLabel()
'    lblNumber.Move (MDIfrmMain.width + 1500)
'    lblDate.Move (MDIfrmMain.width + 1500)
'    lblTime.Move (MDIfrmMain.width + 1500)
'    lblCompanyName.Move lblCompanyName.Left, lblCompanyName.Top, Me.width - 500, lblCompanyName.Height
'    lblCaption.Move lblCaption.Left, lblCaption.Top, Me.width - 500, lblCaption.Height
End Sub

Private Sub MDIForm_Resize()
    On Error GoTo ERROR1
ERROR1:
    If Err.Number = 5 Then
    Else
        lblNumber.Move (MDIfrmMain.width - 2000)
        lblDate.Move (MDIfrmMain.width - 2000)
        lblTime.Move (MDIfrmMain.width - 2000)
        lblCompanyName.Move lblCompanyName.Left, lblCompanyName.Top, Me.width - 3500, lblCompanyName.Height
        lblCaption.Move lblCaption.Left, lblCaption.Top, Me.width - 3500, lblCaption.Height
        If WindowState = 0 Then WindowState = 2
    End If
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
On Error Resume Next
    If MainConn.State = 1 Then
        Set MainComm = Nothing
        MainConn.Close
        Set MainConn = Nothing
    End If
        Set MDIfrmMain = Nothing
    End
End Sub

'Private Sub mnuAbout_Click()
'    --frmAbout.Show 1
'End Sub

Private Sub mnuAbsentEntry_Click()
    frmEmpAbsentEntry.Show 1
End Sub

Private Sub mnuAccountEntry_Click()
  frmEmpAccountEntry.Show 1
End Sub

Private Sub mnuAcknowofFundPayPktsAdvanceEx_Click()
    frmRptAdvanceAcknowPayPkts.Show 1
End Sub

Private Sub mnuAcknowofFundPayPktsC_Click()
    frmRptAcknowPayPktsC.Show 1
End Sub

Private Sub mnuAcknowofFundPayPktsEx_Click()
frmRptAcknowPayPktsOT.Show 1
End Sub

Private Sub mnuadjustment_Click()


    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    Set r = New Recordset
    
    MainComm.CommandText = "Select FlagValue from tblIncrementFlag Where WorkingYear = " & PeriodYear & ";"
    Set r = MainComm.Execute
    If r.Fields("FlagValue").Value = 0 Then
        If boSRMgt = True Then boJRMgt = True
        frmadjustmentEdit.Show 1
    Else
        MsgBox "This option is disable now.", vbCritical, App.Title
    End If


End Sub

Private Sub mnuadjustmentnew_Click()
frmrptAdjustmentNew.Show 1
End Sub

Private Sub mnuAdvanceEntry_Click()
    
    frmAdvance.Show 1
End Sub

Private Sub mnuAdvanceSalary_Click()
    frmAdvanceSalaryPaidUnpaid.Show 1, Me
End Sub

Private Sub mnuAdvanceSalarySummary_Click()
    frmRptSummaryAdvance.Show 1
End Sub

Private Sub frmbussummary_Click()
    rptEmpBUSLISTSUMMARY.Show 1
End Sub

Private Sub mnuanalysismanpower_Click()
If CompanyID = 1 Then
    frmManpowerAnalysis.Show 1
    Else
    MsgBox "Report Under Developing...", vbCritical, "Error"
    End If
End Sub

Private Sub mnuanalysismanpowerNew_Click()
    frmManpowerAnalysisNew.Show 1
End Sub

Private Sub mnuAttendanceBounsAndFoodRate_Click()
    frmFoodAttnRate.Show 1
End Sub

Private Sub mnuaudit_Click()
frmRptPOEditDeleteInfo.Show 1
End Sub

Private Sub mnuBonusEntry_Click()
    frmBonusEntry.Show 1
End Sub

Private Sub mnuBonusEntryJR_Click()
    'boJRMgt = True
    'frmBonusEntry.Show 1
End Sub

Private Sub mnuBonusEntryNew_Click()
    frmBonusEntryNew.Show 1, Me
End Sub

Private Sub mnuBonusEntryNewJR_Click()
    'boJRMgt = True
    'frmBonusEntryNew.Show 1, Me
End Sub

Private Sub mnuBonusPaid_Click()
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        frmBonusPaidEntry.Show
    End If
End Sub

Private Sub mnuBusStopageSub_Click()
    frmrptEmployeeListbusStopage.Show 1
End Sub

Private Sub mnubuyerleave_Click()
    frmbuyerleave.Show 1
End Sub

Private Sub mnuChangePrincipal_Click()
    frmChangePrincipal.Show 1
End Sub

Private Sub mnuCloseCompany_Click()
'    For I = 2 To Forms.Count
'        Unload MDIfrmMain.ActiveForm
'    Next I
'    mnucomInfor.Visible = True
'    mnuDataEntry.Visible = False
'    mnuDataEdit.Visible = False
'    mnuExtra.Visible = False
'    mnuReport.Visible = False
'    mnuJRMgt.Visible = False
'    mnuTools.Visible = False
'    mnuCloseCompany.Visible = False
'    mnuNext58.Visible = False
'    lblCompanyName.Caption = "PAYROLL SYSTEM"
'    lblName.Caption = ""
'
'    isPrimaryDB = True
'        Call ConnectDatabase
'    isPrimaryDB = False
End Sub

Private Sub mnuCompStatement_Click()
    frmRptCompStatement.Show 1
End Sub

Private Sub mnuCompStatementSalaryC_Click()
    frmRptCompStatementC.Show 1
End Sub

Private Sub mnuCompStatementSalaryEx_Click()
    frmRptCompStatementOT.Show 1
End Sub

Private Sub mnuCreateBusLine_Click()
    frmCreateBusLine.Show 1
End Sub

Private Sub mnucreateprocess_Click()
frmCreateProcess.Show
End Sub

Private Sub mnuCreateUser_Click()
    frmCreateUser.Show 1
End Sub

Private Sub mnuDailyAttendReportC_Click()
    frmRptEmpAttendanceC.Show 1
End Sub

Private Sub mnuDailyDinnerEntry_Click()
    frmEmpLunDinEntry.Show 1
End Sub

Private Sub mnuDailyProssEntry_Click()
    frmDailyProcessEntryN.Show 1
End Sub

Private Sub mnuDailyTransEntry_Click()
    frmEmpTransportEntry.Show 1
End Sub

Private Sub mnuDeleteCom_Click()
    frmDeleteCompany.Show 1
End Sub

Private Sub mnuDinnerAllowance_Click()
    frmDinnerEntry.Show 1
End Sub

Private Sub mnuDistrictInformation_Click()
    frmRptDistrict.Show 1
End Sub

Private Sub mnuDollarRateEntry_Click()
    frmDollarRateEntry.Show 1
End Sub

Private Sub mnuEditAbsentPayment_Click()
    frmEditLeftWorkerPay.Show 1
End Sub

Private Sub mnuEditAdvanceEntry_Click()
    frmAdvanceEdit.Show 1
End Sub

Private Sub mnuEditBonus_Click()
    frmEditBonus.Show 1
End Sub

Private Sub mnuEditBonusJr_Click()
'    boJRMgt = True
'    frmEditBonus.Show 1
End Sub

Private Sub mnuEditELPay_Click()
    frmEditEmpELPay.Show 1
End Sub

Private Sub mnuEditEmpInfoJR_Click()
'    boJRMgt = True
'    If lblCaption.Caption <> "" Then
'        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
'    Else
'        frmEditEmpInformation.Show
'    End If
End Sub

Private Sub mnuEditEmpInformation_Click()
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        frmEditEmpInformation.Show
    End If
End Sub

Private Sub mnuEditIncrEntry_Click()
    frmEditIncrementEntry.Show 1
End Sub

Private Sub mnuEditIncrEntryJR_Click()
'    boJRMgt = True
'    frmEditIncrementEntry.Show 1
End Sub

Private Sub mnueditleftabsent_Click()
    frmEditLeftWorkerPayOT.Show 1
End Sub

Private Sub mnuEditMonthlyJR_Click()
'    boJRMgt = True
'    If lblCaption.Caption <> "" Then
'        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
'    Else
'        frmEditOfficersEntry.Show
'    End If
End Sub

Private Sub mnuEditOfficers_Click()
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        frmEditOfficersEntry.Show
    End If
End Sub

Private Sub mnuEditSubDept_Click()
    frmEditSubDept.Show 1
End Sub

Private Sub mnuEditWorkForce_Click()
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        frmEditMonthlyEntry.Show
    End If
End Sub

Private Sub mnuELPaid_Click()
    frmELPaidUnpaidEntry.Show
End Sub

Private Sub mnuELPayEntry_Click()
    frmEmpELPayEntry.Show 1
End Sub

Private Sub mnuempabsententry_Click()
  frmrabsentemployee.Show 1
End Sub

Private Sub mnuEmpAttendReport_Click()
'If StrPass = "SOFTPROG" Then
    frmEmpAttendAnalysisReport.Show 1
'    Else
'    MsgBox "Report is underdeveloping...", vbInformation, "Message"
'End If
End Sub

Private Sub mnuEmpDetailsJR_Click()
'    boJRMgt = True
'    frmRptEmpDetailInfo.Show 1
End Sub

Private Sub mnuEmpBudget_Click()
  frmEmpBudgetEntry.Show 1
End Sub
Private Sub mnuEmpDayOffEntry_Click()
  frmEmpDayOffEntry.Show 1
End Sub
Private Sub mnuEmpDesignation_Click()
  frmCreateDesignation.Show 1
End Sub

Private Sub mnuEmpExtDayEntry_Click()
    frmEmpExtraDayEntryN.Show 1
End Sub

Private Sub mnuEmpExtOTEntry_Click()
    frmEmpExtraOTEntryN.Show 1
End Sub

Private Sub mnuEmpInformation_Click()
    boJRMgt = False
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        frmEmpInformation.Show
    End If
End Sub

Private Sub mnuEmpInOutEntry_Click()
    ''frmEmpInOutEntryN.Show 1
End Sub

Private Sub mnuEmpLeaveEntry_Click()
    frmEmpLeaveEntryN.Show 1
End Sub

Private Sub mnuEmpList_Click()
    frmRptEmployeeList.Show 1
End Sub

Private Sub mnuCreateSubDept_Click()
    frmCreateSubDept.Show 1
End Sub

Private Sub mnuEmpListVoot_Click()
    frmVoot.Show 1
End Sub

Private Sub mnuEmpListShift_Click()
  frmrptEMPINFO.Show 1
End Sub

Private Sub mnuEmployeeSearch_Click()
frmSearching.Show 1
End Sub

Private Sub mnuEmpOffOnEntry_Click()
    ''frmEmpShiftNNEntry.Show 1
End Sub

Private Sub mnuEmpPromotion_Click()
frmEmpPromotionEntry.Show
End Sub

Private Sub mnuEmpResigEntry_Click()
    frmResignation.Show 1
End Sub

Private Sub mnuEmpResigEntryJR_Click()
    'boJRMgt = True
    'frmResignation.Show 1
End Sub

Private Sub mnuEmpTrans_Click()
    frmTransferEmployee.Show 1
End Sub

Private Sub mnuEmpTransferShift_Click()
    frmEmpTransferShift.Show 1
End Sub

Private Sub mnuFingerPrint_Click()
 rptEmpFingerPrint.Show 1
End Sub

Private Sub mnuInAndOutTimeEntryC_Click()
    frmEmpInOutEntryC.Show 1
End Sub

Private Sub mnuIncrementUpdate_Click()
    
    Set MainComm = New Command
    MainComm.ActiveConnection = MainConn
    Set r = New Recordset
    
    MainComm.CommandText = "Select FlagValue from tblIncrementFlag Where WorkingYear = " & PeriodYear & ";"
    Set r = MainComm.Execute
    If r.Fields("FlagValue").Value = 0 Then
        If boSRMgt = True Then boJRMgt = True
        frmTempIncrementEdit.Show 1
    Else
        MsgBox "This option is disable now.", vbCritical, App.Title
    End If
End Sub

Private Sub mnuIncrEntry_Click()
    frmIncrementEntry.Show 1
End Sub

Private Sub mnuIncrEntryJR_Click()
    'boJRMgt = True
    'frmIncrementEntry.Show 1
End Sub

Private Sub mnuLeaveSummary_Click()
    frmrptLeaveSummary.Show 1
End Sub

Private Sub mnuLeftAbsentPay_Click()
    frmLeftWorkerPayment.Show 1
End Sub

Private Sub mnuleftabsentpayment_Click()
    frmLeftWorkerPaymentOT.Show
End Sub

Private Sub mnuLeftAbsentPaymentOT_Click()
    frmRptLeftAbsentPaymentOT.Show 1
End Sub

Private Sub mnuLogIn_Click()
    frmLogin.Show 1
End Sub

Private Sub mnuLunchBill_Click()
    frmRptLunchBill.Show 1
End Sub

Private Sub mnuMaternityLeaveNew_Click()
    frmMaternityLeave.Show 1
End Sub

Private Sub mnuMatLBenifit_Click()
    frmMatLeaveBenifitEntry.Show 1
End Sub

Private Sub mnuMatLBenifitJR_Click()
    'boJRMgt = True
    'frmMatLeaveBenifitEntry.Show 1
End Sub

Private Sub mnumgtlateupdate_Click()
If CompanyID = 1 Then
    frmDailyStatus.Show 1
Else
    MsgBox "Under Developing..Please Contact Software Vendor.", vbOKOnly, cnstMsgInfo
End If
End Sub

Private Sub mnuModifyCompany_Click()
    frmModifyCompany.Show 1
End Sub

Private Sub mnuMOfficersEntry_Click()
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        frmMOfficersEntry.Show
    End If
End Sub

Private Sub mnuMonthlyAttendanceC_Click()
    frmMonthlyProcessC.Show 1
End Sub

Private Sub mnumonthlydinner_Click()
frmMonthlyProcessdinner.Show 1
End Sub

Private Sub mnuMonthlyEntry_Click()
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        frmMWorkForceEntry.Show
    End If
End Sub

Private Sub mnuMonthlySheet_Click()
    frmRptOTAndSalarySheet.Show 1
End Sub

Private Sub mnuMonthlySummary_Click()
    frmRptOTAndSalarySummary.Show 1
End Sub

Private Sub mnuMonthlyProcessOT_Click()
    frmMonthlyProcessNOT.Show 1
End Sub

Private Sub mnuMonthlySalarySummary_Click()
    frmRptSummaryOT.Show 1
End Sub

Private Sub mnuMonthlySalarySummaryC_Click()
    frmRptSummaryC.Show 1
End Sub

Private Sub mnuMonthlyUnpaidSummaryC_Click()
    frmRptUnpaidSummary.Show 1
End Sub

Private Sub mnuMonthlyUnpaidSummaryEx_Click()
    frmRptUnpaidSummaryOT.Show 1
End Sub

Private Sub mnuMProcessNew_Click()
'If strUserlogvar <> cnstUserlogvar Then Exit Sub
    frmMonthlyProcessN2.Show 1
End Sub

Private Sub mnunew_Click()
    frmCreateCompany.Show 1
End Sub

Private Sub mnuNewEmpJR_Click()
    boJRMgt = True
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        'frmEmpInformation.Show
    End If
End Sub

Private Sub mnuOpen_Click()
    frmOpenCompany.Show 1
End Sub

Private Sub mnuoptCompanyPermission_Click()
    frmLoginInformation.Show 1
End Sub

Private Sub mnuOptLockDataEditing_Click()
    frmLockDataEditing.Show 1, Me
End Sub

Private Sub mnuOTEditManagement_Click()
    frmEditOTOfficers.Show 1
End Sub

Private Sub mnuOTEditWorkForce_Click()
    frmEditOTWorkForce.Show 1
End Sub

Private Sub mnuOTManagement_Click()
    frmOTOfficersEntry.Show 1
End Sub

Private Sub mnuOTSummary_Click()
    frmRptOTSummary.Show 1
End Sub

Private Sub mnuOTWorkForce_Click()
    frmOTWorkForceEntry.Show 1
End Sub

Private Sub mnuOTJobCard_Click()
''    frmRptEmpJobCardNOT.Show 1
End Sub

Private Sub mnuOTReqEntry_Click()
  frmOTRequisitionEntry.Show 1
End Sub

Private Sub mnuOvertimeReport_Click()
'    frmrptOTCalculationDaily.Show 1, Me
    frmrptOvertime.Show 1, Me
End Sub

Private Sub mnuPaidEntryOT_Click()
    frmWagesPaidEntryOT.Show
End Sub

Private Sub mnuPaidUnpaidAdvanceSalary_Click()
'    boJRMgt = True
'        frmAdvanceSalaryPaidUnpaid.Show 1, Me
'    boJRMgt = False
End Sub

Private Sub mnuPaidUnpaidJR_Click()
'    boJRMgt = True
'    If lblCaption.Caption <> "" Then
'        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
'    Else
'        boJRMgt = True
'        frmPaidUnpaidEntry.Show
'    End If
End Sub

Private Sub mnuPayAdvice_Click()
    frmPayAdviceOfficer.Show 1
End Sub

Private Sub mnuPFMemberEntry_Click()
    frmPFMemberEntry.Show 1
End Sub

Private Sub mnuPFMembersJR_Click()
'    boJRMgt = True
'    If lblCaption.Caption <> "" Then
'        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
'    Else
'        frmPFMemberEntry.Show 1
'    End If
End Sub

Private Sub mnuProcess_Click()
  frmEmpProcessEntry.Show 1
End Sub

Private Sub mnuProposeOT_Click()
    frmRptOTPropose.Show 1
End Sub

Private Sub mnuQuit_Click()
    If MsgBox("Are you sure to Exit", vbQuestion + vbYesNo + vbDefaultButton1, cnstMsgQ) = vbNo Then Exit Sub
    Call MDIForm_Unload(0)
End Sub

Private Sub mnuRecallEmp_Click()
''  frmRecallEmployee.optLVNo.Enabled = False
''  frmRecallEmployee.optLeftNo.Enabled = False
''  Set r = New ADODB.Recordset
''  StrRecord = "SELECT Editstatus,DelStatus FROM Sys_User_Name WHERE UserId='" & bytUserID & "';"
''  r.Open StrRecord, MainConn, adOpenStatic
''  If r![Editstatus] = 1 Then
    frmRecallEmployee.optLVNo.Enabled = True
    frmRecallEmployee.optLeftNo.Enabled = True
''  End If
''  r.Close
  frmRecallEmployee.Show 1
End Sub

Private Sub mnuRecruitmentInformation_Click()
  frmRptRecruitment.Show 1
End Sub

Private Sub mnuReligionInformation_Click()
  frmRptRelegion.Show 1
End Sub

Private Sub mnuResigReqPaid_Click()
  frmRequisitionPaidUnpaid.Show
End Sub

Private Sub mnuRPrintError_Click()
    Screen.MousePointer = vbHourglass
        Set MainComm = New ADODB.Command
        MainComm.ActiveConnection = MainConn
        MainComm.CommandTimeout = 500

        MainConn.BeginTrans
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_District_Information;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Detail_Info;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Information;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Incr_Information;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Recruit_Information;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Religion_Information;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Salary_And_Wages;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Summary_Consolidated;"
            MainComm.Execute
            MainComm.CommandText = "SET NOCOUNT ON DELETE FROM Temp_Emp_Daily_Atten;"
            MainComm.Execute
        MainConn.CommitTrans
    Screen.MousePointer = vbDefault
    MsgBox "Successfully Removed Print Error", vbInformation, cnstMsgInfo
End Sub

Private Sub mnurptAdvanceSalary_Click()
   frmrptAdvanceSalary.Show 1, Me
End Sub

Private Sub mnurptAdvanceSalaryJR_Click()
'    boJRMgt = True
'        frmrptAdvanceSalary.Show 1, Me
'    boJRMgt = False
End Sub

Private Sub mnuRptAdvanceSheet_Click()
    ''frmrptAdvance.Show 1
End Sub

Private Sub mnuRptAttenStatus_Click()
    frmRptAttendanceStatus.Show 1
End Sub

Private Sub mnuRptBloodGroupList_Click()
    frmrptBloodGroup.Show 1
End Sub

Private Sub mnurptBonusAcknowPayPkts_Click()
    frmrptAcknowBonusPayPkts.Show 1
End Sub

Private Sub mnuRptBonusSheet_Click()
    frmRptBonusSheet.Show 1
End Sub

Private Sub mnuRptBonusSheetJR_Click()
'    boJRMgt = True
'    frmRptBonusSheet.Show 1
End Sub

Private Sub mnuRptBonusSummary_Click()
    frmRptBonusSummary.Show 1
End Sub

Private Sub mnuRptBonusSummaryJR_Click()
'    boJRMgt = True
'    frmRptBonusSummary.Show 1
End Sub

Private Sub mnuRptCompStatementCon_Click()
    frmRptCompStatementCon.Show 1
End Sub

Private Sub mnuRptDailyAttendance_Click()
''    frmRptEmpAttendanceN.Show 1
End Sub

'Private Sub mnuRptDailyAttendanceT_Click()
'    frmRptEmpAttendanceT.Show 1
'End Sub

Private Sub mnuRptDollarRateWiseList_Click()
    frmRptDollarRateWiseInfo.Show 1
End Sub

Private Sub mnuRptELSheet_Click()
    frmrptELPayment.Show 1
End Sub

Private Sub mnuRptEmpAbsentList_Click()
    frmRptEmpAbsentList.Show 1
End Sub

Private Sub mnuRptEmpInfoDetail_Click()
    frmRptEmpDetailInfo.Show 1
End Sub

Private Sub mnuRptEmpJobCard_Click()
''    frmRptEmpJobCardN.Show 1
End Sub

Private Sub mnuRptEmpJobCardC_Click()
    frmRptEmpJobCardC.Show 1
End Sub

Private Sub mnuRptEmpLeftList_Click()
    frmRptEmpListLeft.Show 1
End Sub

Private Sub mnurptEmployeeListARA_Click()
    frmrptARA.Show 1
End Sub

Private Sub mnurptEmployeeListBlankBusStopage_Click()
    frmrptEmployeeListbusStopage.Show 1
End Sub

Private Sub mnurptEmployeeShiftTimeCheck_Click()
    frmCheckShiftInTime.Show 1
End Sub

Private Sub mnuRptIncreInfoDetail_Click()
    frmRptIncrementDetail.Show 1
End Sub

Private Sub mnurptIncrementNew_Click()
    frmrptIncrementNew.Show 1
End Sub

Private Sub mnurptIncrementNewJR_Click()

'    boJRMgt = True
'        frmrptIncrementNew.Show 1
'    boJRMgt = False
End Sub

Private Sub mnuRptIncrInfoJR_Click()
    boJRMgt = True
    frmRptIncrementDetail.Show 1
End Sub

Private Sub mnuRptIncrSheet_Click()
    frmRptIncrSheet.Show 1
End Sub

Private Sub mnuRptIncrSummary_Click()
    frmRptIncrSummary.Show 1
End Sub

Private Sub mnurptInsurance_Click()
    frmrptInsurance.Show 1
End Sub

Private Sub mnuRptJoinLetter_Click()
    frmRptEmpJoinLetter.Show 1
End Sub

Private Sub mnuRptLeftAbsentPay_Click()
    frmRptLeftAbsentPayment.Show 1
End Sub

Private Sub mnurptLeftEmployeeList_Click()
    frmrptEmployeeLeft.Show 1
End Sub

Private Sub mnuRptLVRegister_Click()
    frmRptEmpLeaveReg.Show 1
End Sub

Private Sub mnuRptMaleFemaleList_Click()
    frmRptMaleFemale.Show 1
End Sub

Private Sub mnuRptMatLBenifit_Click()
    frmRptMatLeaveBenifit.Show 1
End Sub

Private Sub mnuRptMatLBenifitJR_Click()
'    boJRMgt = True
'    frmRptMatLeaveBenifit.Show 1
End Sub

Private Sub mnuRptMonthlyPross_Click()
    frmMonthlyProcessN.Show 1
End Sub

Private Sub mnuRptOTSheet_Click()
    frmRptOTSheetPaySlip.Show 1
End Sub

Private Sub mnuRptOtUnpaidSummary_Click()
    frmRptUnpaidSummaryOT.Show 1
End Sub

Private Sub mnuRptPayPkts_Click()
    frmRptAcknowPayPkts.Show 1
End Sub

Private Sub mnurptPayPktsAdvance_Click()
    frmRptAdvanceAcknowPayPkts.Show 1
End Sub

Private Sub mnuRptPayPktsOT_Click()
    frmRptAcknowPayPktsOT.Show 1
End Sub

Private Sub mnuRptPFInfoJR_Click()
    boJRMgt = True
    frmRptPFInformation.Show 1
End Sub

Private Sub mnuRptPFInformation_Click()
    frmRptPFInformation.Show 1
End Sub

Private Sub mnuRptProIncrSheetJR_Click()
'    boJRMgt = True
'    frmRptIncrSheet.Show 1
End Sub

Private Sub mnuRptRecruitInfoJR_Click()
'    boJRMgt = True
'    frmRptRecruitment.Show 1
End Sub

Private Sub mnuRptProcessList_Click()
  frmrptProcess.Show 1
End Sub

Private Sub mnuRptResigSummary_Click()
    frmResignationSummary.Show 1
End Sub

Private Sub mnurptServiceLengthInformation_Click()
    frmrptServiceLengthInformation.Show 1
End Sub

Private Sub mnuRptSummary_Click()
    frmRptSummary.Show 1
End Sub

Private Sub mnurptTransferEmployee_Click()
    frmrptTransferEmp.Show 1, Me
End Sub

Private Sub mnurptTransportAvailerList_Click()
    frmRptTransAvailerList.Show 1
End Sub

Private Sub mnuRptUnpaidSummary_Click()
    frmRptUnpaidSummary.Show 1
End Sub

Private Sub mnuRptUnpaidSummaryB_Click()
    frmRptUnpaidSummaryB.Show 1
End Sub

Private Sub mnuRptUnpaidSummaryBJR_Click()
'    boJRMgt = True
'    frmRptUnpaidSummaryB.Show 1
End Sub

Private Sub mnurptYearlySalaryUnpaidSummary_Click()
    ' Call prcConReport(CrystalReport1)
    '-----Dim Appl As New CRAXDRT.Application
    '-----Dim Report As New CRAXDRT.Report
    Set Report = Appl.OpenReport(ReportPath & "rptSalaryUnpaidSummary.rpt")
    Report.SQLQueryString = "Select * from viewUnpaidSummary Where Comid=" & CompanyID & " and Year = " & PeriodYear & ";"
    Report.DiscardSavedData
    frmMainReport.CRVIEWER.Refresh
    frmMainReport.CRVIEWER.ReportSource = Report
    frmMainReport.CRVIEWER.ViewReport
    frmMainReport.Show 1
'    With CrystalReport1
'        .WindowTitle = "Yearly Salary Unpaid Summary"
'
'        .ReportFileName = ReportPath + "rptSalaryUnpaidSummary.rpt"
'        .PrintFileName = ReportPath + "rptSalaryUnpaidSummary.rpt"
'
'        .SQLQuery = "Select * from viewUnpaidSummary Where Comid=" & CompanyID & " and Year = " & PeriodYear & ";"
'        .Destination = crptToWindow
'        .PrintReport
'    End With
End Sub

Private Sub mnuSalaryAndOT_Click()
'If strUserlogvar <> cnstUserlogvar Then Exit Sub
    frmSalaryAndOT.Show 1
End Sub

Private Sub mnuSalaryPaidEntry_Click()
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        boJRMgt = False
        frmWagesPaidEntry.Show
    End If
End Sub

Private Sub mnuSalarySheet_Click()
    frmRptSalarySheetPaySlip.Show 1
End Sub

Private Sub mnuSalarySheetPaySlipC_Click()
    frmRptSalarySheetPaySlipC.Show 1
End Sub

Private Sub mnuSalarySheetPaySlipEx_Click()
    frmRptSalarySheetPaySlipOT.Show 1
End Sub

Private Sub mnuSalEntryJR_Click()
    boJRMgt = True
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        frmMOfficersEntry.Show
    End If
End Sub

Private Sub mnuserverfree_Click()
  frmserverfree.Show 1
End Sub

Private Sub mnuSetAttendID_Click()
    frmSetEmpAttendID.Show 1
End Sub

Private Sub mnuSetAttendOff_Click()
    frmEmpAttendOff.Show 1
End Sub

Private Sub mnuSetAttendOn_Click()
  frmEmpAttendOn.Show 1
End Sub

Private Sub mnuStaffC_Click()
''    If lblCaption.Caption <> "" Then
''        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
''    Else
''        frmMOfficersEntryC.Show
''    End If
End Sub

Private Sub mnuEditStaffOT_Click()
''    If lblCaption.Caption <> "" Then
''        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
''    Else
''        frmEditOfficersEntryOT.Show
''    End If
End Sub

Private Sub mnuStaffOT_Click()
''    frmMOfficersEntryOT.Show
End Sub

Private Sub mnuTemporaryIncrementReport_Click()
    'frmrptIncrementNewtemp.Show 1
    frmrptADJUSTMENTNewtemp.Show 1
End Sub

Private Sub mnuTemporaryIncrementReport2_Click()
frmrptIncrementNewtemp.Show 1
End Sub

Private Sub mnuTransEmployee_Click()
    If lblCaption.Caption <> "" Then
        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
    Else
        frmTransferEmployee.Show
    End If
End Sub

Private Sub mnuTransferEmp_Click()
    frmTransferEmployee.Show 1
End Sub

Private Sub mnuUnpaidSummaryJR_Click()
'    boJRMgt = True
'    frmRptUnpaidSummary.Show 1
End Sub

Private Sub mnuUpdateDesignation_Click()
    frmTemporaryDesignation.Show 1, Me
End Sub

Private Sub mnuUpdateEmployee_Click()
    'frmUpdateEmployee.Show 1
End Sub

Private Sub mnuUpdateEmployeePicture_Click()
    frmUpdateEmployeePicture.Show 1
End Sub

Private Sub mnuAttendanceSummary_Click()
    frmrptYealyAttendanceSummary.Show 1
End Sub

Private Sub mnuUserCompany_Click()
  MsgBox "Company Permisson set With PC Name from" & vbCrLf & "Pacific Database Table Sys_Configure_Status.", vbOKOnly, cnstMsgInfo
''    frmPermissionCom.Show 1
End Sub

Private Sub mnuUserDept_Click()
  frmPermissiondept.Show 1
End Sub

Private Sub mnuUserMenu_Click()
    frmPermissionMenu.Show 1
End Sub

Private Sub mnuWorkForceC_Click()
''    If lblCaption.Caption <> "" Then
''        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
''    Else
''        frmMWorkForceEntryC.Show
''    End If
End Sub

Private Sub mnuEditWorkForceOT_Click()
''    If lblCaption.Caption <> "" Then
''        MsgBox "Close the existing Form", vbInformation, cnstMsgInfo
''    Else
''        frmEditMonthlyEntryOT.Show
''    End If
End Sub

Private Sub mnuWorkForceOT_Click()
''    frmMWorkForceEntryOT.Show
End Sub

Private Sub rptMaternityLeaveBenefitNew_Click()
    frmrptMaternityLeave.Show 1, Me
End Sub
Private Sub Timer1_Timer()

Dim MyDate As Date
    MyDate = Now
    lblNumber = Format(MyDate, "DDDD")
    lblDate = Format(MyDate, "DD-MMM-YYYY")
    lblTime = Format(MyDate, "HH-MM-SS AMPM")
End Sub
