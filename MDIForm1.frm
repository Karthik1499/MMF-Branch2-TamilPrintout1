VERSION 5.00
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H8000000C&
   Caption         =   "Mortgage Management System - [S]"
   ClientHeight    =   10635
   ClientLeft      =   120
   ClientTop       =   735
   ClientWidth     =   18960
   Icon            =   "MDIForm1.frx":0000
   LinkTopic       =   "MDIForm1"
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      BackColor       =   &H0080FFFF&
      Height          =   735
      Left            =   0
      ScaleHeight     =   675
      ScaleWidth      =   18900
      TabIndex        =   0
      Top             =   0
      Width           =   18960
      Begin VB.PictureBox Picture2 
         Height          =   735
         Left            =   3720
         ScaleHeight     =   675
         ScaleWidth      =   915
         TabIndex        =   2
         Top             =   0
         Width           =   975
         Begin VB.Image Image1 
            Height          =   615
            Left            =   100
            Picture         =   "MDIForm1.frx":6988A
            Top             =   0
            Width           =   780
         End
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "MuthuMani Finance - [S]"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   435
         Left            =   7470
         TabIndex        =   1
         Top             =   120
         Width           =   4230
      End
   End
   Begin VB.Menu mnuMaster 
      Caption         =   "&Master"
      Begin VB.Menu smnuCust 
         Caption         =   "&Customer"
      End
      Begin VB.Menu smnuItems 
         Caption         =   "&Items"
      End
      Begin VB.Menu smnuIntConf 
         Caption         =   "I&nterest Config"
      End
      Begin VB.Menu Exit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuEntry 
      Caption         =   "&Entry"
      Begin VB.Menu smnuOrdEntry 
         Caption         =   "Order &Entry"
      End
      Begin VB.Menu smnuIntEntry 
         Caption         =   "&Interest Entry"
         Visible         =   0   'False
      End
      Begin VB.Menu smnuClosure 
         Caption         =   "&Closure"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuReports 
      Caption         =   "&Reports"
      Begin VB.Menu smnuAllCustomers 
         Caption         =   "All C&ustomers"
         Visible         =   0   'False
      End
      Begin VB.Menu smnuAllItems 
         Caption         =   "All &Items"
         Visible         =   0   'False
      End
      Begin VB.Menu smnuOpenOrders 
         Caption         =   "Open Orders"
      End
      Begin VB.Menu smnuClosedOrders 
         Caption         =   "&Closed Orders"
      End
      Begin VB.Menu smnuLedger 
         Caption         =   "Ledger"
      End
      Begin VB.Menu smnuCustomerOrders 
         Caption         =   "Customer Orders"
      End
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub smnuAllCustomers_Click()
    frmReports.Move 0, 0
    frmReports.Show
    drCustomer.Show
End Sub

Private Sub smnuClosedOrders_Click()
    frmReports.Move 0, 0
    frmReports.Show
    frmReports.rbClosed.Value = True
End Sub

Private Sub smnuCust_Click()
    frmCustomer.Move 0, 0
    frmCustomer.Show
End Sub

Private Sub smnuCustomerOrders_Click()
    frmCustReport.Move 0, 0
    frmCustReport.Show
End Sub

Private Sub smnuIntConf_Click()
    frmIntCalc.Move 0, 0
    frmIntCalc.Show
End Sub

Private Sub smnuItems_Click()
    frmItemMaster.Move 0, 0
    frmItemMaster.Show
End Sub

Private Sub smnuLedger_Click()
    frmReports.Move 0, 0
    frmReports.Show
    frmReports.rbLedger.Value = True
End Sub

Private Sub smnuOpenOrders_Click()
    frmReports.Move 0, 0
    frmReports.Show
    frmReports.rbOpen.Value = True
End Sub

Private Sub smnuOrdEntry_Click()
    frmOrderEntry.Move 0, 0
    frmOrderEntry.Show
End Sub

