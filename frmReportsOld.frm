VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomct2.ocx"
Begin VB.Form frmReports 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reports"
   ClientHeight    =   3780
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   3690
   BeginProperty Font 
      Name            =   "Arial Narrow"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3780
   ScaleWidth      =   3690
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraMain 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1545
      Left            =   105
      TabIndex        =   0
      Top             =   1425
      Width           =   3495
      Begin MSComCtl2.DTPicker dtpPerFrom 
         Height          =   375
         Left            =   1725
         TabIndex        =   1
         Top             =   375
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   119078913
         CurrentDate     =   41333
      End
      Begin MSComCtl2.DTPicker dtpPerTo 
         Height          =   375
         Left            =   1725
         TabIndex        =   2
         Top             =   885
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   119078913
         CurrentDate     =   41333
      End
      Begin VB.Label Label4 
         Caption         =   "Period To"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   195
         TabIndex        =   4
         Top             =   915
         Width           =   1305
      End
      Begin VB.Label Label3 
         Caption         =   "Period From"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   180
         TabIndex        =   3
         Top             =   420
         Width           =   1305
      End
   End
   Begin VB.Frame Frame2 
      Height          =   705
      Left            =   780
      TabIndex        =   9
      Top             =   3015
      Width           =   2310
      Begin VB.CommandButton cmdCOView 
         Caption         =   "&View"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   105
         TabIndex        =   11
         Top             =   210
         Width           =   975
      End
      Begin VB.CommandButton cmdCOCus 
         Caption         =   "&Cancel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1185
         TabIndex        =   10
         Top             =   210
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Height          =   1305
      Left            =   120
      TabIndex        =   5
      Top             =   45
      Width           =   3495
      Begin VB.OptionButton rbLedger 
         Caption         =   "Ledger"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2085
         TabIndex        =   8
         Top             =   360
         Width           =   1155
      End
      Begin VB.OptionButton rbClosed 
         Caption         =   "Closed"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   240
         TabIndex        =   7
         Top             =   840
         Width           =   1170
      End
      Begin VB.OptionButton rbOpen 
         Caption         =   "Open"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   255
         TabIndex        =   6
         Top             =   330
         Value           =   -1  'True
         Width           =   1245
      End
   End
End
Attribute VB_Name = "frmReports"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCOCus_Click()
    Unload Me
End Sub

Private Sub cmdCOView_Click()
If MyDataEnvironment.Connection2.State = 1 Then
    Set MyDataEnvironment = Nothing
End If

If rbOpen.Value = True Then
    MyDataEnvironment.OpenOrders "Open", dtpPerFrom.Value, dtpPerTo.Value
    drOpenOrders.Show
ElseIf rbClosed.Value = True Then
    MyDataEnvironment.ClosedOrder "Closed", dtpPerFrom.Value, dtpPerTo.Value
    drClosedOrder.Show
ElseIf rbLedger.Value = True Then
    MyDataEnvironment.LedgerReport dtpPerFrom.Value, dtpPerTo.Value
    drLedger.Show
End If
End Sub

Private Sub SSTab1_DblClick()

End Sub

Private Sub Form_Load()
dtpPerFrom.Value = Now
dtpPerTo.Value = Now
End Sub

Private Sub rbClosed_Click()
fraMain.Visible = True
End Sub

Private Sub rbCust_Click()
fraMain.Visible = False
End Sub

Private Sub rbLedger_Click()
fraMain.Visible = True
End Sub

Private Sub rbOpen_Click()
fraMain.Visible = True
End Sub

