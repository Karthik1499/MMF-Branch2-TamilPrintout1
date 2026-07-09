VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmOrderEntry 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Order Entry"
   ClientHeight    =   8670
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14085
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8670
   ScaleWidth      =   14085
   Begin VB.CommandButton Command 
      Caption         =   "Command2"
      Height          =   375
      Left            =   6840
      TabIndex        =   99
      Top             =   120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton cmdPrintWrd 
      Caption         =   "&Print"
      Height          =   450
      Left            =   9120
      TabIndex        =   94
      Top             =   75
      Width           =   1400
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Left            =   11160
      TabIndex        =   92
      Top             =   120
      Visible         =   0   'False
      Width           =   1335
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   10920
      Top             =   6960
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "E:\MMF - Branch2\Reports\OrderReceipt.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H80000004&
      Caption         =   "Print"
      Height          =   405
      Left            =   11680
      MaskColor       =   &H00808080&
      Style           =   1  'Graphical
      TabIndex        =   91
      Top             =   120
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Frame Frame2 
      Caption         =   "Closure"
      Height          =   1815
      Left            =   10680
      TabIndex        =   78
      Top             =   5040
      Width           =   3255
      Begin VB.Label lblToPay 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs: "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   330
         Left            =   1005
         TabIndex        =   84
         Top             =   1280
         Width           =   540
      End
      Begin VB.Label lblBillDays 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "To Pay :"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   5
         Left            =   120
         TabIndex        =   83
         Top             =   1300
         Width           =   735
      End
      Begin VB.Label lblBillDays 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "0  "
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   12
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   345
         Index           =   0
         Left            =   1800
         TabIndex        =   82
         Top             =   360
         Width           =   315
      End
      Begin VB.Label lblBillDays 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Billable Months :   "
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   1
         Left            =   120
         TabIndex        =   81
         Top             =   405
         Width           =   1635
      End
      Begin VB.Label lblInterestClose 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs: "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   330
         Left            =   1005
         TabIndex        =   80
         Top             =   795
         Width           =   540
      End
      Begin VB.Label lblBillDays 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Interest :"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   3
         Left            =   120
         TabIndex        =   79
         Top             =   855
         Width           =   765
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Renewal"
      Height          =   1335
      Left            =   10680
      TabIndex        =   75
      Top             =   3480
      Width           =   3255
      Begin VB.Label lblRenewMonths 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "0  "
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   12
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   345
         Left            =   1680
         TabIndex        =   88
         Top             =   350
         Width           =   315
      End
      Begin VB.Label lblBillDays 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Months   :   "
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   4
         Left            =   120
         TabIndex        =   85
         Top             =   390
         Width           =   1545
      End
      Begin VB.Label lblnterestRenewal 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs: "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Left            =   1005
         TabIndex        =   77
         Top             =   720
         Width           =   540
      End
      Begin VB.Label lblBillDays 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Interest :"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   2
         Left            =   120
         TabIndex        =   76
         Top             =   780
         Width           =   765
      End
   End
   Begin VB.CommandButton cmdCalcInt 
      Caption         =   "Calc &Int"
      Height          =   405
      Left            =   13080
      TabIndex        =   71
      Top             =   120
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton cmdAddOld 
      Caption         =   "Add Old"
      Height          =   405
      Left            =   12000
      TabIndex        =   68
      Top             =   120
      Visible         =   0   'False
      Width           =   1080
   End
   Begin VB.Frame fraClose 
      BackColor       =   &H8000000A&
      BorderStyle     =   0  'None
      Height          =   1875
      Left            =   6705
      TabIndex        =   62
      Top             =   6495
      Width           =   3600
      Begin MSComCtl2.DTPicker dtpCloseDate 
         Height          =   360
         Left            =   1485
         TabIndex        =   21
         Top             =   150
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   635
         _Version        =   393216
         Format          =   44236801
         CurrentDate     =   41300
      End
      Begin MSMask.MaskEdBox meboxInt 
         Height          =   375
         Left            =   1455
         TabIndex        =   22
         Top             =   650
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   128
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "##,##,##,##0.00"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox meBoxAmtRec 
         Height          =   375
         Left            =   1455
         TabIndex        =   64
         Top             =   1215
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   16711680
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "##,##,##,##0.00"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Close Date"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Index           =   17
         Left            =   75
         TabIndex        =   67
         Top             =   195
         Width           =   1260
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Interest"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   18
         Left            =   90
         TabIndex        =   66
         Top             =   720
         Width           =   870
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Amount Received"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   19
         Left            =   105
         TabIndex        =   65
         Top             =   1170
         Width           =   1110
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "C&lose"
      Height          =   405
      Left            =   10900
      TabIndex        =   20
      Top             =   7560
      Width           =   1140
   End
   Begin VB.Frame fraButtons 
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2775
      Left            =   10590
      TabIndex        =   26
      Top             =   495
      Width           =   1365
      Begin VB.CommandButton CmdDel 
         Caption         =   "&Delete"
         Height          =   375
         Left            =   120
         TabIndex        =   19
         Top             =   1215
         Width           =   1100
      End
      Begin VB.CommandButton CmdEdit 
         Caption         =   "&Edit"
         Height          =   375
         Left            =   135
         TabIndex        =   15
         Top             =   690
         Width           =   1100
      End
      Begin VB.CommandButton CmdAdd 
         Caption         =   "&Add"
         Height          =   375
         Left            =   135
         TabIndex        =   13
         Top             =   195
         Width           =   1100
      End
      Begin VB.CommandButton CmdSave 
         Caption         =   "&Save"
         Height          =   375
         Left            =   120
         TabIndex        =   17
         Top             =   1740
         Width           =   1100
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancel"
         Height          =   375
         Left            =   120
         TabIndex        =   18
         Top             =   2250
         Width           =   1100
      End
   End
   Begin VB.TextBox txtBnkPrefix 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1890
      Locked          =   -1  'True
      TabIndex        =   69
      Top             =   900
      Width           =   360
   End
   Begin VB.CommandButton cmdGo 
      Caption         =   "..."
      DownPicture     =   "frmOrderEntry.frx":0000
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3840
      Picture         =   "frmOrderEntry.frx":C444
      TabIndex        =   1
      Top             =   915
      Width           =   390
   End
   Begin VB.TextBox txtOrderNo 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   2250
      TabIndex        =   0
      Top             =   900
      Width           =   1530
   End
   Begin VB.Frame fraEntry 
      Height          =   8145
      Left            =   90
      TabIndex        =   27
      Top             =   480
      Width           =   10440
      Begin VB.Frame fraItemsAll 
         Enabled         =   0   'False
         Height          =   960
         Left            =   120
         TabIndex        =   56
         Top             =   3540
         Width           =   10200
         Begin VB.Frame fmeItems 
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   675
            Left            =   90
            TabIndex        =   57
            Top             =   195
            Width           =   5940
            Begin VB.ComboBox cmbItems 
               Height          =   360
               ItemData        =   "frmOrderEntry.frx":C975
               Left            =   0
               List            =   "frmOrderEntry.frx":C977
               Style           =   2  'Dropdown List
               TabIndex        =   9
               Top             =   270
               Width           =   2250
            End
            Begin VB.TextBox txtQty 
               Height          =   360
               Left            =   2265
               MaxLength       =   2
               TabIndex        =   10
               Top             =   270
               Width           =   870
            End
            Begin VB.TextBox txtWt 
               Height          =   360
               Left            =   3135
               MaxLength       =   7
               TabIndex        =   11
               Top             =   270
               Width           =   1320
            End
            Begin VB.TextBox txtItemValue 
               Height          =   360
               Left            =   4485
               TabIndex        =   12
               Top             =   270
               Width           =   1410
            End
            Begin VB.Label Label1 
               Caption         =   "Items"
               Height          =   270
               Index           =   8
               Left            =   30
               TabIndex        =   61
               Top             =   0
               Width           =   1275
            End
            Begin VB.Label Label1 
               Caption         =   "Quantity"
               Height          =   255
               Index           =   9
               Left            =   2250
               TabIndex        =   60
               Top             =   0
               Width           =   840
            End
            Begin VB.Label Label1 
               Caption         =   "Weight in grms"
               Height          =   240
               Index           =   10
               Left            =   3150
               TabIndex        =   59
               Top             =   15
               Width           =   1350
            End
            Begin VB.Label Label1 
               Caption         =   "Item Value in Rs"
               Height          =   240
               Index           =   11
               Left            =   4500
               TabIndex        =   58
               Top             =   0
               Width           =   1470
            End
         End
         Begin VB.CommandButton cmdItemUpd 
            Caption         =   "Save"
            Height          =   330
            Left            =   8475
            TabIndex        =   14
            Top             =   480
            Width           =   800
         End
         Begin VB.CommandButton cmdItemCancel 
            Caption         =   "Cancel"
            Height          =   330
            Left            =   9285
            TabIndex        =   16
            Top             =   480
            Width           =   800
         End
         Begin VB.CommandButton cmdItemEdit 
            Caption         =   "Edit"
            Height          =   330
            Left            =   6855
            TabIndex        =   7
            Top             =   465
            Width           =   800
         End
         Begin VB.CommandButton cmdItemDel 
            Caption         =   "Delete"
            Height          =   330
            Left            =   7665
            TabIndex        =   8
            Top             =   480
            Width           =   800
         End
         Begin VB.CommandButton cmdItemAdd 
            Caption         =   "Add"
            Height          =   330
            Left            =   6045
            TabIndex        =   6
            Top             =   480
            Width           =   800
         End
      End
      Begin VB.Frame fraOrder 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3225
         Left            =   120
         TabIndex        =   36
         Top             =   240
         Width           =   10185
         Begin VB.TextBox txtLastName 
            Height          =   360
            Left            =   4560
            TabIndex        =   100
            Top             =   600
            Width           =   2445
         End
         Begin VB.TextBox txtRemarks 
            Height          =   360
            Left            =   6900
            TabIndex        =   5
            Top             =   2805
            Width           =   3135
         End
         Begin VB.TextBox txtPrevLoanNo 
            Height          =   360
            Left            =   1665
            TabIndex        =   4
            Top             =   2790
            Width           =   3660
         End
         Begin VB.OptionButton optExt 
            Caption         =   "Ext Bank"
            Height          =   240
            Left            =   4230
            TabIndex        =   38
            Top             =   255
            Visible         =   0   'False
            Width           =   1125
         End
         Begin VB.OptionButton optInt 
            Caption         =   "Int Bank"
            Height          =   240
            Left            =   4200
            TabIndex        =   37
            Top             =   210
            Value           =   -1  'True
            Visible         =   0   'False
            Width           =   1050
         End
         Begin VB.TextBox txtCustName 
            Height          =   360
            Left            =   1680
            TabIndex        =   3
            Top             =   600
            Width           =   2805
         End
         Begin MSComCtl2.DTPicker dtpOrdDate 
            Height          =   360
            Left            =   6960
            TabIndex        =   2
            Top             =   210
            Width           =   1485
            _ExtentX        =   2619
            _ExtentY        =   635
            _Version        =   393216
            Format          =   129433601
            CurrentDate     =   41300
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Remarks"
            Height          =   285
            Index           =   14
            Left            =   5670
            TabIndex        =   55
            Top             =   2835
            Width           =   1005
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Prev. Bank Loan No"
            Height          =   285
            Index           =   13
            Left            =   120
            TabIndex        =   54
            Top             =   2850
            Width           =   1545
         End
         Begin VB.Label lblCustCode 
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   8655
            TabIndex        =   53
            Top             =   675
            Width           =   1230
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Cust Code"
            Height          =   285
            Index           =   7
            Left            =   7080
            TabIndex        =   52
            Top             =   675
            Width           =   1065
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Alt Cont No."
            Height          =   285
            Index           =   6
            Left            =   5685
            TabIndex        =   51
            Top             =   2070
            Width           =   1065
         End
         Begin VB.Label lblAltContNo 
            BackStyle       =   0  'Transparent
            Height          =   285
            Left            =   6945
            TabIndex        =   50
            Top             =   2040
            Width           =   2910
         End
         Begin VB.Label lblEmail 
            BackStyle       =   0  'Transparent
            Height          =   285
            Left            =   6960
            TabIndex        =   49
            Top             =   1590
            Width           =   2910
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Email Id"
            Height          =   285
            Index           =   5
            Left            =   5685
            TabIndex        =   48
            Top             =   1605
            Width           =   1065
         End
         Begin VB.Label lblMobNo 
            BackStyle       =   0  'Transparent
            Height          =   285
            Left            =   6960
            TabIndex        =   47
            Top             =   1170
            Width           =   2910
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Mobile No"
            Height          =   285
            Index           =   4
            Left            =   5670
            TabIndex        =   46
            Top             =   1155
            Width           =   1065
         End
         Begin VB.Label lblLastName 
            BackStyle       =   0  'Transparent
            Height          =   300
            Left            =   1725
            TabIndex        =   45
            Top             =   1110
            Width           =   3555
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Last Name"
            Height          =   285
            Index           =   3
            Left            =   135
            TabIndex        =   44
            Top             =   1095
            Width           =   1065
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Address"
            Height          =   285
            Index           =   2
            Left            =   135
            TabIndex        =   43
            Top             =   1530
            Width           =   1470
         End
         Begin VB.Label lblCustAddress 
            BackStyle       =   0  'Transparent
            Height          =   1005
            Left            =   1725
            TabIndex        =   42
            Top             =   1545
            Width           =   3525
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Name"
            Height          =   285
            Index           =   1
            Left            =   120
            TabIndex        =   41
            Top             =   675
            Width           =   1530
         End
         Begin VB.Label Label2 
            BackStyle       =   0  'Transparent
            Caption         =   "Order Date"
            Height          =   285
            Left            =   5685
            TabIndex        =   40
            Top             =   270
            Width           =   1155
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Order No."
            Height          =   285
            Index           =   0
            Left            =   135
            TabIndex        =   39
            Top             =   285
            Width           =   1275
         End
      End
      Begin VB.Frame fraListItems 
         Height          =   3540
         Left            =   120
         TabIndex        =   28
         Top             =   4485
         Width           =   10200
         Begin VB.TextBox txtTotItemValues 
            Enabled         =   0   'False
            Height          =   360
            Left            =   1920
            TabIndex        =   98
            Top             =   2880
            Width           =   1575
         End
         Begin VB.TextBox txtTotWeight 
            Enabled         =   0   'False
            Height          =   360
            Left            =   1920
            TabIndex        =   97
            Top             =   2520
            Width           =   1575
         End
         Begin VB.Frame Frame6 
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   585
            Left            =   7485
            TabIndex        =   29
            Top             =   825
            Width           =   2565
            Begin MSMask.MaskEdBox meboxPrinciple 
               Height          =   450
               Left            =   75
               TabIndex        =   30
               Top             =   60
               Width           =   2370
               _ExtentX        =   4180
               _ExtentY        =   794
               _Version        =   393216
               BorderStyle     =   0
               BackColor       =   -2147483633
               ForeColor       =   16711680
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "##,##,##,##0.00"
               PromptChar      =   "_"
            End
         End
         Begin MSComctlLib.ListView lvOrderList 
            Height          =   2145
            Left            =   60
            TabIndex        =   31
            Top             =   225
            Width           =   6405
            _ExtentX        =   11298
            _ExtentY        =   3784
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   0   'False
            HideSelection   =   0   'False
            AllowReorder    =   -1  'True
            FullRowSelect   =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   6
            BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               Text            =   "Sl#"
               Object.Width           =   707
            EndProperty
            BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   1
               Text            =   "ItemCode"
               Object.Width           =   0
            EndProperty
            BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   2
               Text            =   "Item Desc"
               Object.Width           =   3246
            EndProperty
            BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   3
               Text            =   "Qty"
               Object.Width           =   1588
            EndProperty
            BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   4
               Text            =   "Weight"
               Object.Width           =   2293
            EndProperty
            BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   5
               Text            =   "Item Value"
               Object.Width           =   3221
            EndProperty
         End
         Begin VB.Label lblBillDays 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Tot Item Value    "
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   9
            Left            =   240
            TabIndex        =   96
            Top             =   2985
            Width           =   1500
         End
         Begin VB.Label lblBillDays 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Total Weight gms   "
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   8
            Left            =   240
            TabIndex        =   95
            Top             =   2580
            Width           =   1710
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Status"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   16
            Left            =   6600
            TabIndex        =   35
            Top             =   405
            Width           =   675
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "CLOSED"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   14.25
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   405
            Left            =   7650
            TabIndex        =   34
            Top             =   315
            Width           =   1305
         End
         Begin VB.Label lblAmtinWrds 
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   900
            Left            =   3360
            TabIndex        =   33
            Top             =   2520
            Visible         =   0   'False
            Width           =   3420
         End
         Begin VB.Label Label1 
            Caption         =   "Amount"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   12
            Left            =   6615
            TabIndex        =   32
            Top             =   960
            Width           =   870
         End
      End
   End
   Begin MSComctlLib.ListView lvCustomerList 
      Height          =   4110
      Left            =   1890
      TabIndex        =   23
      Top             =   1725
      Visible         =   0   'False
      Width           =   8355
      _ExtentX        =   14737
      _ExtentY        =   7250
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   0   'False
      HideSelection   =   0   'False
      AllowReorder    =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   13
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "Sl#"
         Object.Width           =   1
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "CCode"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "First Name"
         Object.Width           =   4304
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Text            =   "Last Name"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   4
         Text            =   "Phone#"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   5
         Text            =   "Address1"
         Object.Width           =   3422
      EndProperty
      BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   6
         Text            =   "Address2"
         Object.Width           =   2486
      EndProperty
      BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   7
         Text            =   "Address3"
         Object.Width           =   53
      EndProperty
      BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   8
         Text            =   "City"
         Object.Width           =   18
      EndProperty
      BeginProperty ColumnHeader(10) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   9
         Text            =   "Pincode"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(11) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   10
         Text            =   "EmailId"
         Object.Width           =   18
      EndProperty
      BeginProperty ColumnHeader(12) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   11
         Text            =   "State"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(13) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   12
         Text            =   "AltNo"
         Object.Width           =   2540
      EndProperty
   End
   Begin VB.Frame fraBank 
      BorderStyle     =   0  'None
      Height          =   630
      Left            =   140
      TabIndex        =   24
      Top             =   0
      Width           =   3555
      Begin VB.TextBox txtInOut 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   2880
         MaxLength       =   1
         TabIndex        =   70
         Text            =   "M"
         Top             =   150
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.ComboBox cmbBank 
         Height          =   360
         ItemData        =   "frmOrderEntry.frx":C979
         Left            =   2880
         List            =   "frmOrderEntry.frx":C97B
         Style           =   2  'Dropdown List
         TabIndex        =   93
         Top             =   120
         Visible         =   0   'False
         Width           =   585
      End
      Begin VB.Label Label1 
         Caption         =   "MuthuMani Finance Reciept"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   15
         Left            =   120
         TabIndex        =   25
         Top             =   240
         Width           =   3075
      End
   End
   Begin VB.CommandButton cmdCancelConf 
      Caption         =   "&Cancel"
      Enabled         =   0   'False
      Height          =   405
      Left            =   12240
      TabIndex        =   74
      Top             =   8040
      Width           =   1140
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "Confir&m"
      Enabled         =   0   'False
      Height          =   405
      Left            =   10900
      TabIndex        =   63
      Top             =   8040
      Width           =   1140
   End
   Begin VB.Label lblROI 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   13380
      TabIndex        =   90
      Top             =   2910
      Width           =   135
   End
   Begin VB.Label lblBillDays 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ROI in  Rs : "
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   7
      Left            =   12120
      TabIndex        =   89
      Top             =   2910
      Width           =   1080
   End
   Begin VB.Label lblTotMonths 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   12
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   345
      Left            =   13350
      TabIndex        =   87
      Top             =   2385
      Width           =   165
   End
   Begin VB.Label lblBillDays 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total Months: "
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   6
      Left            =   12120
      TabIndex        =   86
      Top             =   2430
      Width           =   1155
   End
   Begin VB.Label Label3 
      Caption         =   "Interest Period :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   12120
      TabIndex        =   73
      Top             =   720
      Width           =   1695
   End
   Begin VB.Label lblTotalDays 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   240
      Index           =   20
      Left            =   12120
      TabIndex        =   72
      Top             =   1080
      Width           =   60
   End
End
Attribute VB_Name = "frmOrderEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private CRApp   As New CRAXDDRT.Application
Private CRRep   As New CRAXDDRT.Report
Private RepConn As New ADODB.Connection


'Dim iSelIndx As Integer
Dim liOrders As ListItem

Dim Number2s(2 To 9) As String
Dim Number1s(1 To 19) As String
Dim Steps(1 To 4) As String
Dim strItmMode As String
Dim iSelIndx As Integer
Dim sMode As String
Dim iTotQty As Integer
Dim bDblClick As Boolean


Private Sub cmbBank_Click()
    If cmbBank.Text = "M" Then
        fraOrder.BackColor = &HC0FFFF
        txtBnkPrefix = "M-"
    Else
        fraOrder.BackColor = &H80FF80
        txtBnkPrefix = "B-"
    End If
    clearAll
    ClearItemTextBoxes
    lvOrderList.ListItems.Clear
End Sub


Private Sub cmbBank_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 120 Then
        If cmdAddOld.Visible Then
            cmdAddOld.Visible = False
        Else
            cmdAddOld.Visible = True
        End If
    End If
End Sub

Private Sub CmdAdd_Click()
    clearAll
    ClearItemTextBoxes
    lvOrderList.ListItems.Clear
    
    If cmbBank.Text = "B" Then
        Set rs = Conn.Execute("Select Top 1 BankPrefix, OrderId FROM OrderDetails WHERE ExtBankLoan = True ORDER BY OrderId DESC")
    Else
        Set rs = Conn.Execute("Select Top 1 BankPrefix, OrderId FROM OrderDetails WHERE ExtBankLoan = False ORDER BY OrderId DESC")
    End If
    
    If Not rs.EOF Then
        If cmbBank.Text = "B" Then
            txtBnkPrefix.Text = rs(0).Value & "-"
            txtOrderNo.Text = Int(rs(1).Value) + 1
        Else
            txtBnkPrefix.Text = rs(0).Value & "-"
            txtOrderNo.Text = Int(rs(1).Value) + 1
        End If
    Else
        If cmbBank.Text = "B" Then
            txtBnkPrefix.Text = "B-"
            txtOrderNo.Text = "101"
        Else
            txtBnkPrefix.Text = "M-"
            txtOrderNo.Text = "101"
        End If
    End If
    lblStatus.Caption = "OPEN"
    lblStatus.ForeColor = &H8000&
    sMode = "ADD"
    fraBank.Enabled = False
    fraOrder.Enabled = True
    txtOrderNo.Locked = True
    dtpOrdDate.SetFocus
    cmdPrintWrd.Enabled = False
    
    fraItemsAll.Enabled = True
    fraListItems.Enabled = True
    
    EnableButtons False, False, False, True, True, False
End Sub

Private Sub cmdAddOld_Click()
    clearAll
    ClearItemTextBoxes
    lvOrderList.ListItems.Clear
    
    If cmbBank.Text = "B" Then
        Set rs = Conn.Execute("Select Top 1 BankPrefix, OrderId FROM OrderDetails WHERE ExtBankLoan = True ORDER BY OrderId DESC")
    Else
        Set rs = Conn.Execute("Select Top 1 BankPrefix, OrderId FROM OrderDetails WHERE ExtBankLoan = False ORDER BY OrderId DESC")
    End If
    
    If Not rs.EOF Then
        If cmbBank.Text = "B" Then
            txtBnkPrefix.Text = rs(0).Value & "-"
'            txtOrderNo.Text = Int(Rs(1).Value) + 1
        Else
            txtBnkPrefix.Text = rs(0).Value & "-"
'            txtOrderNo.Text = Int(Rs(1).Value) + 1
        End If
    Else
        If cmbBank.Text = "B" Then
            txtBnkPrefix.Text = "B-"
'            txtOrderNo.Text = "1001"
        Else
            txtBnkPrefix.Text = "M-"
'            txtOrderNo.Text = "1001"
        End If
    End If
    lblStatus.Caption = "OPEN"
    lblStatus.ForeColor = &H8000&
    sMode = "ADD"
    fraBank.Enabled = False
    fraOrder.Enabled = True
    txtOrderNo.Locked = False
    
    fraItemsAll.Enabled = True
    fraListItems.Enabled = True
    
    EnableButtons False, False, False, True, True, False
    
    txtOrderNo.Text = ""
    txtOrderNo.SetFocus
    cmdAddOld.Visible = False
    cmdPrintWrd.Enabled = False
End Sub

Private Sub cmdCalcInt_Click()
    CalcInterest
    frmIntCalc.Visible = True
    frmIntCalc.Show
End Sub

Private Sub CmdCancel_Click()
    dtpOrdDate.Value = Now
    clearAll
    ClearItemTextBoxes
    lvOrderList.ListItems.Clear
    fraBank.Enabled = True
    fraOrder.Enabled = False
    lvCustomerList.Visible = False
    fmeItems.Enabled = False
    fraItemsAll.Enabled = False
    fraListItems.Enabled = False
    EnableButtons True, False, False, False, False, False
    txtOrderNo.Locked = False
    txtOrderNo.SetFocus
    cmdPrintWrd.Enabled = False
End Sub

Private Sub cmdCancelConf_Click()
    cmdClose.Enabled = True
    cmdConfirm.Enabled = False
    cmdCancelConf.Enabled = False
    cmdGo_Click
    fraButtons.Enabled = True
    fraClose.Enabled = False
    Exit Sub
End Sub

Private Sub cmdClose_Click()
cmdPrintWrd.Enabled = False

If Len(Trim(txtCustName)) <= 0 Then
    MsgBox "Invalid Customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Val(lblCustCode.Caption) = 0 Or Len(lblCustCode.Caption) = 0 Then
    MsgBox "Invalid Customer. Please select the customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Len(Trim(txtOrderNo.Text)) = 0 Then
    MsgBox "Invalid Order No", vbCritical, "Information"
    txtOrderNo.SetFocus
    Exit Sub
End If

iTotQty = ChkTotalQty
If iTotQty = 0 Then
    MsgBox "Invalid Items. Please select the items.", vbInformation, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

SQLStmt = " SELECT OD.BankPrefix, OD.OrderID, OD.OrderDate, OD.TotalAmount, OD.PrevBankLoanNo, OD.Remarks, Cus.CustCode, Cus.CustFirstName, Cus.CustLastName," & _
          " Cus.Address1, Cus.Address2, Cus.Address3, Cus.City, Cus.State, Cus.Pincode, Cus.MobileNo, Cus.AltNo, Cus.EmailId," & _
          " OrID.ItemCode, ItDet.ItemDesc, OrID.Weight, OrID.ItemValue, OrID.ItemQuantity, OD.Status " & _
          " FROM ((OrderDetails OD " & _
          " INNER JOIN OrderItemDetails OrID ON OrID.OrderID = OD.OrderID AND OrID.BankPrefix = OD.BankPrefix ) " & _
          " INNER JOIN Customer Cus ON OD.Custcode = Cus.Custcode) " & _
          " INNER JOIN ItemDets ItDet ON ItDet.Itemcode = OrID.Itemcode " & _
          " WHERE OD.BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'" & _
          " AND OD.OrderID = " & Val(Trim(txtOrderNo.Text))
Set rs = Conn.Execute(SQLStmt)

' Create a Recordset by executing an SQL statement.
If Not rs.EOF Then
    rs.MoveFirst
    'lvOrderList.ListItems.Clear
    EnableButtons True, True, True, False, False, True
Else
    MsgBox "No records found for the given order id!", vbCritical, "Warning!"
    CmdCancel_Click
    Exit Sub
End If

fraClose.Enabled = True
fraEntry.Enabled = False
fraButtons.Enabled = False
fraBank.Enabled = False
cmdClose.Enabled = False
cmdConfirm.Enabled = True
cmdCancelConf.Enabled = True
cmdPrintWrd.Enabled = True
End Sub

Private Sub cmdConfirm_Click()
If Len(Trim(txtCustName)) <= 0 Then
    MsgBox "Invalid Customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Val(lblCustCode.Caption) = 0 Or Len(lblCustCode.Caption) = 0 Then
    MsgBox "Invalid Customer. Please select the customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Len(Trim(txtOrderNo.Text)) = 0 Then
    MsgBox "Invalid Order No", vbCritical, "Information"
    txtOrderNo.SetFocus
    Exit Sub
End If

If Len(Trim(meboxInt.Text)) = 0 Then
    MsgBox "Invalid Interest Amount", vbCritical, "Information"
    meboxInt.SetFocus
    Exit Sub
End If


iTotQty = ChkTotalQty
If iTotQty = 0 Then
    MsgBox "Invalid Items. Please select the items.", vbInformation, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If cmbBank.Text = "M" Then
    iBnkOrderNo = Val(txtOrderNo.Text)
    bIntBank = False
'    strBnkPrefix = "I-"
Else
    iBnkOrderNo = Val(txtOrderNo.Text)
    bIntBank = True
'    strBnkPrefix = "B-"
End If

If dtpCloseDate < dtpOrdDate Then
    MsgBox "Close date is less than Order date. Please select the valid close date.", vbCritical, "Warning"
    dtpCloseDate.SetFocus

    cmdClose.Enabled = True
    cmdConfirm.Enabled = False
    cmdCancelConf.Enabled = False

'    cmdGo_Click
'    fraButtons.Enabled = True
'    fraClose.Enabled = False
    
    Exit Sub
End If


If MsgBox("Are you sure want to CLOSE this order?", vbYesNo + vbQuestion, "Confirmation...") = vbYes Then
    SQLStmt = "UPDATE OrderDetails SET ClosureDate = '" & dtpCloseDate.Value & "', Interest = " & Val(meboxInt.Text) & _
              ", AmtReceived = " & Val(meBoxAmtRec.Text) & ", Status = 'CLOSED' " & _
              " WHERE OrderID = " & Val(Trim(txtOrderNo.Text)) & " AND BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'"
    Conn.Execute SQLStmt
    
    SQLStmt = "UPDATE OrderItemDetails SET ClosureDate = '" & dtpCloseDate.Value & "'" & _
              " WHERE OrderID = " & Val(Trim(txtOrderNo.Text)) & " AND BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'"
    Conn.Execute SQLStmt
Else
    cmdClose.Enabled = True
    cmdConfirm.Enabled = False
    cmdCancelConf.Enabled = False
    cmdGo_Click
    fraButtons.Enabled = True
    fraClose.Enabled = False
    Exit Sub
End If
fraClose.Enabled = False
fraEntry.Enabled = True
fraButtons.Enabled = True
fraBank.Enabled = True
cmdConfirm.Enabled = False
cmdCancelConf.Enabled = False
cmdGo_Click
End Sub

Private Sub CmdDel_Click()
cmdPrintWrd.Enabled = False

If Len(Trim(txtCustName)) <= 0 Then
    MsgBox "Invalid Customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Val(lblCustCode.Caption) = 0 Or Len(lblCustCode.Caption) = 0 Then
    MsgBox "Invalid Customer. Please select a valid customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Len(Trim(txtOrderNo.Text)) = 0 Then
    MsgBox "Invalid Order No", vbCritical, "Information"
    txtOrderNo.SetFocus
    Exit Sub
End If

iTotQty = ChkTotalQty
If iTotQty = 0 Then
    MsgBox "Invalid Items. Please select the items.", vbInformation, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

SQLStmt = " SELECT OD.BankPrefix, OD.OrderID, OD.OrderDate, OD.TotalAmount, OD.PrevBankLoanNo, OD.Remarks, Cus.CustCode, Cus.CustFirstName, Cus.CustLastName," & _
          " Cus.Address1, Cus.Address2, Cus.Address3, Cus.City, Cus.State, Cus.Pincode, Cus.MobileNo, Cus.AltNo, Cus.EmailId," & _
          " OrID.ItemCode, ItDet.ItemDesc, OrID.Weight, OrID.ItemValue, OrID.ItemQuantity, OD.Status " & _
          " FROM ((OrderDetails OD " & _
          " INNER JOIN OrderItemDetails OrID ON OrID.OrderID = OD.OrderID AND OrID.BankPrefix = OD.BankPrefix ) " & _
          " INNER JOIN Customer Cus ON OD.Custcode = Cus.Custcode) " & _
          " INNER JOIN ItemDets ItDet ON ItDet.Itemcode = OrID.Itemcode " & _
          " WHERE OD.BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'" & _
          " AND OD.OrderID = " & Val(Trim(txtOrderNo.Text))
Set rs = Conn.Execute(SQLStmt)
' Create a Recordset by executing an SQL statement.
If Not rs.EOF Then
    rs.MoveFirst
Else
    MsgBox "No records found for the given order id!", vbCritical, "Warning!"
    CmdCancel_Click
    Exit Sub
End If


If MsgBox("Are you sure want to Delete this record?", vbYesNo + vbQuestion, "Confirmation...") = vbYes Then
    ' Delete all records from OrderDetails table
    SQLStmt = "DELETE * FROM OrderDetails WHERE OrderID = " & Val(Trim(txtOrderNo.Text)) & " AND BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'"
    Conn.Execute SQLStmt
    
    ' Delete all records from OrderItemDetails table
    SQLStmt = "DELETE * FROM OrderItemDetails WHERE OrderID = " & Val(Trim(txtOrderNo.Text)) & " AND BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'"
    Conn.Execute SQLStmt
    CmdCancel_Click
End If

End Sub

Private Sub CmdEdit_Click()
cmdPrintWrd.Enabled = False

If Len(Trim(txtCustName)) <= 0 Then
    MsgBox "Invalid Customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Val(lblCustCode.Caption) = 0 Or Len(lblCustCode.Caption) = 0 Then
    MsgBox "Invalid Customer. Please select the customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Len(Trim(txtOrderNo.Text)) = 0 Then
    MsgBox "Invalid Order No", vbCritical, "Information"
    txtOrderNo.SetFocus
    Exit Sub
End If

iTotQty = ChkTotalQty
If iTotQty = 0 Then
    MsgBox "Invalid Items. Please select the items.", vbInformation, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

SQLStmt = " SELECT OD.BankPrefix, OD.OrderID, OD.OrderDate, OD.TotalAmount, OD.PrevBankLoanNo, OD.Remarks, Cus.CustCode, Cus.CustFirstName, Cus.CustLastName," & _
          " Cus.Address1, Cus.Address2, Cus.Address3, Cus.City, Cus.State, Cus.Pincode, Cus.MobileNo, Cus.AltNo, Cus.EmailId," & _
          " OrID.ItemCode, ItDet.ItemDesc, OrID.Weight, OrID.ItemValue, OrID.ItemQuantity, OD.Status " & _
          " FROM ((OrderDetails OD " & _
          " INNER JOIN OrderItemDetails OrID ON OrID.OrderID = OD.OrderID AND OrID.BankPrefix = OD.BankPrefix ) " & _
          " INNER JOIN Customer Cus ON OD.Custcode = Cus.Custcode) " & _
          " INNER JOIN ItemDets ItDet ON ItDet.Itemcode = OrID.Itemcode " & _
          " WHERE OD.BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'" & _
          " AND OD.OrderID = " & Val(Trim(txtOrderNo.Text))
Set rs = Conn.Execute(SQLStmt)

' Create a Recordset by executing an SQL statement.
If Not rs.EOF Then
    rs.MoveFirst
'    lvOrderList.ListItems.Clear
    EnableButtons True, True, True, False, False, True
Else
    MsgBox "No records found for the given order id!", vbCritical, "Warning!"
    CmdCancel_Click
    Exit Sub
End If

sMode = "MOD"
fraBank.Enabled = False
fraOrder.Enabled = True
txtOrderNo.Locked = True
dtpOrdDate.SetFocus
fraItemsAll.Enabled = True
fraListItems.Enabled = True
cmdPrintWrd.Enabled = False

EnableButtons False, False, False, True, True, False
End Sub

Private Sub cmdGo_Click()
    If txtBnkPrefix.Text = "" Then
        MsgBox "Invalid Bank Prefix.", vbCritical, "Warning!"
        CmdCancel_Click
        Exit Sub
    End If
    If Not IsNumeric(txtOrderNo.Text) Then
        MsgBox "Invalid Order No. Please enter a valid Order No for the selected bank.", vbCritical, "Warning!"
        CmdCancel_Click
        Exit Sub
    End If
    
    
    SQLStmt = " SELECT OD.BankPrefix, OD.OrderID, OD.OrderDate, OD.TotalAmount, OD.PrevBankLoanNo, OD.Remarks, OD.Interest, OD.ClosureDate, OD.AmtReceived, Cus.CustCode, Cus.CustFirstName, Cus.CustLastName," & _
              " Cus.Address1, Cus.Address2, Cus.Address3, Cus.City, Cus.State, Cus.Pincode, Cus.MobileNo, Cus.AltNo, Cus.EmailId," & _
              " OrID.ItemCode, ItDet.ItemDesc, OrID.Weight, OrID.ItemValue, OrID.ItemQuantity, OD.Status " & _
              " FROM ((OrderDetails OD " & _
              " INNER JOIN OrderItemDetails OrID ON OrID.OrderID = OD.OrderID AND OrID.BankPrefix = OD.BankPrefix ) " & _
              " INNER JOIN Customer Cus ON OD.Custcode = Cus.Custcode) " & _
              " INNER JOIN ItemDets ItDet ON ItDet.Itemcode = OrID.Itemcode " & _
              " WHERE OD.BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'" & _
              " AND OD.OrderID = " & Val(Trim(txtOrderNo.Text))
    Set rs = Conn.Execute(SQLStmt)
    
    ' Create a Recordset by executing an SQL statement.
    If Not rs.EOF Then
        rs.MoveFirst
        
        lvOrderList.ListItems.Clear
        EnableButtons True, True, True, False, False, True
    Else
        MsgBox "No records found for the given order id!", vbCritical, "Warning!"
        CmdCancel_Click
        Exit Sub
    End If
    
    Do While Not rs.EOF
        dtpOrdDate.Value = rs("OrderDate")
        lblCustCode.Caption = rs("CustCode")
        txtCustName.Text = rs("CustFirstName")
        txtLastName.Text = rs("CustLastName")
        lblLastName.Caption = rs("CustLastName")
        lblCustAddress.Caption = rs("Address1") & vbCrLf & rs("Address2") & vbCrLf & rs("Address3") & vbCrLf & rs("City")
        lblMobNo.Caption = IIf(IsNull(rs("MobileNo")), "", rs("MobileNo"))
        lblEmail.Caption = IIf(IsNull(rs("EmailId")), "", rs("EmailId"))
        lblAltContNo.Caption = IIf(IsNull(rs("AltNo")), "", rs("AltNo"))
        lblStatus.Caption = UCase(rs("Status"))
        txtPrevLoanNo.Text = IIf(IsNull(rs("PrevBankLoanNo")), "", rs("PrevBankLoanNo"))
        txtRemarks.Text = IIf(IsNull(rs("Remarks")), "", rs("Remarks"))
        
        Set lsItemDets = Me.lvOrderList.ListItems.add(, , Me.lvOrderList.ListItems.Count + 1)
        lsItemDets.SubItems(1) = IIf(IsNull(rs("ItemCode")), "", rs("ItemCode"))
        lsItemDets.SubItems(2) = IIf(IsNull(rs("ItemDesc")), "", rs("ItemDesc"))
        lsItemDets.SubItems(3) = IIf(IsNull(rs("ItemQuantity")), "", rs("ItemQuantity"))
        lsItemDets.SubItems(4) = IIf(IsNull(rs("Weight")), "", rs("Weight"))
        lsItemDets.SubItems(5) = IIf(IsNull(rs("ItemValue")), "", rs("ItemValue"))
        
        meboxPrinciple.Text = IIf(IsNull(rs("TotalAmount")), "", rs("TotalAmount"))
        meBoxAmtRec.Text = IIf(IsNull(rs("AmtReceived")), "", rs("AmtReceived"))
        meboxInt.Text = IIf(IsNull(rs("Interest")), "", rs("Interest"))
        dtpCloseDate.Value = IIf(IsNull(rs("ClosureDate")), Now, rs("ClosureDate"))
        lblAmtinWrds.Caption = SpellNumber(meboxPrinciple.Text)
        rs.MoveNext
    Loop
    lvCustomerList.Visible = False
    
    If lblStatus.Caption = "CLOSED" Then
        EnableButtons True, False, False, False, False, False
        fraClose.Enabled = False
    End If
    
    If lvOrderList.ListItems.Count > 0 Then
        EnableItemButtons True, True, True, False, False
    End If
    
    lblTotalDays(20).Caption = ""
    CalcInterest
    ReorderSlNo
        
    cmdPrintWrd.Enabled = True
        
    'CalcInterest ' (Int(meboxPrinciple.Text), date("01/01/2020"))
    'CalcInterestTEST
End Sub

Private Sub cmdItemAdd_Click()
    If lvOrderList.ListItems.Count >= 5 Then
        MsgBox "Maximum limit reached. You cannot add more than 5 items.", vbCritical, "Max Limit Exceeded"
        Exit Sub ' Stop execution here so no new line is added
    End If
    
    strItmMode = "Add"
    ClearItemTextBoxes
    fmeItems.Enabled = True
    fraItemsAll.Enabled = True
    fraListItems.Enabled = True
    EnableItemButtons False, False, False, True, True
    cmbItems.SetFocus
End Sub

Private Sub cmdItemCancel_Click()
    strItmMode = ""
    fmeItems.Enabled = False
'    fraItemsAll.Enabled = False
'    fraListItems.Enabled = False
    EnableItemButtons True, True, True, False, False

'    If lvOrderList.ListItems.Count > 0 Then
'        EnableItemButtons True, True, True, False, False
'        ReorderSlNo
'        If lvOrderList.ListItems.Count = 0 Then EnableItemButtons True, False, False, False, False
'    End If
    ClearItemTextBoxes
End Sub

Private Sub cmdItemDel_Click()
If Len(cmbItems.Text) = 0 Then MsgBox "Items should be selected before deleting", vbExclamation: Exit Sub
    
If lvOrderList.ListItems.Count > 0 Then
    lvOrderList.ListItems.Remove (lvOrderList.SelectedItem.Index)
    ReorderSlNo
    If lvOrderList.ListItems.Count = 0 Then EnableItemButtons True, False, False, False, False
End If
ClearItemTextBoxes
End Sub

Private Sub cmdItemEdit_Click()
If Len(cmbItems.Text) = 0 Then MsgBox "Items should be selected before editing", vbExclamation: Exit Sub

If lvOrderList.ListItems.Count > 0 Then
    strItmMode = "Mod"
    fmeItems.Enabled = True
    fraItemsAll.Enabled = True
    fraListItems.Enabled = True
    EnableItemButtons False, False, False, True, True
    cmbItems.SetFocus
End If
End Sub

Private Sub cmdItemUpd_Click()
If IsNumeric(txtItemValue.Text) = True And Val(Trim(txtItemValue.Text)) < 0 Then
    MsgBox "Please enter a valid weight in grams (###.###)", vbInformation, "Information"
    Exit Sub
End If

If IsNumeric(txtItemValue.Text) = True And Val(Trim(txtItemValue.Text)) < 0 Then
    MsgBox "Please enter the Amount > 0", vbInformation, "Information"
    Exit Sub
End If

If strItmMode = "Add" Then
    If Len(cmbItems.Text) > 0 And IsNumeric(txtQty.Text) = True And IsNumeric(txtWt.Text) = True And IsNumeric(txtItemValue.Text) = True Then
        Set liOrders = lvOrderList.ListItems.add(, , lvOrderList.ListItems.Count + 1)
        liOrders.SubItems(1) = cmbItems.ItemData(cmbItems.ListIndex)
        liOrders.SubItems(2) = cmbItems.Text
        liOrders.SubItems(3) = Trim(txtQty.Text)
        liOrders.SubItems(4) = Trim(txtWt.Text)
        liOrders.SubItems(5) = Trim(txtItemValue.Text)
    Else
        MsgBox "Invalid Value in required fields!", vbInformation, "Information"
        Exit Sub
    End If
    lvOrderList_ItemClick lvOrderList.ListItems.Item(lvOrderList.ListItems.Count)
    ClearItemTextBoxes
ElseIf strItmMode = "Mod" Then
    If Len(cmbItems.Text) > 0 And IsNumeric(txtQty.Text) = True And IsNumeric(txtWt.Text) = True And IsNumeric(txtItemValue.Text) = True Then
        Set liOrders = lvOrderList.ListItems.Item(iSelIndx)
        
        liOrders.SubItems(1) = cmbItems.ItemData(cmbItems.ListIndex)
        liOrders.SubItems(2) = cmbItems.Text
        liOrders.SubItems(3) = Trim(txtQty.Text)
        liOrders.SubItems(4) = Trim(txtWt.Text)
        liOrders.SubItems(5) = Trim(txtItemValue.Text)
    Else
        MsgBox "Invalid Value in required fields!", vbInformation, "Information"
    End If
    ClearItemTextBoxes
End If
ReorderSlNo
fmeItems.Enabled = False
'fraItemsAll.Enabled = False
EnableItemButtons True, True, True, False, False
lvOrderList.SetFocus


End Sub

Private Sub cmdReset_Click()

End Sub

Private Sub cmdPrint_Click()
If Trim(txtOrderNo.Text) = "" Or Val(txtOrderNo.Text) = 0 Then
    MsgBox "Invalid Order No", vbCritical, "Information"
    Exit Sub
End If

If Len(Trim(txtCustName)) <= 0 Then
    MsgBox "Invalid Customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Val(lblCustCode.Caption) = 0 Or Len(lblCustCode.Caption) = 0 Then
    MsgBox "Invalid Customer. Please select the customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Len(Trim(txtOrderNo.Text)) = 0 Then
    MsgBox "Invalid Order No", vbCritical, "Information"
    txtOrderNo.SetFocus
    Exit Sub
End If

iTotQty = ChkTotalQty
If iTotQty = 0 Then
    MsgBox "Invalid Items. Please select the items.", vbInformation, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If IsNumeric(meBoxAmtRec.Text) = True And Val(Trim(meBoxAmtRec.Text)) = 0 Then
    MsgBox "Please Enter the Total Amount > 0", vbCritical, "Warning!!!"
    Exit Sub
End If


Set RepConn = New ADODB.Connection

'Working fine for MDB
RepConn.ConnectionString = "provider=Microsoft.Jet.OLEDB.4.0;data source=" & App.Path & "\MMF-S.mdb"
RepConn.Open

'Set CRRep = CRApp.OpenReport("E:\MMS Code\MMS\Reports\OrderReceipt.rpt")
Set CRRep = CRApp.OpenReport(App.Path & "\Reports\OrderReceipt.rpt")

' ++++++++++c goOOD using viewer
'frmCrysRep.CRViewer1.ReportSource = CRRep
'frmCrysRep.CRViewer1.ViewReport
'
'CRRep.ParameterFields.Item(1).AddCurrentValue Int(txtOrderNo.Text)
'frmCrysRep.Show
''+++++ END

frmCrysRep.CRViewer1.ReportSource = CRRep
'frmCrysRep.CRViewer1.ViewReport
CRRep.ParameterFields.Item(1).AddCurrentValue Int(txtOrderNo.Text)
frmCrysRep.Show


'' NNEED TO UN COMMENT +++++++++++
'CRRep.PrinterSetup Me.hWnd
'CRRep.PrintOut False
''+++++++++
 
' TAMIL REPORT
' ===============
'Set CRRep = CRApp.OpenReport("E:\MMS Code\MMS\Reports\OrderReceipt.rpt")
'Set CRRep = CRApp.OpenReport(App.Path & "\Reports\OrderReceiptTamil.rpt")

'frmCrysRep.CRViewer1.ReportSource = CRRep
'CRRep.ParameterFields.Item(1).AddCurrentValue Int(txtOrderNo.Text)
'frmCrysRep.Show

' NEED TO UN COMMENT +++++++++++
'CRRep.PrinterSetup Me.hWnd
'CRRep.PrintOut False

'+++++++++

End Sub

Private Sub cmdPrintWrd_Click()
Dim wdApp As Object
Dim wdDoc As Object
Dim db As DAO.Database
Dim rs As DAO.Recordset

Dim itemIndex As Integer

ConnectDB

Set db = OpenDatabase(App.Path & "\MMF-S.mdb")
Set rs = db.OpenRecordset("SELECT * FROM CustomerTamil")

If Trim(txtOrderNo.Text) = "" Or Val(txtOrderNo.Text) = 0 Then
    MsgBox "Invalid Order No", vbCritical, "Information"
    Exit Sub
End If

If Len(Trim(txtCustName)) <= 0 Then
    MsgBox "Invalid Customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Val(lblCustCode.Caption) = 0 Or Len(lblCustCode.Caption) = 0 Then
    MsgBox "Invalid Customer. Please select the customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Len(Trim(txtOrderNo.Text)) = 0 Then
    MsgBox "Invalid Order No", vbCritical, "Information"
    txtOrderNo.SetFocus
    Exit Sub
End If

iTotQty = ChkTotalQty
If iTotQty = 0 Then
    MsgBox "Invalid Items. Please select the items.", vbInformation, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If IsNumeric(meBoxAmtRec.Text) = True And Val(Trim(meBoxAmtRec.Text)) = 0 Then
    MsgBox "Please Enter the Total Amount > 0", vbCritical, "Warning!!!"
    Exit Sub
End If

SQLStmt = " SELECT OD.BankPrefix, OD.OrderID, OD.OrderDate, OD.TotalAmount, OD.PrevBankLoanNo, OD.Remarks, OD.Interest, OD.ClosureDate, OD.AmtReceived, Cus.CustCode, Cus.CustFirstName, Cus.CustLastName," & _
          " Cus.Address1, Cus.Address2, Cus.Address3, Cus.City, Cus.State, Cus.Pincode, Cus.MobileNo, Cus.AltNo, Cus.EmailId," & _
          " OrID.ItemCode, ItDet.ItemDescTamil, OrID.Weight, OrID.ItemValue, OrID.ItemQuantity, OD.Status " & _
          " FROM ((OrderDetails OD " & _
          " INNER JOIN OrderItemDetails OrID ON OrID.OrderID = OD.OrderID AND OrID.BankPrefix = OD.BankPrefix ) " & _
          " INNER JOIN CustomerTamil Cus ON OD.Custcode = Cus.Custcode) " & _
          " INNER JOIN ItemDets ItDet ON ItDet.Itemcode = OrID.Itemcode " & _
          " WHERE OD.BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'" & _
          " AND OD.OrderID = " & Val(Trim(txtOrderNo.Text))

'Set rs = db.OpenRecordset(SQLStmt)
Set rsTam = Conn.Execute(SQLStmt)

' Start Word
Set wdApp = CreateObject("Word.Application")
wdApp.Visible = True

' Open template
Set wdDoc = wdApp.Documents.add(App.Path & "\PrintSetup\PrintOut-Tamil2.dotx")
Set oTable1 = wdDoc.Tables(1)
Set oTable2 = wdDoc.Tables(2)
Set oTable3 = wdDoc.Tables(3)
Set oTable4 = wdDoc.Tables(4)
Set oTable5 = wdDoc.Tables(5)
Set oTable6 = wdDoc.Tables(6) ' Change (1) if it's a different table in the doc
'Set oTable7 = wdDoc.Tables(7) ' Remarks table
'Set oTable8 = wdDoc.Tables(8) ' Remarks table

' Ensure Tamil font
'wdDoc.Content.Font.Name = "LathaRegular"
'wdDoc.Content.Font.Size = "10"
'wdDoc.Content.Font.Bold = True

itemIndex = 1

'oTable1.Borders.Enable = False
'oTable2.Borders.Enable = False
'oTable3.Borders.Enable = False
'oTable4.Borders.Enable = False
'oTable5.Borders.Enable = False
'oTable6.Borders.Enable = False
'
'oTable1.Range.Font.Name = "LathaRegular"
'
'oTable1.Cell(1, 2).Range.Font.Size = 16
'oTable1.Cell(1, 2).Range.Font.Bold = True
'
''oTable1.Range.Font.Size = 12
'oTable1.Cell(2, 2).Range.Font.Size = 12
'oTable1.Cell(2, 2).Range.Font.Bold = True
'
'oTable2.Range.Font.Name = "LathaRegular"
'oTable2.Range.Font.Size = 9
'oTable2.Cell(2, 3).Range.Font.Size = 14
'oTable2.Cell(4, 3).Range.Font.Size = 11
'
'oTable2.Cell(2, 3).Range.Font.Bold = True
'
'
'oTable3.Range.Font.Name = "LathaRegular"
'oTable3.Range.Font.Size = 10
'
'oTable5.Range.Font.Name = "LathaRegular"
'oTable5.Range.Font.Size = 12
'oTable5.Cell(1, 2).Range.Font.Size = 16
'oTable5.Cell(1, 2).Range.Font.Bold = True
'
'oTable5.Cell(2, 2).Range.Font.Size = 12
'oTable5.Cell(2, 2).Range.Font.Bold = True
'
'oTable6.Range.Font.Name = "LathaRegular"
'oTable6.Range.Font.Size = 9
'oTable6.Cell(2, 3).Range.Font.Size = 14
'oTable6.Cell(4, 3).Range.Font.Size = 11
'oTable6.Cell(2, 3).Range.Font.Bold = True
'
'
'oTable7.Range.Font.Name = "LathaRegular"
'oTable7.Range.Font.Size = 10

Do While Not rsTam.EOF And itemIndex <= 5
    If itemIndex = 1 Then
        ' Loading Order Details
        oTable1.Cell(1, 2).Range.Text = rsTam!OrderID
        oTable1.Cell(3, 2).Range.Text = Format$(rsTam!OrderDate, "dd-mm-yyyy")
        
        ' Loading Customer details
        oTable2.Cell(1, 2).Range.Text = IIf(IsNull(rsTam!CustFirstName), "", rsTam!CustFirstName)
        oTable2.Cell(2, 2).Range.Text = IIf(IsNull(rsTam!CustLastName), "", rsTam!CustLastName)
        oTable2.Cell(3, 2).Range.Text = IIf(IsNull(rsTam!Address1), "", rsTam!Address1)
        oTable2.Cell(3, 3).Range.Text = IIf(IsNull(rsTam!Address2), "", rsTam!Address2)
        oTable2.Cell(4, 2).Range.Text = IIf(IsNull(rsTam!Address3), "", rsTam!Address3)
        oTable2.Cell(4, 3).Range.Text = IIf(IsNull(rsTam!City), "", rsTam!City)
        oTable2.Cell(5, 2).Range.Text = IIf(IsNull(rsTam!MobileNo), "", rsTam!MobileNo)
        
        ' Total Amount and Tot Weight
'        oTable2.Cell(2, 4).Range.Text = "Rs. " & Format$(rsTam!TotalAmount, "0,000") & "/-"
        oTable2.Cell(2, 4).Range.Text = "Rs. " & Format(rsTam!TotalAmount, "#,##,###") & "/-" ' rsTam!TotalAmount
        oTable2.Cell(5, 4).Range.Text = Format$(txtTotWeight.Text, "0.000")
        
        ' Amount in Words Tamil
        wdDoc.Bookmarks("AmountWords1").Range.Font.Name = "Calibri"
        wdDoc.Bookmarks("AmountWords1").Range.Font.Size = 10
        wdDoc.Bookmarks("AmountWords1").Range.Text = "Amount: " & lblAmtinWrds.Caption ' SpellNumberTamil(rsTam!TotalAmount)
    End If
    ' Filling the Items Table rows with specific fields
    oTable3.Cell(itemIndex + 1, 1).Range.Text = itemIndex 'rs.Fields("").Value & ""
    oTable3.Cell(itemIndex + 1, 2).Range.Text = rsTam.Fields("ItemDescTamil").Value & ""
    oTable3.Cell(itemIndex + 1, 3).Range.Text = rsTam.Fields("ItemQuantity").Value & ""
    oTable3.Cell(itemIndex + 1, 4).Range.Text = Format$(rsTam.Fields("Weight").Value & "", "0.000")
    
    oTable3.Cell(2, 5).Range.Text = "Remarks "
    oTable3.Cell(3, 5).Range.Text = IIf(IsNull(rsTam!Remarks), "", rsTam!Remarks)


    ' ----------------------------------
    ' Duplicate Print Copy DataFilling
    ' ----------------------------------
    If itemIndex = 1 Then
        oTable4.Cell(1, 2).Range.Text = rsTam!OrderID
        oTable4.Cell(3, 2).Range.Text = Format$(rsTam!OrderDate, "dd-mm-yyyy")
        
        ' Loading Customer details
        oTable5.Cell(1, 2).Range.Text = IIf(IsNull(rsTam!CustFirstName), "", rsTam!CustFirstName)
        oTable5.Cell(2, 2).Range.Text = IIf(IsNull(rsTam!CustLastName), "", rsTam!CustLastName)
        oTable5.Cell(3, 2).Range.Text = IIf(IsNull(rsTam!Address1), "", rsTam!Address1)
        oTable5.Cell(3, 3).Range.Text = IIf(IsNull(rsTam!Address2), "", rsTam!Address2)
        oTable5.Cell(4, 2).Range.Text = IIf(IsNull(rsTam!Address3), "", rsTam!Address3)
        oTable5.Cell(4, 3).Range.Text = IIf(IsNull(rsTam!City), "", rsTam!City)
        oTable5.Cell(5, 2).Range.Text = IIf(IsNull(rsTam!MobileNo), "", rsTam!MobileNo)
        
        'oTable5.Cell(2, 4).Range.Font.Size = 14
        ' Total Amount and Tot Weight
        oTable5.Cell(2, 4).Range.Text = "Rs. " & Format(rsTam!TotalAmount, "#,##,###") & "/-"
        oTable5.Cell(5, 4).Range.Text = Format$(txtTotWeight.Text, "0.000") 'txtTotWeight.Text
        
'        Set wordRange = wdDoc.Range(oTable5.Cell(5, 4).Range.Text = Format$(txtTotWeight.Text, "0.000"))
'        startChar = wordRange.End - 2
'        endChar = wordRange.End
'        wdDoc.Range(startChar, endChar).Font.Italic = True
'
        ' Amount in Words Tamil
        wdDoc.Bookmarks("AmountWords2").Range.Font.Name = "Calibri"
        wdDoc.Bookmarks("AmountWords2").Range.Font.Size = 10
        wdDoc.Bookmarks("AmountWords2").Range.Text = "Amount: " & lblAmtinWrds.Caption ' SpellNumberTamil(rsTam!TotalAmount)
    End If
   
     
    ' Filling the Items Table rows with specific fields
    oTable6.Cell(itemIndex + 1, 1).Range.Text = itemIndex 'rs.Fields("").Value & ""
    oTable6.Cell(itemIndex + 1, 2).Range.Text = rsTam.Fields("ItemDescTamil").Value & ""
    oTable6.Cell(itemIndex + 1, 3).Range.Text = rsTam.Fields("ItemQuantity").Value & ""
    oTable6.Cell(itemIndex + 1, 4).Range.Text = Format$(rsTam.Fields("Weight").Value & "", "0.000")
    
    oTable6.Cell(2, 5).Range.Text = "Remarks "
    oTable6.Cell(3, 5).Range.Text = IIf(IsNull(rsTam!Remarks), "", rsTam!Remarks)
    
    itemIndex = itemIndex + 1
    rsTam.MoveNext
Loop

' Print Word Doc
wdDoc.PrintPreview
wdDoc.Activate
wdDoc.ActiveWindow.ActivePane.View.Zoom.Percentage = 100
AppActivate wdDoc

cmdPrintWrd.Enabled = False

End Sub

Private Sub CmdSave_Click()
Dim bIntBank As Boolean
Dim iBnkOrderNo As Long
Dim iTotQty As Integer
Dim strBnkPrefix As String

If Len(Trim(txtCustName)) <= 0 Then
    MsgBox "Invalid Customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Val(lblCustCode.Caption) = 0 Or Len(lblCustCode.Caption) = 0 Then
    MsgBox "Invalid Customer. Please select the customer.", vbCritical, "Information"
    txtCustName.SetFocus
    Exit Sub
End If

If Len(Trim(txtOrderNo.Text)) = 0 Then
    MsgBox "Invalid Order No", vbCritical, "Information"
    txtOrderNo.SetFocus
    Exit Sub
End If

iTotQty = ChkTotalQty
If iTotQty = 0 Then
    MsgBox "Invalid Items. Please select the items.", vbInformation, "Information"
    txtCustName.SetFocus
    Exit Sub
End If


'If MsgBox("Do you want to save it as M?" & vbCr & _
'       "Press Yes for M or No for B", vbQuestion + vbYesNo) = vbYes Then
'    txtInOut.Text = "M"
'Else
'    txtInOut.Text = "B"
'End If

'MsgBox "TxtInOut : " & txtInOut.Text
'Exit Sub

If cmbBank.Text = "M" Then
    iBnkOrderNo = Val(txtOrderNo.Text)
    bIntBank = False
'    strBnkPrefix = "I-"
Else
    iBnkOrderNo = Val(txtOrderNo.Text)
    bIntBank = True
'    strBnkPrefix = "B-"
End If

'MsgBox iBnkOrderNo

If sMode = "ADD" Then
    If MsgBox("Are you sure want to Save this record?", vbYesNo + vbQuestion, "Confirmation...") = vbYes Then
        SQLStmt = "INSERT INTO OrderDetails (CustCode, BankPrefix, OrderID, OrderDate, TotalNoItems, TotalAmount, PrevBankLoanNo, Remarks, ExtBankLoan, Status, InOut) VALUES (" & _
                  Val(lblCustCode.Caption) & ",'" & Left(Trim(txtBnkPrefix.Text), 1) & "'," & iBnkOrderNo & ",'" & _
                  dtpOrdDate.Value & "'," & iTotQty & "," & Val(meboxPrinciple.Text) & ",'" & _
                  txtPrevLoanNo.Text & "','" & txtRemarks.Text & "'," & bIntBank & ",'Open','" & txtInOut.Text & "')"
        Conn.Execute SQLStmt
        
        For i = 1 To lvOrderList.ListItems.Count
            SQLStmt = "INSERT INTO OrderItemDetails (BankPrefix, OrderID, OrderDate, ItemCode, ItemQuantity, Weight, ItemValue) VALUES ('" & _
                      "" & Left(Trim(txtBnkPrefix.Text), 1) & "'," & iBnkOrderNo & ",'" & _
                      dtpOrdDate.Value & "'," & Val(lvOrderList.ListItems.Item(i).SubItems(1)) & "," & Val(lvOrderList.ListItems.Item(i).SubItems(3)) & "," & _
                      Format(Val(lvOrderList.ListItems.Item(i).SubItems(4)), "0.000") & "," & Val(lvOrderList.ListItems.Item(i).SubItems(5)) & ")"
            Conn.Execute SQLStmt
        Next
    Else
        CmdCancel_Click
    End If
'    LoadCustomerList
'    lvCustomerDets_ItemClick lvCustomerDets.ListItems.Item(lvCustomerDets.ListItems.Count)
ElseIf sMode = "MOD" Then
    If MsgBox("Are you sure want to Update this record?", vbYesNo + vbQuestion, "Confirmation...") = vbYes Then
        SQLStmt = "UPDATE OrderDetails SET CustCode = " & Val(lblCustCode.Caption) & ", BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & _
                  "', OrderID = " & iBnkOrderNo & ", OrderDate = '" & dtpOrdDate.Value & "', TotalNoItems = " & iTotQty & _
                  ", TotalAmount = " & Val(meboxPrinciple.Text) & ", PrevBankLoanNo = '" & txtPrevLoanNo.Text & "', Remarks = '" & Trim(txtRemarks.Text) & _
                  "', ExtBankLoan = " & bIntBank & ", Status = 'Open', InOut = '" & Trim(UCase(txtInOut.Text)) & "'" & _
                  " WHERE OrderID = " & Val(Trim(txtOrderNo.Text)) & " AND BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'"
        Conn.Execute SQLStmt
        
        ' Delete all records from OrderItemDetails table
        SQLStmt = "DELETE * FROM OrderItemDetails WHERE OrderID = " & Val(Trim(txtOrderNo.Text)) & " AND BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'"
        Conn.Execute SQLStmt

        ' Add all records into OrderItemDetails
        For i = 1 To lvOrderList.ListItems.Count
            SQLStmt = "INSERT INTO OrderItemDetails (BankPrefix, OrderID, OrderDate, ItemCode, ItemQuantity, Weight, ItemValue) VALUES ('" & _
                      "" & Left(Trim(txtBnkPrefix.Text), 1) & "'," & iBnkOrderNo & ",'" & _
                      dtpOrdDate.Value & "'," & Val(lvOrderList.ListItems.Item(i).SubItems(1)) & "," & Val(lvOrderList.ListItems.Item(i).SubItems(3)) & "," & _
                      Format(Val(lvOrderList.ListItems.Item(i).SubItems(4)), "0.000") & "," & Val(lvOrderList.ListItems.Item(i).SubItems(5)) & ")"
            Conn.Execute SQLStmt
        Next
    Else
        CmdCancel_Click
    End If
End If
EnableButtons True, True, True, False, False, True

fraBank.Enabled = True
fraOrder.Enabled = False
fmeItems.Enabled = False
fraItemsAll.Enabled = False
fraListItems.Enabled = False

txtOrderNo.Locked = False
txtOrderNo.SetFocus

cmdPrintWrd.Enabled = True
'SendKeys "{Home}+{End}"
End Sub

Private Sub Command_Click()
'Dim f As New frmChil
'f.WebBrowser1.Navigate "F:\KarthiK\Personal\Midintt Software\VB\MMF - Branch2\sample.docx"
'f.Show
End Sub

Private Sub Command1_Click()
Dim wdApp As Object
Dim wdDoc As Object
Dim db As DAO.Database
Dim rs As DAO.Recordset

Set db = OpenDatabase(App.Path & "\MMF-S.mdb")
Set rs = db.OpenRecordset("SELECT * FROM CustomerTamil")


SQLStmt = " SELECT OD.BankPrefix, OD.OrderID, OD.OrderDate, OD.TotalAmount, OD.PrevBankLoanNo, OD.Remarks, OD.Interest, OD.ClosureDate, OD.AmtReceived, Cus.CustCode, Cus.CustFirstName, Cus.CustLastName," & _
          " Cus.Address1, Cus.Address2, Cus.Address3, Cus.City, Cus.State, Cus.Pincode, Cus.MobileNo, Cus.AltNo, Cus.EmailId," & _
          " OrID.ItemCode, ItDet.ItemDesc, OrID.Weight, OrID.ItemValue, OrID.ItemQuantity, OD.Status " & _
          " FROM ((OrderDetails OD " & _
          " INNER JOIN OrderItemDetails OrID ON OrID.OrderID = OD.OrderID AND OrID.BankPrefix = OD.BankPrefix ) " & _
          " INNER JOIN CustomerTamil Cus ON OD.Custcode = Cus.Custcode) " & _
          " INNER JOIN ItemDets ItDet ON ItDet.Itemcode = OrID.Itemcode " & _
          " WHERE OD.BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'" & _
          " AND OD.OrderID = " & Val(Trim(txtOrderNo.Text))

Set rs = db.OpenRecordset(SQLStmt)


' Start Word
Set wdApp = CreateObject("Word.Application")
wdApp.Visible = True

' Open template
Set wdDoc = wdApp.Documents.add(App.Path & "\PrintOutTamil2.dotx")
Set oTable = wdDoc.Tables(1) ' Change (1) if it's a different table in the doc

' Ensure Tamil font
wdDoc.Content.Font.Name = "LathaRegular"

Dim itemIndex As Integer
itemIndex = 1

' Fill bookmarks


Do While Not rs.EOF And itemIndex <= 5
    If itemIndex = 1 Then
        wdDoc.Bookmarks("FirstName").Range.Text = rs!CustFirstName
        wdDoc.Bookmarks("LastName").Range.Text = rs!CustLastName
        wdDoc.Bookmarks("Address1").Range.Text = rs!Address1
        wdDoc.Bookmarks("Address2").Range.Text = rs!Address2
        wdDoc.Bookmarks("City").Range.Text = rs!City
        wdDoc.Bookmarks("OrderNo").Range.Text = rs!OrderID
        wdDoc.Bookmarks("OrderDate").Range.Text = Format$(rs!OrderDate, "dd-mmm-yyyy")
        wdDoc.Bookmarks("TotalAmount").Range.Text = rs!TotalAmount
    End If
    
    If rs!itemvalue <> 0 Then
        wdDoc.Bookmarks("TotalWeight").Range.Text = rs!Weight
    End If
    
    
    ' Example: Filling row 1 with specific fields
    ' oTable.Cell(Row, Column).Range.Text = Value
    oTable.Cell(itemIndex, 1).Range.Text = itemIndex 'rs.Fields("").Value & ""
    oTable.Cell(itemIndex, 2).Range.Text = rs.Fields("ItemDesc").Value & ""
    oTable.Cell(itemIndex, 3).Range.Text = rs.Fields("ItemQuantity").Value & ""
    oTable.Cell(itemIndex, 4).Range.Text = rs.Fields("Weight").Value & ""
    
    
    
'    wdDoc.Bookmarks("Item" & itemIndex).Range.Text = itemIndex & "     " & rs!ItemDesc & "      " & rs!ItemQuantity & "      " & rs!Weight
'    wdDoc.Bookmarks("Item" & itemIndex).Range.Text = rs!City
'    wdDoc.Bookmarks("Item" & itemIndex).Range.Text = rs!City
    
    itemIndex = itemIndex + 1
    rs.MoveNext
Loop
' Amount ? Tamil words
'wdDoc.Bookmarks("AmountWords").Range.Text = NumberToTamilWords(rs!Amount)

' Print
wdDoc.Activate
'wdDoc.PrintOut
End Sub

Private Sub Command2_Click()
Dim wdApp As Object
Dim wdDoc As Object
Dim db As DAO.Database
Dim rs As DAO.Recordset

Dim itemIndex As Integer

ConnectDB
'
Set db = OpenDatabase(App.Path & "\MMF-S.mdb")
Set rs = db.OpenRecordset("SELECT * FROM CustomerTamil")

SQLStmt = " SELECT OD.BankPrefix, OD.OrderID, OD.OrderDate, OD.TotalAmount, OD.PrevBankLoanNo, OD.Remarks, OD.Interest, OD.ClosureDate, OD.AmtReceived, Cus.CustCode, Cus.CustFirstName, Cus.CustLastName," & _
          " Cus.Address1, Cus.Address2, Cus.Address3, Cus.City, Cus.State, Cus.Pincode, Cus.MobileNo, Cus.AltNo, Cus.EmailId," & _
          " OrID.ItemCode, ItDet.ItemDescTamil, OrID.Weight, OrID.ItemValue, OrID.ItemQuantity, OD.Status " & _
          " FROM ((OrderDetails OD " & _
          " INNER JOIN OrderItemDetails OrID ON OrID.OrderID = OD.OrderID AND OrID.BankPrefix = OD.BankPrefix ) " & _
          " INNER JOIN CustomerTamil Cus ON OD.Custcode = Cus.Custcode) " & _
          " INNER JOIN ItemDets ItDet ON ItDet.Itemcode = OrID.Itemcode " & _
          " WHERE OD.BankPrefix = '" & Left(txtBnkPrefix.Text, 1) & "'" & _
          " AND OD.OrderID = " & Val(Trim(txtOrderNo.Text))

'Set rs = db.OpenRecordset(SQLStmt)
Set rsTam = Conn.Execute(SQLStmt)



' Start Word
Set wdApp = CreateObject("Word.Application")
wdApp.Visible = True

' Open template
Set wdDoc = wdApp.Documents.add(App.Path & "\PrintOut-Tamil.dotx")
Set oTable1 = wdDoc.Tables(1)
Set oTable2 = wdDoc.Tables(2)
Set oTable3 = wdDoc.Tables(3)
Set oTable4 = wdDoc.Tables(4)
Set oTable5 = wdDoc.Tables(5)
Set oTable6 = wdDoc.Tables(6) ' Change (1) if it's a different table in the doc

' Ensure Tamil font
wdDoc.Content.Font.Name = "LathaRegular"
wdDoc.Content.Font.Size = "10"
wdDoc.Content.Font.Bold = True

itemIndex = 1

oTable1.Range.Font.Name = "LathaRegular"
oTable1.Range.Font.Size = 12
oTable1.Cell(2, 2).Range.Font.Size = 10

oTable2.Range.Font.Name = "LathaRegular"
oTable2.Range.Font.Size = 8
oTable2.Cell(2, 3).Range.Font.Size = 10
oTable2.Cell(4, 3).Range.Font.Size = 9

oTable3.Range.Font.Name = "LathaRegular"
oTable3.Range.Font.Size = 8


oTable4.Range.Font.Name = "LathaRegular"
oTable4.Range.Font.Size = 12
oTable4.Cell(2, 2).Range.Font.Size = 10

oTable5.Range.Font.Name = "LathaRegular"
oTable5.Range.Font.Size = 8
oTable5.Cell(2, 3).Range.Font.Size = 10
oTable5.Cell(4, 3).Range.Font.Size = 9

oTable6.Range.Font.Name = "LathaRegular"
oTable6.Range.Font.Size = 8

Do While Not rsTam.EOF And itemIndex <= 5
    If itemIndex = 1 Then
        oTable1.Cell(1, 2).Range.Text = rsTam!OrderID
        oTable1.Cell(2, 2).Range.Text = Format$(rsTam!OrderDate, "dd-mm-yyyy")
        
        oTable2.Cell(1, 1).Range.Text = IIf(IsNull(rsTam!CustFirstName), "", rsTam!CustFirstName)
        oTable2.Cell(2, 1).Range.Text = IIf(IsNull(rsTam!CustLastName), "", rsTam!CustLastName)
        oTable2.Cell(3, 1).Range.Text = IIf(IsNull(rsTam!Address1), "", rsTam!Address1)
        oTable2.Cell(3, 2).Range.Text = IIf(IsNull(rsTam!Address2), "", rsTam!Address2)
        oTable2.Cell(4, 1).Range.Text = IIf(IsNull(rsTam!Address3), "", rsTam!Address3)
        oTable2.Cell(5, 1).Range.Text = IIf(IsNull(rsTam!City), "", rsTam!City)
        oTable2.Cell(5, 2).Range.Text = IIf(IsNull(rsTam!MobileNo), "", rsTam!MobileNo)
        
        oTable2.Cell(2, 3).Range.Text = rsTam!TotalAmount
        oTable2.Cell(4, 3).Range.Text = txtTotWeight.Text
        ' Amount in Words Tamil
        wdDoc.Bookmarks("AmountWords").Range.Text = lblAmtinWrds.Caption ' SpellNumberTamil(rsTam!TotalAmount)
    End If
    
    ' Example: Filling row 1 with specific fields
    oTable3.Cell(itemIndex, 1).Range.Text = itemIndex 'rs.Fields("").Value & ""
    oTable3.Cell(itemIndex, 2).Range.Text = rsTam.Fields("ItemDescTamil").Value & ""
    oTable3.Cell(itemIndex, 3).Range.Text = rsTam.Fields("ItemQuantity").Value & ""
    oTable3.Cell(itemIndex, 4).Range.Text = rsTam.Fields("Weight").Value & ""

    
' Duplicate Copy DataFilling
    If itemIndex = 1 Then
        oTable4.Cell(1, 2).Range.Text = rsTam!OrderID
        oTable4.Cell(2, 2).Range.Text = Format$(rsTam!OrderDate, "dd-mm-yyyy")
        
        oTable5.Cell(1, 1).Range.Text = IIf(IsNull(rsTam!CustFirstName), "", rsTam!CustFirstName)
        oTable5.Cell(2, 1).Range.Text = IIf(IsNull(rsTam!CustLastName), "", rsTam!CustLastName)
        oTable5.Cell(3, 1).Range.Text = IIf(IsNull(rsTam!Address1), "", rsTam!Address1)
        oTable5.Cell(3, 2).Range.Text = IIf(IsNull(rsTam!Address2), "", rsTam!Address2)
        oTable5.Cell(4, 1).Range.Text = IIf(IsNull(rsTam!Address3), "", rsTam!Address3)
        oTable5.Cell(5, 1).Range.Text = IIf(IsNull(rsTam!City), "", rsTam!City)
        oTable5.Cell(5, 2).Range.Text = IIf(IsNull(rsTam!MobileNo), "", rsTam!MobileNo)
        
        oTable5.Cell(2, 3).Range.Text = rsTam!TotalAmount
        oTable5.Cell(4, 3).Range.Text = txtTotWeight.Text
    
        ' Amount in Words Tamil
        wdDoc.Bookmarks("AmountWords2").Range.Text = lblAmtinWrds.Caption ' SpellNumberTamil(rsTam!TotalAmount)
    End If
   
    
    ' Example: Filling row 1 with specific fields
    oTable6.Cell(itemIndex, 1).Range.Text = itemIndex 'rs.Fields("").Value & ""
    oTable6.Cell(itemIndex, 2).Range.Text = rsTam.Fields("ItemDescTamil").Value & ""
    oTable6.Cell(itemIndex, 3).Range.Text = rsTam.Fields("ItemQuantity").Value & ""
    oTable6.Cell(itemIndex, 4).Range.Text = rsTam.Fields("Weight").Value & ""
    
    itemIndex = itemIndex + 1
    rsTam.MoveNext
Loop

' Print
wdDoc.Activate
wdDoc.PrintPreview
'wdDoc.PrintOut

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
MsgBox "Keyasc"
End Sub

Private Sub Form_Load()
    dtpOrdDate.Value = Now
    dtpCloseDate.Value = Now
    ConnectDB
    LoadItems
    LoadBank
    fraItemsAll.Enabled = False
    fraListItems.Enabled = False
    fraClose.Enabled = False
    cmdPrintWrd.Enabled = False
    EnableItemButtons True, False, False, False, False
    EnableButtons True, False, False, False, False, False
End Sub

Private Sub lblStatus_Change()
    If UCase(lblStatus.Caption) = "OPEN" Then
        lblStatus.ForeColor = &H8000&
    ElseIf UCase(lblStatus.Caption) = "CLOSED" Then
        lblStatus.ForeColor = &HFF&
    End If
End Sub


Private Sub lvCustomerList_DblClick()
    bDblClick = True
    'iSelIndx = lvCustomerList.SelectedItem.Index
    txtCustName.Text = lvCustomerList.SelectedItem.SubItems(2)
    txtLastName.Text = lvCustomerList.SelectedItem.SubItems(3)
    lblCustAddress.Caption = lvCustomerList.SelectedItem.SubItems(5) & vbCrLf & lvCustomerList.SelectedItem.SubItems(6) & vbCrLf & lvCustomerList.SelectedItem.SubItems(7) & vbCrLf & lvCustomerList.SelectedItem.SubItems(8)
    lblLastName.Caption = lvCustomerList.SelectedItem.SubItems(3)
    lblMobNo.Caption = lvCustomerList.SelectedItem.SubItems(4)
    lblEmail.Caption = lvCustomerList.SelectedItem.SubItems(10)
    lblAltContNo.Caption = lvCustomerList.SelectedItem.SubItems(12)
    lblCustCode.Caption = lvCustomerList.SelectedItem.SubItems(1)

    lvCustomerList.Visible = False
    txtCustName.SetFocus
'    SendKeys "{Home}+{End}"
    bDblClick = False
End Sub

Private Sub lvCustomerList_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        lvCustomerList_DblClick
    End If
End Sub

Private Sub lvOrderList_ItemClick(ByVal Item As MSComctlLib.ListItem)
    iSelIndx = lvOrderList.SelectedItem.Index
    For i = 0 To cmbItems.ListCount - 1
        If cmbItems.ItemData(i) = lvOrderList.SelectedItem.SubItems(1) Then
            cmbItems.ListIndex = i
        End If
    Next
    txtQty.Text = lvOrderList.SelectedItem.SubItems(3)
    txtWt.Text = lvOrderList.SelectedItem.SubItems(4)
    txtItemValue.Text = lvOrderList.SelectedItem.SubItems(5)
    
    ReorderSlNo
End Sub

Private Sub SSTab1_DblClick()

End Sub

Private Sub meboxInt_LostFocus()
    If Not IsNumeric(meboxInt) Then
        MsgBox "Invalid Interest Amount!", vbCritical, "Warning!"
        meboxInt.SetFocus
'        SendKeys "{Home}+{End}"
        Exit Sub
    End If
    meBoxAmtRec.Text = Val(meboxInt.Text) + Val(meboxPrinciple.Text)
End Sub

'Private Sub optExt_Click()
'    If optInt.Value = True Then
'        txtOrderNo.BackColor = &HC0C0FF
'    Else
'        txtOrderNo.BackColor = &H80FF80
'    End If
'End Sub
'
'Private Sub optInt_Click()
'    If optInt.Value = True Then
'        txtOrderNo.BackColor = &HC0C0FF
'    Else
'        txtOrderNo.BackColor = &H80FF80
'    End If
'End Sub

Private Sub txtCustName_Change()
    If Not bDblClick Then SearchCustomer
    lvCustomerList.Visible = True
    lvCustomerList.ZOrder 0
End Sub

Public Sub SearchCustomer()
    SQLStmt = "Select * From Customer WHERE CustFirstName LIKE '" & Trim(Me.txtCustName.Text) & "%' AND CustLastName LIKE '" & Trim(Me.txtLastName.Text) & "%' AND ActiveStatus = YES "

    Set Rs1 = Conn.Execute(SQLStmt)
    ' Create a Recordset by executing an SQL statement.
    
    Me.lvCustomerList.ListItems.Clear
    If Not Rs1.EOF Then Rs1.MoveFirst
    
    Do While Not Rs1.EOF
        Set lsItmCust = Me.lvCustomerList.ListItems.add(, , Me.lvCustomerList.ListItems.Count + 1)
        lsItmCust.SubItems(1) = Rs1("CustCode")
        lsItmCust.SubItems(2) = IIf(IsNull(Rs1("CustFirstName")), "", Rs1("CustFirstName"))
        lsItmCust.SubItems(3) = IIf(IsNull(Rs1("CustLastName")), "", Rs1("CustLastName"))
        lsItmCust.SubItems(4) = IIf(IsNull(Rs1("MobileNo")), "", Rs1("MobileNo"))
        lsItmCust.SubItems(5) = IIf(IsNull(Rs1("Address1")), "", Rs1("Address1"))
        lsItmCust.SubItems(6) = IIf(IsNull(Rs1("Address2")), "", Rs1("Address2"))
        lsItmCust.SubItems(7) = IIf(IsNull(Rs1("Address3")), "", Rs1("Address3"))
        lsItmCust.SubItems(8) = IIf(IsNull(Rs1("City")), "", Rs1("City"))
        lsItmCust.SubItems(9) = IIf(Rs1("Pincode") = 0, "", Rs1("Pincode"))
        lsItmCust.SubItems(10) = IIf(IsNull(Rs1("EmailId")), "", Rs1("EmailId"))
        lsItmCust.SubItems(11) = IIf(IsNull(Rs1("State")), "", Rs1("State"))
        lsItmCust.SubItems(12) = IIf(IsNull(Rs1("AltNo")), "", Rs1("AltNo"))
        Rs1.MoveNext
    Loop
End Sub

Private Sub txtCustName_KeyDown(KeyCode As Integer, Shift As Integer)
If lvCustomerList.Visible Then
    If KeyCode >= 37 And KeyCode <= 40 Then
        Me.lvCustomerList.SetFocus
    End If
End If
End Sub

Public Sub LoadItems()
Dim iCnt As Integer
' Create a Recordset by executing an SQL statement.
SQLStmt = "Select * From ItemDets ORDER BY ItemDesc"
Set rs = Conn.Execute(SQLStmt)

cmbItems.Clear
Do While Not rs.EOF
    cmbItems.AddItem rs("ItemDesc")
    cmbItems.ItemData(cmbItems.ListCount - 1) = rs("ItemCode")
    rs.MoveNext
Loop
End Sub

Public Sub ReorderSlNo()
Dim intTotWt As Double
Dim intTotAmt As Double
For i = 1 To lvOrderList.ListItems.Count
    lvOrderList.ListItems.Item(i).Text = i
    intTotWt = intTotWt + lvOrderList.ListItems.Item(i).SubItems(4)
    intTotAmt = intTotAmt + lvOrderList.ListItems.Item(i).SubItems(5)
Next
meboxPrinciple.Text = intTotAmt
txtTotWeight.Text = intTotWt
txtTotItemValues.Text = intTotAmt
'meboxInt.Text = intTotAmt
'meBoxAmtRec.Text = intTotAmt

lblAmtinWrds.Caption = SpellNumber(meboxPrinciple.Text)
End Sub

Sub ClearItemTextBoxes()
'If cmbItems.ListCount > 0 Then cmbItems.ListIndex = 0
    LoadItems
    txtItemValue.Text = ""
    txtQty.Text = ""
    txtWt.Text = ""
    txtTotWeight.Text = ""
    txtTotItemValues.Text = ""
    lblTotalDays(20).Caption = ""
End Sub

Private Function EnableItemButtons(add As Boolean, edit As Boolean, del As Boolean, save As Boolean, canc As Boolean)
    cmdItemAdd.Enabled = add
    cmdItemEdit.Enabled = edit
    cmdItemDel.Enabled = del
    cmdItemCancel.Enabled = canc
    cmdItemUpd.Enabled = save
End Function

Private Function EnableButtons(add As Boolean, edit As Boolean, del As Boolean, save As Boolean, canc As Boolean, clos As Boolean)
    CmdAdd.Enabled = add
    CmdEdit.Enabled = edit
    CmdDel.Enabled = del
    CmdCancel.Enabled = canc
    CmdSave.Enabled = save
    cmdClose.Enabled = clos
End Function

Function clearAll()
    txtCustName = ""
    txtLastName = ""
    txtOrderNo = ""
    txtPrevLoanNo = ""
    txtQty = ""
    txtRemarks = ""
    lblCustCode.Caption = ""
    lblAltContNo.Caption = ""
    lblAmtinWrds.Caption = ""
    lblCustAddress.Caption = ""
    lblEmail.Caption = ""
    lblLastName.Caption = ""
    lblMobNo.Caption = ""
    lblStatus.Caption = ""
    meboxPrinciple.Text = ""
    meBoxAmtRec.Text = ""
    meboxInt.Text = ""
    lvCustomerList.Visible = False
    dtpCloseDate.Value = Now
    dtpOrdDate.Value = Now
    lblTotalDays(20).Caption = ""
    lblTotMonths.Caption = ""
    lblRenewMonths.Caption = ""
    lblnterestRenewal.Caption = ""
    lblInterestClose.Caption = ""
    lblBillDays(0).Caption = ""
    lblToPay.Caption = ""
    lblROI.Caption = ""
    txtTotWeight.Text = ""
    txtTotItemValues.Text = ""
End Function

Function LoadBank()
    cmbBank.Clear
    cmbBank.AddItem "M"
    cmbBank.ItemData(cmbBank.ListCount - 1) = "0"
    cmbBank.AddItem "B"
    cmbBank.ItemData(cmbBank.ListCount - 1) = "1"
    cmbBank.ListIndex = 0
End Function

Function ChkTotalQty() As Integer
For i = 1 To lvOrderList.ListItems.Count
    lvOrderList.ListItems.Item(i).Text = i
    iTotQty = iTotQty + lvOrderList.ListItems.Item(i).SubItems(3)
Next
ChkTotalQty = iTotQty
End Function


Private Sub txtLName_Change()
    If Not bDblClick Then SearchCustomer
    lvCustomerList.Visible = True
    lvCustomerList.ZOrder 0
End Sub

Private Sub txtLName_KeyDown(KeyCode As Integer, Shift As Integer)
If lvCustomerList.Visible Then
    If KeyCode >= 37 And KeyCode <= 40 Then
        Me.lvCustomerList.SetFocus
    End If
End If
End Sub

Private Sub txtLastName_Change()
    If Not bDblClick Then SearchCustomer
    lvCustomerList.Visible = True
    lvCustomerList.ZOrder 0

End Sub

Private Sub txtLastName_KeyDown(KeyCode As Integer, Shift As Integer)
If lvCustomerList.Visible Then
    If KeyCode >= 37 And KeyCode <= 40 Then
        Me.lvCustomerList.SetFocus
    End If
End If
End Sub

Private Sub txtOrderNo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 120 Then
        If cmdAddOld.Visible Then
            cmdAddOld.Visible = False
        Else
            cmdAddOld.Visible = True
        End If
    End If
End Sub

Private Sub txtOrderNo_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 8 Or KeyAscii = 13 Then
    Else
        KeyAscii = 0
    End If
    If KeyAscii = 13 Then
        cmdGo_Click
    End If
End Sub

Private Sub txtQty_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtWt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then
        If Len(txtWt.Text) = 0 Then
            txtWt.Text = "0."
'            SendKeys ("{Home} + {End}")
            KeyAscii = 0
        End If
        
        Exit Sub
    End If

    If (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtWt_LostFocus()
    If Len(txtWt.Text) = 0 Then Exit Sub
    If Int(txtWt.Text) <= 0 Then
        txtWt.Text = Format(txtWt.Text, "0.000")
    Else
        txtWt.Text = Format(txtWt.Text, ".000")
    End If
End Sub

Private Sub CalcInterest()
    ' Interest calculation
    Dim IntAmt As Double
    Dim TotIntYears As Integer
    Dim TotIntMonths As Double
    Dim TotIntDays As Integer
    Dim TmpDate1 As Date     ' Temp date
    Dim TmpDate2 As Date     ' Temp date
    
    Dim OrdDate As Date
    Dim IntRate As Double
    Dim dLimitAmt1 As Double
    Dim dLimitAmt2 As Double
    Dim dLimitAmt3 As Double
    
    dLimitAmt1 = Int(frmIntCalc.txtLimitFrm1.Text)
    dLimitAmt2 = Int(frmIntCalc.txtLimitFrm2.Text)
    dLimitAmt3 = Int(frmIntCalc.txtLimitFrm3.Text)
    
    If Val(txtOrderNo.Text) = 0 Then Exit Sub
    If Val(meboxPrinciple.Text) = 0 Then Exit Sub
        
    If meboxPrinciple.Text >= dLimitAmt3 Then
        lblROI.Caption = Val(frmIntCalc.txtLimitRate3.Text)
        IntRate = Val(frmIntCalc.txtLimitRate3.Text) / 100
    ElseIf meboxPrinciple.Text >= dLimitAmt2 Then
        lblROI.Caption = Val(frmIntCalc.txtLimitRate2.Text)
        IntRate = Val(frmIntCalc.txtLimitRate2.Text) / 100
    ElseIf meboxPrinciple.Text >= dLimitAmt1 Then
        lblROI.Caption = Val(frmIntCalc.txtLimitRate1.Text)
        IntRate = Val(frmIntCalc.txtLimitRate1.Text) / 100
    End If
    frmIntCalc.Visible = False
    
    'Calculate the Total Years difference
    TotIntYears = DateDiff("yyyy", dtpOrdDate, dtpCloseDate) - IIf(Month(dtpCloseDate) < Month(dtpOrdDate), 1, 0)
    
    'Calculate the Total Months difference
    TmpDate1 = DateAdd("yyyy", TotIntYears, dtpOrdDate)
    TotIntMonths = DateDiff("m", TmpDate1, dtpCloseDate) - IIf(Day(dtpCloseDate) < Day(dtpOrdDate), 1, 0)
    
    'Calculate the Total Days difference
    TmpDate2 = DateAdd("m", TotIntMonths, TmpDate1)
    TotIntDays = DateDiff("d", TmpDate2, dtpCloseDate)
    
    'Display the Total days of Interest from Order date
    lblTotalDays(20).Caption = "Year(s)    : " & TotIntYears & vbCrLf & " Month(s) : " & TotIntMonths & vbCrLf & " Day(s)     : " & TotIntDays
    
    ' Add Additional 1/2 or 1 month interest if the days exceeds a month & 3 days
    If TotIntDays > 3 And TotIntDays < 16 Then
        If TotIntMonths >= 1 Then
            TotIntMonths = TotIntMonths + 0.5
        ElseIf TotIntMonths <= 0 Then
            If meboxPrinciple.Text > LimitAmt Then
                TotIntMonths = TotIntMonths + 0.5
            Else
                TotIntMonths = TotIntMonths + 1
            End If
        End If
    End If
    
    ' Adding 1 month if the days is > 15
    If TotIntDays > 15 Then
        TotIntMonths = TotIntMonths + 1
    End If
    
    ' Renewal Interest Calc
    lblTotMonths.Caption = (TotIntYears * 12) + TotIntMonths
    lblnterestRenewal.Caption = "Rs: " & Format(meboxPrinciple * ((TotIntYears * 12) + TotIntMonths) * (IntRate), "##,##,###.##")
    lblRenewMonths.Caption = lblTotMonths.Caption
    
    ' Reduce 1 Month as we will be getting the first month Interest in advance
    If TotIntMonths > 1 Then
        TotIntMonths = TotIntMonths - 1
    End If
        
    ' Reduce 1 month in Year if the month is 0
    If TotIntMonths = 0 Then
        TotIntMonths = -1
    End If
        
'    IntAmt = meboxPrinciple * ((TotIntYears * 12) + TotIntMonths + Int(TotIntDays / 15)) * (IntRate)
'    MsgBox "Yrs " & TotIntYears & ", Mnths " & TotIntMonths & " and Days: " & TotIntDays & "   INTTTTT " & IntAmt & " --- IntRate " & IntRate
    
    ' To PAY interest amount
    If TotIntMonths = -1 Then
        IntAmt = meboxPrinciple * ((TotIntYears * 12) + 0) * (IntRate)
        lblBillDays(0).Caption = "" & (TotIntYears * 12) + 0
        lblInterestClose.Caption = "Rs: " & Format(IntAmt, "##,##,###.##")
        lblToPay.Caption = "Rs: " & Format(Val(meboxPrinciple) + IntAmt, "##,##,###.##")
    Else
        IntAmt = meboxPrinciple * ((TotIntYears * 12) + TotIntMonths) * (IntRate)
        lblBillDays(0).Caption = "" & (TotIntYears * 12) + TotIntMonths
        lblInterestClose.Caption = "Rs: " & Format(IntAmt, "##,##,###.##")
        lblToPay.Caption = "Rs: " & Format(Val(meboxPrinciple) + IntAmt, "##,##,###.##")
    End If

'    MsgBox "Yrs " & TotIntYears & ", Mnths " & TotIntMonths & " and Days: " & TotIntDays & "   INTTTTT2222 " & IntAmt

End Sub


Private Sub CalcInterestTEST()
    ' Interest calculation
    Dim IntAmt As Integer
    
'    TotIntDays = DateDiff("d", OrdDate, Now)
'    TotIntYears = DateDiff("yyyy", OrdDate, Now)
'    TotIntMonths = DateDiff("m", OrdDate, Now)
   
   
'********************
Dim a As Date     ' Date of birth
Dim b As Date     ' Age on date
Dim c As Date     ' Temp date
Dim d As Date     ' temp date

a = DateSerial(2018, 10, 2)
b = DateSerial(2020, 5, 24)

Dim intYears As Integer
intYears = DateDiff("yyyy", a, b) - IIf(Month(b) < Month(a), 1, 0)

Dim intMonths As Integer
c = DateAdd("yyyy", intYears, a)
intMonths = DateDiff("m", c, b) - IIf(Day(b) < Day(a), 1, 0)

Dim intDays As Integer
d = DateAdd("m", intMonths, c)
intDays = DateDiff("d", d, b)
    
    
    MsgBox "Yrs " & intYears & ", Mnths " & intMonths & " and Days: " & intDays
End Sub


