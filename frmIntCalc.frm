VERSION 5.00
Begin VB.Form frmIntCalc 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Interest Configuration"
   ClientHeight    =   2640
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6240
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   2640
   ScaleWidth      =   6240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Enabled         =   0   'False
      Height          =   2535
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   6015
      Begin VB.TextBox txtLimitFrm3 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1320
         TabIndex        =   15
         Text            =   "100001"
         Top             =   1800
         Width           =   855
      End
      Begin VB.TextBox txtLimitFrm2 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1320
         TabIndex        =   14
         Text            =   "10001"
         Top             =   1320
         Width           =   855
      End
      Begin VB.TextBox txtLimitTo2 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3000
         TabIndex        =   13
         Text            =   "100000"
         Top             =   1320
         Width           =   855
      End
      Begin VB.TextBox txtLimitTo1 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3000
         TabIndex        =   12
         Text            =   "10000"
         Top             =   840
         Width           =   855
      End
      Begin VB.TextBox txtLimitRate3 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4680
         TabIndex        =   11
         Text            =   "2.00"
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox txtLimitRate2 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4680
         TabIndex        =   9
         Text            =   "2.00"
         Top             =   1320
         Width           =   975
      End
      Begin VB.TextBox txtLimitFrm1 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1320
         TabIndex        =   4
         Text            =   "0"
         Top             =   840
         Width           =   855
      End
      Begin VB.TextBox txtLimitRate1 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4680
         TabIndex        =   2
         Text            =   "2.50"
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label5 
         Caption         =   "Above "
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
         Left            =   360
         TabIndex        =   10
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "To"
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
         Index           =   1
         Left            =   2400
         TabIndex        =   8
         Top             =   1320
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "From"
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
         Index           =   1
         Left            =   360
         TabIndex        =   7
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label4 
         Caption         =   "To"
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
         Index           =   0
         Left            =   2400
         TabIndex        =   6
         Top             =   840
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "From"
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
         Index           =   0
         Left            =   360
         TabIndex        =   5
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Amount Limit in Rupees"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   3
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Interest Rate in Rupees"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   4680
         TabIndex        =   1
         Top             =   240
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmIntCalc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
Dim iCnt As Integer
ConnectDB

SQLStmt = "Select * From InterestConfig WHERE Active = Yes"
Set rs = Conn.Execute(SQLStmt)

iCnt = 1
Do While Not rs.EOF
    If iCnt = 1 Then
        frmIntCalc.txtLimitFrm1 = rs("AmountFrom")
        frmIntCalc.txtLimitTo1 = rs("AmountTo")
        frmIntCalc.txtLimitRate1 = rs("Rate")
    ElseIf iCnt = 2 Then
        frmIntCalc.txtLimitFrm2 = rs("AmountFrom")
        frmIntCalc.txtLimitTo2 = rs("AmountTo")
        frmIntCalc.txtLimitRate2 = rs("Rate")
    ElseIf iCnt = 3 Then
        frmIntCalc.txtLimitFrm3 = rs("AmountFrom")
        frmIntCalc.txtLimitRate3 = rs("Rate")
    End If
    iCnt = iCnt + 1
    rs.MoveNext
Loop

End Sub
