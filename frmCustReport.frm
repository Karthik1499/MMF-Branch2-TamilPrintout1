VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmCustReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Customerwise Report"
   ClientHeight    =   4245
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   8070
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   4245
   ScaleWidth      =   8070
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdClear 
      Caption         =   "C&lear"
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
      Left            =   6720
      TabIndex        =   25
      Top             =   3600
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   6675
      TabIndex        =   20
      Top             =   1560
      Width           =   1215
      Begin VB.OptionButton OptClosed 
         Caption         =   "Closed"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   23
         Top             =   1080
         Width           =   975
      End
      Begin VB.OptionButton OptOpen 
         Caption         =   "Open"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   22
         Top             =   720
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.OptionButton OptAll 
         Caption         =   "All"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   21
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Frame fraCust 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3990
      Left            =   240
      TabIndex        =   6
      Top             =   15
      Width           =   6270
      Begin VB.TextBox txtLastName 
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
         Left            =   4200
         TabIndex        =   2
         Top             =   240
         Width           =   1995
      End
      Begin VB.TextBox txtMobile 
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
         Left            =   1320
         TabIndex        =   3
         Top             =   720
         Width           =   1755
      End
      Begin VB.TextBox txtCustName 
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
         Left            =   1320
         TabIndex        =   1
         Top             =   240
         Width           =   1755
      End
      Begin VB.Label Label8 
         Caption         =   "Sur Name"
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
         Left            =   3250
         TabIndex        =   24
         Top             =   300
         Width           =   1515
      End
      Begin VB.Label lblMobile 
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
         Left            =   1710
         TabIndex        =   19
         Top             =   2280
         Width           =   3900
      End
      Begin VB.Label Label6 
         Caption         =   "Mobile"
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
         Left            =   120
         TabIndex        =   18
         Top             =   2280
         Width           =   1515
      End
      Begin VB.Label Label1 
         Caption         =   "Mobile No"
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
         Left            =   120
         TabIndex        =   17
         Top             =   780
         Width           =   1515
      End
      Begin VB.Label Label7 
         Caption         =   "Cust Code"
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
         Left            =   150
         TabIndex        =   15
         Top             =   1200
         Width           =   1515
      End
      Begin VB.Label lblCustCode 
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
         Left            =   1740
         TabIndex        =   14
         Top             =   1200
         Width           =   3915
      End
      Begin VB.Label Label5 
         Caption         =   "Address"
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
         Left            =   120
         TabIndex        =   13
         Top             =   2670
         Width           =   1515
      End
      Begin VB.Label Label4 
         Caption         =   "Last Name"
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
         Left            =   120
         TabIndex        =   12
         Top             =   1935
         Width           =   1515
      End
      Begin VB.Label Label2 
         Caption         =   "First Name"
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
         Left            =   135
         TabIndex        =   11
         Top             =   1575
         Width           =   1515
      End
      Begin VB.Label lblFName 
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
         Left            =   1725
         TabIndex        =   10
         Top             =   1575
         Width           =   3915
      End
      Begin VB.Label Label3 
         Caption         =   "First Name"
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
         Left            =   120
         TabIndex        =   9
         Top             =   300
         Width           =   1275
      End
      Begin VB.Label lblLastName 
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
         Left            =   1710
         TabIndex        =   8
         Top             =   1935
         Width           =   3900
      End
      Begin VB.Label lblAdd 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   945
         Left            =   1725
         TabIndex        =   7
         Top             =   2670
         Width           =   3840
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1215
      Left            =   6675
      TabIndex        =   0
      Top             =   60
      Width           =   1230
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
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   975
      End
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
         Left            =   120
         TabIndex        =   4
         Top             =   210
         Width           =   975
      End
   End
   Begin MSComctlLib.ListView lvCustomerList 
      Height          =   2040
      Left            =   1585
      TabIndex        =   16
      Top             =   1095
      Visible         =   0   'False
      Width           =   6360
      _ExtentX        =   11218
      _ExtentY        =   3598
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
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   13
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "Sl#"
         Object.Width           =   1
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "CCode"
         Object.Width           =   35
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "First Name"
         Object.Width           =   3529
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Text            =   "Last Name"
         Object.Width           =   2646
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   4
         Text            =   "Phone#"
         Object.Width           =   705
      EndProperty
      BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   5
         Text            =   "Address1"
         Object.Width           =   4410
      EndProperty
      BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   6
         Text            =   "Address2"
         Object.Width           =   723
      EndProperty
      BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   7
         Text            =   "Address3"
         Object.Width           =   18
      EndProperty
      BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   8
         Text            =   "City"
         Object.Width           =   18
      EndProperty
      BeginProperty ColumnHeader(10) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   9
         Text            =   "Pincode"
         Object.Width           =   18
      EndProperty
      BeginProperty ColumnHeader(11) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   10
         Text            =   "EmailId"
         Object.Width           =   18
      EndProperty
      BeginProperty ColumnHeader(12) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   11
         Text            =   "State"
         Object.Width           =   18
      EndProperty
      BeginProperty ColumnHeader(13) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   12
         Text            =   "AltNo"
         Object.Width           =   2540
      EndProperty
   End
End
Attribute VB_Name = "frmCustReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim bDblClick As Boolean

Private Sub cmdClear_Click()
    txtCustName.Text = ""
    txtLastName.Text = ""
    lblAdd.Caption = ""
    lblFName.Caption = ""
    lblLastName.Caption = ""
    lblCustCode.Caption = ""
    lblMobile.Caption = ""
    txtMobile.Text = ""
    
    lvCustomerList.Visible = False
    txtCustName.SetFocus
'    SendKeys "{Home}+{End}"

End Sub

Private Sub cmdCOCus_Click()
Unload Me
End Sub

Private Sub cmdCOView_Click()
'If MyDataEnvironment.Connection2.State Then
'    MyDataEnvironment.Connection2.Close
'End If

If Len(lblCustCode.Caption) > 0 Then
    If OptOpen.Value = True Then
        MyDataEnvironment.CustOrders Val(lblCustCode.Caption), "Open"
        drCustOrder.Show
    ElseIf OptClosed.Value = True Then
        MyDataEnvironment.CustOrders Val(lblCustCode.Caption), "Closed"
        drCustOrder.Show
    ElseIf OptAll.Value = True Then
        MyDataEnvironment.CustOrdersAll Val(lblCustCode.Caption)
        drCustOrderAll.Show
    End If

'    MyDataEnvironment.CustOrders Val(lblCustCode.Caption)
'    drCustOrder.Show
End If
End Sub

Private Sub Form_Load()
    ConnectDB
End Sub

Private Sub lvCustomerList_DblClick()
    bDblClick = True
    'iSelIndx = lvCustomerList.SelectedItem.Index
    txtCustName.Text = lvCustomerList.SelectedItem.SubItems(2)
    txtLastName.Text = lvCustomerList.SelectedItem.SubItems(3)
    lblAdd.Caption = lvCustomerList.SelectedItem.SubItems(5) & vbCrLf & lvCustomerList.SelectedItem.SubItems(6) & vbCrLf & lvCustomerList.SelectedItem.SubItems(7) & vbCrLf & lvCustomerList.SelectedItem.SubItems(8)
    lblFName.Caption = lvCustomerList.SelectedItem.SubItems(2)
    lblLastName.Caption = lvCustomerList.SelectedItem.SubItems(3)
    lblCustCode.Caption = lvCustomerList.SelectedItem.SubItems(1)
    lblMobile.Caption = lvCustomerList.SelectedItem.SubItems(4)

    lvCustomerList.Visible = False
    txtCustName.SetFocus
'    SendKeys "{Home}+{End}"
    bDblClick = False
    lvCustomerList.Visible = False
End Sub

Private Sub lvCustomerList_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        lvCustomerList_DblClick
    End If
End Sub

Private Sub txtCustName_Change()
    If Not bDblClick Then SearchCustomer
    lvCustomerList.Visible = True
    lvCustomerList.ZOrder 0
End Sub

Public Sub SearchCustomer()
    If Len(Trim(Me.txtCustName.Text)) > 0 And Len(Trim(Me.txtLastName.Text)) > 0 And Len(Trim(Me.txtMobile.Text)) = 0 Then
        SQLStmt = "Select * From Customer WHERE CustFirstName LIKE '" & Trim(Me.txtCustName.Text) & "%' AND CustLastName LIKE '" & Trim(Me.txtLastName.Text) & "%' AND ActiveStatus = YES "
    End If
    
    If Len(Trim(Me.txtCustName.Text)) > 0 And Len(Trim(Me.txtLastName.Text)) = 0 And Len(Trim(Me.txtMobile.Text)) = 0 Then
        SQLStmt = "Select * From Customer WHERE CustFirstName LIKE '" & Trim(Me.txtCustName.Text) & "%' AND ActiveStatus = YES "
    End If
        
    If Len(Trim(Me.txtCustName.Text)) > 0 And Len(Trim(Me.txtLastName.Text)) = 0 And Len(Trim(Me.txtMobile.Text)) > 0 Then
        SQLStmt = "Select * From Customer WHERE CustFirstName LIKE '" & Trim(Me.txtCustName.Text) & "%' AND MobileNo LIKE '" & Trim(Me.txtMobile.Text) & "%' AND ActiveStatus = YES "
    End If
    
    If Len(Trim(Me.txtCustName.Text)) = 0 And Len(Trim(Me.txtLastName.Text)) > 0 And Len(Trim(Me.txtMobile.Text)) = 0 Then
        SQLStmt = "Select * From Customer WHERE CustLastName LIKE '" & Trim(Me.txtLastName.Text) & "%' AND ActiveStatus = YES "
    End If
    
    If Len(Trim(Me.txtCustName.Text)) = 0 And Len(Trim(Me.txtLastName.Text)) = 0 And Len(Trim(Me.txtMobile.Text)) > 0 Then
        SQLStmt = "Select * From Customer WHERE MobileNo LIKE '" & Trim(Me.txtMobile.Text) & "%' AND ActiveStatus = YES "
    End If
    
    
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

Private Sub txtMobile_Change()
    If Not bDblClick Then SearchCustomer
    lvCustomerList.Visible = True
    lvCustomerList.ZOrder 0
End Sub

Private Sub txtMobile_KeyDown(KeyCode As Integer, Shift As Integer)
If lvCustomerList.Visible Then
    If KeyCode >= 37 And KeyCode <= 40 Then
        Me.lvCustomerList.SetFocus
    End If
End If
End Sub
