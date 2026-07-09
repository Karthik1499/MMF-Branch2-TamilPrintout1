VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Object = "{8405D0DF-9FDD-4829-AEAD-8E2B0A18FEA4}#1.0#0"; "Inked.dll"
Begin VB.Form frmCustomer 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Customer Entry"
   ClientHeight    =   8820
   ClientLeft      =   255
   ClientTop       =   795
   ClientWidth     =   12600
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
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8820
   ScaleWidth      =   12600
   Begin VB.Frame fmeSearch 
      Caption         =   "Search"
      Height          =   5415
      Left            =   120
      TabIndex        =   36
      Top             =   3420
      Width           =   12495
      Begin MSComctlLib.ListView lvCustomerDetsTam 
         Height          =   2655
         Left            =   1320
         TabIndex        =   53
         Top             =   2400
         Visible         =   0   'False
         Width           =   12255
         _ExtentX        =   21616
         _ExtentY        =   4683
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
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
         NumItems        =   0
      End
      Begin MSComctlLib.ListView lvCustomerDets 
         Height          =   4455
         Left            =   120
         TabIndex        =   52
         Top             =   840
         Width           =   12255
         _ExtentX        =   21616
         _ExtentY        =   7858
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin VB.TextBox txtSrchCCode 
         Height          =   360
         Left            =   120
         TabIndex        =   0
         Top             =   495
         Width           =   1400
      End
      Begin VB.TextBox txtSrchPhone 
         Height          =   360
         Left            =   6015
         TabIndex        =   3
         Top             =   495
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.TextBox txtSrchLName 
         Height          =   360
         Left            =   4020
         TabIndex        =   2
         Top             =   495
         Width           =   1935
      End
      Begin VB.TextBox txtSrchFName 
         Height          =   360
         Left            =   1515
         TabIndex        =   1
         Top             =   495
         Width           =   2415
      End
      Begin VB.Label Label2 
         Caption         =   "Cust Code"
         Height          =   255
         Index           =   15
         Left            =   120
         TabIndex        =   40
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Phone No"
         Height          =   255
         Index           =   14
         Left            =   6030
         TabIndex        =   38
         Top             =   255
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Last Name"
         Height          =   255
         Index           =   13
         Left            =   4050
         TabIndex        =   39
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "First Name"
         Height          =   255
         Index           =   12
         Left            =   1545
         TabIndex        =   37
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3285
      Left            =   11130
      TabIndex        =   23
      Top             =   -15
      Width           =   1365
      Begin VB.CommandButton cmdReset 
         Caption         =   "&Reset"
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   2760
         Width           =   1100
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancel"
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   2280
         Width           =   1100
      End
      Begin VB.CommandButton CmdSave 
         Caption         =   "&Save"
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   1755
         Width           =   1100
      End
      Begin VB.CommandButton CmdAdd 
         Caption         =   "&Add"
         Height          =   375
         Left            =   135
         TabIndex        =   4
         Top             =   210
         Width           =   1100
      End
      Begin VB.CommandButton CmdEdit 
         Caption         =   "&Edit"
         Height          =   375
         Left            =   120
         TabIndex        =   5
         Top             =   735
         Width           =   1100
      End
      Begin VB.CommandButton CmdDel 
         Caption         =   "&Delete"
         Height          =   375
         Left            =   120
         TabIndex        =   6
         Top             =   1260
         Width           =   1100
      End
   End
   Begin VB.Frame fmeCustDets 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3405
      Left            =   120
      TabIndex        =   22
      Top             =   0
      Width           =   10800
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Tamil "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2535
         Left            =   6120
         TabIndex        =   41
         Top             =   120
         Width           =   4575
         Begin INKEDLibCtl.InkEdit inkFName 
            Height          =   420
            Left            =   1320
            OleObjectBlob   =   "frmCustomer.frx":0000
            TabIndex        =   42
            Top             =   200
            Width           =   3135
         End
         Begin INKEDLibCtl.InkEdit inkLName 
            Height          =   375
            Left            =   1320
            OleObjectBlob   =   "frmCustomer.frx":0203
            TabIndex        =   45
            Top             =   600
            Width           =   3135
         End
         Begin INKEDLibCtl.InkEdit inkAdd1 
            Height          =   375
            Left            =   1320
            OleObjectBlob   =   "frmCustomer.frx":0400
            TabIndex        =   46
            Top             =   960
            Width           =   3135
         End
         Begin INKEDLibCtl.InkEdit inkAdd2 
            Height          =   375
            Left            =   1320
            OleObjectBlob   =   "frmCustomer.frx":05FD
            TabIndex        =   48
            Top             =   1320
            Width           =   3135
         End
         Begin INKEDLibCtl.InkEdit inkAdd3 
            Height          =   375
            Left            =   1320
            OleObjectBlob   =   "frmCustomer.frx":07FA
            TabIndex        =   49
            Top             =   1680
            Width           =   3135
         End
         Begin INKEDLibCtl.InkEdit inkCity 
            Height          =   375
            Left            =   1320
            OleObjectBlob   =   "frmCustomer.frx":09F7
            TabIndex        =   50
            Top             =   2040
            Width           =   3135
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "Address 3"
            Height          =   255
            Index           =   21
            Left            =   240
            TabIndex        =   55
            Top             =   1800
            Width           =   975
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "Address 2"
            Height          =   255
            Index           =   20
            Left            =   240
            TabIndex        =   54
            Top             =   1440
            Width           =   975
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "City"
            Height          =   255
            Index           =   19
            Left            =   345
            TabIndex        =   51
            Top             =   2085
            Width           =   795
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "Address 1"
            Height          =   255
            Index           =   18
            Left            =   240
            TabIndex        =   47
            Top             =   1080
            Width           =   975
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "FatherName"
            Height          =   255
            Index           =   17
            Left            =   120
            TabIndex        =   44
            Top             =   700
            Width           =   1095
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "Name"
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
            Index           =   16
            Left            =   240
            TabIndex        =   43
            Top             =   320
            Width           =   975
         End
      End
      Begin VB.TextBox txtEmailId 
         Height          =   360
         Left            =   5520
         TabIndex        =   19
         Top             =   2655
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtCustCode 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2040
         TabIndex        =   10
         Top             =   120
         Width           =   2415
      End
      Begin VB.TextBox txtFName 
         Height          =   345
         Left            =   2040
         TabIndex        =   11
         Top             =   480
         Width           =   3855
      End
      Begin VB.TextBox txtLName 
         Height          =   360
         Left            =   2040
         TabIndex        =   12
         Top             =   840
         Width           =   3855
      End
      Begin VB.TextBox txtAdd1 
         Height          =   360
         Left            =   2040
         TabIndex        =   13
         Top             =   1200
         Width           =   3855
      End
      Begin VB.TextBox txtAdd2 
         Height          =   360
         Left            =   2040
         TabIndex        =   14
         Top             =   1560
         Width           =   3855
      End
      Begin VB.TextBox txtAdd3 
         Height          =   360
         Left            =   2040
         TabIndex        =   15
         Top             =   1920
         Width           =   3855
      End
      Begin VB.TextBox txtCity 
         Height          =   360
         Left            =   2040
         TabIndex        =   16
         Top             =   2280
         Width           =   2415
      End
      Begin VB.TextBox txtState 
         Height          =   360
         Left            =   2040
         TabIndex        =   17
         Top             =   3000
         Width           =   2415
      End
      Begin VB.TextBox txtPincode 
         Height          =   360
         Left            =   2040
         MaxLength       =   6
         TabIndex        =   18
         Top             =   2655
         Width           =   2415
      End
      Begin VB.TextBox txtMobNo 
         Height          =   360
         Left            =   7440
         MaxLength       =   10
         TabIndex        =   20
         Top             =   2640
         Width           =   3135
      End
      Begin VB.TextBox txtAltContNo 
         Height          =   360
         Left            =   7440
         TabIndex        =   21
         Top             =   3015
         Width           =   3135
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "State"
         Height          =   255
         Index           =   3
         Left            =   105
         TabIndex        =   35
         Top             =   3045
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Email ID"
         Height          =   255
         Index           =   11
         Left            =   5040
         TabIndex        =   34
         Top             =   2760
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Mobile No"
         Height          =   255
         Index           =   6
         Left            =   5640
         TabIndex        =   33
         Top             =   2730
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Alt Contact No"
         Height          =   255
         Index           =   7
         Left            =   5640
         TabIndex        =   32
         Top             =   3090
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Customer Code"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   31
         Top             =   120
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "First Name"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   30
         Top             =   495
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Pincode"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   29
         Top             =   2700
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Address 1"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   28
         Top             =   1230
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Address 2"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   27
         Top             =   1605
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Address 3"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   26
         Top             =   1995
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "City"
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   25
         Top             =   2355
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Last Name"
         Height          =   255
         Index           =   10
         Left            =   480
         TabIndex        =   24
         Top             =   885
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmCustomer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sMode As String
Dim iSelIndx As Integer

Private Sub CmdAdd_Click()
    clearAll
    Set rs = Conn.Execute("Select Top 1 CustCode From Customer ORDER BY CustCode DESC")
    If Not rs.EOF Then
        txtCustCode.Text = Int(rs(0).Value) + 1
    End If
    sMode = "ADD"
    fmeSearch.Enabled = False
    fmeCustDets.Enabled = True
    txtFName.SetFocus
    EnableButtons False, False, False, True, True, True
End Sub

Private Sub CmdCancel_Click()
    EnableButtons True, True, True, False, False, False
    fmeSearch.Enabled = True
    fmeCustDets.Enabled = False
    LoadCustomerList
    sMode = ""
    If lvCustomerDets.ListItems.Count > 0 Then
        If iSelIndx <= 0 Then iSelIndx = 1
        lvCustomerDets.ListItems.Item(iSelIndx).Selected = True
        lvCustomerDets_ItemClick lvCustomerDets.ListItems.Item(iSelIndx)
    End If
End Sub

Private Sub CmdDel_Click()
    If MsgBox("Are you sure want to DELETE this record", vbYesNo + vbQuestion, "Confirmation") = vbYes Then
        SQLStmt = "UPDATE Customer SET ActiveStatus = NO WHERE CustCode = " & Val(Trim(txtCustCode.Text)) & ""
        Conn.Execute SQLStmt
    End If
    EnableButtons True, True, True, False, False, False
    fmeSearch.Enabled = True
    fmeCustDets.Enabled = False
    LoadCustomerList
    lvCustomerDets_ItemClick lvCustomerDets.ListItems.Item(1)
End Sub

Private Sub CmdEdit_Click()
    sMode = "MOD"
    fmeSearch.Enabled = False
    fmeCustDets.Enabled = True
    txtFName.SetFocus
    EnableButtons False, False, False, True, True, True
End Sub

Private Sub cmdReset_Click()
    clearAll
    txtFName.SetFocus
End Sub

Private Sub CmdSave_Click()
If Len(Trim(txtFName)) <= 0 Then
    MsgBox "Invalid First Name", vbInformation, "Information"
    txtFName.SetFocus
    Exit Sub
End If
If sMode = "ADD" Then
    If MsgBox("Are you sure want to Add this record", vbYesNo + vbQuestion, "Confirmation") = vbYes Then
        SQLStmt = "INSERT INTO Customer VALUES ('" & txtCustCode.Text & "','" & txtFName.Text & "','" & _
                  txtLName.Text & "','" & txtAdd1.Text & "','" & txtAdd2.Text & "','" & txtAdd3.Text & "','" & _
                  txtCity.Text & "','" & txtState.Text & "'," & Val(txtPincode.Text) & ",'" & txtMobNo.Text & "','" & _
                  txtAltContNo.Text & "','" & txtEmailId.Text & "', 1)"
        Conn.Execute SQLStmt
        
        ' saving in Tamil
        SQLStmt = "INSERT INTO CustomerTamil VALUES ('" & txtCustCode.Text & "','" & inkFName.Text & "','" & _
                  inkLName.Text & "','" & inkAdd1.Text & "','" & inkAdd2.Text & "','" & inkAdd3.Text & "','" & _
                  inkCity.Text & "','" & txtState.Text & "'," & Val(txtPincode.Text) & ",'" & txtMobNo.Text & "','" & _
                  txtAltContNo.Text & "','" & txtEmailId.Text & "', 1)"
        Conn.Execute SQLStmt
    End If
    LoadCustomerList
    lvCustomerDets_ItemClick lvCustomerDets.ListItems.Item(lvCustomerDets.ListItems.Count)
ElseIf sMode = "MOD" Then
    If MsgBox("Are you sure want to Update this record", vbYesNo + vbQuestion, "Confirmation") = vbYes Then
        SQLStmt = "UPDATE Customer SET CustFirstName = '" & Trim(txtFName.Text) & "', CustLastName = '" & Trim(txtLName.Text) & _
                  "', Address1 = '" & Trim(txtAdd1.Text) & "', Address2 = '" & Trim(txtAdd2.Text) & "', Address3 = '" & Trim(txtAdd3.Text) & _
                  "', City = '" & Trim(txtCity.Text) & "', State = '" & Trim(txtState.Text) & "', Pincode = " & Val(txtPincode.Text) & _
                  ", MobileNo = '" & Trim(txtMobNo.Text) & "', AltNo = '" & Trim(txtAltContNo.Text) & "', EmailId = '" & Trim(txtEmailId.Text) & "', ActiveStatus = 1 " & _
                  " WHERE CustCode = " & Val(Trim(txtCustCode.Text)) & ""
        Conn.Execute SQLStmt
    
        ' Update Tamil
        SQLStmt = "UPDATE CustomerTamil SET CustFirstName = '" & Trim(inkFName.Text) & "', CustLastName = '" & Trim(inkLName.Text) & _
                  "', Address1 = '" & Trim(inkAdd1.Text) & "', Address2 = '" & Trim(inkAdd2.Text) & "', Address3 = '" & Trim(inkAdd3.Text) & _
                  "', City = '" & Trim(inkCity.Text) & "', State = '" & Trim(txtState.Text) & "', Pincode = " & Val(txtPincode.Text) & _
                  ", MobileNo = '" & Trim(txtMobNo.Text) & "', AltNo = '" & Trim(txtAltContNo.Text) & "', EmailId = '" & Trim(txtEmailId.Text) & "', ActiveStatus = 1 " & _
                  " WHERE CustCode = " & Val(Trim(txtCustCode.Text)) & ""
        Conn.Execute SQLStmt
    End If
    LoadCustomerList
    lvCustomerDets.ListItems.Item(iSelIndx).Selected = True
    lvCustomerDets_ItemClick lvCustomerDets.ListItems.Item(iSelIndx)
End If
EnableButtons True, True, True, False, False, False
fmeSearch.Enabled = True
fmeCustDets.Enabled = False
sMode = ""
lvCustomerDets.SetFocus
End Sub

Private Sub cmdSearch_Click()
    LoadSearchCustomer
End Sub

Private Sub Form_Load()
    Dim i As Integer
    i = 1
    ConnectDB
    
    PrepareListViews
    LoadCustomerList
    fmeSearch.Enabled = True
    fmeCustDets.Enabled = False
    If lvCustomerDets.ListItems.Count > 0 Then
        LoadCustomerList
        lvCustomerDets.ListItems.Item(i).Selected = True
        lvCustomerDets_ItemClick lvCustomerDets.ListItems.Item(i)
        EnableButtons True, True, True, False, False, False
    Else
        EnableButtons True, False, False, False, False, False
    End If
End Sub

Private Sub clearAll()
'    frmCustomer.txtCustCode.Text = ""
    frmCustomer.txtFName.Text = ""
    frmCustomer.txtLName.Text = ""
    frmCustomer.txtAdd1.Text = ""
    frmCustomer.txtAdd2.Text = ""
    frmCustomer.txtAdd3.Text = ""
    frmCustomer.txtCity.Text = ""
    frmCustomer.txtAltContNo.Text = ""
    frmCustomer.txtPincode.Text = ""
    frmCustomer.txtAltContNo.Text = ""
    frmCustomer.txtMobNo.Text = ""
    frmCustomer.txtEmailId.Text = ""
    frmCustomer.txtState.Text = ""
End Sub

Private Function EnableButtons(add As Boolean, edit As Boolean, del As Boolean, save As Boolean, canc As Boolean, Reset As Boolean)
    CmdAdd.Enabled = add
    CmdEdit.Enabled = edit
    CmdDel.Enabled = del
    CmdCancel.Enabled = canc
    CmdSave.Enabled = save
    cmdReset.Enabled = Reset
End Function

Private Sub InkEdit1_Change()

End Sub

Private Sub ineFname_Change()

End Sub

Private Sub lvCustomerDets_Click()
    iSelIndx = lvCustomerDets.SelectedItem.Index
    txtCustCode.Text = lvCustomerDets.SelectedItem.SubItems(1)
    txtFName.Text = lvCustomerDets.SelectedItem.SubItems(2)
    txtLName.Text = lvCustomerDets.SelectedItem.SubItems(3)
    txtMobNo.Text = lvCustomerDets.SelectedItem.SubItems(4)
    txtAdd1.Text = lvCustomerDets.SelectedItem.SubItems(5)
    txtAdd2.Text = lvCustomerDets.SelectedItem.SubItems(6)
    txtAdd3.Text = lvCustomerDets.SelectedItem.SubItems(7)
    txtCity.Text = lvCustomerDets.SelectedItem.SubItems(8)
    txtPincode.Text = lvCustomerDets.SelectedItem.SubItems(9)
    txtEmailId.Text = lvCustomerDets.SelectedItem.SubItems(10)
    txtState.Text = lvCustomerDets.SelectedItem.SubItems(11)
    txtAltContNo.Text = lvCustomerDets.SelectedItem.SubItems(12)
    
    
' TAMIL Text loading

'Set inkFName.Font = New StdFont
'inkFName.Font.Name = "Latha"
'inkFName.InkMode = IEM_Disabled

' Create a Recordset by executing an SQL statement.
SQLStmt = "Select * From CustomerTamil WHERE CustCode = " & (txtCustCode.Text) & " AND ActiveStatus = YES"
Set rsTam = Conn.Execute(SQLStmt)
'MsgBox "DB Connected "

frmCustomer.lvCustomerDetsTam.ListItems.Clear
Do While Not rsTam.EOF
    inkFName.Text = IIf(IsNull(rsTam("CustFirstName").Value), "", rsTam("CustFirstName"))
    inkLName.Text = IIf(IsNull(rsTam("CustLastName").Value), "", rsTam("CustLastName"))
    inkAdd1.Text = IIf(IsNull(rsTam("Address1").Value), "", rsTam("Address1"))
    inkAdd2.Text = IIf(IsNull(rsTam("Address2").Value), "", rsTam("Address2"))
    inkAdd3.Text = IIf(IsNull(rsTam("Address3").Value), "", rsTam("Address3"))
    inkCity.Text = IIf(IsNull(rsTam("City").Value), "", rsTam("City"))

    rsTam.MoveNext
Loop
    
End Sub

Private Sub lvCustomerDets_ItemClick(ByVal Item As MSComctlLib.ListItem)
    txtCustCode.Text = Item.SubItems(1)
    txtFName.Text = Item.SubItems(2)
    txtLName.Text = Item.SubItems(3)
    txtMobNo.Text = Item.SubItems(4)
    txtAdd1.Text = Item.SubItems(5)
    txtAdd2.Text = Item.SubItems(6)
    txtAdd3.Text = Item.SubItems(7)
    txtCity.Text = Item.SubItems(8)
    txtPincode.Text = Item.SubItems(9)
    txtEmailId.Text = Item.SubItems(10)
    txtState.Text = Item.SubItems(11)
    txtAltContNo.Text = Item.SubItems(12)
    

' TAMIL Text loading

'Set inkFName.Font = New StdFont
'inkFName.Font.Name = "Latha"
'inkFName.InkMode = IEM_Disabled

' Create a Recordset by executing an SQL statement.
SQLStmt = "Select * From CustomerTamil WHERE CustCode = " & (txtCustCode.Text) & " AND ActiveStatus = YES"
Set rsTam = Conn.Execute(SQLStmt)
'MsgBox "DB Connected "

frmCustomer.lvCustomerDetsTam.ListItems.Clear
Do While Not rsTam.EOF
    inkFName.Text = IIf(IsNull(rsTam("CustFirstName").Value), "", rsTam("CustFirstName"))
    inkLName.Text = IIf(IsNull(rsTam("CustLastName").Value), "", rsTam("CustLastName"))
    inkAdd1.Text = IIf(IsNull(rsTam("Address1").Value), "", rsTam("Address1"))
    inkAdd2.Text = IIf(IsNull(rsTam("Address2").Value), "", rsTam("Address2"))
    inkAdd3.Text = IIf(IsNull(rsTam("Address3").Value), "", rsTam("Address3"))
    inkCity.Text = IIf(IsNull(rsTam("City").Value), "", rsTam("City"))

    rsTam.MoveNext
Loop

End Sub

Private Sub txtAdd1_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtAdd2_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtAdd3_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtAltContNo_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
    
    If KeyAscii = "39" Or Not ((KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 127 Or KeyAscii = 8 Or KeyAscii = 32 Or KeyAscii = 44 Or KeyAscii = 47) Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtCity_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Or Not ((KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122) Or KeyAscii = 32 Or KeyAscii = 8) Then
            KeyAscii = 0
    End If
End Sub

Private Sub txtCustCode_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtEmailId_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtEmailId_LostFocus()
Dim iAtPostn, iAt2Postn, iDotPostn As Integer
Dim lEmailVal As Boolean

    lEmailVal = True
    If Len(Trim(txtEmailId.Text)) > 0 Then
        iAtPostn = InStr(1, Trim(txtEmailId.Text), "@", vbTextCompare)
        If iAtPostn > 0 Then
            iAt2Postn = InStr(iAtPostn, Trim(txtEmailId.Text), "@", vbTextCompare)
            If iAt2Postn > 0 Then
                lEmailVal = False
                GoTo eMailValid
            End If
            
            iDotPostn = InStr(iAtPostn, Trim(txtEmailId.Text), ".", vbTextCompare)
            If iDotPostn > 0 Then
                If Len(Trim(txtEmailId.Text)) > iDotPostn + 1 Then
                    lEmailVal = True
                    GoTo eMailValid
                Else
                    lEmailVal = False
                    GoTo eMailValid
                End If
            Else
                lEmailVal = False
                GoTo eMailValid
            End If
        Else
            lEmailVal = False
            GoTo eMailValid
        End If
    End If
    
eMailValid:
    If lEmailVal = False Then
        MsgBox "Invalid Email Id", vbCritical, "Information"
    End If
End Sub

Private Sub txtFName_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
    
    If Not ((KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122) Or KeyAscii = 32 Or KeyAscii = 8) Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtLName_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Or Not ((KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122) Or KeyAscii = 32 Or KeyAscii = 8) Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtMobNo_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Or Not ((KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 127 Or KeyAscii = 8) Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtPincode_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
    
  If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 127 Or KeyAscii = 8) Then
    KeyAscii = 0
  End If
End Sub

Private Sub txtSrchCCode_Change()
    LoadSearchCustomer
End Sub

Private Sub txtSrchFName_Change()
    LoadSearchCustomer
End Sub

Private Sub txtSrchFName_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtSrchLName_Change()
    LoadSearchCustomer
End Sub

Private Sub txtSrchLName_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtSrchPhone_Change()
    LoadSearchCustomer
End Sub

Private Sub txtSrchPhone_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtState_KeyPress(KeyAscii As Integer)
    If KeyAscii = "39" Or Not ((KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122) Or KeyAscii = 32 Or KeyAscii = 8) Then
       KeyAscii = 0
    End If
End Sub


