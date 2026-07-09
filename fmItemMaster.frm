VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Object = "{8405D0DF-9FDD-4829-AEAD-8E2B0A18FEA4}#1.0#0"; "Inked.dll"
Begin VB.Form frmItemMaster 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Item Master"
   ClientHeight    =   5565
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   8055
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
   ScaleHeight     =   5565
   ScaleWidth      =   8055
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fmeSearch 
      Caption         =   "Search"
      Height          =   4080
      Left            =   60
      TabIndex        =   11
      Top             =   1440
      Width           =   6465
      Begin VB.TextBox txtSrchItem 
         Height          =   360
         Left            =   1725
         TabIndex        =   12
         Top             =   240
         Width           =   4530
      End
      Begin MSComctlLib.ListView lvItemDets 
         Height          =   3345
         Left            =   90
         TabIndex        =   13
         Top             =   630
         Width           =   6195
         _ExtentX        =   10927
         _ExtentY        =   5900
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
         NumItems        =   3
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Sn#"
            Object.Width           =   1676
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Item Code"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Item Description"
            Object.Width           =   3951
         EndProperty
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Item Description"
         Height          =   285
         Index           =   3
         Left            =   90
         TabIndex        =   15
         Top             =   285
         Width           =   1470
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
      Height          =   2670
      Left            =   6630
      TabIndex        =   5
      Top             =   15
      Width           =   1350
      Begin VB.CommandButton CmdDel 
         Caption         =   "&Delete"
         Height          =   375
         Left            =   105
         TabIndex        =   10
         Top             =   1140
         Width           =   1100
      End
      Begin VB.CommandButton CmdEdit 
         Caption         =   "&Edit"
         Height          =   375
         Left            =   105
         TabIndex        =   9
         Top             =   660
         Width           =   1100
      End
      Begin VB.CommandButton CmdAdd 
         Caption         =   "&Add"
         Height          =   375
         Left            =   105
         TabIndex        =   8
         Top             =   210
         Width           =   1100
      End
      Begin VB.CommandButton CmdSave 
         Caption         =   "&Save"
         Height          =   375
         Left            =   105
         TabIndex        =   7
         Top             =   1635
         Width           =   1100
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancel"
         Height          =   375
         Left            =   90
         TabIndex        =   6
         Top             =   2160
         Width           =   1100
      End
   End
   Begin VB.Frame fmeItemDets 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1350
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   6480
      Begin INKEDLibCtl.InkEdit inkItemDesc 
         Height          =   400
         Left            =   4200
         OleObjectBlob   =   "fmItemMaster.frx":0000
         TabIndex        =   16
         Top             =   795
         Width           =   2055
      End
      Begin VB.TextBox txtItemDesc 
         Height          =   360
         Left            =   1800
         TabIndex        =   2
         Top             =   795
         Width           =   1905
      End
      Begin VB.TextBox txtItemCode 
         Enabled         =   0   'False
         Height          =   360
         Left            =   1800
         TabIndex        =   1
         Top             =   405
         Width           =   825
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Item Description"
         Height          =   255
         Index           =   1
         Left            =   0
         TabIndex        =   4
         Top             =   810
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Item Code"
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   3
         Top             =   405
         Width           =   1575
      End
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Item Description"
      Height          =   255
      Index           =   2
      Left            =   225
      TabIndex        =   14
      Top             =   2250
      Width           =   1575
   End
End
Attribute VB_Name = "frmItemMaster"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sMode As String
Dim iSelIndx As Integer

Private Sub CmdAdd_Click()
    Clearval
    Set rs = Conn.Execute("Select Top 1 ItemCode From ItemDets ORDER BY ItemCode DESC")
    If Not rs.EOF Then
        txtItemCode.Text = Int(rs(0).Value) + 1
    End If
    sMode = "ADD"
    fmeSearch.Enabled = False
    fmeItemDets.Enabled = True
    txtItemDesc.SetFocus
    EnableButtons False, False, False, True, True, True
End Sub

Private Sub CmdCancel_Click()
    EnableButtons True, True, True, False, False, False
    fmeSearch.Enabled = True
    fmeItemDets.Enabled = False
    LoadItemsList
    If lvItemDets.ListItems.Count > 0 Then
        If iSelIndx <= 0 Then iSelIndx = 1
        lvItemDets.ListItems.Item(iSelIndx).Selected = True
        lvItemDets_ItemClick lvItemDets.ListItems.Item(iSelIndx)
    End If
End Sub

Private Sub CmdDel_Click()
    If MsgBox("Are you sure want to DELETE this record", vbYesNo + vbQuestion, "Confirmation") = vbYes Then
        SQLStmt = "DELETE FROM ItemDets WHERE ItemCode = " & Val(Trim(txtItemCode.Text)) & ""
        Conn.Execute SQLStmt
    End If
    EnableButtons True, True, True, False, False, False
    fmeSearch.Enabled = True
    fmeItemDets.Enabled = False
    LoadItemsList
    lvItemDets_ItemClick lvItemDets.ListItems.Item(1)
End Sub

Private Sub CmdEdit_Click()
    sMode = "MOD"
    fmeSearch.Enabled = False
    fmeItemDets.Enabled = True
    txtItemDesc.SetFocus
    EnableButtons False, False, False, True, True, True
End Sub

Private Sub cmdReset_Click()
Clearval
txtItemDesc.SetFocus
End Sub

Private Sub CmdSave_Click()
If Len(Trim(txtItemDesc)) <= 0 Then
    MsgBox "Invalid Item Description", vbInformation, "Information"
    txtItemDesc.SetFocus
    Exit Sub
End If
If sMode = "ADD" Then
    If MsgBox("Are you sure want to Add this record", vbYesNo + vbQuestion, "Confirmation") = vbYes Then
        SQLStmt = "INSERT INTO ItemDets VALUES ('" & txtItemCode.Text & "','" & txtItemDesc.Text & "','" & inkItemDesc.Text & "')"
        Conn.Execute SQLStmt
    End If
    LoadItemsList
    lvItemDets_ItemClick lvItemDets.ListItems.Item(lvItemDets.ListItems.Count)
ElseIf sMode = "MOD" Then
    If MsgBox("Are you sure want to Update this record", vbYesNo + vbQuestion, "Confirmation") = vbYes Then
        SQLStmt = "UPDATE ItemDets SET ItemDesc = '" & Trim(txtItemDesc.Text) & "', ItemDescTamil = '" & Trim(inkItemDesc.Text) & "'   WHERE ItemCode = " & Val(Trim(txtItemCode.Text)) & ""
        Conn.Execute SQLStmt
    End If
    LoadItemsList
    lvItemDets.ListItems.Item(iSelIndx).Selected = True
    lvItemDets_ItemClick lvItemDets.ListItems.Item(iSelIndx)
End If
EnableButtons True, True, True, False, False, False
fmeSearch.Enabled = True
fmeItemDets.Enabled = False
sMode = ""
lvItemDets.SetFocus
End Sub



Private Sub Form_Load()
ConnectDB
LoadItemsList
fmeSearch.Enabled = True
fmeItemDets.Enabled = False
If lvItemDets.ListItems.Count > 0 Then
    LoadItemsList
    lvItemDets.ListItems.Item(1).Selected = True
    lvItemDets_ItemClick lvItemDets.ListItems.Item(1)
    EnableButtons True, True, True, False, False, False
Else
    EnableButtons True, False, False, False, False, False
End If
End Sub
Private Function EnableButtons(add As Boolean, edit As Boolean, del As Boolean, save As Boolean, canc As Boolean, Reset As Boolean)
    CmdAdd.Enabled = add
    CmdEdit.Enabled = edit
    CmdDel.Enabled = del
    CmdCancel.Enabled = canc
    CmdSave.Enabled = save
'    cmdReset.Enabled = Reset
End Function
Private Sub Clearval()
txtItemCode.Text = ""
txtItemDesc.Text = ""
End Sub


Private Sub lvItemDets_Click()
    iSelIndx = lvItemDets.SelectedItem.Index
    txtItemCode.Text = lvItemDets.SelectedItem.SubItems(1)
    txtItemDesc.Text = lvItemDets.SelectedItem.SubItems(2)
    
    
' TAMIL Text loading

SQLStmt = "Select * From ItemDets WHERE ItemCode = " & (txtItemCode.Text) & ""
Set rsTam = Conn.Execute(SQLStmt)

Do While Not rsTam.EOF
    inkItemDesc.Text = IIf(IsNull(rsTam("ItemDescTamil").Value), "", rsTam("ItemDescTamil"))

    rsTam.MoveNext
Loop
    
End Sub

Private Sub lvItemDets_ItemClick(ByVal Item As MSComctlLib.ListItem)
txtItemCode.Text = Item.SubItems(1)
txtItemDesc.Text = Item.SubItems(2)

' TAMIL Text loading

SQLStmt = "Select * From ItemDets WHERE ItemCode = " & (txtItemCode.Text) & ""
Set rsTam = Conn.Execute(SQLStmt)

Do While Not rsTam.EOF
    inkItemDesc.Text = IIf(IsNull(rsTam("ItemDescTamil").Value), "", rsTam("ItemDescTamil"))

    rsTam.MoveNext
Loop
End Sub

Private Sub txtSrchItem_Change()
    LoadItemSearch
End Sub
