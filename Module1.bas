Attribute VB_Name = "Module1"
Public db       As Database
Public rs       As ADODB.Recordset
Public rsTam    As ADODB.Recordset
Public Rs1 As ADODB.Recordset
Public SQLStmt As String

Public Conn As ADODB.Connection
Public lsItmCust As ListItem
Public lsItemDets As ListItem

Public Sub ConnectDB()
    'Set DB = OpenDatabase(App.Path & "\MMS.accdb", False, False, "")  ' ;pwd=a*b/c     , , "a*b/c")
    Set Conn = New ADODB.Connection

'    Conn.ConnectionString = "Driver={Microsoft Access Driver (*.mdb, *.accdb)};Dbq=C:\KarthiKN\Personal\Midintt Software\VB\MMS\MMS.accdb;Uid=;Pwd=;"
'    2007 DB connection
'    Conn.ConnectionString = "Driver={Microsoft Access Driver (*.mdb, *.accdb)};Dbq=" & App.Path & "\MMS.accdb;Uid=;Pwd=;"

'    2003 DB connection
    Conn.ConnectionString = "Driver={Microsoft Access Driver (*.mdb)};Dbq=" & App.Path & "\MMF-S.mdb;Uid=;Pwd=;"
    
    'Conn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\MMS2003.mdb;"
    
    '"DRIVER={Progress OpenEdge 10.2B Driver};UID=DEVODBC;HOST=10.80.138.244;PORT=13200;DB=ensura;PWD=devodbc1"
    'MsgBox Conn.ConnectionString
    Conn.Open
End Sub

Public Sub LoadCustomerList()
Dim iCnt As Integer
' Create a Recordset by executing an SQL statement.
SQLStmt = "Select * From Customer WHERE ActiveStatus = YES"
Set rs = Conn.Execute(SQLStmt)
'MsgBox "DB Connected "

frmCustomer.lvCustomerDets.ListItems.Clear
Do While Not rs.EOF
    Set lsItmCust = frmCustomer.lvCustomerDets.ListItems.add(, , frmCustomer.lvCustomerDets.ListItems.Count + 1)
    lsItmCust.SubItems(1) = rs("CustCode")
    lsItmCust.SubItems(2) = IIf(IsNull(rs("CustFirstName")), "", rs("CustFirstName"))
    lsItmCust.SubItems(3) = IIf(IsNull(rs("CustLastName")), "", rs("CustLastName"))
    lsItmCust.SubItems(4) = IIf(IsNull(rs("MobileNo")), "", rs("MobileNo"))
    lsItmCust.SubItems(5) = IIf(IsNull(rs("Address1")), "", rs("Address1"))
    lsItmCust.SubItems(6) = IIf(IsNull(rs("Address2")), "", rs("Address2"))
    lsItmCust.SubItems(7) = IIf(IsNull(rs("Address3")), "", rs("Address3"))
    lsItmCust.SubItems(8) = IIf(IsNull(rs("City")), "", rs("City"))
    lsItmCust.SubItems(9) = IIf(rs("Pincode") = 0, "", rs("Pincode"))
    lsItmCust.SubItems(10) = IIf(IsNull(rs("EmailId")), "", rs("EmailId"))
    lsItmCust.SubItems(11) = IIf(IsNull(rs("State")), "", rs("State"))
    lsItmCust.SubItems(12) = IIf(IsNull(rs("AltNo")), "", rs("AltNo"))
    rs.MoveNext
Loop

'' TAMIL
'
'' Create a Recordset by executing an SQL statement.
'SQLStmt = "Select * From CustomerTamil WHERE ActiveStatus = YES"
'Set rsTam = Conn.Execute(SQLStmt)
''MsgBox "DB Connected "
'
'frmCustomer.lvCustomerDetsTam.ListItems.Clear
'Do While Not rsTam.EOF
'    Set lsItmCust = frmCustomer.lvCustomerDetsTam.ListItems.add(, , frmCustomer.lvCustomerDetsTam.ListItems.Count + 1)
'    lsItmCust.SubItems(1) = rsTam("CustCode")
'    lsItmCust.SubItems(2) = IIf(IsNull(rsTam("CustFirstName")), "", rsTam("CustFirstName"))
'    lsItmCust.SubItems(3) = IIf(IsNull(rsTam("CustLastName")), "", rsTam("CustLastName"))
'    lsItmCust.SubItems(4) = IIf(IsNull(rsTam("MobileNo")), "", rsTam("MobileNo"))
'    lsItmCust.SubItems(5) = IIf(IsNull(rsTam("Address1")), "", rsTam("Address1"))
'    lsItmCust.SubItems(6) = IIf(IsNull(rsTam("Address2")), "", rsTam("Address2"))
'    lsItmCust.SubItems(7) = IIf(IsNull(rsTam("Address3")), "", rsTam("Address3"))
'    lsItmCust.SubItems(8) = IIf(IsNull(rsTam("City")), "", rsTam("City"))
'    'lsItmCust.SubItems(9) = IIf(rsTam("Pincode") = 0, "", rsTam("Pincode"))
'    'lsItmCust.SubItems(10) = IIf(IsNull(rsTam("EmailId")), "", rsTam("EmailId"))
'    'lsItmCust.SubItems(11) = IIf(IsNull(rsTam("State")), "", rsTam("State"))
'    ' lsItmCust.SubItems(12) = IIf(IsNull(rsTam("AltNo")), "", rsTam("AltNo"))
'    rsTam.MoveNext
'Loop

End Sub

Public Sub LoadSearchCustomer()
    SQLStmt = "Select * From Customer WHERE CustFirstName LIKE '" & Trim(frmCustomer.txtSrchFName.Text) & "%' " & _
               " AND CustLastName LIKE '" & Trim(frmCustomer.txtSrchLName.Text) & "%' " & _
               " AND CustCode LIKE '" & Trim(frmCustomer.txtSrchCCode.Text) & "%' AND ActiveStatus = YES ORDER BY CustFirstName"

'                " AND MobileNo LIKE '" & Trim(frmCustomer.txtSrchPhone.Text) & "%' " & _


    Set rs = Conn.Execute(SQLStmt)
    ' Create a Recordset by executing an SQL statement.
    
    frmCustomer.lvCustomerDets.ListItems.Clear
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        Set lsItmCust = frmCustomer.lvCustomerDets.ListItems.add(, , frmCustomer.lvCustomerDets.ListItems.Count + 1)
        lsItmCust.SubItems(1) = rs("CustCode")
        lsItmCust.SubItems(2) = IIf(IsNull(rs("CustFirstName")), "", rs("CustFirstName"))
        lsItmCust.SubItems(3) = IIf(IsNull(rs("CustLastName")), "", rs("CustLastName"))
        lsItmCust.SubItems(4) = IIf(IsNull(rs("MobileNo")), "", rs("MobileNo"))
        lsItmCust.SubItems(5) = IIf(IsNull(rs("Address1")), "", rs("Address1"))
        lsItmCust.SubItems(6) = IIf(IsNull(rs("Address2")), "", rs("Address2"))
        lsItmCust.SubItems(7) = IIf(IsNull(rs("Address3")), "", rs("Address3"))
        lsItmCust.SubItems(8) = IIf(IsNull(rs("City")), "", rs("City"))
        lsItmCust.SubItems(9) = IIf(rs("Pincode") = 0, "", rs("Pincode"))
        lsItmCust.SubItems(10) = IIf(IsNull(rs("EmailId")), "", rs("EmailId"))
        lsItmCust.SubItems(11) = IIf(IsNull(rs("State")), "", rs("State"))
        lsItmCust.SubItems(12) = IIf(IsNull(rs("AltNo")), "", rs("AltNo"))
        rs.MoveNext
    Loop
End Sub

Public Sub PrepareListViews()

' Prepare the Listview in frmCustomer screen
    ' Set the View to Report (Detail View)
    frmCustomer.lvCustomerDets.View = lvwReport
    
    ' Optional settings for better visibility
    frmCustomer.lvCustomerDets.GridLines = True
    frmCustomer.lvCustomerDets.FullRowSelect = True
    
    ' Clear existing headers and add new ones
    ' Syntax: .Add(Index, Key, Text, Width, Alignment)
    With frmCustomer.lvCustomerDets.ColumnHeaders
        .Clear
        .add , "Col1", "SlNo", 500
        .add , "Col2", "CCode", 900
        .add , "Col3", "FName", 1440
        .add , "Col4", "LName", 1440
        .add , "Col5", "PhoneNo", 1440
        .add , "Col6", "Address1", 1440
        .add , "Col7", "Address2", 1440
        .add , "Col8", "Address3", 1440
        .add , "Col9", "City", 1440
        .add , "Col10", "PinCode", 1440
        .add , "Col11", "EmailID", 1440
        .add , "Col12", "State", 1440
        .add , "Col13", "AltNo", 1440
    End With

' Prepare the TAMIL Listview in frmCustomer screen
    ' Set the View to Report (Detail View)
    frmCustomer.lvCustomerDetsTam.View = lvwReport
    
    ' Optional settings for better visibility
    frmCustomer.lvCustomerDetsTam.GridLines = True
    frmCustomer.lvCustomerDetsTam.FullRowSelect = True
    
    ' Clear existing headers and add new ones
    ' Syntax: .Add(Index, Key, Text, Width, Alignment)
    With frmCustomer.lvCustomerDetsTam.ColumnHeaders
        .Clear
        .add , "Col1", "SlNo", 500
        .add , "Col2", "CCode", 900
        .add , "Col3", "FName", 1440
        .add , "Col4", "LName", 1440
        .add , "Col5", "PhoneNo", 1440
        .add , "Col6", "Address1", 1440
        .add , "Col7", "Address2", 1440
        .add , "Col8", "Address3", 1440
        .add , "Col9", "City", 1440
        .add , "Col10", "PinCode", 1440
        .add , "Col11", "EmailID", 1440
        .add , "Col12", "State", 1440
        .add , "Col13", "AltNo", 1440
    End With

End Sub

Public Sub LoadItemsList()
Dim iCnt As Integer
' Create a Recordset by executing an SQL statement.
SQLStmt = "Select * From ItemDets"
Set rs = Conn.Execute(SQLStmt)

frmItemMaster.lvItemDets.ListItems.Clear
Do While Not rs.EOF
    Set lsItemDets = frmItemMaster.lvItemDets.ListItems.add(, , frmItemMaster.lvItemDets.ListItems.Count + 1)
    lsItemDets.SubItems(1) = rs("ItemCode")
    lsItemDets.SubItems(2) = rs("ItemDesc")
  
    rs.MoveNext
Loop
End Sub


Public Sub LoadItemSearch()
SQLStmt = "Select * From ItemDets WHERE ItemDesc LIKE '" & Trim(frmItemMaster.txtSrchItem.Text) & "%' "

    Set rs = Conn.Execute(SQLStmt)
    frmItemMaster.lvItemDets.ListItems.Clear
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        Set lsItemDets = frmItemMaster.lvItemDets.ListItems.add(, , frmItemMaster.lvItemDets.ListItems.Count + 1)
        lsItemDets.SubItems(1) = rs("ItemCode")
        lsItemDets.SubItems(2) = IIf(IsNull(rs("ItemDesc")), "", rs("ItemDesc"))
        
        rs.MoveNext
    Loop
End Sub

' VBA Code for Tamil Number Conversion
Function SpellNumberTamil(ByVal MyNumber)
    Dim Units As Variant, Tens As Variant, Result As String
    Dim DecimalPart As String, WholeNumber As String
    Dim Crore As Long, Lakh As Long, Thousand As Long, Hundred As Long

    ' Tamil Words Mapping
    Units = Array("", " ?????", " ??????", " ??????", " ??????", " ?????", " ???", " ???", " ?????", " ??????", " ?????", " ?????????", " ??????????", " ?????????", " ?????????", " ?????????", " ???????", " ???????", " ?????????", " ??????????")
    Tens = Array("", "", " ??????", " ???????", " ???????", " ??????", " ??????", " ??????", " ??????", " ????????")

    ' Handle Decimal Part (Paise)
    If InStr(MyNumber, ".") > 0 Then
        DecimalPart = Right(MyNumber, Len(MyNumber) - InStr(MyNumber, "."))
        DecimalPart = Left(DecimalPart & "00", 2)
        MyNumber = Int(MyNumber)
        If Val(DecimalPart) > 0 Then
            ' Simplified: You can expand this for paise
            DecimalPart = " ??????? " & "????"
        Else
            DecimalPart = " ???????"
        End If
    Else
        DecimalPart = " ???????"
    End If

    ' Split Number
    If MyNumber = 0 Then
        SpellNumberTamil = "???????" & DecimalPart
        Exit Function
    End If

    Crore = Int(MyNumber / 10000000)
    MyNumber = MyNumber - (Crore * 10000000)
    Lakh = Int(MyNumber / 100000)
    MyNumber = MyNumber - (Lakh * 100000)
    Thousand = Int(MyNumber / 1000)
    MyNumber = MyNumber - (Thousand * 1000)
    Hundred = Int(MyNumber / 100)
    MyNumber = MyNumber - (Hundred * 100)

    ' Construct String
    If Crore > 0 Then Result = Result & SpellNumberTamil(Crore) & " ????"
    If Lakh > 0 Then Result = Result & SpellNumberTamil(Lakh) & " ??????"
    If Thousand > 0 Then Result = Result & SpellNumberTamil(Thousand) & " ??????"
    If Hundred > 0 Then Result = Result & SpellNumberTamil(Hundred) & " ????"
    If MyNumber > 0 Then
        If MyNumber < 20 Then
            Result = Result & Units(MyNumber)
        Else
            Result = Result & Tens(MyNumber \ 10) & Units(MyNumber Mod 10)
        End If
    End If

    SpellNumberTamil = Trim(Result) & " ??????" & DecimalPart
End Function

