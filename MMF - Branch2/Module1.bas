Attribute VB_Name = "Module1"
Public DB As Database
Public rs As ADODB.Recordset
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
    Conn.ConnectionString = "Driver={Microsoft Access Driver (*.mdb, *.accdb)};Dbq=" & App.Path & "\MMF-S.mdb;Uid=;Pwd=;"
    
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


