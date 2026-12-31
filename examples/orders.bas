' Three tables that belong together, as in a database: customers, products and orders. They
' are joined, what has no partner is found, and the bill of each customer is written as SQL.
' At the end a file of 50,000 rows is added up in parts, without loading it at once.
'   qbit install dataframe
'   qb examples/orders.bas && ./examples/orders
$CONSOLE:ONLY
'$IMPORT:'dataframe_analysis'
'$IMPORT:'dataframe_files'
DEFLNG A-Z
nl$ = CHR$(10)
customers = DF_ParseCSV("id,customer,town" + nl$ + "1,Ann,Bangkok" + nl$ + "2,Bob,Phuket" + nl$ + "3,Cara,Bangkok" + nl$ + "4,Dan,Chiang Mai" + nl$)
products = DF_ParseCSV("code,product,price" + nl$ + "TEA,Tea,45" + nl$ + "COF,Coffee,60" + nl$ + "CAK,Cake,85" + nl$)
orders = DF_ParseCSV("no,customer_id,code,qty" + nl$ + "101,1,TEA,2" + nl$ + "102,2,COF,1" + nl$ + "103,1,CAK,1" + nl$ + "104,3,COF,4" + nl$ + "105,2,PIE,2" + nl$ + "106,3,TEA,1" + nl$)

' the keys have two names: customer_id in the orders, id in the customers
full = DF_Merge(DF_Merge(orders, customers, "customer_id = id"), products, "code", "left")
full = DF_Compute(full, "total", "qty * price")
PRINT "Orders with their names:": DF_Print DF_Select(full, "no, customer, product, qty, price, total")
PRINT nl$ + "Orders of a product that is not sold:": DF_Print DF_Merge(orders, products, "code", "anti")
PRINT nl$ + "Customers without an order:": DF_Print DF_Merge(customers, orders, "id = customer_id", "anti")

bills = DF_GroupBy(DF_DropNA(full, "total"), "customer", "total:sum as total, no:count as orders")
bills = DF_Rank(DF_Sort(bills, "total", -1), "place", "total", "min", -1)
PRINT nl$ + "Bills:": DF_Print bills
PRINT nl$ + DF_ToSQL$(bills, "bills")

' a large file, 10,000 rows at a time
OPEN "sales_big.csv" FOR OUTPUT AS #1
PRINT #1, "code,qty"
FOR i = 1 TO 50000
    PRINT #1, MID$("TEACOFCAK", (i MOD 3) * 3 + 1, 3); ","; LTRIM$(STR$(i MOD 7 + 1))
NEXT
CLOSE #1
reader = DF_OpenCSV("sales_big.csv")
DO
    part = DF_ReadPart(reader, 10000)
    IF part = 0 THEN EXIT DO
    rows = rows + DF_Rows(part)
    pieces# = pieces# + DF_Stat(part, "qty", "sum")
    DF_Free part
LOOP
DF_CloseCSV reader
KILL "sales_big.csv"
PRINT "Added up in parts:"; rows; "rows,"; pieces#; "pieces"
