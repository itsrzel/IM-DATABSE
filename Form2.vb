Imports MySql.Data.MySqlClient

Public Class Form2

    Dim connectionString As String = "Server=localhost;Database=db_milkteashop;Uid=root;Pwd=;"

    Dim connection As New MySqlConnection(connectionString)

    Dim cart As New DataTable()



    Private Sub Form2_Load(sender As Object, e As EventArgs) Handles MyBase.Load

        If cart.Columns.Count = 0 Then

            cart.Columns.Add("FlavorID", GetType(Integer))

            cart.Columns.Add("Flavor", GetType(String))

            cart.Columns.Add("Size", GetType(String))

            cart.Columns.Add("Quantity", GetType(Integer))

            cart.Columns.Add("Price", GetType(Decimal))

            cart.Columns.Add("Subtotal", GetType(Decimal))

        End If



        DataGridViewOrders.DataSource = cart

        SetupGrid(DataGridViewOrders)

        If DataGridViewOrders.Columns.Count > 0 Then

            DataGridViewOrders.Columns(0).Visible = False

        End If



        ComboBoxSize.Items.Clear()

        ComboBoxSize.Items.AddRange(New String() {"Small", "Medium", "Large"})

        ComboBoxSize.DropDownStyle = ComboBoxStyle.DropDownList

        ComboBoxSize.SelectedIndex = 0



        LoadFlavors()

        LoadProducts()

        LoadInventory()



        DateTimePickerFrom.Value = Date.Today.AddMonths(-2)

        DateTimePickerTo.Value = Date.Today

        LoadSales()

    End Sub



    Private Sub SetupGrid(grid As DataGridView)

        grid.ReadOnly = True

        grid.AllowUserToAddRows = False

        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect

        grid.RowHeadersVisible = False

        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

    End Sub



    Private Function GetTable(query As String) As DataTable

        Dim table As New DataTable()

        Try

            If connection.State = ConnectionState.Open Then connection.Close()

            connection.Open()

            Dim adapter As New MySqlDataAdapter(query, connection)

            adapter.Fill(table)

        Catch ex As Exception

            MessageBox.Show("Error: " & ex.Message)

        Finally

            If connection.State = ConnectionState.Open Then connection.Close()

        End Try

        Return table

    End Function



    ' ==================== ORDERING ====================



    Private Sub LoadFlavors()

        ComboBoxFlavor.DisplayMember = "Flavor"

        ComboBoxFlavor.ValueMember = "FlavorID"

        ComboBoxFlavor.DataSource = GetTable("SELECT FlavorID, Flavor FROM tbl_products WHERE Availability = 'Available' ORDER BY Flavor")

        ComboBoxFlavor.DropDownStyle = ComboBoxStyle.DropDownList

    End Sub



    Private Sub Add_to_Cart_Click(sender As Object, e As EventArgs) Handles Add_to_Cart.Click

        If ComboBoxFlavor.SelectedValue Is Nothing Or ComboBoxSize.SelectedItem Is Nothing Then

            MessageBox.Show("Choose a flavor and size.")

            Return

        End If

        If NumericQty.Value < 1 Then

            MessageBox.Show("Enter the quantity.")

            Return

        End If



        Dim size As String = ComboBoxSize.SelectedItem.ToString()

        Dim priceColumn As String = ""

        If size = "Small" Then

            priceColumn = "PriceSmall"

        ElseIf size = "Medium" Then

            priceColumn = "PriceMedium"

        ElseIf size = "Large" Then

            priceColumn = "PriceLarge"

        Else

            MessageBox.Show("Invalid size selected.")

            Return

        End If



        Dim price As Decimal = 0

        Try

            If connection.State = ConnectionState.Open Then connection.Close()

            connection.Open()

            Dim command As New MySqlCommand("SELECT " & priceColumn & " FROM tbl_products WHERE FlavorID = @id", connection)

            command.Parameters.AddWithValue("@id", CInt(ComboBoxFlavor.SelectedValue))

            Dim result As Object = command.ExecuteScalar()

            If result Is Nothing OrElse IsDBNull(result) Then

                MessageBox.Show("Price not found for the selected flavor and size.")

                Return

            End If

            price = CDec(result)

        Catch ex As Exception

            MessageBox.Show("Error: " & ex.Message)

            Return

        Finally

            If connection.State = ConnectionState.Open Then connection.Close()

        End Try



        Dim qty As Integer = CInt(NumericQty.Value)

        cart.Rows.Add(CInt(ComboBoxFlavor.SelectedValue), ComboBoxFlavor.Text, size, qty, price, price * qty)

        NumericQty.Value = 0

        ComputeTotal()

    End Sub



    Private Function CartTotal() As Decimal

        Dim totalAmt As Decimal = 0

        For Each r As DataRow In cart.Rows

            totalAmt += CDec(r("Subtotal"))

        Next

        Return totalAmt

    End Function



    Private Sub ComputeTotal()

        Total.Text = CartTotal().ToString("N2")

        Dim changeAmt As Decimal = CDec(Val(TextBoxPayment.Text)) - CartTotal()

        If changeAmt < 0 Then changeAmt = 0

        Change.Text = changeAmt.ToString("N2")

    End Sub



    Private Sub TextBoxPayment_TextChanged(sender As Object, e As EventArgs) Handles TextBoxPayment.TextChanged

        ComputeTotal()

    End Sub



    Private Sub Clear_Cart_Click(sender As Object, e As EventArgs) Handles Clear_Cart.Click

        cart.Rows.Clear()

        TextBoxPayment.Clear()

        NumericQty.Value = 0

        ComputeTotal()

    End Sub



    Private Sub Remove_from_Cart_Click(sender As Object, e As EventArgs) Handles Remove_from_Cart.Click

        If DataGridViewOrders.CurrentRow Is Nothing Then

            MessageBox.Show("Select an item in the cart first.")

            Return

        End If

        DataGridViewOrders.Rows.Remove(DataGridViewOrders.CurrentRow)

        ComputeTotal()

    End Sub



    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click

        If cart.Rows.Count = 0 Then

            MessageBox.Show("The cart is empty.")

            Return

        End If



        Dim totalAmt As Decimal = CartTotal()

        Dim payment As Decimal = CDec(Val(TextBoxPayment.Text))

        If TextBoxPayment.Text.Trim() = "" Or payment < totalAmt Then

            MessageBox.Show("Payment is not enough.")

            Return

        End If



        Dim changeAmt As Decimal = payment - totalAmt

        Total.Text = totalAmt.ToString("N2")

        Change.Text = changeAmt.ToString("N2")



        Dim tran As MySqlTransaction = Nothing

        Try

            If connection.State = ConnectionState.Open Then connection.Close()

            connection.Open()

            tran = connection.BeginTransaction()



            Dim cmdOrder As New MySqlCommand("INSERT INTO tbl_orders (TotalAmount, Payment, ChangeAmount) VALUES (@total, @pay, @change)", connection, tran)

            cmdOrder.Parameters.AddWithValue("@total", totalAmt)

            cmdOrder.Parameters.AddWithValue("@pay", payment)

            cmdOrder.Parameters.AddWithValue("@change", changeAmt)

            cmdOrder.ExecuteNonQuery()

            Dim orderId As Long = cmdOrder.LastInsertedId



            For Each r As DataRow In cart.Rows

                Dim cmdDetail As New MySqlCommand("INSERT INTO tbl_orderdetails (OrderID, FlavorID, Size, Quantity, UnitPrice, Subtotal) VALUES (@oid, @fid, @size, @qty, @price, @sub)", connection, tran)

                cmdDetail.Parameters.AddWithValue("@oid", orderId)

                cmdDetail.Parameters.AddWithValue("@fid", CInt(r("FlavorID")))

                cmdDetail.Parameters.AddWithValue("@size", r("Size").ToString())

                cmdDetail.Parameters.AddWithValue("@qty", CInt(r("Quantity")))

                cmdDetail.Parameters.AddWithValue("@price", CDec(r("Price")))

                cmdDetail.Parameters.AddWithValue("@sub", CDec(r("Subtotal")))

                cmdDetail.ExecuteNonQuery()

            Next



            ' Copy the order into the report tables

            Dim queries() As String = {

"INSERT IGNORE INTO tbl_date SELECT DATE_FORMAT(OrderDate, '%Y%m%d'), DATE(OrderDate), DAY(OrderDate), MONTH(OrderDate), MONTHNAME(OrderDate), QUARTER(OrderDate), YEAR(OrderDate) FROM tbl_orders WHERE OrderID = @oid",

"INSERT IGNORE INTO tbl_flavor (FlavorID, Flavor) SELECT FlavorID, Flavor FROM tbl_products",

"INSERT IGNORE INTO tbl_size (SizeName) VALUES ('Small'), ('Medium'), ('Large')",

"INSERT INTO tbl_salesreport (OrderDetailID, OrderID, DateKey, FlavorKey, SizeKey, Quantity, UnitPrice, SalesAmount) SELECT d.OrderDetailID, o.OrderID, DATE_FORMAT(o.OrderDate, '%Y%m%d'), f.FlavorKey, s.SizeKey, d.Quantity, d.UnitPrice, d.Subtotal FROM tbl_orderdetails d JOIN tbl_orders o ON o.OrderID = d.OrderID JOIN tbl_flavor f ON f.FlavorID = d.FlavorID JOIN tbl_size s ON s.SizeName = d.Size WHERE o.OrderID = @oid"

}

For Each q As String In queries

                Dim cmdReport As New MySqlCommand(q, connection, tran)

                cmdReport.Parameters.AddWithValue("@oid", orderId)

                cmdReport.ExecuteNonQuery()

            Next



            tran.Commit()

            MessageBox.Show("Order #" & orderId & " saved. Change: " & changeAmt.ToString("N2"))

        Catch ex As Exception

            If tran IsNot Nothing Then tran.Rollback()

            MessageBox.Show("Error saving order: " & ex.Message)

            Return

        Finally

            If connection.State = ConnectionState.Open Then connection.Close()

        End Try



        cart.Rows.Clear()

        TextBoxPayment.Clear()

        NumericQty.Value = 0

        ComputeTotal()

        LoadSales()

    End Sub



    ' ==================== PRODUCTS ====================



    Private Sub LoadProducts()

        Dim table As DataTable = GetTable("SELECT * FROM tbl_products ORDER BY FlavorID")

        DataGridViewProducts.DataSource = table

        SetupGrid(DataGridViewProducts)



        FlavorID.Items.Clear()

        For Each r As DataRow In table.Rows

            FlavorID.Items.Add(r("FlavorID").ToString())

        Next

    End Sub



    Private Sub ClearProduct()

        FlavorID.SelectedIndex = -1

        FlavorID.Text = ""

        Flavor.Clear()

        Small.Clear()

        Medium.Clear()

        Large.Clear()

        Availability.Clear()

        Flavor.Focus()

    End Sub



    Private Sub ButtonNew_Click(sender As Object, e As EventArgs) Handles ButtonNew.Click

        ClearProduct()

        Availability.Text = "Available"

    End Sub



    Private Sub ButtonClear_Click(sender As Object, e As EventArgs) Handles ButtonClear.Click

        ClearProduct()

        LoadProducts()

    End Sub



    Private Sub ButtonSearch_Click(sender As Object, e As EventArgs) Handles ButtonSearch.Click

        If FlavorID.Text = "" And Flavor.Text = "" Then

            MessageBox.Show("Type a Flavor ID or flavor to search.")

            Return

        End If



        Try

            If connection.State = ConnectionState.Open Then connection.Close()

            connection.Open()

            Dim query As String = "SELECT * FROM tbl_products WHERE 1=1"

            If FlavorID.Text <> "" Then query &= " AND FlavorID = @id"

            If Flavor.Text <> "" Then query &= " AND Flavor LIKE @flavor"



            Dim adapter As New MySqlDataAdapter(query, connection)

            If FlavorID.Text <> "" Then adapter.SelectCommand.Parameters.AddWithValue("@id", FlavorID.Text)

            If Flavor.Text <> "" Then adapter.SelectCommand.Parameters.AddWithValue("@flavor", "%" & Flavor.Text & "%")

            Dim table As New DataTable()

            adapter.Fill(table)

            DataGridViewProducts.DataSource = table

            If table.Rows.Count = 0 Then MessageBox.Show("No Match Found")

            If table.Rows.Count = 1 Then ShowProduct(table.Rows(0))

        Catch ex As Exception

            MessageBox.Show("Error: " & ex.Message)

        Finally

            If connection.State = ConnectionState.Open Then connection.Close()

        End Try

    End Sub



    Private Sub ShowProduct(r As DataRow)

        FlavorID.Text = r("FlavorID").ToString()

        Flavor.Text = r("Flavor").ToString()

        Small.Text = r("PriceSmall").ToString()

        Medium.Text = r("PriceMedium").ToString()

        Large.Text = r("PriceLarge").ToString()

        Availability.Text = r("Availability").ToString()

    End Sub



    Private Sub DataGridViewProducts_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridViewProducts.CellClick

        If e.RowIndex < 0 Then Return

        ShowProduct(DirectCast(DataGridViewProducts.Rows(e.RowIndex).DataBoundItem, DataRowView).Row)

    End Sub



    Private Sub ButtonSave_Click(sender As Object, e As EventArgs) Handles ButtonSave.Click

        If Flavor.Text = "" Or Not IsNumeric(Small.Text) Or Not IsNumeric(Medium.Text) Or Not IsNumeric(Large.Text) Then

            MessageBox.Show("Enter the flavor and valid prices.")

            Return

        End If

        If Availability.Text = "" Then Availability.Text = "Available"



        Dim query As String

        If FlavorID.Text = "" Then

            query = "INSERT INTO tbl_products (Flavor, PriceSmall, PriceMedium, PriceLarge, Availability) VALUES (@flavor, @small, @medium, @large, @avail)"

        Else

            query = "UPDATE tbl_products SET Flavor = @flavor, PriceSmall = @small, PriceMedium = @medium, PriceLarge = @large, Availability = @avail WHERE FlavorID = @id"

        End If



        Try

            If connection.State = ConnectionState.Open Then connection.Close()

            connection.Open()

            Dim com As New MySqlCommand(query, connection)

            com.Parameters.AddWithValue("@flavor", Flavor.Text)

            com.Parameters.AddWithValue("@small", CDec(Small.Text))

            com.Parameters.AddWithValue("@medium", CDec(Medium.Text))

            com.Parameters.AddWithValue("@large", CDec(Large.Text))

            com.Parameters.AddWithValue("@avail", Availability.Text)

            com.Parameters.AddWithValue("@id", FlavorID.Text)

            com.ExecuteNonQuery()

            MessageBox.Show("Successfully Saved!")

        Catch ex As Exception

            MessageBox.Show("Failed: " & ex.Message)

            Return

        Finally

            If connection.State = ConnectionState.Open Then connection.Close()

        End Try



        ClearProduct()

        LoadProducts()

        LoadFlavors()

    End Sub



    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles Button5.Click

        If FlavorID.Text = "" Then

            MessageBox.Show("Select a flavor first.")

            Return

        End If

        RunById("UPDATE tbl_products SET Availability = IF(Availability = 'Available', 'Not Available', 'Available') WHERE FlavorID = @id", FlavorID.Text)

        ClearProduct()

        LoadProducts()

        LoadFlavors()

    End Sub



    Private Sub ButtonDelete_Click(sender As Object, e As EventArgs) Handles ButtonDelete.Click

        If FlavorID.Text = "" Then

            MessageBox.Show("Select a flavor first.")

            Return

        End If

        If MessageBox.Show("Delete this flavor?", "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) = DialogResult.No Then Return

        RunById("DELETE FROM tbl_products WHERE FlavorID = @id", FlavorID.Text)

        ClearProduct()

        LoadProducts()

        LoadFlavors()

    End Sub



    Private Sub RunById(query As String, id As String)

        Try

            If connection.State = ConnectionState.Open Then connection.Close()

            connection.Open()

            Dim com As New MySqlCommand(query, connection)

            com.Parameters.AddWithValue("@id", id)

            If com.ExecuteNonQuery() > 0 Then

                MessageBox.Show("Done!")

            Else

                MessageBox.Show("No Match Found")

            End If

        Catch ex As Exception

            MessageBox.Show("Failed: " & ex.Message)

        Finally

            If connection.State = ConnectionState.Open Then connection.Close()

        End Try

    End Sub



    ' ==================== SALES ====================

    ' Shows your old sales (tbl_sales) together with new orders. Read only.



    Private Sub LoadSales()

        If DateTimePickerFrom.Value.Date > DateTimePickerTo.Value.Date Then

            MessageBox.Show("The From date cannot be later than the To date.")

            Return

        End If



        Dim allSales As String =

"(SELECT SaleDate, FlavorID, CAST(Size AS CHAR) AS Size, Quantity, TotalPrice FROM tbl_sales " &

"UNION ALL " &

"SELECT DATE(o.OrderDate), d.FlavorID, CAST(d.Size AS CHAR), d.Quantity, d.Subtotal FROM tbl_orderdetails d JOIN tbl_orders o ON o.OrderID = d.OrderID) s " &

"LEFT JOIN tbl_products p ON p.FlavorID = s.FlavorID " &

"WHERE s.SaleDate BETWEEN @from AND @to "



Try

            DataGridViewSales.DataSource = GetSalesTable("SELECT s.SaleDate AS 'Date', p.Flavor, s.Size, s.Quantity, s.TotalPrice AS 'Total' FROM " & allSales & "ORDER BY s.SaleDate DESC")

            SetupGrid(DataGridViewSales)

            DataGridViewBestSellers.DataSource = GetSalesTable("SELECT p.Flavor, SUM(s.Quantity) AS 'Cups Sold', SUM(s.TotalPrice) AS 'Total Sales' FROM " & allSales & "GROUP BY s.FlavorID, p.Flavor ORDER BY SUM(s.Quantity) DESC")

            SetupGrid(DataGridViewBestSellers)

        Catch ex As Exception

            MessageBox.Show("Error loading sales: " & ex.Message)

        End Try

    End Sub



    Private Function GetSalesTable(query As String) As DataTable

        Dim table As New DataTable()

        Try

            If connection.State = ConnectionState.Open Then connection.Close()

            connection.Open()

            Dim adapter As New MySqlDataAdapter(query, connection)

            adapter.SelectCommand.Parameters.AddWithValue("@from", DateTimePickerFrom.Value.Date)

            adapter.SelectCommand.Parameters.AddWithValue("@to", DateTimePickerTo.Value.Date)

            adapter.Fill(table)

        Catch ex As Exception

            MessageBox.Show("Error: " & ex.Message)

        Finally

            If connection.State = ConnectionState.Open Then connection.Close()

        End Try

        Return table

    End Function



    Private Sub Search_Click(sender As Object, e As EventArgs) Handles Search.Click

        LoadSales()

    End Sub



    ' ==================== INVENTORY ====================



    Private Sub LoadInventory()

        Dim table As DataTable = GetTable("SELECT * FROM tbl_inventory ORDER BY ItemID")

        DataGridViewInventory.DataSource = table

        SetupGrid(DataGridViewInventory)



        ItemID.Items.Clear()

        For Each r As DataRow In table.Rows

            ItemID.Items.Add(r("ItemID").ToString())

        Next

    End Sub



    Private Sub ClearInventory()

        ItemID.SelectedIndex = -1

        ItemID.Text = ""

        TextBoxCategory.Clear()

        TextBoxItem.Clear()

        TextBoxStock.Clear()

        TextBoxUnit.Clear()

        TextBoxStatus.Clear()

        TextBoxCategory.Focus()

    End Sub



    Private Sub NewButton_Click(sender As Object, e As EventArgs) Handles NewButton.Click

        ClearInventory()

        TextBoxStatus.Text = "Available"

    End Sub



    Private Sub ClearButton_Click(sender As Object, e As EventArgs) Handles ClearButton.Click

        ClearInventory()

        LoadInventory()

    End Sub



    Private Sub Button7_Click(sender As Object, e As EventArgs) Handles Button7.Click

        If ItemID.Text = "" And TextBoxItem.Text = "" Then

            MessageBox.Show("Type an Item ID or item to search.")

            Return

        End If



        Try

            If connection.State = ConnectionState.Open Then connection.Close()

            connection.Open()

            Dim query As String = "SELECT * FROM tbl_inventory WHERE 1=1"

            If ItemID.Text <> "" Then query &= " AND ItemID = @id"

            If TextBoxItem.Text <> "" Then query &= " AND Item LIKE @item"



            Dim adapter As New MySqlDataAdapter(query, connection)

            adapter.SelectCommand.Parameters.AddWithValue("@id", ItemID.Text)

            adapter.SelectCommand.Parameters.AddWithValue("@item", "%" & TextBoxItem.Text & "%")

            Dim table As New DataTable()

            adapter.Fill(table)

            DataGridViewInventory.DataSource = table

            If table.Rows.Count = 0 Then MessageBox.Show("No Match Found")

            If table.Rows.Count = 1 Then ShowItem(table.Rows(0))

        Catch ex As Exception

            MessageBox.Show("Error: " & ex.Message)

        Finally

            If connection.State = ConnectionState.Open Then connection.Close()

        End Try

    End Sub



    Private Sub ShowItem(r As DataRow)

        ItemID.Text = r("ItemID").ToString()

        TextBoxCategory.Text = r("Category").ToString()

        TextBoxItem.Text = r("Item").ToString()

        TextBoxStock.Text = r("Stock").ToString()

        TextBoxUnit.Text = r("Unit").ToString()

        TextBoxStatus.Text = r("Status").ToString()

    End Sub



    Private Sub DataGridViewInventory_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridViewInventory.CellClick

        If e.RowIndex < 0 Then Return

        ShowItem(DirectCast(DataGridViewInventory.Rows(e.RowIndex).DataBoundItem, DataRowView).Row)

    End Sub



    Private Sub SaveButton_Click(sender As Object, e As EventArgs) Handles SaveButton.Click

        If TextBoxItem.Text = "" Or Not IsNumeric(TextBoxStock.Text) Then

            MessageBox.Show("Enter the item and a valid stock.")

            Return

        End If

        If TextBoxStatus.Text = "" Then TextBoxStatus.Text = "Available"



        Dim query As String

        If ItemID.Text = "" Then

            query = "INSERT INTO tbl_inventory (Category, Item, Stock, Unit, ReorderLevel, Status) VALUES (@category, @item, @stock, @unit, 1, @status)"

        Else

            query = "UPDATE tbl_inventory SET Category = @category, Item = @item, Stock = @stock, Unit = @unit, Status = @status WHERE ItemID = @id"

        End If



        Try

            If connection.State = ConnectionState.Open Then connection.Close()

            connection.Open()

            Dim com As New MySqlCommand(query, connection)

            com.Parameters.AddWithValue("@category", TextBoxCategory.Text)

            com.Parameters.AddWithValue("@item", TextBoxItem.Text)

            com.Parameters.AddWithValue("@stock", CDec(TextBoxStock.Text))

            com.Parameters.AddWithValue("@unit", TextBoxUnit.Text)

            com.Parameters.AddWithValue("@status", TextBoxStatus.Text)

            com.Parameters.AddWithValue("@id", ItemID.Text)

            com.ExecuteNonQuery()

            MessageBox.Show("Successfully Saved!")

        Catch ex As Exception

            MessageBox.Show("Failed: " & ex.Message)

            Return

        Finally

            If connection.State = ConnectionState.Open Then connection.Close()

        End Try



        ClearInventory()

        LoadInventory()

    End Sub



    Private Sub AvailableButton_Click(sender As Object, e As EventArgs) Handles AvailableButton.Click

        If ItemID.Text = "" Then

            MessageBox.Show("Select an item first.")

            Return

        End If

        RunById("UPDATE tbl_inventory SET Status = IF(Status = 'Available', 'Not Available', 'Available') WHERE ItemID = @id", ItemID.Text)

        ClearInventory()

        LoadInventory()

    End Sub



    Private Sub DeleteButton_Click(sender As Object, e As EventArgs) Handles DeleteButton.Click

        If ItemID.Text = "" Then

            MessageBox.Show("Select an item first.")

            Return

        End If

        If MessageBox.Show("Delete this item?", "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) = DialogResult.No Then Return

        RunById("DELETE FROM tbl_inventory WHERE ItemID = @id", ItemID.Text)

        ClearInventory()

        LoadInventory()

    End Sub