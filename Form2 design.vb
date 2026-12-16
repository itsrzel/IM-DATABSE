Imports MySql.Data.MySqlClient

Public Class Form2
    Dim connectionString As String = "Server=localhost;Database=db_milkteashop;Uid=root;Pwd=;"
    Dim connection As New MySqlConnection(connectionString)
    Dim cart As New DataTable()

    Private Sub Form2_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        cart.Columns.AddRange({
            New DataColumn("FlavorID", GetType(Integer)),
            New DataColumn("Flavor", GetType(String)),
            New DataColumn("Size", GetType(String)),
            New DataColumn("Quantity", GetType(Integer)),
            New DataColumn("Price", GetType(Decimal)),
            New DataColumn("Subtotal", GetType(Decimal))
        })

        DataGridViewOrders.DataSource = cart
        SetupGrid(DataGridViewOrders)
        If DataGridViewOrders.Columns.Count > 0 Then DataGridViewOrders.Columns(0).Visible = False

        ComboBoxSize.DropDownStyle = ComboBoxStyle.DropDownList
        ComboBoxSize.Items.AddRange({"Small", "Medium", "Large"})
        ComboBoxSize.SelectedIndex = 0

        DateTimePickerFrom.Value = Date.Today.AddMonths(-2)
        DateTimePickerTo.Value = Date.Today

        LoadFlavors()
        LoadProducts()
        LoadInventory()
        LoadSales()
    End Sub

    Private Sub SetupGrid(grid As DataGridView)
        grid.ReadOnly = True
        grid.AllowUserToAddRows = False
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        grid.RowHeadersVisible = False
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
    End Sub

    Private Function GetTable(query As String, Optional prms As Dictionary(Of String, Object) = Nothing) As DataTable
        Dim table As New DataTable()
        Try
            If connection.State = ConnectionState.Open Then connection.Close()
            connection.Open()
            Using cmd As New MySqlCommand(query, connection)
                If prms IsNot Nothing Then
                    For Each kvp In prms
                        cmd.Parameters.AddWithValue(kvp.Key, kvp.Value)
                    Next
                End If
                Using adapter As New MySqlDataAdapter(cmd)
                    adapter.Fill(table)
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        Finally
            If connection.State = ConnectionState.Open Then connection.Close()
        End Try
        Return table
    End Function

    Private Function RunNonQuery(query As String, prms As Dictionary(Of String, Object)) As Integer
        Try
            If connection.State = ConnectionState.Open Then connection.Close()
            connection.Open()
            Using cmd As New MySqlCommand(query, connection)
                For Each kvp In prms
                    cmd.Parameters.AddWithValue(kvp.Key, kvp.Value)
                Next
                Return cmd.ExecuteNonQuery()
            End Using
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
            Return -1
        Finally
            If connection.State = ConnectionState.Open Then connection.Close()
        End Try
    End Function

    ' ==================== ORDERING ====================

    Private Sub LoadFlavors()
        ComboBoxFlavor.DropDownStyle = ComboBoxStyle.DropDownList
        ComboBoxFlavor.DisplayMember = "Flavor"
        ComboBoxFlavor.ValueMember = "FlavorID"
        ComboBoxFlavor.DataSource = GetTable("SELECT FlavorID, Flavor FROM tbl_products WHERE Availability = 'Available' ORDER BY Flavor")
    End Sub

    Private Sub Add_to_Cart_Click(sender As Object, e As EventArgs) Handles Add_to_Cart.Click
        If ComboBoxFlavor.SelectedValue Is Nothing OrElse ComboBoxSize.SelectedItem Is Nothing Then
            MessageBox.Show("Choose a flavor and size.")
            Return
        End If
        If NumericQty.Value < 1 Then
            MessageBox.Show("Enter the quantity.")
            Return
        End If

        Dim size As String = ComboBoxSize.SelectedItem.ToString()
        Dim priceCol As String
        Select Case size
            Case "Small" : priceCol = "PriceSmall"
            Case "Medium" : priceCol = "PriceMedium"
            Case "Large" : priceCol = "PriceLarge"
            Case Else
                MessageBox.Show("Invalid size selected.")
                Return
        End Select

        Dim price As Decimal = 0
        Try
            If connection.State = ConnectionState.Open Then connection.Close()
            connection.Open()
            Using cmd As New MySqlCommand("SELECT " & priceCol & " FROM tbl_products WHERE FlavorID = @id", connection)
                cmd.Parameters.AddWithValue("@id", CInt(ComboBoxFlavor.SelectedValue))
                Dim res = cmd.ExecuteScalar()
                If res Is Nothing OrElse IsDBNull(res) Then
                    MessageBox.Show("Price not found for the selected flavor and size.")
                    Return
                End If
                price = CDec(res)
            End Using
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
        Dim totalAmt As Decimal = CartTotal()
        Dim changeAmt As Decimal = CDec(Val(TextBoxPayment.Text)) - totalAmt
        Total.Text = totalAmt.ToString("N2")
        Change.Text = Math.Max(0D, changeAmt).ToString("N2")
    End Sub

    Private Sub TextBoxPayment_TextChanged(sender As Object, e As EventArgs) Handles TextBoxPayment.TextChanged
        ComputeTotal()
    End Sub

    Private Sub ClearCartInputs()
        cart.Rows.Clear()
        TextBoxPayment.Clear()
        NumericQty.Value = 0
        ComputeTotal()
    End Sub

    Private Sub Clear_Cart_Click(sender As Object, e As EventArgs) Handles Clear_Cart.Click
        ClearCartInputs()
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
        If TextBoxPayment.Text.Trim() = "" OrElse payment < totalAmt Then
            MessageBox.Show("Payment is not enough.")
            Return
        End If

        Dim changeAmt As Decimal = payment - totalAmt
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

            Dim reportQueries() As String = {
                "INSERT IGNORE INTO tbl_date SELECT DATE_FORMAT(OrderDate, '%Y%m%d'), DATE(OrderDate), DAY(OrderDate), MONTH(OrderDate), MONTHNAME(OrderDate), QUARTER(OrderDate), YEAR(OrderDate) FROM tbl_orders WHERE OrderID = @oid",
                "INSERT IGNORE INTO tbl_flavor (FlavorID, Flavor) SELECT FlavorID, Flavor FROM tbl_products",
                "INSERT IGNORE INTO tbl_size (SizeName) VALUES ('Small'), ('Medium'), ('Large')",
                "INSERT INTO tbl_salesreport (OrderDetailID, OrderID, DateKey, FlavorKey, SizeKey, Quantity, UnitPrice, SalesAmount) SELECT d.OrderDetailID, o.OrderID, DATE_FORMAT(o.OrderDate, '%Y%m%d'), f.FlavorKey, s.SizeKey, d.Quantity, d.UnitPrice, d.Subtotal FROM tbl_orderdetails d JOIN tbl_orders o ON o.OrderID = d.OrderID JOIN tbl_flavor f ON f.FlavorID = d.FlavorID JOIN tbl_size s ON s.SizeName = d.Size WHERE o.OrderID = @oid"
            }
            For Each q As String In reportQueries
                Using cmdReport As New MySqlCommand(q, connection, tran)
                    cmdReport.Parameters.AddWithValue("@oid", orderId)
                    cmdReport.ExecuteNonQuery()
                End Using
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

        ClearCartInputs()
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
        If FlavorID.Text = "" AndAlso Flavor.Text = "" Then
            MessageBox.Show("Type a Flavor ID or flavor to search.")
            Return
        End If

        Dim query As String = "SELECT * FROM tbl_products WHERE 1=1"
        Dim prms As New Dictionary(Of String, Object)
        If FlavorID.Text <> "" Then
            query &= " AND FlavorID = @id"
            prms.Add("@id", FlavorID.Text)
        End If
        If Flavor.Text <> "" Then
            query &= " AND Flavor LIKE @flavor"
            prms.Add("@flavor", "%" & Flavor.Text & "%")
        End If

        Dim table As DataTable = GetTable(query, prms)
        DataGridViewProducts.DataSource = table
        If table.Rows.Count = 0 Then MessageBox.Show("No Match Found")
        If table.Rows.Count = 1 Then ShowProduct(table.Rows(0))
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
        If Flavor.Text = "" OrElse Not IsNumeric(Small.Text) OrElse Not IsNumeric(Medium.Text) OrElse Not IsNumeric(Large.Text) Then
            MessageBox.Show("Enter the flavor and valid prices.")
            Return
        End If
        If Availability.Text = "" Then Availability.Text = "Available"

        Dim query As String = If(FlavorID.Text = "",
            "INSERT INTO tbl_products (Flavor, PriceSmall, PriceMedium, PriceLarge, Availability) VALUES (@flavor, @small, @medium, @large, @avail)",
            "UPDATE tbl_products SET Flavor = @flavor, PriceSmall = @small, PriceMedium = @medium, PriceLarge = @large, Availability = @avail WHERE FlavorID = @id")

        Dim prms As New Dictionary(Of String, Object) From {
            {"@flavor", Flavor.Text},
            {"@small", CDec(Small.Text)},
            {"@medium", CDec(Medium.Text)},
            {"@large", CDec(Large.Text)},
            {"@avail", Availability.Text},
            {"@id", FlavorID.Text}
        }

        If RunNonQuery(query, prms) >= 0 Then
            MessageBox.Show("Successfully Saved!")
            ClearProduct()
            LoadProducts()
            LoadFlavors()
        End If
    End Sub

    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles Button5.Click
        If FlavorID.Text = "" Then
            MessageBox.Show("Select a flavor first.")
            Return
        End If
        If RunNonQuery("UPDATE tbl_products SET Availability = IF(Availability = 'Available', 'Not Available', 'Available') WHERE FlavorID = @id",
                        New Dictionary(Of String, Object) From {{"@id", FlavorID.Text}}) > 0 Then
            MessageBox.Show("Done!")
            ClearProduct()
            LoadProducts()
            LoadFlavors()
        Else
            MessageBox.Show("No Match Found")
        End If
    End Sub

    Private Sub ButtonDelete_Click(sender As Object, e As EventArgs) Handles ButtonDelete.Click
        If FlavorID.Text = "" Then
            MessageBox.Show("Select a flavor first.")
            Return
        End If
        If MessageBox.Show("Delete this flavor?", "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) = DialogResult.No Then Return
        If RunNonQuery("DELETE FROM tbl_products WHERE FlavorID = @id",
                        New Dictionary(Of String, Object) From {{"@id", FlavorID.Text}}) > 0 Then
            MessageBox.Show("Done!")
            ClearProduct()
            LoadProducts()
            LoadFlavors()
        Else
            MessageBox.Show("No Match Found")
        End If
    End Sub

    ' ==================== SALES ====================

    Private Sub LoadSales()
        If DateTimePickerFrom.Value.Date > DateTimePickerTo.Value.Date Then
            MessageBox.Show("The From date cannot be later than the To date.")
            Return
        End If

        Dim prms As New Dictionary(Of String, Object) From {
            {"@from", DateTimePickerFrom.Value.Date},
            {"@to", DateTimePickerTo.Value.Date}
        }

        Dim allSales As String =
            "(SELECT SaleDate, FlavorID, CAST(Size AS CHAR) AS Size, Quantity, TotalPrice FROM tbl_sales " &
            "UNION ALL " &
            "SELECT DATE(o.OrderDate), d.FlavorID, CAST(d.Size AS CHAR), d.Quantity, d.Subtotal FROM tbl_orderdetails d JOIN tbl_orders o ON o.OrderID = d.OrderID) s " &
            "LEFT JOIN tbl_products p ON p.FlavorID = s.FlavorID " &
            "WHERE s.SaleDate BETWEEN @from AND @to "

        DataGridViewSales.DataSource = GetTable("SELECT s.SaleDate AS 'Date', p.Flavor, s.Size, s.Quantity, s.TotalPrice AS 'Total' FROM " & allSales & "ORDER BY s.SaleDate DESC", prms)
        SetupGrid(DataGridViewSales)

        DataGridViewBestSellers.DataSource = GetTable("SELECT p.Flavor, SUM(s.Quantity) AS 'Cups Sold', SUM(s.TotalPrice) AS 'Total Sales' FROM " & allSales & "GROUP BY s.FlavorID, p.Flavor ORDER BY SUM(s.Quantity) DESC", prms)
        SetupGrid(DataGridViewBestSellers)
    End Sub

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
        If ItemID.Text = "" AndAlso TextBoxItem.Text = "" Then
            MessageBox.Show("Type an Item ID or item to search.")
            Return
        End If

        Dim query As String = "SELECT * FROM tbl_inventory WHERE 1=1"
        Dim prms As New Dictionary(Of String, Object)
        If ItemID.Text <> "" Then
            query &= " AND ItemID = @id"
            prms.Add("@id", ItemID.Text)
        End If
        If TextBoxItem.Text <> "" Then
            query &= " AND Item LIKE @item"
            prms.Add("@item", "%" & TextBoxItem.Text & "%")
        End If

        Dim table As DataTable = GetTable(query, prms)
        DataGridViewInventory.DataSource = table
        If table.Rows.Count = 0 Then MessageBox.Show("No Match Found")
        If table.Rows.Count = 1 Then ShowItem(table.Rows(0))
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
        If TextBoxItem.Text = "" OrElse Not IsNumeric(TextBoxStock.Text) Then
            MessageBox.Show("Enter the item and a valid stock.")
            Return
        End If
        If TextBoxStatus.Text = "" Then TextBoxStatus.Text = "Available"

        Dim query As String = If(ItemID.Text = "",
            "INSERT INTO tbl_inventory (Category, Item, Stock, Unit, ReorderLevel, Status) VALUES (@category, @item, @stock, @unit, 1, @status)",
            "UPDATE tbl_inventory SET Category = @category, Item = @item, Stock = @stock, Unit = @unit, Status = @status WHERE ItemID = @id")

        Dim prms As New Dictionary(Of String, Object) From {
            {"@category", TextBoxCategory.Text},
            {"@item", TextBoxItem.Text},
            {"@stock", CDec(TextBoxStock.Text)},
            {"@unit", TextBoxUnit.Text},
            {"@status", TextBoxStatus.Text},
            {"@id", ItemID.Text}
        }

        If RunNonQuery(query, prms) >= 0 Then
            MessageBox.Show("Successfully Saved!")
            ClearInventory()
            LoadInventory()
        End If
    End Sub

    Private Sub AvailableButton_Click(sender As Object, e As EventArgs) Handles AvailableButton.Click
        If ItemID.Text = "" Then
            MessageBox.Show("Select an item first.")
            Return
        End If
        If RunNonQuery("UPDATE tbl_inventory SET Status = IF(Status = 'Available', 'Not Available', 'Available') WHERE ItemID = @id",
                        New Dictionary(Of String, Object) From {{"@id", ItemID.Text}}) > 0 Then
            MessageBox.Show("Done!")
            ClearInventory()
            LoadInventory()
        Else
            MessageBox.Show("No Match Found")
        End If
    End Sub

    Private Sub DeleteButton_Click(sender As Object, e As EventArgs) Handles DeleteButton.Click
        If ItemID.Text = "" Then
            MessageBox.Show("Select an item first.")
            Return
        End If
        If MessageBox.Show("Delete this item?", "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) = DialogResult.No Then Return
        If RunNonQuery("DELETE FROM tbl_inventory WHERE ItemID = @id",
                        New Dictionary(Of String, Object) From {{"@id", ItemID.Text}}) > 0 Then
            MessageBox.Show("Done!")
            ClearInventory()
            LoadInventory()
        Else
            MessageBox.Show("No Match Found")
        End If
    End Sub
End Class