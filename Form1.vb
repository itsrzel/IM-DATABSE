Imports MySql.Data.MySqlClient

Public Class Form1
    Dim connectionString As String = "Server=localhost;Database=db_milkteashop;Uid=root;Pwd=;"
    Dim connection As New MySqlConnection(connectionString)
    Public Shared CurrentUserID As Integer
    Public Shared CurrentUsername As String
    Public Shared CurrentRole As String
    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
    End Sub

    Private Sub ButtonLogIn_Click(sender As Object, e As EventArgs) Handles ButtonLogin.Click
        If TextBoxUserName.Text = "" Or TextBoxPassword.Text = "" Then
            MessageBox.Show("Enter your username and password.")
            Return
        End If

        Dim reader As MySqlDataReader = Nothing
        Try
            If connection.State = ConnectionState.Open Then connection.Close()
            connection.Open()

            Dim query As String = "SELECT UserID, UserName, Role FROM tbl_users WHERE UserName = @user AND Password = @pass"
            Dim command As New MySqlCommand(query, connection)
            command.Parameters.AddWithValue("@user", TextBoxUserName.Text)
            command.Parameters.AddWithValue("@pass", TextBoxPassword.Text)

            reader = command.ExecuteReader()
            If reader.Read() Then
                CurrentUserID = CInt(reader("UserID"))
                CurrentUsername = reader("UserName").ToString()
                CurrentRole = reader("Role").ToString()
                reader.Close()

                Dim mainForm As New Form2()
                mainForm.Show()
                Me.Hide()
            Else
                reader.Close()
                MessageBox.Show("Incorrect username or password.", "Login failed",
                                MessageBoxButtons.OK, MessageBoxIcon.Error)
                TextBoxPassword.Clear()
                TextBoxPassword.Focus()
            End If
        Catch ex As Exception
            MessageBox.Show("Cannot connect to the database. Is MySQL running in XAMPP?" &
                            vbCrLf & ex.Message)
        Finally
            If reader IsNot Nothing AndAlso Not reader.IsClosed Then reader.Close()
            If connection.State = ConnectionState.Open Then connection.Close()
        End Try
    End Sub


End Class