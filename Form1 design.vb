Imports MySql.Data.MySqlClient

Public Class Form1
    Private Const connectionString As String = "Server=localhost;Database=db_milkteashop;Uid=root;Pwd=;"
    Public Shared CurrentUserID As Integer
    Public Shared CurrentUsername As String
    Public Shared CurrentRole As String

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        TextBoxPassword.UseSystemPasswordChar = True
    End Sub

    Private Sub ButtonLogin_Click(sender As Object, e As EventArgs) Handles ButtonLogin.Click
        If TextBoxUserName.Text.Trim() = "" OrElse TextBoxPassword.Text = "" Then
            MessageBox.Show("Enter your username and password.")
            Return
        End If

        Try
            Using connection As New MySqlConnection(connectionString)
                connection.Open()

                Dim query As String = "SELECT UserID, UserName, Role FROM tbl_users WHERE UserName = @user AND Password = @pass"
                Using command As New MySqlCommand(query, connection)
                    command.Parameters.AddWithValue("@user", TextBoxUserName.Text.Trim())
                    command.Parameters.AddWithValue("@pass", TextBoxPassword.Text)

                    Using reader As MySqlDataReader = command.ExecuteReader()
                        If Not reader.Read() Then
                            MessageBox.Show("Incorrect username or password.", "Login failed",
                                            MessageBoxButtons.OK, MessageBoxIcon.Error)
                            TextBoxPassword.Clear()
                            TextBoxPassword.Focus()
                            Return
                        End If

                        CurrentUserID = CInt(reader("UserID"))
                        CurrentUsername = reader("UserName").ToString()
                        CurrentRole = reader("Role").ToString()
                    End Using
                End Using
            End Using

            Dim mainForm As New Form2()
            mainForm.Show()
            Me.Hide()
        Catch ex As Exception
            MessageBox.Show("Login error. Is MySQL running in XAMPP?" & vbCrLf & ex.Message)
        End Try
    End Sub
End Class