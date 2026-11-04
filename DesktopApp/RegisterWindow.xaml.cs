using CityMaintenances.Config;
using System;
using System.Configuration;
using System.Data.SqlClient;
using System.Windows;
using System.Windows.Controls;

namespace CityMaintenances.DesktopApp
{
    public partial class RegisterWindow : Window
    {
        private string connString = SQLConnection.ConnectionString;

        public RegisterWindow()
        {
            InitializeComponent();
        }

        private void BtnRegister_Click(object sender, RoutedEventArgs e)
        {
            string lastName = TxtLastName.Text.Trim();
            string firstName = TxtFirstName.Text.Trim();
            string middleName = TxtMiddleName.Text.Trim();
            string phone = TxtPhone.Text.Trim();
            string password = TxtPassword.Password.Trim();
            string confirm = TxtPasswordConfirm.Password.Trim();

            // Валидация
            if (string.IsNullOrEmpty(lastName) || string.IsNullOrEmpty(firstName)
                || string.IsNullOrEmpty(phone) || string.IsNullOrEmpty(password)
                || string.IsNullOrEmpty(confirm))
            {
                TxtError.Text = "Заполните обязательные поля (фамилия, имя, телефон, пароль)!";
                return;
            }

            if (password.Length < 6)
            {
                TxtError.Text = "Пароль должен содержать минимум 6 символов!";
                return;
            }

            if (password != confirm)
            {
                TxtError.Text = "Пароли не совпадают!";
                return;
            }

            int roleId = 1;
            if (CmbRole.SelectedItem is ComboBoxItem item && item.Tag != null)
                roleId = Convert.ToInt32(item.Tag);

            using (SqlConnection conn = new SqlConnection(connString))
            {
                try
                {
                    conn.Open();

                    string checkQuery = "SELECT COUNT(*) FROM Users WHERE Phone = @Phone";
                    SqlCommand checkCmd = new SqlCommand(checkQuery, conn);
                    checkCmd.Parameters.AddWithValue("@Phone", phone);
                    int exists = Convert.ToInt32(checkCmd.ExecuteScalar());

                    if (exists > 0)
                    {
                        TxtError.Text = "Пользователь с таким телефоном уже существует!";
                        return;
                    }

                    string insertQuery = @"INSERT INTO Users (LastName, FirstName, MiddleName, Phone, Password, RoleID) 
                                   VALUES (@LastName, @FirstName, @MiddleName, @Phone, @Password, @RoleID)";
                    SqlCommand insertCmd = new SqlCommand(insertQuery, conn);
                    insertCmd.Parameters.AddWithValue("@LastName", lastName);
                    insertCmd.Parameters.AddWithValue("@FirstName", firstName);
                    insertCmd.Parameters.AddWithValue("@MiddleName",
                        string.IsNullOrEmpty(middleName) ? (object)DBNull.Value : middleName);
                    insertCmd.Parameters.AddWithValue("@Phone", phone);
                    insertCmd.Parameters.AddWithValue("@Password", password);
                    insertCmd.Parameters.AddWithValue("@RoleID", roleId);

                    insertCmd.ExecuteNonQuery();

                    MessageBox.Show("Регистрация успешна! Теперь вы можете войти в систему.",
                                    "Успех", MessageBoxButton.OK, MessageBoxImage.Information);

                    this.DialogResult = true;
                    this.Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ошибка регистрации: " + ex.Message, "Ошибка",
                                    MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }
        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }
    }
}