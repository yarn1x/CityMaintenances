using CityMaintenances.Config;
using CityMaintenances.MobileEmulator;
using System;
using System.Configuration;
using System.Data.SqlClient;
using System.Windows;

namespace CityMaintenances.DesktopApp
{
    public partial class LoginWindow : Window
    {
        private string connString = SQLConnection.ConnectionString;
        public LoginWindow()
        {
            InitializeComponent();
        }

        private void BtnLogin_Click(object sender, RoutedEventArgs e)
        {
            string phone = TxtPhone.Text.Trim();
            string password = TxtPassword.Password.Trim();

            if (string.IsNullOrEmpty(phone) || string.IsNullOrEmpty(password))
            {
                TxtError.Text = "Заполните все поля!";
                return;
            }

            using (SqlConnection conn = new SqlConnection(connString))
            {
                try
                {
                    conn.Open();
                    string query = @"SELECT UserID,
                                            CONCAT(LastName, ' ', FirstName, ' ', NULLIF(MiddleName, '')) AS FullName,
                                            RoleID
                                     FROM Users 
                                     WHERE Phone = @Phone AND Password = @Password";

                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@Phone", phone);
                    cmd.Parameters.AddWithValue("@Password", password);

                    SqlDataReader reader = cmd.ExecuteReader();
                    if (reader.Read())
                    {
                        int userId = Convert.ToInt32(reader["UserID"]);
                        string fullName = reader["FullName"].ToString();
                        int roleId = Convert.ToInt32(reader["RoleID"]);
                        reader.Close();

                        if (roleId == 2)
                        {
                            MainWindow mainWin = new MainWindow(userId, fullName, roleId);
                            mainWin.Show();
                        }
                        else
                        {
                            MobileEmulatorWindow mobileWin = new MobileEmulatorWindow(userId);
                            mobileWin.Show();
                        }

                        this.Close();
                    }
                    else
                    {
                        TxtError.Text = "Неверный телефон или пароль!";
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ошибка подключения: " + ex.Message, "Ошибка",
                                    MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void BtnRegister_Click(object sender, RoutedEventArgs e)
        {
            RegisterWindow regWin = new RegisterWindow();
            regWin.ShowDialog();
        }
    }
}