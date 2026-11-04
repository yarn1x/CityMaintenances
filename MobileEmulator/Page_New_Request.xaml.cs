using CityMaintenances.Config;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SqlClient;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;

namespace CityMaintenances.MobileEmulator
{
    /// <summary>
    /// Логика взаимодействия для Page_New_Request.xaml
    /// </summary>
    public partial class Page_New_Request : Page
    {

        private string connString = SQLConnection.ConnectionString;
        private int currentUserId;

        public Page_New_Request(int userId)
        {
            InitializeComponent();
            currentUserId = userId;
        }

        private void BtnSend_Click(object sender, RoutedEventArgs e)
        {
            string title = TxtTitle.Text.Trim();
            string address = TxtAddress.Text.Trim();
            string description = TxtDescription.Text.Trim();

            if (string.IsNullOrEmpty(title) || string.IsNullOrEmpty(address) || string.IsNullOrEmpty(description))
            {
                MessageBox.Show("Пожалуйста, заполните все поля!", "Предупреждение",
                                MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            using (SqlConnection conn = new SqlConnection(connString))
            {
                try
                {
                    conn.Open();
                    string query = @"INSERT INTO Requests (Title, Description, Address, UserID, StatusID) 
                                     VALUES (@Title, @Description, @Address, @UserID, 1)";

                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@Title", title);
                    cmd.Parameters.AddWithValue("@Description", description);
                    cmd.Parameters.AddWithValue("@Address", address);
                    cmd.Parameters.AddWithValue("@UserID", currentUserId);

                    cmd.ExecuteNonQuery();

                    MessageBox.Show("Заявка успешно отправлена!", "Успех",
                                    MessageBoxButton.OK, MessageBoxImage.Information);

                    TxtTitle.Clear();
                    TxtAddress.Clear();
                    TxtDescription.Clear();

                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ошибка отправки: " + ex.Message, "Ошибка",
                                    MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }
    }
}
