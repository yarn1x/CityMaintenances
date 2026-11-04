using CityMaintenances.Config;
using System;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Windows;

namespace CityMaintenances.DesktopApp
{
    public partial class RequestDetailWindow : Window
    {
        private string connString = SQLConnection.ConnectionString;
        private int requestId;
        private int userRoleId;
        private MainWindow parentWindow;

        public RequestDetailWindow(int reqId, int roleId, MainWindow parent)
        {
            InitializeComponent();
            requestId = reqId;
            userRoleId = roleId;
            parentWindow = parent;

            LoadStatuses();
            LoadRequestDetails();

            if (userRoleId != 2)
            {
                CmbStatus.IsEnabled = false;
                BtnSaveStatus.Visibility = Visibility.Collapsed;
            }
        }

        private void LoadStatuses()
        {
            using (SqlConnection conn = new SqlConnection(connString))
            {
                SqlDataAdapter da = new SqlDataAdapter("SELECT StatusID, StatusName FROM Statuses", conn);
                DataTable dt = new DataTable();
                da.Fill(dt);
                CmbStatus.ItemsSource = dt.DefaultView;
                CmbStatus.DisplayMemberPath = "StatusName";
                CmbStatus.SelectedValuePath = "StatusID";
            }
        }

        private void LoadRequestDetails()
        {
            using (SqlConnection conn = new SqlConnection(connString))
            {
                conn.Open();
                string query = @"SELECT r.Title, r.Description, r.Address, r.CreatedDate, r.StatusID,
                                        CONCAT(u.LastName, ' ', u.FirstName, ' ', NULLIF(u.MiddleName, '')) AS FullName
                                 FROM Requests r
                                 JOIN Users u ON r.UserID = u.UserID
                                 WHERE r.RequestID = @ID";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@ID", requestId);

                SqlDataReader reader = cmd.ExecuteReader();
                if (reader.Read())
                {
                    TxtTitle.Text = reader["Title"].ToString();
                    TxtUser.Text = "Заявитель: " + reader["FullName"].ToString();
                    TxtAddress.Text = "Адрес: " + reader["Address"].ToString();
                    TxtDate.Text = "Дата подачи: " + Convert.ToDateTime(reader["CreatedDate"]).ToString("dd.MM.yyyy HH:mm");
                    TxtDescription.Text = reader["Description"].ToString();
                    CmbStatus.SelectedValue = reader["StatusID"];
                }
            }
        }

        private void BtnSaveStatus_Click(object sender, RoutedEventArgs e)
        {
            using (SqlConnection conn = new SqlConnection(connString))
            {
                conn.Open();
                string query = "UPDATE Requests SET StatusID = @StatusID WHERE RequestID = @ID";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@StatusID", CmbStatus.SelectedValue);
                cmd.Parameters.AddWithValue("@ID", requestId);

                cmd.ExecuteNonQuery();
                MessageBox.Show("Статус заявки успешно обновлен!", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);

                parentWindow?.LoadRequests();
                this.Close();
            }
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }
    }
}