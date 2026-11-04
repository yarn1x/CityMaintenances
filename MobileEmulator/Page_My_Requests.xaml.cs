using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SqlClient;
using System.Data;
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
using CityMaintenances.Config;

namespace CityMaintenances.MobileEmulator
{
    public partial class Page_My_Requests : Page
    {
        private string connString = SQLConnection.ConnectionString;
        private int currentUserId;

        public Page_My_Requests(int userId)
        {
            InitializeComponent();
            currentUserId = userId;
            LoadMyRequests();
        }

        public void Refresh() 
        { 
            LoadMyRequests(); 
        }

        private void BtnRefresh_Click(object sender, RoutedEventArgs e) 
        { 
            LoadMyRequests(); 
        }

        private void LoadMyRequests()
        {
            using (SqlConnection conn = new SqlConnection(connString))
            {
                string query = @"SELECT r.RequestID, r.Title, r.CreatedDate, s.StatusName
                                 FROM Requests r
                                 JOIN Statuses s ON r.StatusID = s.StatusID
                                 WHERE r.UserID = @UserID
                                 ORDER BY r.CreatedDate DESC";

                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@UserID", currentUserId);

                SqlDataAdapter da = new SqlDataAdapter(cmd);
                DataTable dt = new DataTable();
                da.Fill(dt);
                DgMyRequests.ItemsSource = dt.DefaultView;
            }
        }
    }
}
