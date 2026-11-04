using System;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Windows;

namespace CityMaintenances.MobileEmulator
{
    public partial class MobileEmulatorWindow : Window
    {
        private int currentUserId;

        private Page_New_Request newRequestPage;
        private Page_My_Requests myRequestsPage;

        public MobileEmulatorWindow(int userId)
        {
            InitializeComponent();
            currentUserId = userId;

            newRequestPage = new Page_New_Request(currentUserId);
            myRequestsPage = new Page_My_Requests(currentUserId);

            ShowNewRequestPage();
        }

        private void ShowNewRequestPage()
        {
            mainframe.Content = newRequestPage;
            TxtPageTitle.Text = "Подача заявки";
        }

        private void ShowMyRequestsPage()
        {
            mainframe.Content = myRequestsPage;
            TxtPageTitle.Text = "Мои заявки";
            myRequestsPage.Refresh();
        }

        private void BtnNavNew_Click(object sender, RoutedEventArgs e)
        {
            ShowNewRequestPage();
        }
        private void BtnNavMy_Click(object sender, RoutedEventArgs e)
        {
            ShowMyRequestsPage(); 
        }

    }
}