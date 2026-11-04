using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CityMaintenances.Config
{
    internal static class SQLConnection
    {
        public static readonly string ConnectionString =
            "Server=192.168.1.254,33678;" +
            "Database=CityServicesDB;" +
            "User Id=sa;" +
            "Password=clientDB;" +
            "TrustServerCertificate=True;" +
            "Encrypt=False;";
    }
}
