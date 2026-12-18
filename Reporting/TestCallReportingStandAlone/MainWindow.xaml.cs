using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;


using System.IO;

namespace TestCallReportingStandAlone
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }

        //YFC 20150107 --Load Reporting Application
        private void reportShow()
        {
            string dataSource;
            string initialCatalog;
            string userId;
            string password;
            string userLogin;
            string holeId;
            string wellId;
            string path;
            string category;
            string geominType;
            string pathFile;

            //ConnectionStringProvider csp = CurrentSession.ApplicationContext.ConnectionStringProvider as ConnectionStringProvider;
            //string connectionString = csp.ProviderConnectionString;
            //string[] connectionStrings = connectionString.Split(';');
            //string[] dataSources = connectionStrings[0].Split('=');
            //string[] initialCatalogs = connectionStrings[1].Split('='); ;
            //string[] userIds = connectionStrings[2].Split('='); ;
            //string[] passwords = connectionStrings[3].Split('='); ;


            dataSource = "\"DataSource=ACER-PC\\SQL_2008\"";
            initialCatalog = "\"Database=CONNDB\"";
            userId = "\"UserID=sa\"";
            password = "\"Password=P@ssw0rd\"";
            userLogin = "\"UserLogin=Operations\"";
            holeId = "\"HoleID=5ea2d853-0074-4736-8f3a-635f82f23377\"";
            wellId = "\"WellID=01b14611-6e39-40cf-8d48-8fc70085ca73\"";
            category = "\"CategoryTemplate=Geomin\"";
            geominType = "\"GeominType=Generate\"";
            pathFile = "\"PathFile=\"";

            
            //"ACER-PC\SQL_2008 FTIRDB_Sample sa P@ssw0rd Administrator a58c7ea7-bf1b-4e2d-a666-9703ad841a60 e31d8f12-0a64-4e75-9ea1-8a7a801baf3e Geomin"

            path = AppDomain.CurrentDomain.BaseDirectory; // System.IO.Directory.GetCurrentDirectory();
            DirectoryInfo di = Directory.GetParent(path).Parent;
            //path = Path.Combine(di.FullName, "RWebReporting");
            path = System.IO.Path.Combine("C:\\Program Files (x86)\\RWEB5", "RWebReporting");




            System.Diagnostics.Process proc = new System.Diagnostics.Process();
            proc.EnableRaisingEvents = false;
            proc.StartInfo.FileName = System.IO.Path.Combine(path, "RWebReporting.exe");
            proc.StartInfo.Arguments = dataSource + " " + initialCatalog + " " + userId + " " + password + " " + userLogin + " " + holeId + " " + wellId + " " + category + " " + geominType + " " + pathFile ;
            proc.StartInfo.WindowStyle = System.Diagnostics.ProcessWindowStyle.Maximized;
            proc.Start();

            ////create viewmodel for add/edit 
            //GenerateReportViewModel showReportViewModel = createShowReportViewModel(this.ftir);

            ////show add/edit dialog. 
            //bool result = showReportDialog(showReportViewModel);

            //if (result)
            //{
            //    //actual Edit action is in AddEditViewModel!
            //    //fill();
            //    //setSelectedData(addEditViewModel.Model);
            //}

            //this.ftir.Dispose();
        }

        private void btnTest_Click(object sender, RoutedEventArgs e)
        {
            reportShow();
        }

        private void btnTest2_Click(object sender, RoutedEventArgs e)
        {
            string dataSource;
            string initialCatalog;
            string userId;
            string password;
            string userLogin;
            string holeId;
            string wellId;
            string coreId;
            string report;
            string category;

            dataSource = "\"DataSource=AZLAN-PC\\SQL2019\"";
            initialCatalog = "\"Database=RWEBMARK\"";
            userId = "\"UserID=sa\"";
            password = "\"Password=P@ssw0rd\"";
            userLogin = "\"UserLogin=Operations\"";

            holeId = "\"HoleID=A58C7EA7-BF1B-4E2D-A666-9703AD841A60\"";
            wellId = "\"WellID=E31D8F12-0A64-4E75-9EA1-8A7A801BAF3E\"";
            coreId = "\"CoreID=39F6C99E-413F-4219-9F26-6B8217E13C1E\"";
            report = "\"DefaultReport=Default Core Description Report.rwx\"";
            category = "\"CategoryTemplate=RWEB6\"";


            
        }
    }
}
