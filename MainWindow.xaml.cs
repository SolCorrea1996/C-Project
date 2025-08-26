using System;

using System.Collections.Generic;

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

using Microsoft.Win32;

using Excel = Microsoft.Office.Interop.Excel;

using System.IO;



namespace HMW11

{

    /// <summary>

    /// Interaction logic for MainWindow.xaml

    /// </summary>

    public partial class MainWindow : Window

    {

        private Dictionary<string, int> untCntItm = new Dictionary<string, int>();

        private Dictionary<string, double> rvnItm = new Dictionary<string, double>();

        private Dictionary<string, int> untCntSlRp = new Dictionary<string, int>();

        private Dictionary<string, double> rvnSlRp = new Dictionary<string, double>();

        private Dictionary<string, int> untCntRgn = new Dictionary<string, int>();

        private Dictionary<string, double> rvnRgn = new Dictionary<string, double>();



        private string selectedFilePath = "";

        private bool ExcelFileLoaded = false;



        public MainWindow()

        {

            InitializeComponent();

            lblBig.Content = "select data file to begin";

        }



        private void Menu_Exit(object sender, RoutedEventArgs e)

        {

            MessageBoxResult answer = MessageBox.Show("Really Exit?", "", MessageBoxButton.YesNo, MessageBoxImage.Question);

            if (answer == MessageBoxResult.Yes)

                Application.Current.Shutdown();

        }



        private void Menu_Open(object sender, RoutedEventArgs e)

        {

            OpenFileDialog openFileDialog = new OpenFileDialog

            {

                Filter = "Excel Files (*.xlsx)|*.xlsx|All Files (*.*)|*.*",

                Title = "Select Excel File"

            };



            if (openFileDialog.ShowDialog() == true)

            {

                selectedFilePath = openFileDialog.FileName;

                try

                {

                    LoadExcelData(selectedFilePath);

                    lblBig.Content = "Select Data to Continue";

                    ExcelFileLoaded = true;

                }

                catch (Exception ex)

                {

                    lblBig.Content = "Error loading file: " + ex.Message;

                }

            }

        }



        private void LoadExcelData(string filePath)

        {

            untCntItm.Clear();

            rvnItm.Clear();

            untCntSlRp.Clear();

            rvnSlRp.Clear();

            untCntRgn.Clear();

            rvnRgn.Clear();



            Excel.Application excelApp = null;

            Excel.Workbook workbook = null;



            try

            {

                excelApp = new Excel.Application();

                workbook = excelApp.Workbooks.Open(filePath);

                Excel._Worksheet worksheet = workbook.Sheets[1];

                Excel.Range range = worksheet.UsedRange;



                for (int row = 2; row <= range.Rows.Count; row++)

                {

                    string salesRep = Convert.ToString((range.Cells[row, 2] as Excel.Range).Value2);

                    string region = Convert.ToString((range.Cells[row, 3] as Excel.Range).Value2);

                    string item = Convert.ToString((range.Cells[row, 4] as Excel.Range).Value2);

                    string unitsStr = Convert.ToString((range.Cells[row, 5] as Excel.Range).Value2);

                    string priceStr = Convert.ToString((range.Cells[row, 6] as Excel.Range).Value2);



                    if (int.TryParse(unitsStr, out int units) && double.TryParse(priceStr, out double price))

                    {

                        double revenue = units * price;



                        if (!string.IsNullOrWhiteSpace(item))

                        {

                            if (untCntItm.ContainsKey(item)) untCntItm[item] += units;

                            else untCntItm[item] = units;



                            if (rvnItm.ContainsKey(item)) rvnItm[item] += revenue;

                            else rvnItm[item] = revenue;

                        }



                        if (!string.IsNullOrWhiteSpace(salesRep))

                        {

                            if (untCntSlRp.ContainsKey(salesRep)) untCntSlRp[salesRep] += units;

                            else untCntSlRp[salesRep] = units;



                            if (rvnSlRp.ContainsKey(salesRep)) rvnSlRp[salesRep] += revenue;

                            else rvnSlRp[salesRep] = revenue;

                        }



                        if (!string.IsNullOrWhiteSpace(region))

                        {

                            if (untCntRgn.ContainsKey(region)) untCntRgn[region] += units;

                            else untCntRgn[region] = units;



                            if (rvnRgn.ContainsKey(region)) rvnRgn[region] += revenue;

                            else rvnRgn[region] = revenue;

                        }

                    }

                }

            }

            finally

            {

                workbook?.Close(false);

                excelApp?.Quit();

            }

        }



        private void Menu_RunReport(object sender, RoutedEventArgs e)

        {

            if (!ExcelFileLoaded)

            {

                lblBig.Content = "No Data to Process";

                return;

            }



            try

            {

                Dictionary<string, int> intDict = null;

                Dictionary<string, double> doubleDict = null;



                if (radItem.IsChecked == true && radUnitsSold.IsChecked == true)

                    intDict = untCntItm;

                else if (radItem.IsChecked == true && radRevenue.IsChecked == true)

                    doubleDict = rvnItm;

                else if (radSalesRep.IsChecked == true && radUnitsSold.IsChecked == true)

                    intDict = untCntSlRp;

                else if (radSalesRep.IsChecked == true && radRevenue.IsChecked == true)

                    doubleDict = rvnSlRp;

                else if (radRegion.IsChecked == true && radUnitsSold.IsChecked == true)

                    intDict = untCntRgn;

                else if (radRegion.IsChecked == true && radRevenue.IsChecked == true)

                    doubleDict = rvnRgn;



                if (intDict != null)

                {

                    if (radHighestValue.IsChecked == true)

                    {

                        var max = intDict.OrderByDescending(x => x.Value).First();

                        if (radItem.IsChecked == true && radUnitsSold.IsChecked == true)

                            lblBig.Content = $"Most popular item overall = {max.Key} ({max.Value} units)";

                        else if (radSalesRep.IsChecked == true)

                            lblBig.Content = $"Sales Rep with Most Units = {max.Key} ({max.Value} units)";

                        else if (radRegion.IsChecked == true)

                            lblBig.Content = $"Region with Most Units = {max.Key} ({max.Value} units)";

                        else

                            lblBig.Content = $"Highest = {max.Key} ({max.Value} units)";

                    }

                    else if (radLowestValue.IsChecked == true)

                    {

                        var min = intDict.OrderBy(x => x.Value).First();

                        if (radItem.IsChecked == true && radUnitsSold.IsChecked == true)

                            lblBig.Content = $"Least popular item overall = {min.Key} ({min.Value} units)";

                        else if (radSalesRep.IsChecked == true)

                            lblBig.Content = $"Sales Rep with Least Units = {min.Key} ({min.Value} units)";

                        else if (radRegion.IsChecked == true)

                            lblBig.Content = $"Region with Least Units = {min.Key} ({min.Value} units)";

                        else

                            lblBig.Content = $"Lowest = {min.Key} ({min.Value} units)";

                    }

                    else

                    {

                        int longest = intDict.Keys.Max(k => k.Length);

                        lblBig.Content = string.Join("\n", intDict.Select(x => $"{x.Key.PadRight(longest)} : {x.Value,8} units"));

                    }

                }

                else if (doubleDict != null)

                {

                    if (radHighestValue.IsChecked == true)

                    {

                        var max = doubleDict.OrderByDescending(x => x.Value).First();

                        if (radItem.IsChecked == true)

                            lblBig.Content = $"Item with Most Revenue = {max.Key} (${max.Value:F2})";

                        else if (radSalesRep.IsChecked == true)

                            lblBig.Content = $"Sales Rep with Most Revenue = {max.Key} (${max.Value:F2})";

                        else if (radRegion.IsChecked == true)

                            lblBig.Content = $"Region with Most Revenue = {max.Key} (${max.Value:F2})";

                        else

                            lblBig.Content = $"Highest = {max.Key} (${max.Value:F2})";

                    }

                    else if (radLowestValue.IsChecked == true)

                    {

                        var min = doubleDict.OrderBy(x => x.Value).First();

                        if (radItem.IsChecked == true)

                            lblBig.Content = $"Item with Least Revenue = {min.Key} (${min.Value:F2})";

                        else if (radSalesRep.IsChecked == true)

                            lblBig.Content = $"Sales Rep with Least Revenue = {min.Key} (${min.Value:F2})";

                        else if (radRegion.IsChecked == true)

                            lblBig.Content = $"Region with Least Revenue = {min.Key} (${min.Value:F2})";

                        else

                            lblBig.Content = $"Lowest = {min.Key} (${min.Value:F2})";

                    }

                    else

                    {

                        int longest = doubleDict.Keys.Max(k => k.Length);

                        lblBig.Content = string.Join("\n", doubleDict.Select(x => $"{x.Key.PadRight(longest)} : {x.Value,10:F2}"));

                    }

                }

                else

                {

                    lblBig.Content = "No matching report found.";

                }

            }

            catch (Exception ex)

            {

                lblBig.Content = "Error generating report: " + ex.Message;

            }

        }

    }

}

