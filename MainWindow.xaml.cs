using System.Data;
using System.IO;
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
using ClosedXML.Excel;
using Microsoft.Win32;

namespace VisualizarExcel
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        OpenFileDialog buscarArchivo = new OpenFileDialog();
        public MainWindow()
        {
            InitializeComponent();
            

        }

        private void botonBuscarExcel_Click(object sender, RoutedEventArgs e)
        {
            seleccionarExcel();
        }

        public void seleccionarExcel() {
            var fileContent = string.Empty;
            buscarArchivo.InitialDirectory = "c:\\";
            buscarArchivo.Filter = "Archivos Excel (*.xlsx;*.xls)|*.xlsx;*.xls";
            buscarArchivo.FilterIndex = 2;
            buscarArchivo.Multiselect = false;
            buscarArchivo.RestoreDirectory = true;
            if(buscarArchivo.ShowDialog() == true)
            {
                string rutaArchivo = buscarArchivo.FileName;
                using (var workbook = new XLWorkbook(rutaArchivo))
                {
                    var worksheet = workbook.Worksheet(1);
                    var dataTable = new DataTable();
                    bool primeraFila = true;
                    foreach(var row in worksheet.RowsUsed())
                    {
                        if(primeraFila)
                        {
                            foreach(var cell in row.Cells())
                            {
                                dataTable.Columns.Add(cell.Value.ToString());
                            }
                            primeraFila = false;
                        }
                        else
                        {
                            dataTable.Rows.Add(row.Cells().Select(c => c.Value.ToString()).ToArray());
                        }
                    }
                    datosGrid.ItemsSource = dataTable.DefaultView;
                }
            }
        }
    }
}