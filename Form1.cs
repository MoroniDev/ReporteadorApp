using System;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using iTextSharp.text;
using iTextSharp.text.pdf;
using Font = iTextSharp.text.Font;
using BaseColor = iTextSharp.text.BaseColor;

namespace ReporteadorApp
{
    public partial class Form1 : Form
    {
        private string connectionString;
        private DataTable datosProductos;

        public Form1()
        {
            InitializeComponent();
            ObtenerConnectionString();
            ConfigurarDataGridView();
        }

        private void ObtenerConnectionString()
        {
            try
            {
                connectionString = ConfigurationManager.ConnectionStrings["ClipDB_Connection"].ConnectionString;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error al obtener la cadena de conexión: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                connectionString = string.Empty;
            }
        }

        private void ConfigurarDataGridView()
        {
            // Crear DataGridView si no existe en el diseñador
            if (dgvProductos == null)
            {
                dgvProductos = new DataGridView();
                dgvProductos.Location = new System.Drawing.Point(50, 300);
                dgvProductos.Size = new System.Drawing.Size(700, 150);
                dgvProductos.Name = "dgvProductos";
                dgvProductos.Visible = false; // Oculto inicialmente
                this.Controls.Add(dgvProductos);
            }

            dgvProductos.AutoGenerateColumns = false;
            dgvProductos.AllowUserToAddRows = false;
            dgvProductos.AllowUserToDeleteRows = false;
            dgvProductos.ReadOnly = true;
            dgvProductos.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvProductos.MultiSelect = false;

            dgvProductos.Columns.Clear();

            DataGridViewTextBoxColumn colCodigo = new DataGridViewTextBoxColumn
            {
                Name = "colCodigo",
                HeaderText = "Código Producto",
                DataPropertyName = "CCODIGOPRODUCTO",
                Width = 120
            };

            DataGridViewTextBoxColumn colNombre = new DataGridViewTextBoxColumn
            {
                Name = "colNombre",
                HeaderText = "Nombre Producto",
                DataPropertyName = "CNOMBREPRODUCTO",
                Width = 200,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            };

            DataGridViewTextBoxColumn colZona = new DataGridViewTextBoxColumn
            {
                Name = "colZona",
                HeaderText = "Zona",
                DataPropertyName = "CZONA",
                Width = 80
            };

            DataGridViewTextBoxColumn colAnaquel = new DataGridViewTextBoxColumn
            {
                Name = "colAnaquel",
                HeaderText = "Anaquel",
                DataPropertyName = "CANAQUEL",
                Width = 80
            };

            dgvProductos.Columns.AddRange(colCodigo, colNombre, colZona, colAnaquel);
        }

        // Reporte 1 - Productos con ubicación
        private void button1_Click(object sender, EventArgs e)
        {
            CargarDatosReporte1();
        }

        private void CargarDatosReporte1()
        {
            if (string.IsNullOrEmpty(connectionString))
            {
                MessageBox.Show("No se pudo obtener la cadena de conexión.", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            string query = @"
                SELECT
                    p.CCODIGOPRODUCTO,
                    p.CNOMBREPRODUCTO,
                    m.CZONA,
                    m.CANAQUEL
                FROM admProductos p
                INNER JOIN admMaximosMinimos m
                    ON p.CIDPRODUCTO = m.CIDPRODUCTO
                ORDER BY p.CNOMBREPRODUCTO;";

            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        connection.Open();

                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            datosProductos = new DataTable();
                            adapter.Fill(datosProductos);

                            // Mostrar el DataGridView con los resultados
                            dgvProductos.Visible = true;
                            dgvProductos.DataSource = datosProductos;
                            dgvProductos.BringToFront();

                            // Preguntar si desea generar PDF
                            if (datosProductos.Rows.Count > 0)
                            {
                                DialogResult result = MessageBox.Show(
                                    $"Se encontraron {datosProductos.Rows.Count} registros.\n¿Desea generar el reporte en PDF?",
                                    "Reporte 1 - Productos con Ubicación",
                                    MessageBoxButtons.YesNo,
                                    MessageBoxIcon.Question);

                                if (result == DialogResult.Yes)
                                {
                                    GenerarPDF("Reporte de Productos - Ubicación en Almacén");
                                }
                            }
                            else
                            {
                                MessageBox.Show("No se encontraron registros para este reporte.",
                                    "Reporte 1", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                        }
                    }
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error de base de datos: {ex.Message}\n\nVerifica tu conexión a Internet y la configuración del servidor.",
                    "Error de Conexión", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Método para generar PDF (adaptado de tu código original)
        private void GenerarPDF(string tituloReporte)
        {
            if (datosProductos == null || datosProductos.Rows.Count == 0)
            {
                MessageBox.Show("No hay datos para generar el PDF.",
                    "Advertencia", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SaveFileDialog saveFileDialog = new SaveFileDialog
            {
                Filter = "Archivos PDF (*.pdf)|*.pdf",
                Title = "Guardar PDF",
                FileName = $"{tituloReporte.Replace(" ", "_")}_{DateTime.Now:yyyyMMdd_HHmmss}.pdf",
                DefaultExt = "pdf"
            };

            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    // Crear documento PDF
                    Document document = new Document(PageSize.A4.Rotate(), 20f, 20f, 30f, 30f);

                    // Crear escritor PDF
                    PdfWriter writer = PdfWriter.GetInstance(document, new FileStream(saveFileDialog.FileName, FileMode.Create));

                    // Abrir documento
                    document.Open();

                    // Crear fuentes
                    Font titleFont = FontFactory.GetFont("Arial", 18, iTextSharp.text.Font.BOLD, BaseColor.BLUE);
                    Font headerFont = FontFactory.GetFont("Arial", 10, iTextSharp.text.Font.BOLD, BaseColor.WHITE);
                    Font dataFont = FontFactory.GetFont("Arial", 9, iTextSharp.text.Font.NORMAL, BaseColor.BLACK);
                    Font footerFont = FontFactory.GetFont("Arial", 8, iTextSharp.text.Font.ITALIC, BaseColor.GRAY);

                    // Agregar título
                    Paragraph title = new Paragraph(tituloReporte, titleFont);
                    title.Alignment = Element.ALIGN_CENTER;
                    title.SpacingAfter = 20f;
                    document.Add(title);

                    // Agregar fecha de generación
                    Paragraph fecha = new Paragraph($"Generado: {DateTime.Now:dd/MM/yyyy HH:mm:ss}", footerFont);
                    fecha.Alignment = Element.ALIGN_RIGHT;
                    fecha.SpacingAfter = 10f;
                    document.Add(fecha);

                    // Crear tabla
                    PdfPTable table = new PdfPTable(4);
                    table.WidthPercentage = 100;

                    // Configurar anchos de columnas
                    float[] columnWidths = { 1.5f, 3f, 1f, 1f };
                    table.SetWidths(columnWidths);

                    // Agregar encabezados
                    AddTableHeader(table, "Código Producto", headerFont);
                    AddTableHeader(table, "Nombre Producto", headerFont);
                    AddTableHeader(table, "Zona", headerFont);
                    AddTableHeader(table, "Anaquel", headerFont);

                    // Agregar filas de datos
                    int rowCount = 0;
                    foreach (DataRow row in datosProductos.Rows)
                    {
                        AddTableCell(table, row["CCODIGOPRODUCTO"]?.ToString() ?? "", dataFont);
                        AddTableCell(table, row["CNOMBREPRODUCTO"]?.ToString() ?? "", dataFont);
                        AddTableCell(table, row["CZONA"]?.ToString() ?? "", dataFont);
                        AddTableCell(table, row["CANAQUEL"]?.ToString() ?? "", dataFont);

                        rowCount++;

                        // Alternar color de fondo para mejor legibilidad
                        if (rowCount % 2 == 0)
                        {
                            foreach (PdfPCell cell in table.Rows[table.Rows.Count - 1].GetCells())
                            {
                                cell.BackgroundColor = new BaseColor(240, 240, 240);
                            }
                        }
                    }

                    // Agregar tabla al documento
                    document.Add(table);

                    // Agregar pie de página con total de registros
                    Paragraph footer = new Paragraph($"Total de registros: {rowCount}", footerFont);
                    footer.Alignment = Element.ALIGN_RIGHT;
                    footer.SpacingBefore = 15f;
                    document.Add(footer);

                    // Agregar información de la empresa
                    Paragraph infoEmpresa = new Paragraph("ComercialSP - Sistema de Inventarios", footerFont);
                    infoEmpresa.Alignment = Element.ALIGN_LEFT;
                    infoEmpresa.SpacingBefore = 10f;
                    document.Add(infoEmpresa);

                    // Cerrar documento
                    document.Close();

                    MessageBox.Show($"PDF generado exitosamente:\n{saveFileDialog.FileName}",
                        "PDF Generado", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    // Opcional: Abrir el PDF automáticamente
                    if (MessageBox.Show("¿Desea abrir el archivo PDF?", "Abrir PDF",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                    {
                        System.Diagnostics.Process.Start(saveFileDialog.FileName);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Error al generar PDF: {ex.Message}",
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void AddTableHeader(PdfPTable table, string text, Font font)
        {
            PdfPCell cell = new PdfPCell(new Phrase(text, font));
            cell.BackgroundColor = new BaseColor(0, 102, 204);
            cell.HorizontalAlignment = Element.ALIGN_CENTER;
            cell.Padding = 5f;
            table.AddCell(cell);
        }

        private void AddTableCell(PdfPTable table, string text, Font font)
        {
            PdfPCell cell = new PdfPCell(new Phrase(text, font));
            cell.Padding = 4f;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            table.AddCell(cell);
        }

        // Reportes 2-8 (puedes personalizar cada uno con diferentes consultas)
        private void button2_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Reporte 2 - En desarrollo", "Reporteador",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void button3_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Reporte 3 - En desarrollo", "Reporteador",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void button4_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Reporte 4 - En desarrollo", "Reporteador",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void button5_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Reporte 5 - En desarrollo", "Reporteador",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void button6_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Reporte 6 - En desarrollo", "Reporteador",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void button7_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Reporte 7 - En desarrollo", "Reporteador",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void button8_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Reporte 8 - En desarrollo", "Reporteador",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}