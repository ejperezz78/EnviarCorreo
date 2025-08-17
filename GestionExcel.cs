using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace enviarCorreo
{
    public class GestionExcel
    {
        System.Data.DataTable dtC = new System.Data.DataTable();
        System.Data.DataTable dtR = new System.Data.DataTable();
        public int excel { get; set; }
        public byte[] Generar(int cli, DateTime fecha)
        {
            //Datos del reporte
            apoyo apoyo = new apoyo();
            dtC = apoyo.clientTable;

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package = new ExcelPackage();
            ExcelWorksheet worksheet = package.Workbook.Worksheets.Add("ReporteEXCEL");

            // Cargar la imagen del logo
            string logoPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "LogoPremier.png");
            var excelImage = worksheet.Drawings.AddPicture("Logo", logoPath);

            // Insertar la imagen en la hoja (por ejemplo, en la celda A1)
            excelImage.SetPosition(15, 0); // Fila 0, Columna 0
            excelImage.SetSize(160, 36); // Ajustar el tamaño de la imagen (ancho, alto)


            worksheet.Row(1).Height = 30;
            worksheet.Cells["b1:b1"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            worksheet.Cells["b1:b1"].Value = "PREMIER LOGISTICS S. A.";
            worksheet.Cells["b1:b1"].Style.Font.Size = 16;
            worksheet.Cells["b1:b1"].Style.Font.Color.SetColor(116, 116, 116, 116);

            worksheet.Cells["b2:b2"].Value = "ESTADO DE CUENTA";
            worksheet.Cells["b2:b2"].Style.Font.Size = 11;
            worksheet.Cells["b2:b2"].Style.Font.Color.SetColor(1, 226, 107, 10);
            worksheet.Cells["b2:b2"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            worksheet.Row(2).Height = 13;

            worksheet.Cells["b3:b3"].Value = "Cortado al " + DateTime.Today.ToString("dd-MMM-yyyy");
            worksheet.Cells["b3:b3"].Style.Font.Size = 8;
            worksheet.Cells["b3:b3"].Style.Font.Color.SetColor(116, 116, 116, 116);
            worksheet.Cells["b3:b3"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            worksheet.Row(3).Height = 11;


            worksheet.Cells["b4:b4"].Value = "EXPRESADO EN MONEDA DÓLARES";
            worksheet.Cells["b4:b4"].Style.Font.Size = 8;
            worksheet.Cells["b4:b4"].Style.Font.Color.SetColor(116, 116, 116, 116);
            worksheet.Cells["b4:b4"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            worksheet.Row(3).Height = 11;



            worksheet.Cells["b1:j1"].Merge = true;
            worksheet.Cells["b2:j2"].Merge = true;
            worksheet.Cells["b3:j3"].Merge = true;
            worksheet.Cells["b4:j4"].Merge = true;

            worksheet.Cells["a5:j5"].Style.Font.Size = 8;
            worksheet.Cells["a1:b6"].Style.Font.Name = "Times New Roman";
            worksheet.Cells["b1:b4"].Style.Font.Bold = true;

            //Encabezado del reporte
            worksheet.Cells["a6"].Value = "Fecha de Emisión";
            worksheet.Cells["b6"].Value = "Fecha Vencimiento";
            worksheet.Cells["c6"].Value = "Tipo Documento";
            worksheet.Cells["d6"].Value = "Referencia";
            worksheet.Cells["e6"].Value = "Número de Documento";
            worksheet.Cells["f6"].Value = "Emitido por US$";
            worksheet.Cells["g6"].Value = "Saldo Pendiente de Pago US$";
            worksheet.Cells["h6"].Value = "Dias Vencimiento";
            worksheet.Cells["i6"].Value = "Unidad de Negocio";
            worksheet.Cells["j6"].Value = "Gestión";

            worksheet.Cells["a6:j6"].Style.Font.Name = "Times New Roman";
            worksheet.Cells["a6:j6"].Style.Font.Size = 8;
            worksheet.Cells["a6:j6"].Style.Fill.PatternType = ExcelFillStyle.Solid;
            worksheet.Cells["a6:j6"].Style.Fill.BackgroundColor.SetColor(1, 226, 107, 10);
            worksheet.Row(6).Height = 28;
            worksheet.Row(6).Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            worksheet.Row(6).Style.VerticalAlignment = ExcelVerticalAlignment.Center;

            //Bordes
            bordes(worksheet, "a6", Color.White);
            bordes(worksheet, "b6", Color.White);
            bordes(worksheet, "c6", Color.White);
            bordes(worksheet, "d6", Color.White);
            bordes(worksheet, "e6", Color.White);
            bordes(worksheet, "f6", Color.White);
            bordes(worksheet, "g6", Color.White);
            bordes(worksheet, "h6", Color.White);
            bordes(worksheet, "i6", Color.White);
            bordes(worksheet, "j6", Color.White);

            //Ancho
            worksheet.Column(1).Width = 8.6;
            worksheet.Column(2).Width = 8.6;
            worksheet.Column(3).Width = 12;
            worksheet.Column(4).Width = 9.5;
            worksheet.Column(5).Width = 9.5;
            worksheet.Column(6).Width = 10.8;
            worksheet.Column(7).Width = 10.8;
            worksheet.Column(8).Width = 8;
            worksheet.Column(9).Width = 15.6;
            worksheet.Column(10).Width = 10;

            //Ajustar el texto
            worksheet.Cells["a6:j6"].Style.WrapText = true;

            //Datos del encabezado
            worksheet.Cells["a5"].Value = "Cliente:";
            dtC = apoyo.GetDataCli(cli, fecha);
            int i = 7;
            for (int j = 0; j < dtC.Rows.Count; j++)
            {
                if (j == 0)
                {
                    worksheet.Cells["a" + (i - 2)].Value = "Cliente: " + dtC.Rows[j]["Nombre"].ToString() + "   RUC: " + dtC.Rows[j]["Ruc"].ToString() + "   Plazo: " + dtC.Rows[j]["pzo_cre"].ToString();
                    worksheet.Cells["a" + (i - 2)].Style.Font.Bold = true;
                }
                worksheet.Cells["a" + i].Value = dtC.Rows[j][0];
                bordes(worksheet, "a" + i, Color.Black);
                worksheet.Cells["b" + i].Value = dtC.Rows[j][1];
                bordes(worksheet, "b" + i, Color.Black);
                worksheet.Cells["c" + i].Value = dtC.Rows[j][2];
                bordes(worksheet, "c" + i, Color.Black);
                worksheet.Cells["d" + i].Value = dtC.Rows[j][3];
                bordes(worksheet, "d" + i, Color.Black);
                worksheet.Cells["e" + i].Value = dtC.Rows[j][4];
                bordes(worksheet, "e" + i, Color.Black);
                worksheet.Cells["f" + i].Value = dtC.Rows[j][5];
                bordes(worksheet, "f" + i, Color.Black);
                worksheet.Cells["g" + i].Value = dtC.Rows[j][6];
                bordes(worksheet, "g" + i, Color.Black);
                worksheet.Cells["h" + i].Value = dtC.Rows[j][7];
                bordes(worksheet, "h" + i, Color.Black);
                worksheet.Cells["i" + i].Value = dtC.Rows[j][8];
                bordes(worksheet, "i" + i, Color.Black);
                worksheet.Cells["j" + i].Value = dtC.Rows[j][9];
                bordes(worksheet, "j" + i, Color.Black);

                i++;

            }
            worksheet.Cells["a7:b" + i].Style.Numberformat.Format = "dd-MMM-yyyy";
            worksheet.Cells["f7:g" + i].Style.Numberformat.Format = "#,##0.00";

            worksheet.Cells["a7:j" + i].Style.Font.Name = "Times New Roman";
            worksheet.Cells["a7:j" + i].Style.Font.Size = 8;

            //Crear el resumen
            worksheet.Cells["b" + (i + 3)].Value = "RESUMEN";
            worksheet.Cells["b" + (i + 3) + ":E" + (i + 3)].Merge = true;
            bordes(worksheet, "b" + (i + 3) + ":E" + (i + 3), Color.Black);


            worksheet.Cells["F" + (i + 3)].Value = "Dólares";
            worksheet.Cells["G" + (i + 3)].Value = "Córdobas";
            bordes(worksheet, "F" + (i + 3), Color.Black);
            bordes(worksheet, "G" + (i + 3), Color.Black);


            worksheet.Cells["b" + (i + 3) + ":G" + (i + 3)].Style.Font.Name = "Times New Roman";
            worksheet.Cells["b" + (i + 3) + ":G" + (i + 3)].Style.Font.Size = 9;

            worksheet.Cells["b" + (i + 3) + ":G" + (i + 3)].Style.Fill.PatternType = ExcelFillStyle.Solid;
            worksheet.Cells["b" + (i + 3) + ":G" + (i + 3)].Style.Fill.BackgroundColor.SetColor(1, 192, 192, 192);

            //Extraer los datos
            dtR = apoyo.subReporte(cli, fecha);
            i = i + 4;
            int k = i;
            for (int j = 0; j < dtR.Rows.Count; j++)
            {

                worksheet.Cells["b" + i].Value = dtR.Rows[j][0];
                worksheet.Cells["f" + i].Value = dtR.Rows[j][1];
                worksheet.Cells["g" + i].Value = dtR.Rows[j][2];
                worksheet.Cells["b" + i + ":e" + i].Merge = true;
                bordes(worksheet, "b" + i + ":g" + i, Color.Black);
                i++;

            }

            worksheet.Cells["f" + k + ":G" + i].Style.Numberformat.Format = "#,##0.00";
            worksheet.Cells["b" + k + ":G" + i].Style.Font.Name = "Times New Roman";
            worksheet.Cells["b" + k + ":G" + i].Style.Font.Size = 9;
            worksheet.Cells["b" + i + ":G" + i].Style.Font.Bold = true;



            worksheet.Cells["b" + i].Value = "Generado el " + DateTime.Now.ToString();
            worksheet.Cells["b" + i].Style.Numberformat.Format = "dd-MMM-yyyy HH:MM";
            worksheet.Cells["b" + i].Style.Font.Size = 8;
            worksheet.Cells["b" + i + ":c" + i].Merge = true;
            worksheet.Cells["b" + i + ":c" + i].Style.HorizontalAlignment = ExcelHorizontalAlignment.Left;

            worksheet.Cells["b" + (i - 1) + ":g" + (i - 1)].Style.Font.Bold = true;
            worksheet.Cells["b" + (i - 5) + ":g" + (i - 5)].Style.Font.Bold = true;


            worksheet.PrinterSettings.LeftMargin = (decimal)0.2;
            worksheet.PrinterSettings.RightMargin = (decimal)0.2;
            worksheet.PrinterSettings.TopMargin = (decimal)0.2; 
            worksheet.PrinterSettings.BottomMargin = (decimal)0.2;

            //pasarlo a la memoria
            MemoryStream excelStream = new MemoryStream();
            package.SaveAs(excelStream);
            excelStream.Position = 0; // Reiniciar la posición del stream
            package.SaveAs(excelStream);

            return excelStream.ToArray();
        }

        private void bordes(ExcelWorksheet ws, string dir, Color color)
        {
            ExcelRange cell = ws.Cells[dir];
            cell.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
            cell.Style.Border.Bottom.Color.SetColor(color);

            cell.Style.Border.Top.Style = ExcelBorderStyle.Thin;
            cell.Style.Border.Top.Color.SetColor(color);

            cell.Style.Border.Left.Style = ExcelBorderStyle.Thin;
            cell.Style.Border.Left.Color.SetColor(color);

            cell.Style.Border.Right.Style = ExcelBorderStyle.Thin;
            cell.Style.Border.Right.Color.SetColor(color);
        }      
    }
}

