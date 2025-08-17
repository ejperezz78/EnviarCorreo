using System.Net.Mail;
using System.Net;
using System.Data;
using Microsoft.Data.SqlClient;
using Microsoft.Reporting.NETCore;
using DocumentFormat.OpenXml.Drawing.Diagrams;
using Microsoft.ReportingServices.Interfaces;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel;
using System.Net.Mime;


namespace enviarCorreo
{
    internal class apoyo 
    {
        public static float nAleatorio;
        public static DataTable clientTable = new DataTable();
        public static DataTable subReport = new DataTable();
        public string reportPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Estado de Cuenta.RDLC");

        public static void lstCli()
        {
            //Generamos número aleatorio para identificar los datos de la session
            Random random = new Random();
            nAleatorio = random.Next(100000, 1000000);

            ConexionSQL cnxSQL = new ConexionSQL();
            SqlParameter[] parameter = new SqlParameter[1];
            parameter[0] = new SqlParameter("@key", SqlDbType.Float);
            parameter[0].Value = nAleatorio;
           
            clientTable = cnxSQL.ExeStoreProc("spParaEc", parameter);
            //string query = "select * from tmpParaEC where [key] = " + nAleatorio;
            //clientTable = cnxSQL.GetData(query);
        }

        public static DataTable subReporte(int cli, DateTime fecha)
        {
            DataTable subReporte = new DataTable();
            try
            {
                SqlParameter[] param = new SqlParameter[2];
                param[0] = new SqlParameter("@cli", SqlDbType.Int);
                param[0].Value = cli;

                param[1] = new SqlParameter("@fecha", SqlDbType.DateTime);
                param[1].Value = fecha;

                ConexionSQL cnx = new ConexionSQL();
                subReporte = cnx.ExeStoreProc("AdjuntoDesglose", param);
            }
            catch (Exception ex)
            {
                // Ruta del archivo de log
                string logFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "log.txt");

                // Mensaje de error
                string errorMessage = $"{DateTime.Now}: {ex.Message}\n{ex.StackTrace}";

                // Escribir el mensaje de error en el archivo de log
                File.AppendAllText(logFilePath, errorMessage + Environment.NewLine);
            }
            return subReporte;
        }

        public static DataTable GetDataCli(int cliente, DateTime fecha)
        {            
            DataTable DataCli = new DataTable();

            ConexionSQL conexionSQL = new ConexionSQL();
            using (SqlConnection connection = conexionSQL.ObtenerConexion())
            {
                string query = @"select ds.fc_trans, ds.venc, t.DS_trans, ds.ref, ds.nu_trans, ds.vl, ds.saldo, ds.dias, b.ds_bodega, ds.gestion,
                c.nombre, c.ruc, c.pzo_cre 
                from DetalleSaldo(@cliente, @fecha) ds inner join lstclientes c on ds.cd_cli = c.cd_cli 
                inner join[Tab12Tipos de Transacciones] t on ds.cd_trans = t.cd_trans and ds.cd_bodega = t.uNegocio
                inner join Tab01Bodegas b on ds.cd_bodega = b.cd_bodega
                order by ds.dias DESC, nu_trans";
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.Add(new SqlParameter("@cliente", SqlDbType.Int)).Value = cliente;
                command.Parameters.Add(new SqlParameter("@fecha", SqlDbType.DateTime)).Value = fecha;

                SqlDataAdapter adapter = new SqlDataAdapter(command);
                adapter.Fill(DataCli);
            }
            return DataCli;
        }

        public static void SendReportsToClients()
        {

            try
            {
                // Obtener la lista de clientes
                lstCli();

                // Iterar sobre cada cliente
                foreach (DataRow row in clientTable.Rows)
                {
                    int clientId = Convert.ToInt32(row["cliente"]);
                    string clientName = row["Nombre"].ToString();
                    apoyo a = new apoyo();

                    // Enviar el reporte por correo electrónico
                    SendEmail(a.GenReporte(clientId, DateTime.Today), clientId, clientName);

                }
                //borrar la informacion de la tabla temporal

                ConexionSQL conexionsql = new ConexionSQL();
                using (SqlConnection connection = conexionsql.ObtenerConexion())
                {
                    string sql = "Delete from tmpParaEC where [key] = " + nAleatorio;
                    SqlCommand command = new SqlCommand(sql, connection);
                    command.CommandType = CommandType.Text;
                    command.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                // Ruta del archivo de log
                string logFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "log.txt");

                // Mensaje de error
                string errorMessage = $"{DateTime.Now}: {ex.Message}\n{ex.StackTrace}";

                // Escribir el mensaje de error en el archivo de log
                File.AppendAllText(logFilePath, errorMessage + Environment.NewLine);
            }
        }

        public static void SendEmail(DataTable doc, int cliente, string clientName)
        {
            // Crear el mensaje de correo electrónico
            DataTable correo = new DataTable();
            string[] files = Directory.GetFiles(@"\\10.200.10.23\Administracion\CONTANCIAS");
            try
            {
                string query = "SELECT correo FROM paraEmail where cliente = " + cliente + " and [key] = " + nAleatorio;
                ConexionSQL cnxSQL = new ConexionSQL();
                correo = cnxSQL.GetData(query);

               
                string texto = $@"
                        <p>Estimados Señores {clientName},</p>
                        <p>Nos permitimos compartirles, en archivo adjunto, el Estado de Cuenta correspondiente.</p>
                        <p>Este es un correo de notificación. Si tiene algún comentario o consulta, favor dirigirlo al siguiente correo:  <a href='mailto:carteraycobro@premierlogistics.com.ni'>carteraycobro@premierlogistics.com.ni</a></p>
                        <p>A continuación, detallamos nuestros números de cuenta para su referencia:</p>
                        <ul>
                            <li>Cuenta Corriente Córdobas Banpro: 10011700002770</li>
                            <li>Cuenta Corriente Dólares Banpro: 10011710002512</li>
                            <h4> </h4>
                            <li>Cuenta Corriente Córdobas Lafise: 106016298</li>
                            <li>Cuenta Corriente Dólares Lafise: 106210144</li>
                        </ul>

                        <p><strong>Agradeceremos que, al momento de realizar su pago, tomar en consideración lo siguiente :</strong></p>
                        <h4> </h4>
                        <li>Incluir en la referencia del depósito o transferencia el número de factura o el nombre de su representada, para una correcta aplicación del pago.</li>
                        <li>Realizar el pago únicamente a las cuentas oficiales de PREMIER LOGISTICS, indicadas en este correo.</li>
                        <li>Las retenciones deben ser entregadas a nuestra empresa dentro del mismo mes en que se efectúe el pago correspondiente; de lo contrario, no serán<br>
                            &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;aceptadas ni reconocidas para efectos de aplicación a las facturas pendientes.</li>
                        <li>De acuerdo con el Plan de Arbitrios Municipal y la Ley No. 257, solo se aceptarán retenciones efectuadas por la Alcaldía de Managua, ya que nuestros<br>
                            &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;servicios son prestados y facturados en esta ciudad.</li>
                        <h4></h4>
                        <p>Agradeciendo de antemano su atención y colaboración, quedamos atentos a cualquier consulta.</p>
                        <h4></h4>
                        <p>Atentamente, </p>

                        <p><img src='cid:firmaDeCobranza'></p>";

                MailMessage mail = new MailMessage();
                mail.From = new MailAddress("cobranza@premierlogistics.com.ni");
                mail.Subject = $"Estado de Cuenta {clientName}";
                mail.IsBodyHtml = true;
                //mail.Body = texto;

                foreach (DataRow row in correo.Rows)
                {
                    mail.To.Add(row["correo"].ToString());
                }

                //Adjuntar los archivos al correo
                foreach (DataRow row in doc.Rows)
                {
                    MemoryStream ms = new MemoryStream((byte[])row["Datos"]);
                    Attachment attachment = new Attachment(ms, (string)row["nReporte"]);
                    mail.Attachments.Add(attachment);
                }

                //Adjunto otros archivos
                foreach (string filePath in files)
                {
                    // Obtener el nombre del archivo
                    string fileName = Path.GetFileName(filePath);

                    // Excluir el archivo "thumbnails" y sus variaciones (como thumbnails.db)
                    if (fileName.ToLower() != "thumbs" &&  !fileName.ToLower().StartsWith("thumbs."))
                    {
                        Attachment attachment = new Attachment(filePath);
                        mail.Attachments.Add(attachment);
                    }
                }

                // Configurar el cliente SMTP
                SmtpClient smtpClient = new SmtpClient("smtp.office365.com")
                {
                    Port = 587, // Puerto SMTP
                    Credentials = new NetworkCredential("cobranza@premierlogistics.com.ni", "pre$2024"),
                    EnableSsl = true,
                };

                // Crea la vista HTML con la imagen incrustada
                AlternateView htmlView = AlternateView.CreateAlternateViewFromString(texto, null, MediaTypeNames.Text.Html);

                // Crea el recurso vinculado (la imagen)
                LinkedResource linkedImage = new LinkedResource(@"C:\sicga\apEnviarCorreo\Firma de Cobranza.png", MediaTypeNames.Image.Jpeg)
                {
                    ContentId = "firmaDeCobranza"
                };

                // Añade el recurso vinculado a la vista HTML
                htmlView.LinkedResources.Add(linkedImage);

                // Añade la vista HTML al mensaje
                mail.AlternateViews.Add(htmlView);


                // Enviar el correo electrónico
                smtpClient.Send(mail);
            }
            catch
            (Exception ex)
            {
                // Ruta del archivo de log
                string logFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "log.txt");

                // Mensaje de error
                string errorMessage = $"{DateTime.Now}: {ex.Message}\n{ex.StackTrace}";

                // Escribir el mensaje de error en el archivo de log
                File.AppendAllText(logFilePath, errorMessage + Environment.NewLine);
            }

        }

        public DataTable GenReporte(int cliente, DateTime fecha)
        {
            //Crear el datatable para guardar los archivos generados
            DataTable dt = new DataTable();
            try
            {
                //Revisar los formatos que se tienen que generar
                int pdf = 0;
                int excel = 0;
                int html = 0;
                byte[]? byteFormatEXCEL = null;
                byte[]? byteFormatPDF = null;

                foreach (DataRow row in clientTable.Rows)
                {
                    if (Convert.ToInt32(row["cliente"]) == cliente)
                    {
                        pdf = Convert.ToInt32(row["PDF"]);
                        excel = Convert.ToInt32(row["EXCEL"]);
                        html = Convert.ToInt32(row["HTML"]);
                    }
                }

              
                dt.Columns.Add("Datos", typeof(byte[]));
                dt.Columns.Add("Cli", typeof(int));
                dt.Columns.Add("nReporte", typeof(string));


                GestionExcel gex = new GestionExcel();
                if (excel == -1)
                {
                    byteFormatEXCEL = gex.Generar(cliente, fecha);
                    DataRow datarow = dt.NewRow();
                    datarow["Datos"] = byteFormatEXCEL;
                    datarow["Cli"] = cliente;
                    datarow["nreporte"] = "ReporteEXCEL.xlsx";
                    dt.Rows.Add(datarow);
                    //outputPath = @"\\10.200.13.21\tmpReporte\reportePDF.pdf";
                }
                if (pdf == -1)
                {
                    // Configurar el ReportViewer
                    
                    var reportViewer = new LocalReport();
                    ReportDataSource rdsPrincipal = new ReportDataSource("EstadoCuenta", GetDataCli(cliente, fecha));
                    reportViewer.DataSources.Add(new ReportDataSource("EstadoCuenta", GetDataCli(cliente, fecha)));
                    reportViewer.ReportPath = @"c:\sicga\apEnviarCorreo\Estado de Cuenta.rdlc";

                    reportViewer.SubreportProcessing += (sender, e) =>
                    {
                        e.DataSources.Add(new ReportDataSource("AdjuntoEC", subReporte(cliente, fecha)));
                    };
                    byteFormatPDF = reportViewer.Render("PDF");
                    DataRow datarow = dt.NewRow();
                    datarow["Datos"] = byteFormatPDF;
                    datarow["Cli"] = cliente;
                    datarow["nreporte"] = "ReportePDF.pdf";
                    dt.Rows.Add(datarow);
                    //outputPath = @"\\10.200.13.21\tmpReporte\reporteEXCEL.xlsx";
                }
                //if (html == -1)
                //{
                //    byteFormat = report.Render("MHTML");
                //    DataRow datarow = dt.NewRow();
                //    datarow["Datos"] = byteFormat;
                //    datarow["Cli"] = cliente;
                //    datarow["nreporte"] = "ReporteMHTML.HTML";
                //    dt.Rows.Add(datarow);
                //    //outputPath = @"\\10.200.13.21\tmpReporte\reporteHTML.html";
                //}

                // Guardar en el formato definido
                //File.WriteAllBytes(outputPath, byteFormat);
            }

            catch (Exception ex)
            {
                // Ruta del archivo de log
                string logFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "log.txt");

                // Mensaje de error
                string errorMessage = $"{DateTime.Now}: {ex.Message}\n{ex.StackTrace}";

                // Escribir el mensaje de error en el archivo de log
                File.AppendAllText(logFilePath, errorMessage + Environment.NewLine);
            }
            return dt;
        }
    }
}

