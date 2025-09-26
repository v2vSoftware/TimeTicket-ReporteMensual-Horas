
using System;
using System.IO;
using System.Net.Mail;
using System.Net;
using System.Security.Cryptography.X509Certificates;
using System.Net.Security;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.ExtendedProperties;

class Program
{
    static void Main(string[] args)
    {
        // 🚨 Configuración del servidor SMTP (AJUSTA ESTOS VALORES)
        string smtpServer = "MailHub.otis.com"; // Por ejemplo: smtp.gmail.com
        int smtpPort = 25;
        string senderEmail = "luis.vera@otis.com";
        //string senderPassword = "tu_contraseña";

        // ⚠️ Temporal: Para depuración, ignora los errores de validación de certificado.
        // NO USAR EN UN ENTORNO DE PRODUCCIÓN.
        ServicePointManager.ServerCertificateValidationCallback = delegate (object s, X509Certificate certificate, X509Chain chain, SslPolicyErrors sslPolicyErrors){
                return true;
            };



        string executablePath= AppDomain.CurrentDomain.BaseDirectory;
        string iniFileName = "config.txt";
        //string iniFilePath=Path.Combine(executablePath, iniFileName);
        string iniFilePath = "C:\\Temp4\\TimeTicket_Report\\Config.ini";


        //string filePath = iniFilePath; 




        if (File.Exists(iniFilePath))
            {
                var lines = File.ReadAllLines(iniFilePath);
                foreach (var line in lines)
                {
                    var parts = line.Split('=', 2);
                    if (parts.Length == 2)
                    {
                        var key = parts[0].Trim();
                        var value = parts[1].Trim();
                        switch (key)
                        {
                            case "smtpServer":
                                smtpServer = value;
                                break;
                            case "smtpPort":
                                if (int.TryParse(value, out int port))
                                {
                                    smtpPort = port;
                                }
                                break;
                            case "senderEmail":
                                senderEmail = value;
                                break;
                            //case "senderPassword":
                            //    senderPassword = value;
                            //    break;
                        }
                    }
                }
            }
            else
            {
                Console.WriteLine($"Archivo de configuración no encontrado: {iniFilePath}");
                // Puedes optar por salir del programa o continuar con valores predeterminados
                // return; // Descomenta esta línea si deseas salir si no se encuentra el archivo
            }

        // Ruta del archivo Excel
         string filePath = @"C:\Temp4\TimeTicket_Report\Novedades.xlsx";

        

        // Verifica si el archivo existe
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: El archivo no se encuentra en la ruta especificada: {filePath}");
            return;
        }

        try
        {
            // Abre el libro de trabajo de Excel
            using (var workbook = new XLWorkbook(filePath))
            {
                var worksheet = workbook.Worksheet(1); // Selecciona la primera hoja de trabajo

                // Recorre las filas a partir de la fila 3 (ya que el encabezado está en la fila 2)
                var firstUsedRow = worksheet.FirstRowUsed();
                var lastUsedRow = worksheet.LastRowUsed();

                string fechaCorte = "10-08-2025 al 11-09-2025";

                for (int row = firstUsedRow.RowNumber() + 3; row <= lastUsedRow.RowNumber(); row++)
                {
                    // Captura los datos de cada fila
                    // 💡 Usa .Trim() para limpiar espacios en blanco y evitar errores de formato en el correo
                    string nombreCompleto = worksheet.Cell(row, "A").Value.ToString().Trim();
                    string email = worksheet.Cell(row, "B").Value.ToString().Trim();

                    // 💡 Convierte los valores numéricos a entero para eliminar decimales
                    //string horasNormales = ((int)worksheet.Cell(row, "F").Value).ToString();
                    //string horasDobles = ((int)worksheet.Cell(row, "G").Value).ToString();
                    //string horasDoblesYMedia = ((int)worksheet.Cell(row, "H").Value).ToString();
                    //string horasIncentivos = ((int)worksheet.Cell(row, "I").Value).ToString();
                    //string complementoInterior = ((int)worksheet.Cell(row, "J").Value).ToString();
                    //string horasNocturnas = ((int)worksheet.Cell(row, "K").Value).ToString();
                    //string presentismo = ((int)worksheet.Cell(row, "L").Value).ToString();


                    string horasNormales = worksheet.Cell(row, "F").Value.ToString();
                    string horasDobles = worksheet.Cell(row, "G").Value.ToString();
                    string horasDoblesYMedia = worksheet.Cell(row, "H").Value.ToString();
                    string horasIncentivos = ((int)worksheet.Cell(row, "I").Value).ToString();
                    string complementoInterior = worksheet.Cell(row, "J").Value.ToString();
                    string horasNocturnas = worksheet.Cell(row, "K").Value.ToString();
                    string presentismo = worksheet.Cell(row, "L").Value.ToString();


                    // Verifica que la dirección de correo no esté vacía
                    if (!string.IsNullOrWhiteSpace(email))
                    {
                        // Construye el cuerpo del correo en formato HTML
                        string mailBody = $@"
                            <html>
                            <body style='font-family: Arial, sans-serif; font-size: 14px;'>
                                <p>Hola {nombreCompleto}, adjunto el resumen de las horas del mes que se están liquidando. </p>
                                <p>PERIODO : {fechaCorte}  </p>
                                

                                <table style='width:30%; border-collapse: collapse; margin-top: 20px; border: 1px solid #ddd;'>
                                    <tr style='background-color:#f2f2f2;'>
                                        <th style='border: 1px solid #ddd; padding: 12px; text-align: left;'>**Concepto**</th>
                                        <th style='border: 1px solid #ddd; padding: 12px; text-align: right;'>**Horas**</th>
                                    </tr>
                                    <tr>
                                        <td style='border: 1px solid #ddd; padding: 10px;'>Horas Normales</td>
                                        <td style='border: 1px solid #ddd; padding: 10px; text-align:right;'>{horasNormales}</td>
                                    </tr>
                                    <tr>
                                        <td style='border: 1px solid #ddd; padding: 10px;'>Horas Dobles</td>
                                        <td style='border: 1px solid #ddd; padding: 10px; text-align:right;'>{horasDobles}</td>
                                    </tr>
                                    <tr>
                                        <td style='border: 1px solid #ddd; padding: 10px;'>Horas Dobles y Media</td>
                                        <td style='border: 1px solid #ddd; padding: 10px; text-align:right;'>{horasDoblesYMedia}</td>
                                    </tr>
                                    <tr>
                                        <td style='border: 1px solid #ddd; padding: 10px;'>Horas Incentivos</td>
                                        <td style='border: 1px solid #ddd; padding: 10px; text-align:right;'>{horasIncentivos}</td>
                                    </tr>
                                    <tr>
                                        <td style='border: 1px solid #ddd; padding: 10px;'>Complemento Interior</td>
                                        <td style='border: 1px solid #ddd; padding: 10px; text-align:right;'>{complementoInterior}</td>
                                    </tr>
                                    <tr>
                                        <td style='border: 1px solid #ddd; padding: 10px;'>Horas Nocturnas</td>
                                        <td style='border: 1px solid #ddd; padding: 10px; text-align:right;'>{horasNocturnas}</td>
                                    </tr>
                                    
                                </table>
                                <p style='margin-top: 20px;'>Saludos cordiales,<br/>Equipo de Recursos Humanos</p>
                            </body>
                            </html>";

                        // Envía el correo usando la configuración definida
                        SendEmail(email, "Horas del mes : " + nombreCompleto + "  [Periodo : " + fechaCorte + "]" , mailBody, smtpServer, smtpPort, senderEmail);
                        Console.WriteLine($"Correo enviado a {nombreCompleto} ({email})");
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Ocurrió un error: {ex.Message}");
        }
    }

    /// <summary>
    /// Método para enviar un correo electrónico usando un cliente SMTP.
    /// </summary>
    static void SendEmail(string toEmail, string subject, string body, string smtpServer, int smtpPort, string senderEmail)
    {
        try
        {
            using (MailMessage mail = new MailMessage())
            {
                mail.From = new MailAddress(senderEmail);
                mail.To.Add(toEmail);
                mail.Subject = subject;
                mail.Body = body;
                mail.IsBodyHtml = true; // 📧 IMPORTANTE: Habilita el formato HTML

                using (SmtpClient smtpClient = new SmtpClient(smtpServer))
                {
                    smtpClient.Port = smtpPort;
                    //smtpClient.Credentials = new NetworkCredential(senderEmail);
                    smtpClient.EnableSsl = true;
                    smtpClient.UseDefaultCredentials = true;
                    smtpClient.DeliveryMethod = SmtpDeliveryMethod.Network;
                    smtpClient.EnableSsl = true; // Habilita SSL/TLS
                    smtpClient.Send(mail);
                }

            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error al enviar el correo a {toEmail}: {ex.Message}");
        }
    }
}





// ********************************************* codigo sin formateo *******************************************
//using System;
//using System.IO;
//using System.Net;
//using System.Net.Mail;
//using ClosedXML.Excel;

//using System.Net.Security;
//using System.Security.Cryptography.X509Certificates;



//class Program
//{
//    static void Main(string[] args)
//    {

//        // Ruta del archivo Excel
//        string filePath = @"C:\Temp4\TimeTicket_Report\Novedades.xlsx";
//        ServicePointManager.ServerCertificateValidationCallback = delegate (object s, X509Certificate certificate, X509Chain chain, SslPolicyErrors sslPolicyErrors) 
//        {
//        return true;
//    };




//        // Verifica si el archivo existe
//        if (!File.Exists(filePath))
//        {
//            Console.WriteLine($"Error: El archivo no se encuentra en la ruta especificada: {filePath}");
//            return;
//        }

//        try
//        {
//            // Abre el libro de trabajo de Excel
//            using (var workbook = new XLWorkbook(filePath))
//            {
//                var worksheet = workbook.Worksheet(1); // Selecciona la primera hoja de trabajo

//                // Recorre las filas a partir de la fila 3
//                var firstUsedRow = worksheet.FirstRowUsed();
//                var lastUsedRow = worksheet.LastRowUsed();

//                for (int row = firstUsedRow.RowNumber() + 2; row <= lastUsedRow.RowNumber(); row++)
//                {
//                    // Captura los datos de cada fila
//                    string nombreCompleto = ((int)worksheet.Cell(row, "A").Value).ToString();
//                    string email = ((int)worksheet.Cell(row, "B").Value).ToString();
//                    string horasNormales = ((int)worksheet.Cell(row, "F").Value).ToString();
//                    string horasDobles = ((int)worksheet.Cell(row, "G").Value).ToString();
//                    string horasDoblesyMedia = ((int)worksheet.Cell(row, "H").Value).ToString();
//                    //string horasIncentivos = worksheet.Cell(row, "I").Value.ToString();
//                    string horasIncentivos = ((int)worksheet.Cell(row, "I").Value).ToString();
//                    string complementoInterior = ((int)worksheet.Cell(row, "J").Value).ToString();
//                    string horasNocturnas= ((int)worksheet.Cell(row, "K").Value).ToString();
//                    string presentismo= ((int)worksheet.Cell(row, "L").Value).ToString();


//                    // Verifica que la dirección de correo no esté vacía
//                    if (!string.IsNullOrWhiteSpace(email))
//                    {
//                        // Construye el cuerpo del correo
//                        string mailBody = $"Hola {nombreCompleto},\n\n" +
//                                          $"Adjunto el resumen de las horas del mes que se estarán reportando para el pago de tu sueldo:\n\n" +
//                                          $"- Horas Normales: {horasNormales}\n" +
//                                          $"- Horas Dobles: {horasDobles}\n" +
//                                          $"- Horas Dobles y 1/2: {horasDoblesyMedia}\n" +
//                                          $"- Horas Incentivos: {horasIncentivos}\n" +
//                                          $"- Complemento Interior: {complementoInterior}\n" +
//                                          $"- Horas Nocturnas : {horasNocturnas}\n" +
//                                          $"- Horas Nocturnas : {presentismo}\n\n\n" +
//                                          "Saludos,\n" +
//                                          "Recursos Humanos";

//                        // Envía el correo
//                        SendEmail(email, "Resumen de Horas de Trabajo", mailBody);
//                        Console.WriteLine($"Correo enviado a {nombreCompleto} ({email})");
//                    }
//                }
//            }
//        }
//        catch (Exception ex)
//        {
//            Console.WriteLine($"Ocurrió un error: {ex.Message}");
//        }
//    }

//    /// <summary>
//    /// Método para enviar un correo electrónico.
//    /// Es necesario configurar el cliente SMTP.
//    /// </summary>
//    /// <param name="toEmail">Correo del destinatario.</param>
//    /// <param name="subject">Asunto del correo.</param>
//    /// <param name="body">Cuerpo del correo.</param>
//    static void SendEmail(string toEmail, string subject, string body)
//    {
//        try
//        {
//            using (MailMessage mail = new MailMessage())
//            {
//                mail.From = new MailAddress("Luis.Vera@otis.com"); // 📧 Cambia por tu dirección de correo
//                mail.To.Add(toEmail);
//                mail.Subject = subject;
//                mail.Body = body;
//                mail.IsBodyHtml = false; // El cuerpo del correo es texto plano

//                // Configuración del cliente SMTP
//                using (SmtpClient smtpClient = new SmtpClient("MailHub.otis.com")) // 🌐 Cambia por tu servidor SMTP
//                {
//                    smtpClient.Port = 25; // Puerto SMTP, 587 es el común para TLS
//                    //smtpClient.Credentials = new System.Net.NetworkCredential("tu_correo@ejemplo.com", "tu_contraseña"); // 🔑 Cambia por tus credenciales
//                    smtpClient.UseDefaultCredentials = true;
//                    smtpClient.DeliveryMethod = SmtpDeliveryMethod.Network;
//                    smtpClient.EnableSsl = true; // Habilita SSL/TLS

//                    smtpClient.Send(mail);
//                }
//            }
//        }
//        catch (Exception ex)
//        {
//            Console.WriteLine($"Error al enviar el correo a {toEmail}: {ex.Message}");
//        }
//    }
//}
