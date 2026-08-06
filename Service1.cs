using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SqlClient;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.ServiceProcess;
using System.Text;
using System.Timers;
using ClosedXML.Excel;

namespace BekleyenSatışSiparişleriYönetim
{
    public partial class Service1 : ServiceBase
    {
        private Timer _timer;
        private DateTime _lastRunDate = DateTime.MinValue;

        private readonly string _logPath = Path.Combine(
            AppDomain.CurrentDomain.BaseDirectory,
            "yonetim-service-log.txt");

        private class CompanyReportData
        {
            public MailJobConfig Job { get; set; }
            public List<BekleyenSiparisDto> Data { get; set; }
        }

        public Service1()
        {
            InitializeComponent();
        }

        protected override void OnStart(string[] args)
        {
            WriteLog("INFO", "SERVICE", "Servis başladı.");

            int intervalMinutes = Convert.ToInt32(ConfigurationManager.AppSettings["TimerIntervalMinutes"] ?? "5");

            _timer = new Timer(intervalMinutes * 60 * 1000);
            _timer.Elapsed += TimerElapsed;
            _timer.AutoReset = true;
            _timer.Start();

            WriteLog("INFO", "SERVICE", "Timer başlatıldı. IntervalMinutes: " + intervalMinutes);

            // Test
            // RunProcessForTest();
        }

        protected override void OnStop()
        {
            if (_timer != null)
            {
                _timer.Stop();
                _timer.Dispose();
            }

            WriteLog("INFO", "SERVICE", "Servis durdu.");
        }

        private void TimerElapsed(object sender, ElapsedEventArgs e)
        {
            try
            {
                WriteLog("INFO", "TIMER", "Timer tetiklendi.");
                RunProcess();
            }
            catch (Exception ex)
            {
                WriteLog("ERROR", "TIMER", "TimerElapsed HATA: " + ex);

                WriteSqlLog(
                    "TIMER",
                    "ERROR",
                    false,
                    ex.ToString());
            }
        }

        private void RunProcess()
        {
            try
            {
                if (!ShouldRunNow())
                {
                    WriteLog("INFO", "SERVICE", "Aylık çalışma zamanı uygun değil.");
                    return;
                }

                WriteLog("INFO", "SERVICE", "Aylık çalışma zamanı uygun. Yönetim raporu başlatılıyor.");

                string detail = RunCombinedProcess();

                _lastRunDate = DateTime.Today;

                WriteSqlLog(
                    "YONETIM_MAIL",
                    "COMPLETED",
                    true,
                    detail);

                WriteLog("INFO", "SERVICE", "_lastRunDate güncellendi: " + _lastRunDate.ToString("yyyy-MM-dd"));
            }
            catch (Exception ex)
            {
                WriteLog("ERROR", "SERVICE", "RunProcess HATA: " + ex);

                WriteSqlLog(
                    "YONETIM_MAIL",
                    "ERROR",
                    false,
                    ex.ToString());
            }
        }

        private void RunProcessForTest()
        {
            try
            {
                WriteLog("INFO", "SERVICE", "Manuel çalıştırma başladı."); 

                string detail = RunCombinedProcess();

                WriteSqlLog(
                    "YONETIM_MAIL",
                    "COMPLETED",
                    true,
                    detail);

                WriteLog("INFO", "SERVICE", "Manuel çalıştırma tamamlandı.");
            }
            catch (Exception ex)
            {
                WriteLog("ERROR", "SERVICE", "Manuel çalıştırma HATA: " + ex);

                WriteSqlLog(
                    "YONETIM_MAIL",
                    "ERROR",
                    false,
                    ex.ToString());
            }
        }

        private bool ShouldRunNow()
        {
            DateTime now = DateTime.Now;

            int runDayOfMonth = Convert.ToInt32(ConfigurationManager.AppSettings["RunDayOfMonth"] ?? "1");
            int runHour = Convert.ToInt32(ConfigurationManager.AppSettings["RunHour"] ?? "9");
            int runMinute = Convert.ToInt32(ConfigurationManager.AppSettings["RunMinute"] ?? "0");

            if (now.Day != runDayOfMonth)
                return false;

            if (now.Hour < runHour)
                return false;

            if (now.Hour == runHour && now.Minute < runMinute)
                return false;

            if (_lastRunDate.Year == now.Year && _lastRunDate.Month == now.Month)
                return false;

            return true;
        }

        private string RunCombinedProcess()
        {
            string step = "START";
            string excelPath = null;
            List<string> detailParts = new List<string>();

            try
            {
                List<MailJobConfig> jobs = GetJobs();
                List<CompanyReportData> reports = new List<CompanyReportData>();

                foreach (MailJobConfig job in jobs)
                {
                    step = "DATA_FETCH_" + job.JobName;

                    WriteLog("INFO", job.JobName, "Veri çekme başladı.");

                    List<BekleyenSiparisDto> data = GetData(
                        job.ConnectionStringName,
                        job.ViewName,
                        job.JobName);

                    CompanyReportData report = new CompanyReportData
                    {
                        Job = job,
                        Data = data
                    };

                    reports.Add(report);

                    detailParts.Add(job.DisplayName + " veri çekildi. Satır sayısı: " + data.Count);
                }

                step = "HTML_BODY";
                string body = BuildCombinedMailBody(reports);

                step = "EXCEL_CREATE";
                excelPath = CreateCombinedExcelFile(reports);

                WriteLog("INFO", "EXCEL", "Tek Excel oluşturuldu: " + excelPath);

                step = "MAIL_SEND";
                SendCombinedMail(reports, body, excelPath);

                detailParts.Add("Tek mail gönderildi. Firma sayısı: " + reports.Count);
                detailParts.Add("Tek Excel dosyası gönderildi. Sayfa sayısı: " + reports.Count);

                return string.Join(" | ", detailParts);
            }
            catch (Exception ex)
            {
                throw new Exception("Hata adımı: " + step + " | " + ex.Message, ex);
            }
            finally
            {
                try
                {
                    if (!string.IsNullOrWhiteSpace(excelPath) && File.Exists(excelPath))
                        File.Delete(excelPath);
                }
                catch (Exception exDelete)
                {
                    WriteLog("ERROR", "EXCEL_DELETE", "Geçici excel silinemedi: " + excelPath + " | " + exDelete.Message);
                }
            }
        }

        private List<MailJobConfig> GetJobs()
        {
            List<MailJobConfig> jobs = new List<MailJobConfig>();

            string jobNames = ConfigurationManager.AppSettings["JobNames"] ?? "";

            List<string> names = jobNames
                .Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(x => x.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            WriteLog("INFO", "SERVICE", "Config JobNames: " + string.Join(", ", names));

            foreach (string name in names)
            {
                MailJobConfig job = new MailJobConfig
                {
                    JobName = name,
                    DisplayName = ConfigurationManager.AppSettings[name + ".DisplayName"] ?? name,
                    ConnectionStringName = ConfigurationManager.AppSettings[name + ".ConnectionStringName"],
                    ViewName = ConfigurationManager.AppSettings[name + ".ViewName"]
                };

                ValidateJob(job);
                jobs.Add(job);

                WriteLog(
                    "INFO",
                    "SERVICE",
                    "Job yüklendi: " +
                    job.JobName +
                    " | DisplayName: " +
                    job.DisplayName +
                    " | ConnectionStringName: " +
                    job.ConnectionStringName +
                    " | ViewName: " +
                    job.ViewName);
            }

            return jobs;
        }

        private void ValidateJob(MailJobConfig job)
        {
            if (job == null)
                throw new Exception("Job bilgisi boş.");

            if (string.IsNullOrWhiteSpace(job.JobName))
                throw new Exception("JobName boş.");

            if (string.IsNullOrWhiteSpace(job.DisplayName))
                throw new Exception("DisplayName boş. Job: " + job.JobName);

            if (string.IsNullOrWhiteSpace(job.ConnectionStringName))
                throw new Exception("ConnectionStringName boş. Job: " + job.JobName);

            if (ConfigurationManager.ConnectionStrings[job.ConnectionStringName] == null)
                throw new Exception("Connection string bulunamadı: " + job.ConnectionStringName + " | Job: " + job.JobName);

            if (string.IsNullOrWhiteSpace(job.ViewName))
                throw new Exception("ViewName boş. Job: " + job.JobName);
        }

        private string ValidateViewName(string viewName)
        {
            if (string.IsNullOrWhiteSpace(viewName))
                throw new Exception("ViewName boş.");

            foreach (char c in viewName)
            {
                if (!char.IsLetterOrDigit(c) && c != '_' && c != '.')
                    throw new Exception("Geçersiz ViewName: " + viewName);
            }

            return viewName;
        }

        private List<BekleyenSiparisDto> GetData(string connectionStringName, string viewName, string jobName)
        {
            List<BekleyenSiparisDto> list = new List<BekleyenSiparisDto>();

            ConnectionStringSettings cs = ConfigurationManager.ConnectionStrings[connectionStringName];

            if (cs == null || string.IsNullOrWhiteSpace(cs.ConnectionString))
                throw new Exception("Connection string bulunamadı: " + connectionStringName);

            string connectionString = cs.ConnectionString;
            string safeViewName = ValidateViewName(viewName);

            WriteLog(
                "INFO",
                jobName,
                "Veri çekme başladı. ConnectionStringName: " +
                connectionStringName +
                " | ViewName: " +
                safeViewName);

            string query = @"
SELECT
    CariHesapKodu,
    CariHesapUnvani,
    BekleyenSiparisSayisi,
    BekleyenSiparisKalemiSayisi,
    ToplamMiktar,
    SevkEdilenMiktar,
    KalanMiktar,
    BekleyenTutarTL,
    BekleyenTutarEUR,
    OrtalamaGecenGun
FROM " + safeViewName + @"
ORDER BY BekleyenTutarTL DESC, CariHesapKodu;";

            using (SqlConnection conn = new SqlConnection(connectionString))
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                cmd.CommandTimeout = 300;

                conn.Open();
                WriteLog("INFO", jobName, "SQL bağlantısı açıldı.");

                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        BekleyenSiparisDto item = new BekleyenSiparisDto
                        {
                            CariHesapKodu = reader["CariHesapKodu"] == DBNull.Value
                                ? ""
                                : reader["CariHesapKodu"].ToString(),

                            CariHesapUnvani = reader["CariHesapUnvani"] == DBNull.Value
                                ? ""
                                : reader["CariHesapUnvani"].ToString(),

                            BekleyenSiparisSayisi = reader["BekleyenSiparisSayisi"] == DBNull.Value
                                ? 0
                                : Convert.ToInt32(reader["BekleyenSiparisSayisi"]),

                            BekleyenSiparisKalemiSayisi = reader["BekleyenSiparisKalemiSayisi"] == DBNull.Value
                                ? 0
                                : Convert.ToInt32(reader["BekleyenSiparisKalemiSayisi"]),

                            ToplamMiktar = reader["ToplamMiktar"] == DBNull.Value
                                ? 0
                                : Convert.ToDecimal(reader["ToplamMiktar"]),

                            SevkEdilenMiktar = reader["SevkEdilenMiktar"] == DBNull.Value
                                ? 0
                                : Convert.ToDecimal(reader["SevkEdilenMiktar"]),

                            KalanMiktar = reader["KalanMiktar"] == DBNull.Value
                                ? 0
                                : Convert.ToDecimal(reader["KalanMiktar"]),

                            BekleyenTutarTL = reader["BekleyenTutarTL"] == DBNull.Value
                                ? 0
                                : Convert.ToDecimal(reader["BekleyenTutarTL"]),

                            BekleyenTutarEUR = reader["BekleyenTutarEUR"] == DBNull.Value
                                ? 0
                                : Convert.ToDecimal(reader["BekleyenTutarEUR"]),

                            OrtalamaGecenGun = reader["OrtalamaGecenGun"] == DBNull.Value
                                ? 0
                                : Convert.ToInt32(reader["OrtalamaGecenGun"])
                        };

                        list.Add(item);
                    }
                }
            }

            WriteLog("INFO", jobName, "Veri çekme tamamlandı. Satır sayısı: " + list.Count);

            return list;
        }

        private string BuildCombinedMailBody(List<CompanyReportData> reports)
        {
            StringBuilder sb = new StringBuilder();

            sb.Append("<html><head><meta charset='utf-8' />");
            sb.Append("<style>");

            sb.Append("body { font-family: Arial, Helvetica, sans-serif; font-size: 12px; color: #1F1F1F; background-color: #FFFFFF; }");
            sb.Append("h2 { color: #1F4E79; margin-bottom: 6px; }");
            sb.Append("p { color: #333333; }");

            sb.Append(".company-title { background-color: #1F4E79; color: #FFFFFF; padding: 10px; margin-top: 25px; font-size: 16px; font-weight: bold; }");

            sb.Append(".summary { background-color: #EAF3F8; border: 1px solid #B7D7EA; color: #1F1F1F; padding: 8px; margin: 10px 0 15px 0; font-size: 13px; }");
            sb.Append(".summary b { color: #1F4E79; }");

            sb.Append("table { border-collapse: collapse; width: 100%; margin-bottom: 25px; }");
            sb.Append("th { background-color: #D9EAF7; color: #1F1F1F; border: 1px solid #9EBDD0; padding: 6px; text-align: left; font-weight: bold; }");
            sb.Append("td { background-color: #FFFFFF; color: #1F1F1F; border: 1px solid #D9D9D9; padding: 6px; }");

            sb.Append(".num { text-align: right; }");

            sb.Append(".total-row td { background-color: #F2F2F2; color: #1F1F1F; font-weight: bold; border-top: 2px solid #1F4E79; }");

            sb.Append("</style></head><body>");

            foreach (CompanyReportData report in reports)
            {
                AppendCompanySummaryHtml(sb, report);
            }

            sb.Append("</body></html>");

            return sb.ToString();
        }

        private void AppendCompanySummaryHtml(StringBuilder sb, CompanyReportData report)
        {
            string displayName = report.Job.DisplayName;
            List<BekleyenSiparisDto> data = report.Data ?? new List<BekleyenSiparisDto>();

            sb.Append("<div class='company-title'>" + HtmlEncode(displayName) + "</div>");

            if (data.Count == 0)
            {
                sb.Append("<p>Bekleyen sipariş kaydı bulunamadı.</p>");
                return;
            }

            int toplamCariSayisi = data.Count;
            int toplamSiparisSayisi = data.Sum(x => x.BekleyenSiparisSayisi);
            int toplamKalemSayisi = data.Sum(x => x.BekleyenSiparisKalemiSayisi);

            decimal toplamMiktar = data.Sum(x => x.ToplamMiktar);
            decimal toplamSevkEdilen = data.Sum(x => x.SevkEdilenMiktar);
            decimal toplamKalan = data.Sum(x => x.KalanMiktar);
            decimal toplamTL = data.Sum(x => x.BekleyenTutarTL);
            decimal toplamEUR = data.Sum(x => x.BekleyenTutarEUR);

            int ortalamaGecenGun = data.Count > 0
                ? Convert.ToInt32(Math.Round(data.Average(x => x.OrtalamaGecenGun), 0))
                : 0;

            sb.Append("<div class='summary'>");
            sb.Append("Cari Sayısı: <b>" + toplamCariSayisi.ToString("N0") + "</b>");
            sb.Append(" | Bekleyen Sipariş Sayısı: <b>" + toplamSiparisSayisi.ToString("N0") + "</b>");
            sb.Append(" | Bekleyen Kalem Sayısı: <b>" + toplamKalemSayisi.ToString("N0") + "</b>");
            sb.Append(" | Bekleyen Tutar TL: <b>" + toplamTL.ToString("N2") + "</b>");
            sb.Append(" | Bekleyen Tutar EUR: <b>" + toplamEUR.ToString("N2") + "</b>");
            sb.Append("</div>");

            sb.Append("<table>");
            sb.Append("<tr>");
            sb.Append("<th>Cari Hesap Kodu</th>");
            sb.Append("<th>Cari Hesap Ünvanı</th>");
            sb.Append("<th>Bekleyen Sipariş</th>");
            sb.Append("<th>Bekleyen Kalem</th>");
            sb.Append("<th>Toplam Miktar</th>");
            sb.Append("<th>Sevk Edilen</th>");
            sb.Append("<th>Kalan Miktar</th>");
            sb.Append("<th>Bekleyen Tutar TL</th>");
            sb.Append("<th>Bekleyen Tutar EUR</th>");
            sb.Append("<th>Ort. Geçen Gün</th>");
            sb.Append("</tr>");

            foreach (BekleyenSiparisDto item in data.OrderByDescending(x => x.BekleyenTutarTL))
            {
                sb.Append("<tr>");
                sb.Append("<td>" + HtmlEncode(item.CariHesapKodu) + "</td>");
                sb.Append("<td>" + HtmlEncode(item.CariHesapUnvani) + "</td>");
                sb.Append("<td class='num'>" + item.BekleyenSiparisSayisi.ToString("N0") + "</td>");
                sb.Append("<td class='num'>" + item.BekleyenSiparisKalemiSayisi.ToString("N0") + "</td>");
                sb.Append("<td class='num'>" + item.ToplamMiktar.ToString("N2") + "</td>");
                sb.Append("<td class='num'>" + item.SevkEdilenMiktar.ToString("N2") + "</td>");
                sb.Append("<td class='num'>" + item.KalanMiktar.ToString("N2") + "</td>");
                sb.Append("<td class='num'>" + item.BekleyenTutarTL.ToString("N2") + "</td>");
                sb.Append("<td class='num'>" + item.BekleyenTutarEUR.ToString("N2") + "</td>");
                sb.Append("<td class='num'>" + item.OrtalamaGecenGun.ToString("N0") + "</td>");
                sb.Append("</tr>");
            }

            sb.Append("<tr class='total-row'>");
            sb.Append("<td colspan='2'>TOPLAM</td>");
            sb.Append("<td class='num'>" + toplamSiparisSayisi.ToString("N0") + "</td>");
            sb.Append("<td class='num'>" + toplamKalemSayisi.ToString("N0") + "</td>");
            sb.Append("<td class='num'>" + toplamMiktar.ToString("N2") + "</td>");
            sb.Append("<td class='num'>" + toplamSevkEdilen.ToString("N2") + "</td>");
            sb.Append("<td class='num'>" + toplamKalan.ToString("N2") + "</td>");
            sb.Append("<td class='num'>" + toplamTL.ToString("N2") + "</td>");
            sb.Append("<td class='num'>" + toplamEUR.ToString("N2") + "</td>");
            sb.Append("<td class='num'>" + ortalamaGecenGun.ToString("N0") + "</td>");
            sb.Append("</tr>");

            sb.Append("</table>");
        }

        private string CreateCombinedExcelFile(List<CompanyReportData> reports)
        {
            string fileName = "BekleyenSatisSiparisleri_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xlsx";
            string filePath = Path.Combine(Path.GetTempPath(), fileName);

            using (XLWorkbook workbook = new XLWorkbook())
            {
                foreach (CompanyReportData report in reports)
                {
                    string sheetName = MakeSafeSheetName(report.Job.DisplayName);
                    AddCompanyWorksheet(workbook, sheetName, report.Data ?? new List<BekleyenSiparisDto>());
                }

                workbook.SaveAs(filePath);
            }

            return filePath;
        }

        private void AddCompanyWorksheet(XLWorkbook workbook, string sheetName, List<BekleyenSiparisDto> data)
        {
            var ws = workbook.Worksheets.Add(sheetName);

            ws.Cell(1, 1).Value = "Cari Hesap Kodu";
            ws.Cell(1, 2).Value = "Cari Hesap Ünvanı";
            ws.Cell(1, 3).Value = "Bekleyen Sipariş Sayısı";
            ws.Cell(1, 4).Value = "Bekleyen Sipariş Kalemi Sayısı";
            ws.Cell(1, 5).Value = "Toplam Miktar";
            ws.Cell(1, 6).Value = "Sevk Edilen Miktar";
            ws.Cell(1, 7).Value = "Kalan Miktar";
            ws.Cell(1, 8).Value = "Bekleyen Tutar TL";
            ws.Cell(1, 9).Value = "Bekleyen Tutar EUR";
            ws.Cell(1, 10).Value = "Ortalama Geçen Gün";

            ws.Range(1, 1, 1, 10).Style.Font.Bold = true;
            ws.Range(1, 1, 1, 10).Style.Fill.BackgroundColor = XLColor.LightGray;

            int row = 2;

            foreach (BekleyenSiparisDto item in data.OrderByDescending(x => x.BekleyenTutarTL))
            {
                ws.Cell(row, 1).Value = item.CariHesapKodu;
                ws.Cell(row, 2).Value = item.CariHesapUnvani;
                ws.Cell(row, 3).Value = item.BekleyenSiparisSayisi;
                ws.Cell(row, 4).Value = item.BekleyenSiparisKalemiSayisi;
                ws.Cell(row, 5).Value = item.ToplamMiktar;
                ws.Cell(row, 6).Value = item.SevkEdilenMiktar;
                ws.Cell(row, 7).Value = item.KalanMiktar;
                ws.Cell(row, 8).Value = item.BekleyenTutarTL;
                ws.Cell(row, 9).Value = item.BekleyenTutarEUR;
                ws.Cell(row, 10).Value = item.OrtalamaGecenGun;

                row++;
            }

            int totalRow = row;

            ws.Cell(totalRow, 1).Value = "TOPLAM";
            ws.Range(totalRow, 1, totalRow, 2).Merge();

            ws.Cell(totalRow, 3).Value = data.Sum(x => x.BekleyenSiparisSayisi);
            ws.Cell(totalRow, 4).Value = data.Sum(x => x.BekleyenSiparisKalemiSayisi);
            ws.Cell(totalRow, 5).Value = data.Sum(x => x.ToplamMiktar);
            ws.Cell(totalRow, 6).Value = data.Sum(x => x.SevkEdilenMiktar);
            ws.Cell(totalRow, 7).Value = data.Sum(x => x.KalanMiktar);
            ws.Cell(totalRow, 8).Value = data.Sum(x => x.BekleyenTutarTL);
            ws.Cell(totalRow, 9).Value = data.Sum(x => x.BekleyenTutarEUR);
            ws.Cell(totalRow, 10).Value = data.Count > 0
                ? Convert.ToInt32(Math.Round(data.Average(x => x.OrtalamaGecenGun), 0))
                : 0;

            ws.Range(totalRow, 1, totalRow, 10).Style.Font.Bold = true;
            ws.Range(totalRow, 1, totalRow, 10).Style.Fill.BackgroundColor = XLColor.LightGray;

            ws.Columns(3, 4).Style.NumberFormat.Format = "#,##0";
            ws.Columns(5, 9).Style.NumberFormat.Format = "#,##0.00";
            ws.Column(10).Style.NumberFormat.Format = "#,##0";

            ws.SheetView.FreezeRows(1);
            ws.Columns().AdjustToContents();
        }

        private void SendCombinedMail(List<CompanyReportData> reports, string body, string excelPath)
        {
            string from = ConfigurationManager.AppSettings["ManagementMailFrom"];
            string to = ConfigurationManager.AppSettings["ManagementMailTo"];
            string bcc = ConfigurationManager.AppSettings["ManagementMailBcc"];

            string subjectTemplate = ConfigurationManager.AppSettings["ManagementMailSubject"]
                ?? "Bekleyen Satış Siparişleri Yönetim Raporu - {Tarih}";

            string subject = subjectTemplate.Replace("{Tarih}", DateTime.Now.ToString("dd.MM.yyyy"));

            string smtpHost = ConfigurationManager.AppSettings["SmtpHost"];
            int smtpPort = Convert.ToInt32(ConfigurationManager.AppSettings["SmtpPort"]);
            string smtpUser = ConfigurationManager.AppSettings["SmtpUser"];
            string smtpPassword = ConfigurationManager.AppSettings["SmtpPassword"];
            bool enableSsl = Convert.ToBoolean(ConfigurationManager.AppSettings["EnableSsl"]);

            using (MailMessage mail = new MailMessage())
            {
                mail.From = new MailAddress(from);

                if (!string.IsNullOrWhiteSpace(to))
                {
                    foreach (var address in to.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        if (!string.IsNullOrWhiteSpace(address))
                            mail.To.Add(address.Trim());
                    }
                }

                if (!string.IsNullOrWhiteSpace(bcc))
                {
                    foreach (var address in bcc.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        if (!string.IsNullOrWhiteSpace(address))
                            mail.Bcc.Add(address.Trim());
                    }
                }

                mail.Subject = subject;
                mail.Body = body;
                mail.IsBodyHtml = true;

                if (!string.IsNullOrWhiteSpace(excelPath) && File.Exists(excelPath))
                {
                    mail.Attachments.Add(new Attachment(excelPath));
                }

                using (SmtpClient smtp = new SmtpClient(smtpHost, smtpPort))
                {
                    smtp.Credentials = new NetworkCredential(smtpUser, smtpPassword);
                    smtp.EnableSsl = enableSsl;
                    smtp.Send(mail);
                }
            }
        }

        private void WriteSqlLog(string jobName, string status, bool success, string detail)
        {
            try
            {
                ConnectionStringSettings cs = ConfigurationManager.ConnectionStrings["LogDb"];

                if (cs == null || string.IsNullOrWhiteSpace(cs.ConnectionString))
                {
                    WriteLog("ERROR", "SQLLOG", "LogDb connection string bulunamadı.");
                    return;
                }

                using (SqlConnection conn = new SqlConnection(cs.ConnectionString))
                using (SqlCommand cmd = new SqlCommand(@"
INSERT INTO dbo.YonetimServiceLog
(
    LogDate,
    JobName,
    Status,
    Success,
    Detail,
    MachineName,
    ServiceName
)
VALUES
(
    GETDATE(),
    @JobName,
    @Status,
    @Success,
    @Detail,
    @MachineName,
    @ServiceName
);", conn))
                {
                    cmd.Parameters.AddWithValue("@JobName", jobName ?? "");
                    cmd.Parameters.AddWithValue("@Status", status ?? "");
                    cmd.Parameters.AddWithValue("@Success", success);
                    cmd.Parameters.AddWithValue("@Detail", string.IsNullOrWhiteSpace(detail) ? (object)DBNull.Value : detail);
                    cmd.Parameters.AddWithValue("@MachineName", Environment.MachineName);
                    cmd.Parameters.AddWithValue("@ServiceName", this.ServiceName);

                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                WriteLog("ERROR", "SQLLOG", "SQL log yazılamadı. Job: " + jobName + " | Status: " + status + " | Hata: " + ex);
            }
        }

        private void WriteLog(string message)
        {
            WriteLog("INFO", "GENERAL", message);
        }

        private void WriteLog(string level, string source, string message)
        {
            try
            {
                string directory = Path.GetDirectoryName(_logPath);

                if (!Directory.Exists(directory))
                    Directory.CreateDirectory(directory);

                string logLine = string.Format(
                    "{0} | {1,-5} | {2} | {3}{4}",
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    level,
                    source,
                    message,
                    Environment.NewLine);

                File.AppendAllText(_logPath, logLine, Encoding.UTF8);
            }
            catch
            {
            }
        }

        private string HtmlEncode(string value)
        {
            return WebUtility.HtmlEncode(value ?? "");
        }

        private string MakeSafeFileName(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return "Unknown";

            foreach (char c in Path.GetInvalidFileNameChars())
            {
                value = value.Replace(c, '_');
            }

            return value;
        }

        private string MakeSafeSheetName(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return "Sayfa";

            foreach (char c in new[] { '\\', '/', '*', '[', ']', ':', '?' })
            {
                value = value.Replace(c, '_');
            }

            if (value.Length > 31)
                value = value.Substring(0, 31);

            return value;
        }
    }
}