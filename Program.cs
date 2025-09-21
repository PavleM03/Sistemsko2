using System.Net;
using System.Text;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

public class WebServer
{
    private static readonly Dictionary<string, byte[]> _cache = new Dictionary<string, byte[]>();
    private static readonly SemaphoreSlim _cacheLock = new SemaphoreSlim(1, 1);
    private static readonly SemaphoreSlim _concurrencyLimiter = new SemaphoreSlim(10);

    public static async Task Main()
    {
        HttpListener listener = new HttpListener();
        listener.Prefixes.Add("http://localhost:5050/");
        listener.Start();

        Console.WriteLine("Server je pokrenut na adresi http://localhost:5050/");

        while (true)
        {
            HttpListenerContext context = await listener.GetContextAsync();
            _ = ProcessRequestAsync(context);
        }
    }

    private static async Task ProcessRequestAsync(HttpListenerContext context)
    {
        await _concurrencyLimiter.WaitAsync();

        string fileName = string.Empty;

        try
        {
            HttpListenerRequest request = context.Request;
            HttpListenerResponse response = context.Response;
            fileName = Path.GetFileName(request.Url!.LocalPath);

            byte[]? responseData = null;

            await _cacheLock.WaitAsync();
            try
            {
                if (_cache.ContainsKey(fileName))
                {
                    responseData = _cache[fileName];
                }
            }
            finally
            {
                _cacheLock.Release();
            }
            
            if (responseData == null)
            {
                string csvFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, fileName);

                if (File.Exists(csvFilePath))
                {
                    string[] csvLines = await File.ReadAllLinesAsync(csvFilePath);
                    
                    responseData = await Task.Run(() => GenerateExcelFromCsv(csvLines));

                    await _cacheLock.WaitAsync();
                    try
                    {
                        _cache[fileName] = responseData;
                    }
                    finally
                    {
                        _cacheLock.Release();
                    }
                }
                else
                {
                    response.StatusCode = (int)HttpStatusCode.NotFound;
                    responseData = Encoding.UTF8.GetBytes($"Greska: Fajl '{fileName}' nije pronadjen.");
                }
            }

            response.ContentLength64 = responseData.Length;
            if (response.StatusCode == (int)HttpStatusCode.OK)
            {
                response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
                response.AddHeader("Content-Disposition", $"attachment; filename={Path.GetFileNameWithoutExtension(fileName)}.xlsx");
            }

            await response.OutputStream.WriteAsync(responseData, 0, responseData.Length);
        }
        catch (Exception)
        {
            try
            {
                context.Response.StatusCode = (int)HttpStatusCode.InternalServerError;
                byte[] errorBytes = Encoding.UTF8.GetBytes("Došlo je do interne greške na serveru.");
                await context.Response.OutputStream.WriteAsync(errorBytes, 0, errorBytes.Length);
            }
            catch {}
        }
        finally
        {
            _concurrencyLimiter.Release();
            context.Response.OutputStream.Close();
        }
    }
    
    private static byte[] GenerateExcelFromCsv(string[] csvLines)
    {
        XSSFWorkbook workbook = new XSSFWorkbook();
        ISheet sheet = workbook.CreateSheet("Podaci");
        for (int i = 0; i < csvLines.Length; i++)
        {
            string[] cells = csvLines[i].Split(',');
            IRow row = sheet.CreateRow(i);
            for (int j = 0; j < cells.Length; j++)
            {
                row.CreateCell(j).SetCellValue(cells[j]);
            }
        }
        using (MemoryStream ms = new MemoryStream())
        {
            workbook.Write(ms);
            return ms.ToArray();
        }
    }
}