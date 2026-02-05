using ClosedXML.Excel;
using HtmlAgilityPack;
using System.Text.RegularExpressions;

class Program
{
    private static readonly HttpClient httpClient = new HttpClient
    {
        BaseAddress = new Uri("https://sevenforce.ru"),
        Timeout = TimeSpan.FromSeconds(30)
    };

    static async Task Main(string[] args)
    {
        httpClient.DefaultRequestHeaders.UserAgent.ParseAdd("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36");

        var dataList = new List<TuningData>();

        Console.WriteLine("Парсинг каталога chip-tuning...");

        var brands = await GetBrandsAsync();
        foreach (var brand in brands)
        {
            Console.WriteLine($"\nМарка: {brand.Name}");

            var models = await GetModelsAsync(brand.Url);
            foreach (var model in models)
            {
                Console.WriteLine($"  Модель: {model.Name}");

                var generations = await GetGenerationsAsync(model.Url);
                foreach (var gen in generations)
                {
                    Console.WriteLine($"    Поколение: {gen.Generations}");

                    var engines = await GetEnginesAsync(gen.Url);
                    foreach (var eng in engines)
                    {
                        Console.WriteLine($"      Двигатель: {eng.DisplayName}");

                        var tuningData = await ParseEnginePageAsync(eng.Url, brand.Name, model.Name, gen.Generations, eng.DisplayName);
                        dataList.AddRange(tuningData);

                        await Task.Delay(1000); // Задержка
                    }
                    await Task.Delay(2000);
                }
                await Task.Delay(3000);
            }
            await Task.Delay(5000);
        }

        SaveToExcel(dataList, "ChipTuningParsed.xlsx");
        Console.WriteLine($"\nГотово. {dataList.Count} записей сохранено в ChipTuningParsed.xlsx");
    }

    static async Task<List<Brand>> GetBrandsAsync()
    {
        var doc = await LoadDocumentAsync("/chip-tuning");
        var nodes = doc.DocumentNode.SelectNodes("//a[contains(@class, 'item') and contains(@class, 'col-') and contains(@class, 'p-3')]");

        var list = new List<Brand>();
        if (nodes != null)
        {
            foreach (var a in nodes)
            {
                string href = a.GetAttributeValue("href", null);
                string name = a.SelectSingleNode(".//span[contains(@class, 'name')]")?.InnerText.Trim();
                if (!string.IsNullOrEmpty(href) && !string.IsNullOrEmpty(name))
                {
                    list.Add(new Brand { Name = name, Url = href });
                }
            }
        }
        return list;
    }

    static async Task<List<Model>> GetModelsAsync(string brandUrl)
    {
        var doc = await LoadDocumentAsync(brandUrl);
        var nodes = doc.DocumentNode.SelectNodes("//a[contains(@class, 'item') and contains(@class, 'col-') and contains(@class, 'p-3')]");

        var list = new List<Model>();
        if (nodes != null)
        {
            foreach (var a in nodes)
            {
                string href = a.GetAttributeValue("href", null);
                string name = a.SelectSingleNode(".//span[contains(@class, 'name')]")?.InnerText.Trim();
                if (!string.IsNullOrEmpty(href) && !string.IsNullOrEmpty(name))
                {
                    list.Add(new Model { Name = name, Url = href });
                }
            }
        }
        return list;
    }

    static async Task<List<Generation>> GetGenerationsAsync(string modelUrl)
    {
        var doc = await LoadDocumentAsync(modelUrl);
        var nodes = doc.DocumentNode.SelectNodes("//a[contains(@class, 'table-row')]");

        var list = new List<Generation>();
        if (nodes != null)
        {
            foreach (var a in nodes)
            {
                string href = a.GetAttributeValue("href", null);
                string genText = a.InnerText.Trim();
                if (!string.IsNullOrEmpty(href) && !string.IsNullOrEmpty(genText))
                {
                    list.Add(new Generation { Generations = genText, Url = href });
                }
            }
        }
        return list;
    }

    static async Task<List<Engine>> GetEnginesAsync(string genUrl)
    {
        var doc = await LoadDocumentAsync(genUrl);
        var nodes = doc.DocumentNode.SelectNodes("//a[contains(@class, 'table-row') and contains(@href, '/chip-tuning/')]");

        var list = new List<Engine>();
        if (nodes != null)
        {
            foreach (var a in nodes)
            {
                string href = a.GetAttributeValue("href", null);
                string mod = a.SelectSingleNode(".//span[contains(@class, 'mod')]")?.InnerText.Trim() ?? a.InnerText.Trim();
                if (!string.IsNullOrEmpty(href) && !string.IsNullOrEmpty(mod))
                {
                    list.Add(new Engine { DisplayName = mod, Url = href });
                }
            }
        }
        return list;
    }

    static async Task<List<TuningData>> ParseEnginePageAsync(string engineUrl, string brand, string model, string generation, string engine)
    {
        var doc = await LoadDocumentAsync(engineUrl);
        var data = new List<TuningData>();

        // Топливо из h2
        string h2Text = doc.DocumentNode.SelectSingleNode("//h2")?.InnerText.Trim() ?? "";
        string fuel = h2Text.Contains("дизель") ? "дизель" : "бензин";

        // Объём
        string volumeRaw = doc.DocumentNode.SelectSingleNode("//div[contains(@class, 'table-row')]//div[contains(text(), 'Объём двигателя')]/following-sibling::div[1]")?.InnerText.Trim() ?? "";
        int? displacement = ParseNumber(volumeRaw);

        // Оборудование (коробка) — если есть, иначе null
        string gearbox = doc.DocumentNode.SelectSingleNode("//*[contains(text(), 'Коробка')]/following-sibling::*[1]")?.InnerText.Trim() ?? null;

        // Stages
        var stageButtons = doc.DocumentNode.SelectNodes("//button[contains(@data-tab, '.stages-tabs')]");
        int stageCount = stageButtons?.Count ?? 1;

        for (int i = 1; i <= stageCount; i++)
        {
            string stage = $"Stage {i}";

            // Таблица параметров для этого stage (все таблицы похожи, но по номеру)
            var table = doc.DocumentNode.SelectSingleNode($"//div[contains(@class, 'grid-stage-{i}')]//div[contains(@class, 'table')] | //div[contains(@class, 'table')]");

            int? powerBefore = null, powerAfter = null, torqueBefore = null, torqueAfter = null;
            decimal? accelBefore = null, accelAfter = null;

            var rows = table?.SelectNodes(".//div[contains(@class, 'table-row')]");
            if (rows != null)
            {
                foreach (var row in rows)
                {
                    var cells = row.SelectNodes(".//div[contains(@class, 'col-')]");
                    if (cells == null || cells.Count < 4) continue;

                    string param = cells[0].InnerText.Trim().ToLower();
                    string before = cells[1].InnerText.Trim();
                    string after = cells[2].InnerText.Trim();

                    if (param.Contains("мощность"))
                    {
                        powerBefore = ParseNumber(before);
                        powerAfter = ParseNumber(after);
                    }
                    else if (param.Contains("крутящий момент"))
                    {
                        torqueBefore = ParseNumber(before);
                        torqueAfter = ParseNumber(after);
                    }
                    else if (param.Contains("0-100"))
                    {
                        accelBefore = ParseTime(before);
                        accelAfter = ParseTime(after);
                    }
                }
            }

            // Цена stage (из .price-block > .price.total)
            string priceRaw = doc.DocumentNode.SelectSingleNode("//span[contains(@class, 'price total')]")?.InnerText.Trim() ?? "";
            int? price = ParseNumber(priceRaw);

            data.Add(new TuningData
            {
                Brand = brand,
                Model = model,
                Generation = generation,
                Engine = engine,
                Section = stage,
                PowerBefore = powerBefore,
                PowerAfter = powerAfter,
                TorqueBefore = torqueBefore,
                TorqueAfter = torqueAfter,
                AccelBefore = accelBefore,
                AccelAfter = accelAfter,
                Price = price,
                Fuel = fuel,
                Displacement = displacement,
                Gearbox = gearbox
            });
        }

        // Доп.опции (из table.options-table)
        var optRows = doc.DocumentNode.SelectNodes("//table[contains(@class, 'options-table')]//tr[position() > 1 and not(contains(td, 'Рассчет'))]");
        if (optRows != null)
        {
            foreach (var row in optRows)
            {
                var cells = row.SelectNodes("td");
                if (cells == null || cells.Count < 3) continue;

                string optName = cells[0].InnerText.Trim();
                string optDesc = cells[1].InnerText.Trim();
                string priceRaw = cells[2].InnerText.Trim().Replace(" <i class=\"fas fa-ruble-sign\"></i>", "").Replace(" ", "");

                int? optPrice = ParseNumber(priceRaw);

                data.Add(new TuningData
                {
                    Brand = brand,
                    Model = model,
                    Generation = generation,
                    Engine = engine,
                    Section = "Допопция",
                    OptionName = optName,
                    OptionDesc = optDesc,
                    Price = optPrice,
                    Fuel = fuel,
                    Displacement = displacement,
                    Gearbox = gearbox
                });
            }
        }

        return data;
    }

    static int? ParseNumber(string text)
    {
        string digits = Regex.Replace(text ?? "", @"[^\d]", "");
        return int.TryParse(digits, out int num) ? num : null;
    }

    static decimal? ParseTime(string text)
    {
        string cleaned = Regex.Replace(text ?? "", @"[^\d\.,]", "").Replace(",", ".");
        return decimal.TryParse(cleaned, out decimal dec) ? dec : null;
    }

    static async Task<HtmlDocument> LoadDocumentAsync(string relativeUrl)
    {
        try
        {
            string html = await httpClient.GetStringAsync(relativeUrl);
            var doc = new HtmlDocument();
            doc.LoadHtml(html);
            return doc;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Ошибка: {ex.Message}");
            return new HtmlDocument();
        }
    }

    static void SaveToExcel(List<TuningData> data, string filePath)
    {
        using (var workbook = new XLWorkbook())
        {
            var worksheet = workbook.Worksheets.Add("Data");

            // Заголовки
            worksheet.Cell(1, 1).Value = "Марка";
            worksheet.Cell(1, 2).Value = "Модель";
            worksheet.Cell(1, 3).Value = "Годы (поколения)";
            worksheet.Cell(1, 4).Value = "Мотор";
            worksheet.Cell(1, 5).Value = "Название раздела";
            worksheet.Cell(1, 6).Value = "Мощность до";
            worksheet.Cell(1, 7).Value = "Мощность после";
            worksheet.Cell(1, 8).Value = "Крутящий момент до";
            worksheet.Cell(1, 9).Value = "Крутящий момент после";
            worksheet.Cell(1, 10).Value = "0-100 км/ч до";
            worksheet.Cell(1, 11).Value = "0-100 км/ч после";
            worksheet.Cell(1, 12).Value = "Название доп. опции";
            worksheet.Cell(1, 13).Value = "Описание доп. опции";
            worksheet.Cell(1, 14).Value = "Цена";
            worksheet.Cell(1, 15).Value = "Топливо";
            worksheet.Cell(1, 16).Value = "Смещение";
            worksheet.Cell(1, 17).Value = "Оборудование";

            int row = 2;
            foreach (var item in data)
            {
                worksheet.Cell(row, 1).Value = item.Brand;
                worksheet.Cell(row, 2).Value = item.Model;
                worksheet.Cell(row, 3).Value = item.Generation;
                worksheet.Cell(row, 4).Value = item.Engine;
                worksheet.Cell(row, 5).Value = item.Section;
                worksheet.Cell(row, 6).Value = item.PowerBefore;
                worksheet.Cell(row, 7).Value = item.PowerAfter;
                worksheet.Cell(row, 8).Value = item.TorqueBefore;
                worksheet.Cell(row, 9).Value = item.TorqueAfter;
                worksheet.Cell(row, 10).Value = item.AccelBefore;
                worksheet.Cell(row, 11).Value = item.AccelAfter;
                worksheet.Cell(row, 12).Value = item.OptionName;
                worksheet.Cell(row, 13).Value = item.OptionDesc;
                worksheet.Cell(row, 14).Value = item.Price;
                worksheet.Cell(row, 15).Value = item.Fuel;
                worksheet.Cell(row, 16).Value = item.Displacement;
                worksheet.Cell(row, 17).Value = item.Gearbox ?? "не указана";
                row++;
            }

            workbook.SaveAs(filePath);
        }
    }
}

class Brand
{
    public string Name { get; set; }
    public string Url { get; set; }
}

class Model
{
    public string Name { get; set; }
    public string Url { get; set; }
}

class Generation
{
    public string Generations { get; set; }
    public string Url { get; set; }
}

class Engine
{
    public string DisplayName { get; set; }
    public string Url { get; set; }
}

class TuningData
{
    public string Brand { get; set; }
    public string Model { get; set; }
    public string Generation { get; set; }
    public string Engine { get; set; }
    public string Section { get; set; }
    public int? PowerBefore { get; set; }
    public int? PowerAfter { get; set; }
    public int? TorqueBefore { get; set; }
    public int? TorqueAfter { get; set; }
    public decimal? AccelBefore { get; set; }
    public decimal? AccelAfter { get; set; }
    public string OptionName { get; set; }
    public string OptionDesc { get; set; }
    public int? Price { get; set; }
    public string Fuel { get; set; }
    public int? Displacement { get; set; }
    public string Gearbox { get; set; }
}