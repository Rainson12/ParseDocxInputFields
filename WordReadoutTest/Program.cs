using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Data.Sqlite;
using System.Text;
using DocumentFormat.OpenXml.Office.CustomUI;

namespace WordReadoutTest;

class FormField
{
    public string Title { get; set; }
    public string Tag { get; set; }
    public string Value { get; set; }
}

class Program
{
    static void Main(string[] args)
    {
        string docxPath = "";
        string dbPath = "";

        var fields = ExtractFormFields(docxPath);

        SaveToSqlite(fields, dbPath);

        foreach (var field in fields)
        {
            Console.WriteLine($"Title: {field.Title}, Tag: {field.Tag}, Value: {field.Value}");
        }
    }

    static List<FormField> ExtractFormFields(string filepath)
    {
        var results = new List<FormField>();

        using (WordprocessingDocument doc = WordprocessingDocument.Open(filepath, false))
        {
            var mainPart = doc.MainDocumentPart;
            var sdtElements = mainPart.Document.Descendants<SdtElement>();

            foreach (SdtElement sdt in sdtElements)
            {
                var props = sdt.SdtProperties;
                if (props == null)
                    continue;

                string title = props.GetFirstChild<SdtAlias>()?.Val?.Value;
                string tag = props.GetFirstChild<Tag>()?.Val?.Value;
                string value = "";
                

                // Try to extract value as plain text
                var textElems = sdt.Descendants<Text>().ToList();
                
                // Get Placeholder text
                var placeholder = sdt.SdtProperties
                    ?.GetFirstChild<SdtPlaceholder>()
                    ?.DocPartReference
                    ?.Val?.Value; // This is the docPart id, not actual placeholder text
                string placeholderText = GetPlaceholderText(doc, placeholder);

                if (textElems.Count > 0)
                {
                    value = string.Join(" ", textElems.Select(t => t.Text));
                }

                // if placeholder text equals inputfield text = field is not filled
                if (value == placeholderText)
                    value = "";

                if (!string.IsNullOrEmpty(title) || !string.IsNullOrEmpty(tag))
                {
                    results.Add(new FormField { Title = title, Tag = tag, Value = value });
                }
            }
        }

        return results;
    }
    
    static string GetPlaceholderText(WordprocessingDocument doc, string docPartId)
    {
        if (doc.MainDocumentPart.GlossaryDocumentPart != null && docPartId != null)
        {
            var docPartEntry = doc.MainDocumentPart.GlossaryDocumentPart
                .RootElement.Descendants<DocPart>()
                .FirstOrDefault(d => d.DocPartProperties.DocPartName.Val == docPartId);

            return docPartEntry?.InnerText;
        }
        return null;
    }

    static void SaveToSqlite(List<FormField> fields, string dbPath)
    {
        if (File.Exists(dbPath))
            File.Delete(dbPath);

        using (var connection = new SqliteConnection($"Data Source={dbPath}"))
        {
            connection.Open();
            var createCmd = connection.CreateCommand();
            createCmd.CommandText = @"
                    CREATE TABLE FormFields (
                        Id INTEGER PRIMARY KEY AUTOINCREMENT,
                        Title TEXT,
                        Tag TEXT,
                        Value TEXT
                    );
                ";
            createCmd.ExecuteNonQuery();

            foreach (var field in fields)
            {
                var insertCmd = connection.CreateCommand();
                insertCmd.CommandText = @"
                        INSERT INTO FormFields (Title, Tag, Value)
                        VALUES ($title, $tag, $value)";
                insertCmd.Parameters.AddWithValue("$title", field.Title ?? "");
                insertCmd.Parameters.AddWithValue("$tag", field.Tag ?? "");
                insertCmd.Parameters.AddWithValue("$value", field.Value ?? "");
                insertCmd.ExecuteNonQuery();
            }
        }
    }
}