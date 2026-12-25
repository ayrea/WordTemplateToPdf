using System.Text;
using DocxToPdf;
using WordTemplatePopulator;

namespace WordToPdf;

internal static class Program
{
    private const string Usage =
        """
        Usage:
          WordToPdf docx <template.docx> <data.json> <output.docx>               Populate the template only
          WordToPdf pdf  <input.docx> <output.pdf>                               Render a .docx to PDF only
          WordToPdf all  <template.docx> <data.json> <output.docx> <output.pdf>  Populate, then render
          WordToPdf      <template.docx> <data.json> <output.docx> <output.pdf>  Same as 'all'
        """;

    private static int Main(string[] args)
    {
        string command = args.Length > 0 ? args[0].ToLowerInvariant() : "";
        string[] rest = args.Length > 0 ? args[1..] : [];

        // The original form, with no command: four paths.
        if (command is not ("docx" or "pdf" or "all") && args.Length == 4)
        {
            command = "all";
            rest = args;
        }

        int expected = command switch { "docx" => 3, "pdf" => 2, "all" => 4, _ => -1 };
        if (rest.Length != expected)
        {
            Console.Error.WriteLine(Usage);
            return 1;
        }

        try
        {
            switch (command)
            {
                case "docx":
                    Populate(rest[0], rest[1], rest[2]);
                    break;
                case "pdf":
                    Render(rest[0], rest[1]);
                    break;
                case "all":
                    Populate(rest[0], rest[1], rest[2]);
                    Render(rest[2], rest[3]);
                    break;
            }
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"ERROR: {ForConsole(ex.Message)}");
            return 2;
        }
    }

    private static void Populate(string templatePath, string jsonPath, string outDocx)
    {
        var result = TemplatePopulator.Populate(templatePath, jsonPath, outDocx);

        Console.WriteLine($"Loaded {result.ValueCount} value(s) from {jsonPath}");
        foreach (var w in result.Warnings)
            Console.WriteLine($"  WARNING: {ForConsole(w)}");
        Console.WriteLine($"Replaced {result.ReplacedControls} content control(s); created {result.RepeatedItems} repeated item(s).");
        foreach (var name in result.UnmatchedFields)
            Console.WriteLine($"  WARNING: no JSON value for field '{ForConsole(name)}' (left unchanged)");
        foreach (var key in result.UnusedValues)
            Console.WriteLine($"  NOTE: JSON value '{ForConsole(key)}' was not used by any field");
        Console.WriteLine($"Populated Word document written to {outDocx}");
    }

    private static void Render(string docxPath, string pdfPath)
    {
        if (!File.Exists(docxPath)) throw new FileNotFoundException("Word document not found", docxPath);
        PdfConverter.Convert(docxPath, pdfPath);
        Console.WriteLine($"PDF written to {pdfPath}");
    }

    /// <summary>
    /// Makes text from the JSON or the template safe to write to the console: control characters
    /// (including ESC, which starts terminal escape sequences) are shown as \uXXXX instead of being
    /// sent to the terminal, where they could change its title, colours or contents.
    /// </summary>
    private static string ForConsole(string s)
    {
        var sb = new StringBuilder(s.Length);
        foreach (char c in s)
        {
            if (char.IsControl(c) || char.IsSurrogate(c) || c is >= '\u202A' and <= '\u202E' or >= '\u2066' and <= '\u2069')
                sb.Append("\\u").Append(((int)c).ToString("X4"));
            else
                sb.Append(c);
        }
        return sb.ToString();
    }
}
