using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace MyExcel.Services;

/// <summary>
/// Optional bridge to the installed desktop version of Microsoft Excel.
/// VBA project import requires Excel's "Trust access to the VBA project object model" setting.
/// This service never runs a macro unless RunMacro is explicitly requested by the user.
/// </summary>
public static class VbaAutomationService
{
    public static bool IsExcelInstalled()
    {
        try
        {
            return Type.GetTypeFromProgID("Excel.Application") is not null;
        }
        catch
        {
            return false;
        }
    }

    public static void ImportBasModules(string sourceWorkbook, IReadOnlyList<string> basFiles, string outputXlsm)
    {
        if (basFiles.Count == 0)
            throw new ArgumentException("هیچ فایل BAS انتخاب نشده است.", nameof(basFiles));

        EnsureExcelAvailable();
        ValidateWorkbookPath(sourceWorkbook);
        ValidateOutputPath(outputXlsm);

        foreach (var file in basFiles)
        {
            if (!File.Exists(file) || !string.Equals(Path.GetExtension(file), ".bas", StringComparison.OrdinalIgnoreCase))
                throw new FileNotFoundException("فایل BAS معتبر پیدا نشد.", file);
        }

        object? excel = null;
        object? workbooks = null;
        object? workbook = null;
        object? vbProject = null;
        object? components = null;
        try
        {
            var excelType = Type.GetTypeFromProgID("Excel.Application")!;
            excel = Activator.CreateInstance(excelType) ?? throw new InvalidOperationException("اجرای Microsoft Excel ممکن نشد.");
            dynamic app = excel;
            app.Visible = false;
            app.DisplayAlerts = false;
            app.AskToUpdateLinks = false;
            app.EnableEvents = false;
            app.AutomationSecurity = 3; // msoAutomationSecurityForceDisable: do not auto-run workbook macros during import.

            workbooks = app.Workbooks;
            dynamic books = workbooks;
            workbook = books.Open(Path.GetFullPath(sourceWorkbook), 0, false);
            dynamic book = workbook;

            // Excel blocks this unless the user has enabled trusted programmatic access.
            vbProject = book.VBProject;
            dynamic project = vbProject;
            components = project.VBComponents;
            dynamic moduleCollection = components;

            foreach (var file in basFiles)
            {
                object? importedComponent = null;
                try
                {
                    importedComponent = moduleCollection.Import(Path.GetFullPath(file));
                }
                finally
                {
                    ReleaseCom(importedComponent);
                }
            }

            // 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
            book.SaveAs(Path.GetFullPath(outputXlsm), 52);
            book.Close(false);
            workbook = null;
        }
        catch (COMException ex)
        {
            var message = ex.Message;
            if (message.Contains("Programmatic Access", StringComparison.OrdinalIgnoreCase) ||
                message.Contains("VBProject", StringComparison.OrdinalIgnoreCase) || ex.HResult == unchecked((int)0x800A03EC))
            {
                throw new InvalidOperationException(
                    "Excel اجازه دسترسی برنامه به پروژه VBA را نداده است. در Excel از مسیر File > Options > Trust Center > Trust Center Settings > Macro Settings، گزینه Trust access to the VBA project object model را فعال کنید و دوباره تلاش کنید. همچنین ممکن است سیاست امنیتی سازمان این دسترسی را بسته باشد.", ex);
            }
            throw new InvalidOperationException("Excel هنگام واردکردن ماژول BAS خطا داد: " + message, ex);
        }
        finally
        {
            try
            {
                if (workbook is not null)
                {
                    ((dynamic)workbook).Close(false);
                }
            }
            catch { /* Best-effort COM cleanup. */ }

            try
            {
                if (excel is not null)
                    ((dynamic)excel).Quit();
            }
            catch { /* Best-effort COM cleanup. */ }

            ReleaseCom(components);
            ReleaseCom(vbProject);
            ReleaseCom(workbook);
            ReleaseCom(workbooks);
            ReleaseCom(excel);
        }

        if (!File.Exists(outputXlsm))
            throw new IOException("Excel گزارش خطا نداد، اما فایل خروجی XLSM ساخته نشد.");
    }

    public static void RunMacro(string workbookPath, string macroName)
    {
        EnsureExcelAvailable();
        ValidateWorkbookPath(workbookPath);

        if (!string.Equals(Path.GetExtension(workbookPath), ".xlsm", StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("برای اجرای ماکرو، ابتدا فایل را با فرمت XLSM ذخیره کنید.");
        if (string.IsNullOrWhiteSpace(macroName) || !Regex.IsMatch(macroName, @"^[A-Za-z_][A-Za-z0-9_.]*$"))
            throw new ArgumentException("نام ماکرو معتبر نیست. فقط حروف انگلیسی، عدد، نقطه و زیرخط مجاز است.", nameof(macroName));

        object? excel = null;
        object? workbooks = null;
        object? workbook = null;
        try
        {
            var excelType = Type.GetTypeFromProgID("Excel.Application")!;
            excel = Activator.CreateInstance(excelType) ?? throw new InvalidOperationException("اجرای Microsoft Excel ممکن نشد.");
            dynamic app = excel;
            app.Visible = true;
            app.DisplayAlerts = true;
            app.EnableEvents = false; // Skip Workbook_Open before the user-requested macro.
            workbooks = app.Workbooks;
            dynamic books = workbooks;
            workbook = books.Open(Path.GetFullPath(workbookPath), 0, false);
            app.EnableEvents = true; // Re-enable events for the explicitly requested macro.
            var qualifiedName = $"'{Path.GetFileName(workbookPath)}'!{macroName}";
            app.Run(qualifiedName);
            ((dynamic)workbook).Save();
            ((dynamic)workbook).Close(false);
            workbook = null;
        }
        finally
        {
            try
            {
                if (workbook is not null)
                    ((dynamic)workbook).Close(false);
            }
            catch { /* Best-effort cleanup after a failed macro. */ }
            try
            {
                if (excel is not null)
                    ((dynamic)excel).Quit();
            }
            catch { /* Best-effort cleanup after a failed macro. */ }
            ReleaseCom(workbook);
            ReleaseCom(workbooks);
            ReleaseCom(excel);
        }
    }

    private static void EnsureExcelAvailable()
    {
        if (!IsExcelInstalled())
            throw new InvalidOperationException("برای واردکردن یا اجرای VBA باید نسخه دسکتاپ Microsoft Excel روی همین ویندوز نصب باشد.");
    }

    private static void ValidateWorkbookPath(string path)
    {
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            throw new FileNotFoundException("فایل اکسل پیدا نشد.", path);
    }

    private static void ValidateOutputPath(string path)
    {
        if (string.IsNullOrWhiteSpace(path) || !string.Equals(Path.GetExtension(path), ".xlsm", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("مسیر خروجی باید پسوند .xlsm داشته باشد.", nameof(path));
        var directory = Path.GetDirectoryName(Path.GetFullPath(path));
        if (string.IsNullOrEmpty(directory) || !Directory.Exists(directory))
            throw new DirectoryNotFoundException("پوشهٔ مقصد فایل XLSM وجود ندارد.");
    }

    private static void ReleaseCom(object? value)
    {
        if (value is not null && Marshal.IsComObject(value))
        {
            try { Marshal.FinalReleaseComObject(value); }
            catch { /* Ignore cleanup errors. */ }
        }
    }
}
