using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;

public static class WriteExample
{
    [STAThread]
    public static void Run()
    {
        var desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
        var docPath = Path.Combine(desktop, "demo_word_interop.docx");

        dynamic? word = null;
        dynamic? doc = null;

        try
        {
            // 1) Crear instancia de Word vía COM (late binding)
            var t = Type.GetTypeFromProgID("Word.Application");
            if (t == null)
            {
                Console.WriteLine("❌ No encontré Microsoft Word instalado.");
                return;
            }

            word = Activator.CreateInstance(t);
            word.Visible = true; // ponlo en false si no quieres ver la UI
            doc = word.Documents.Add();

            // 2) Escribir título en negrita y texto normal
            var sel = word.Selection;
            sel.Font.Bold = 1;
            sel.TypeText("Mi Título Automatizado");
            sel.TypeParagraph();
            sel.Font.Bold = 0;
            sel.TypeText("Este es el contenido del documento escrito con COM (late binding).");

            // 3) Guardar y cerrar
            doc.SaveAs2(docPath);
            doc.Close(false);
            word.Quit(false);

            Console.WriteLine("✅ Documento guardado en: " + docPath);

           // 4) Abrir en Word directamente
            try
            {
                Process.Start(new ProcessStartInfo("winword.exe", $"\"{docPath}\"") { UseShellExecute = true });
            }
            catch
            {
                // Si no encuentra winword.exe, abre con el programa asociado
                Process.Start(new ProcessStartInfo(docPath) { UseShellExecute = true });
            }

            // 5) Abrir también el Explorador seleccionando el archivo
            try
            {
                Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{docPath}\"") { UseShellExecute = true });
            }
            catch { /* ignorar */ }

        }
        catch (Exception ex)
        {
            Console.WriteLine("❌ Error: " + ex.Message);
        }
        finally
        {
            // Liberar COM si quedaron referencias
            SafeRelease(doc);
            SafeRelease(word);
        }
    }

    private static void SafeRelease(object? com)
    {
        try
        {
            if (com != null && Marshal.IsComObject(com))
                Marshal.FinalReleaseComObject(com);
        }
        catch { /* ignore */ }
    }
}
