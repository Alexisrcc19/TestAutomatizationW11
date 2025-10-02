using System;
using System.Threading;
using FlaUI.Core;
using FlaUI.Core.AutomationElements;
using FlaUI.Core.Input;
using FlaUI.UIA3;

public static class CalcExample
{
    public static void Run()
    {
        const string CalcAppId = "Microsoft.WindowsCalculator_8wekyb3d8bbwe!App";
        Application app = null;

        try
        {
            app = Application.LaunchStoreApp(CalcAppId);
        }
        catch
        {
            System.Diagnostics.Process.Start("calc.exe");
            Thread.Sleep(1200);
            app = TryAttach("Calculator") ?? TryAttach("Calculadora");
            if (app == null) { Console.WriteLine("No pude adjuntarme a Calculadora."); return; }
        }

        using var automation = new UIA3Automation();
        var window = app.GetMainWindow(automation, TimeSpan.FromSeconds(5));
        if (window == null) { Console.WriteLine("No encontré la ventana."); return; }

        window.Focus();
        Thread.Sleep(250);

        Click(window, "num1Button");
        Click(window, "num2Button");
        Click(window, "num3Button");
        Click(window, "plusButton");
        Click(window, "num4Button");
        Click(window, "num5Button");
        Click(window, "num6Button");
        Click(window, "equalButton");

        var result = window.FindFirstDescendant(c => c.ByAutomationId("CalculatorResults"))?.AsLabel()?.Text ?? "(sin texto)";
        Console.WriteLine("Resultado mostrado: " + result);

        Thread.Sleep(1200);
        try { app.Close(); } catch { }
    }

    static void Click(Window win, string id)
    {
        var b = win.FindFirstDescendant(c => c.ByAutomationId(id))?.AsButton();
        b?.Invoke();
        Thread.Sleep(120);
    }

    static Application TryAttach(string procName)
    {
        try { return Application.Attach(procName); } catch { return null; }
    }
}
