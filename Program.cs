using System;

class Program
{
    static void Main(string[] args)
    {
        Console.WriteLine("Seleccione qué demo ejecutar:");
        Console.WriteLine("1 = Calculadora");
        Console.WriteLine("2 = Escribir");
        Console.Write("Opción: ");

        var input = Console.ReadLine();

        if (input == "1")
        {
            CalcExample.Run();
        }
        else if (input == "2")
        {
            WriteExample.Run();
        }
        else
        {
            Console.WriteLine("Opción inválida.");
        }
    }
}
