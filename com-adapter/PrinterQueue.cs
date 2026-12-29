using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace OfficeComutator;

/// <summary>La file d'attente d'une imprimante, telle que Windows la décrit.</summary>
sealed class PrinterQueue : IDisposable
{
    // La liste que Windows tient pour les anciens programmes, avec une valeur par imprimante : « winspool,Ne01: ».
    const string Devices = @"HKEY_CURRENT_USER\Software\Microsoft\Windows NT\CurrentVersion\Devices";

    readonly string printer;
    readonly IntPtr handle;

    public PrinterQueue(string printer)
    {
        this.printer = printer;
        if (!OpenPrinter(printer, out handle, IntPtr.Zero))
        {
            throw new Win32Exception();
        }
    }

    /// <summary>
    /// Les ports de l'imprimante : une adresse, une prise du poste, un fichier ou une question. S'y ajoute celui que
    /// Windows lui donne dans la session, comme « Ne01: ».
    /// </summary>
    public IEnumerable<string> ReadPorts()
    {
        // La description commence par le nom de l'imprimante, puis ses ports.
        const int nameAndPorts = 5;
        string ports = Read(
            (IntPtr memory, int size, out int needed) => GetPrinter(handle, nameAndPorts, memory, size, out needed),
            memory => Marshal.PtrToStringUni(Marshal.ReadIntPtr(memory, IntPtr.Size)) ?? "");
        var device = Registry.GetValue(Devices, printer, null) as string ?? "";
        return ports.Split(',').Concat(device.Split(',').Skip(1));
    }

    /// <summary>
    /// Dit si quelqu'un supprime ce travail. Windows en reçoit alors les pages suivantes, souvent sans rien dire.
    /// </summary>
    public bool IsBeingDeleted(int job)
    {
        // La description commence par le numéro du travail et six textes, puis son état.
        const int basics = 1, state = 7, deleting = 4;
        try
        {
            return Read(
                (IntPtr memory, int size, out int needed) => GetJob(handle, job, basics, memory, size, out needed),
                memory => (Marshal.ReadInt32(memory, state * IntPtr.Size) & deleting) != 0);
        }
        catch (Win32Exception)
        {
            // Il n'est pas encore dans la file, ou il en est déjà sorti.
            return false;
        }
    }

    public void Dispose()
    {
        ClosePrinter(handle);
    }

    static T Read<T>(Describe describe, Func<IntPtr, T> read)
    {
        // Le premier appel donne la taille à réserver.
        describe(IntPtr.Zero, 0, out int size);
        IntPtr memory = Marshal.AllocHGlobal(size);
        try
        {
            if (!describe(memory, size, out _))
            {
                throw new Win32Exception();
            }
            return read(memory);
        }
        finally
        {
            Marshal.FreeHGlobal(memory);
        }
    }

    delegate bool Describe(IntPtr memory, int size, out int needed);

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool OpenPrinter(string printer, out IntPtr handle, IntPtr defaults);

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, EntryPoint = "GetPrinterW", SetLastError = true)]
    static extern bool GetPrinter(IntPtr handle, int level, IntPtr description, int size, out int needed);

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, EntryPoint = "GetJobW", SetLastError = true)]
    static extern bool GetJob(IntPtr handle, int job, int level, IntPtr description, int size, out int needed);

    [DllImport("winspool.drv")]
    static extern bool ClosePrinter(IntPtr handle);
}
