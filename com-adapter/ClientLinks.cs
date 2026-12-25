using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;

namespace OfficeComutator;

/// <summary>Par cette interface, Windows dit à un objet qu'une application cliente le garde, puis le lâche.</summary>
[ComImport, Guid("00000019-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IExternalConnection
{
    [PreserveSig]
    int AddConnection(int kind, int reserved);

    [PreserveSig]
    int ReleaseConnection(int kind, int reserved, [MarshalAs(UnmanagedType.Bool)] bool closesLast);
}

/// <summary>Un objet que l'application cliente peut garder. Ce programme continue tant qu'elle en garde un.</summary>
public abstract class LinkedObject : IExternalConnection
{
    int IExternalConnection.AddConnection(int kind, int reserved)
    {
        return ClientLinks.Add();
    }

    int IExternalConnection.ReleaseConnection(int kind, int reserved, bool closesLast)
    {
        return ClientLinks.Release();
    }
}

/// <summary>Suit les liens de l'application cliente avec tous les objets de ce processus.</summary>
static class ClientLinks
{
    // Numéros des programmes qui ont fait un appel et qui tournent encore. L'application cliente peut avoir donné un
    // objet à un autre programme.
    static readonly HashSet<int> callers = new HashSet<int>();
    static int count;

    /// <summary>L'application cliente a lâché tous ses objets, ou elle a disparu.</summary>
    public static readonly ManualResetEvent Lost = new ManualResetEvent(false);

    public static int Add()
    {
        return Interlocked.Increment(ref count);
    }

    public static int Release()
    {
        int left = Interlocked.Decrement(ref count);
        if (left == 0)
        {
            Lost.Set();
        }
        return left;
    }

    /// <summary>
    /// Guette la fin du programme qui fait l'appel en cours. Quand il est tué, Windows met jusqu'à six minutes à rompre
    /// ses liens.
    /// </summary>
    public static void WatchCaller()
    {
        I_RpcBindingInqLocalClientPID(IntPtr.Zero, out int caller);
        lock (callers)
        {
            if (callers.Add(caller))
            {
                new Thread(() => WaitForEnd(caller)) { IsBackground = true }.Start();
            }
        }
    }

    static void WaitForEnd(int caller)
    {
        try
        {
            Process.GetProcessById(caller).WaitForExit();
        }
        catch (ArgumentException)
        {
            // Il s'est arrêté aussitôt.
        }
        catch (Win32Exception)
        {
            // Programme inconnu ou protégé : il reste dans la liste, et seul Windows dira sa fin.
            return;
        }
        lock (callers)
        {
            callers.Remove(caller);
            if (callers.Count == 0)
            {
                Lost.Set();
            }
        }
    }

    [DllImport("rpcrt4.dll")]
    static extern int I_RpcBindingInqLocalClientPID(IntPtr binding, out int process);
}
