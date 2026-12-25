using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace OfficeComutator;

/// <summary>
/// Le parcours que « For Each » fait des documents ouverts. Comme dans Word, un document ouvert entre-temps n'y entre
/// que si l'application cliente reprend du début, et un document fermé entre-temps est sauté.
/// </summary>
[ClassInterface(ClassInterfaceType.None)]
public sealed class DocumentWalk : LinkedObject, IEnumVARIANT
{
    const int Ok = 0;
    const int Fewer = 1;

    readonly IEnumerable<WordDocument> opened;
    WordDocument[] documents;
    int place;

    internal DocumentWalk(IEnumerable<WordDocument> opened)
    {
        this.opened = opened;
        documents = opened.ToArray();
    }

    int IEnumVARIANT.Next(int count, object[] items, IntPtr taken)
    {
        return Answer("Next", () => Advance(count, taken, (document, i) => items[i] = new DispatchWrapper(document)));
    }

    int IEnumVARIANT.Skip(int count)
    {
        return Answer("Skip", () => Advance(count, IntPtr.Zero, (document, i) => { }));
    }

    int IEnumVARIANT.Reset()
    {
        return Answer("Reset", () =>
        {
            documents = opened.ToArray();
            place = 0;
            return Ok;
        });
    }

    IEnumVARIANT IEnumVARIANT.Clone()
    {
        IEnumVARIANT copy = null;
        int code = Answer("Clone", () =>
        {
            copy = (IEnumVARIANT)MemberwiseClone();
            return Ok;
        });
        return copy ?? throw Marshal.GetExceptionForHR(code);
    }

    int Advance(int count, IntPtr taken, Action<WordDocument, int> take)
    {
        int found = 0;
        for (; found < count && place < documents.Length; place++)
        {
            if (!documents[place].IsClosed)
            {
                take(documents[place], found++);
            }
        }
        if (taken != IntPtr.Zero)
        {
            Marshal.WriteInt32(taken, found);
        }
        return found == count ? Ok : Fewer;
    }

    /// <summary>Répond à un appel comme ComObject : à son tour, sauf après « Quit », et en le notant.</summary>
    static int Answer(string member, Func<int> call)
    {
        ClientLinks.WatchCaller();
        lock (ComObject.Turn)
        {
            try
            {
                return Journal.Record(nameof(Documents), member, () =>
                {
                    Program.CheckNotEnded();
                    return call();
                });
            }
            catch (WordError failure)
            {
                return failure.Report(IntPtr.Zero);
            }
        }
    }
}
