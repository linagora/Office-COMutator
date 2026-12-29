using System;
using System.Collections.Generic;
using System.Drawing.Printing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Threading;
using Windows.Data.Pdf;
using Windows.Foundation;
using Windows.Storage.Streams;

namespace OfficeComutator;

/// <summary>
/// Les pages d'un PDF, que Windows dessine lui-même, en tracés, et envoie à une imprimante. Tout ce qui dépend de son
/// lecteur de PDF est ici, pour pouvoir le remplacer : voir docs/adr/0008-pages-dessinees-par-windows.md.
/// </summary>
sealed class WindowsPages
{
    // Windows donne à un trait fin au moins un pixel, soit 0,75 point. Une page dessinée plus grande, puis réduite,
    // garde la finesse de ses traits.
    const int Magnification = 16;

    // Le lecteur compte en 96es de pouce, et les imprimantes en centièmes.
    const double HundredthsPerPixel = 100 / 96.0;

    readonly PdfDocument document;

    public WindowsPages(byte[] pdf)
    {
        var stream = new InMemoryRandomAccessStream();
        var writer = new DataWriter(stream);
        writer.WriteBytes(pdf);
        Wait(writer.StoreAsync());
        writer.DetachStream();
        stream.Seek(0);
        document = Wait(PdfDocument.LoadFromStreamAsync(stream));
        Sizes = new (double, double)[document.PageCount];
        for (int i = 0; i < Sizes.Length; i++)
        {
            using PdfPage page = document.GetPage((uint)i);
            Sizes[i] = (page.Size.Width * HundredthsPerPixel, page.Size.Height * HundredthsPerPixel);
        }
    }

    /// <summary>La largeur et la hauteur de chaque page, en centièmes de pouce.</summary>
    public (double Width, double Height)[] Sizes { get; }

    /// <summary>
    /// Imprime des pages dans cet ordre, et rend la main quand Windows les a toutes reçues. Une page blanche a le
    /// format de celle dont elle porte le numéro. `sheetOf` donne la feuille d'une page, la même pour toutes celles de
    /// ce format. Appelle `advance` à chaque progrès, avec le numéro du travail dans la file, ou 0 tant que Windows ne
    /// l'a pas donné. Annule le travail en cas d'échec, ou si l'appelant abandonne.
    /// </summary>
    public void Print(PrinterSettings printer, IEnumerable<(int Page, bool IsBlank)> order, Func<int, Sheet> sheetOf,
        string title, Action<int> advance, CancellationToken abandoned)
    {
        using var tickets = new TicketWriter(printer);
        using var native = new NativeObjects();
        // Sans carte graphique, qu'un poste peut ne pas avoir.
        const int software = 5, sharesWithDirect2D = 0x20, version = 7;
        Check(D3D11CreateDevice(IntPtr.Zero, software, IntPtr.Zero, sharesWithDirect2D, IntPtr.Zero, 0, version,
            out IntPtr graphics, IntPtr.Zero, IntPtr.Zero));
        native.Keep(graphics);
        IntPtr surface = native.Query(graphics, "54EC77FA-1377-44E6-8C32-88FD5F44C84C");
        Check(D2D1CreateDevice(surface, IntPtr.Zero, out IntPtr device));
        native.Keep(device);
        Check(Method<CreateDeviceContext>(device, 4)(device, 0, out IntPtr context));
        native.Keep(context);
        Check(PdfCreateRenderer(surface, out IntPtr renderer));
        native.Keep(renderer);
        IntPtr images = native.Create("CACAF262-9370-4615-A13B-9F5539DA4C0A", "EC5EC8A9-C395-4314-9C77-54D7A935FF70");

        abandoned.ThrowIfCancellationRequested();
        var targets = (IPrintDocumentPackageTargetFactory)native.Create("348EF17D-6C81-4982-92B4-EE188A43867A");
        // Comme avec Word, le travail a les réglages de sa première feuille.
        IStream whole = tickets.Write(sheetOf(order.First().Page).Settings, TicketWriter.WholeJob);
        targets.CreateDocumentPackageTargetForPrintJob(
            printer.PrinterName, title, null, whole, out IPrintDocumentPackageTarget target);
        native.Keep(target);
        try
        {
            using var news = new PrintNews(target);
            // Ce que l'imprimante ne sait pas tracer devient une image, à 600 points par pouce au lieu de 150.
            var properties = new PrintControlProperties { RasterDpi = 600, ColorSpace = 1 };
            Check(Method<CreatePrintControl>(device, 5)(device, images, target, ref properties, out IntPtr control));
            native.Keep(control);
            var written = new Dictionary<Sheet, IStream>();
            foreach ((int page, bool isBlank) in order)
            {
                abandoned.ThrowIfCancellationRequested();
                Sheet sheet = sheetOf(page);
                if (!written.ContainsKey(sheet))
                {
                    written[sheet] = tickets.Write(sheet.Settings, TicketWriter.OnePage);
                }
                // Une copie par page, car Windows avance dans celle qu'il lit.
                written[sheet].Clone(out IStream ticket);
                AddPage(page, isBlank, sheet, control, context, renderer, ticket);
                advance(news.Job);
            }
            Check(Method<Close>(control, 4)(control));
            while (!news.WaitForEnd(abandoned))
            {
                advance(news.Job);
            }
        }
        catch
        {
            target.Cancel();
            throw;
        }
    }

    void AddPage(int index, bool isBlank, Sheet sheet, IntPtr control, IntPtr context, IntPtr renderer, IStream ticket)
    {
        using PdfPage page = document.GetPage((uint)index);
        using var native = new NativeObjects();
        static float ToPixels(double hundredths) => (float)(hundredths / HundredthsPerPixel);
        // Le fond est blanc, même si Windows est réglé en contraste élevé.
        var parameters = new RenderParameters
        {
            Width = (int)Math.Round(page.Size.Width * Magnification),
            Height = (int)Math.Round(page.Size.Height * Magnification),
            Red = 1, Green = 1, Blue = 1, Alpha = 1,
            IgnoreHighContrast = 1,
        };
        float scale = (float)(sheet.Scale / Magnification);
        var placement = new Matrix { M11 = scale, M22 = scale, X = ToPixels(sheet.Left), Y = ToPixels(sheet.Top) };
        var size = new SheetSize { Width = ToPixels(sheet.Width), Height = ToPixels(sheet.Height) };
        IntPtr pagePointer = native.Keep(Marshal.GetIUnknownForObject(page));

        Check(Method<CreateCommandList>(context, 67)(context, out IntPtr drawing));
        native.Keep(drawing);
        Method<SetTarget>(context, 74)(context, drawing);
        Method<BeginDraw>(context, 48)(context);
        Method<SetTransform>(context, 30)(context, ref placement);
        if (!isBlank)
        {
            Check(Method<RenderPageToDeviceContext>(renderer, 4)(renderer, pagePointer, context, ref parameters));
        }
        Check(Method<EndDraw>(context, 49)(context, IntPtr.Zero, IntPtr.Zero));
        Method<SetTarget>(context, 74)(context, IntPtr.Zero);
        Check(Method<Close>(drawing, 5)(drawing));
        Check(Method<AddPageToJob>(control, 3)(control, drawing, size, ticket, IntPtr.Zero, IntPtr.Zero));
    }

    static T Wait<T>(IAsyncOperation<T> operation)
    {
        while (operation.Status == AsyncStatus.Started)
        {
            Thread.Sleep(1);
        }
        return operation.GetResults();
    }

    static void Check(int result)
    {
        Marshal.ThrowExceptionForHR(result);
    }

    /// <summary>Une méthode d'un objet de Windows, par sa place parmi celles que décrit sa documentation.</summary>
    static T Method<T>(IntPtr target, int place) where T : Delegate
    {
        IntPtr method = Marshal.ReadIntPtr(Marshal.ReadIntPtr(target), place * IntPtr.Size);
        return (T)Marshal.GetDelegateForFunctionPointer(method, typeof(T));
    }

    /// <summary>Garde des objets de Windows, et les libère tous à la fin, du dernier au premier.</summary>
    sealed class NativeObjects : IDisposable
    {
        readonly Stack<Action> releases = new Stack<Action>();

        public IntPtr Keep(IntPtr pointer)
        {
            releases.Push(() => Marshal.Release(pointer));
            return pointer;
        }

        public void Keep(object reference)
        {
            releases.Push(() => Marshal.ReleaseComObject(reference));
        }

        /// <summary>Demande à un objet une autre de ses interfaces.</summary>
        public IntPtr Query(IntPtr target, string interfaceId)
        {
            var id = new Guid(interfaceId);
            Check(Marshal.QueryInterface(target, ref id, out IntPtr found));
            return Keep(found);
        }

        public object Create(string classId)
        {
            object created = Activator.CreateInstance(Type.GetTypeFromCLSID(new Guid(classId), throwOnError: true));
            Keep(created);
            return created;
        }

        public IntPtr Create(string classId, string interfaceId)
        {
            return Query(Keep(Marshal.GetIUnknownForObject(Create(classId))), interfaceId);
        }

        public void Dispose()
        {
            while (releases.Count > 0)
            {
                releases.Pop()();
            }
        }
    }

    /// <summary>Écrit les réglages d'une imprimante sous la forme que lit Windows : un « ticket ».</summary>
    sealed class TicketWriter : IDisposable
    {
        public const int OnePage = 0, WholeJob = 2;

        readonly PrinterSettings printer;
        readonly IntPtr provider;

        public TicketWriter(PrinterSettings printer)
        {
            this.printer = printer;
            Check(PTOpenProvider(printer.PrinterName, 1, out provider));
        }

        public IStream Write(PageSettings settings, int scope)
        {
            IntPtr handle = printer.GetHdevmode(settings), mode = GlobalLock(handle);
            try
            {
                // La taille de ces réglages, puis celle des réglages propres à ce modèle d'imprimante.
                int size = (ushort)Marshal.ReadInt16(mode, 68) + (ushort)Marshal.ReadInt16(mode, 70);
                Check(CreateStreamOnHGlobal(IntPtr.Zero, true, out IStream ticket));
                Check(PTConvertDevModeToPrintTicket(provider, size, mode, scope, ticket));
                ticket.Seek(0, 0, IntPtr.Zero);
                return ticket;
            }
            finally
            {
                GlobalUnlock(handle);
                GlobalFree(handle);
            }
        }

        public void Dispose()
        {
            PTCloseProvider(provider);
        }
    }

    /// <summary>Les nouvelles que Windows donne d'un travail d'impression, dans un autre fil.</summary>
    sealed class PrintNews : IPrintDocumentPackageStatusEvent, IDisposable
    {
        const int InProgress = 0, Completed = 1, Canceled = 2;

        readonly AutoResetEvent arrived = new AutoResetEvent(false);
        readonly IConnectionPoint source;
        readonly int subscription;
        PrintDocumentPackageStatus last;

        public int Job => last.JobId;

        public PrintNews(IPrintDocumentPackageTarget target)
        {
            Guid events = typeof(IPrintDocumentPackageStatusEvent).GUID;
            ((IConnectionPointContainer)target).FindConnectionPoint(ref events, out source);
            source.Advise(this, out subscription);
        }

        public void PackageStatusUpdated(ref PrintDocumentPackageStatus status)
        {
            last = status;
            arrived.Set();
        }

        /// <summary>Attend une nouvelle, et dit si Windows a tout reçu. Échoue si le travail a échoué.</summary>
        public bool WaitForEnd(CancellationToken abandoned)
        {
            WaitHandle.WaitAny(new[] { arrived, abandoned.WaitHandle });
            abandoned.ThrowIfCancellationRequested();
            switch (last.Completion)
            {
                case InProgress:
                    return false;
                case Completed:
                    return true;
                case Canceled:
                    throw new WordError(WordError.Failure, "Impression annulée dans la file de l'imprimante.");
                default:
                    Check(last.PackageStatus);
                    throw new WordError(WordError.Failure, "L'impression a échoué, sans que Windows dise pourquoi.");
            }
        }

        public void Dispose()
        {
            source.Unadvise(subscription);
        }
    }

    [StructLayout(LayoutKind.Sequential)]
    struct PrintControlProperties
    {
        public int FontSubset;
        public float RasterDpi;
        public int ColorSpace;
    }

    [StructLayout(LayoutKind.Sequential)]
    struct SheetSize
    {
        public float Width, Height;
    }

    [StructLayout(LayoutKind.Sequential)]
    struct Matrix
    {
        public float M11, M12, M21, M22, X, Y;
    }

    // La partie de la page à dessiner, ou toute la page à zéro, puis la taille du dessin et la couleur du fond.
    [StructLayout(LayoutKind.Sequential)]
    struct RenderParameters
    {
        public float Left, Top, Right, Bottom;
        public int Width, Height;
        public float Red, Green, Blue, Alpha;
        public byte IgnoreHighContrast;
    }

    [StructLayout(LayoutKind.Sequential)]
    struct PrintDocumentPackageStatus
    {
        public int JobId, CurrentDocument, CurrentPage, CurrentPageTotal, Completion, PackageStatus;
    }

    delegate int CreateDeviceContext(IntPtr device, int options, out IntPtr context);
    delegate int CreatePrintControl(IntPtr device, IntPtr images, IPrintDocumentPackageTarget target,
        ref PrintControlProperties properties, out IntPtr control);
    delegate int CreateCommandList(IntPtr context, out IntPtr list);
    delegate void SetTarget(IntPtr context, IntPtr image);
    delegate void SetTransform(IntPtr context, ref Matrix matrix);
    delegate void BeginDraw(IntPtr context);
    delegate int EndDraw(IntPtr context, IntPtr firstTag, IntPtr secondTag);
    delegate int RenderPageToDeviceContext(
        IntPtr renderer, IntPtr page, IntPtr context, ref RenderParameters parameters);
    delegate int AddPageToJob(
        IntPtr control, IntPtr list, SheetSize size, IStream ticket, IntPtr firstTag, IntPtr secondTag);
    delegate int Close(IntPtr target);

    [ComImport, Guid("D2959BF7-B31B-4A3D-9600-712EB1335BA4"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IPrintDocumentPackageTargetFactory
    {
        void CreateDocumentPackageTargetForPrintJob([MarshalAs(UnmanagedType.LPWStr)] string printer,
            [MarshalAs(UnmanagedType.LPWStr)] string title, IStream output, IStream ticket,
            out IPrintDocumentPackageTarget target);
    }

    [ComImport, Guid("1B8EFEC4-3019-4C27-964E-367202156906"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IPrintDocumentPackageTarget
    {
        void GetPackageTargetTypes(out int count, out IntPtr types);

        void GetPackageTarget(ref Guid type, ref Guid interfaceId, out IntPtr target);

        void Cancel();
    }

    [ComImport, Guid("ED90C8AD-5C34-4D05-A1EC-0E8A9B3AD7AF"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    interface IPrintDocumentPackageStatusEvent
    {
        [DispId(1)]
        void PackageStatusUpdated([In] ref PrintDocumentPackageStatus status);
    }

    [DllImport("d3d11.dll")]
    static extern int D3D11CreateDevice(IntPtr adapter, int driver, IntPtr module, int flags, IntPtr levels, int count,
        int version, out IntPtr device, IntPtr level, IntPtr context);

    [DllImport("d2d1.dll")]
    static extern int D2D1CreateDevice(IntPtr surface, IntPtr properties, out IntPtr device);

    [DllImport("Windows.Data.Pdf.dll")]
    static extern int PdfCreateRenderer(IntPtr surface, out IntPtr renderer);

    [DllImport("ole32.dll")]
    static extern int CreateStreamOnHGlobal(IntPtr memory, bool release, out IStream stream);

    [DllImport("prntvpt.dll", CharSet = CharSet.Unicode)]
    static extern int PTOpenProvider(string printer, int version, out IntPtr provider);

    [DllImport("prntvpt.dll")]
    static extern int PTCloseProvider(IntPtr provider);

    [DllImport("prntvpt.dll")]
    static extern int PTConvertDevModeToPrintTicket(IntPtr provider, int size, IntPtr mode, int scope, IStream ticket);

    [DllImport("kernel32.dll")]
    static extern IntPtr GlobalLock(IntPtr handle);

    [DllImport("kernel32.dll")]
    static extern bool GlobalUnlock(IntPtr handle);

    [DllImport("kernel32.dll")]
    static extern IntPtr GlobalFree(IntPtr handle);
}
