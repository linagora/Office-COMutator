using System;
using System.Drawing.Printing;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeComutator;

/// <summary>Imprime les pages d'un document sur une imprimante du poste. Aucune fenêtre ne s'ouvre.</summary>
static class Printing
{
    // Deux millimètres, en centièmes de pouce : l'écart permis entre une page et sa feuille.
    const double Tolerance = 8;

    // Sans progrès pendant ce temps, l'impression est abandonnée.
    static readonly TimeSpan patience = TimeSpan.FromMinutes(1);

    // Avec ces ports, Windows demande à l'écran un nom de fichier ou un numéro de télécopie.
    static readonly string[] askingPorts = { "PORTPROMPT:", "FILE:", "XPSPort:", "SHRFAX:" };

    /// <summary>
    /// Imprime toutes les pages d'un PDF sur l'imprimante par défaut de Windows, et rend la main quand Windows les a
    /// toutes reçues. `title` s'affiche dans la file d'attente de l'imprimante.
    /// </summary>
    public static void Print(byte[] pdf, string title)
    {
        var progress = new AutoResetEvent(false);
        var abandon = new CancellationTokenSource();
        WindowsPages pages = null;
        // Dans un autre fil, car un appel à Windows peut ne jamais revenir.
        Task printing = Task.Factory.StartNew(() =>
        {
            pages = new WindowsPages(pdf);
            progress.Set();
            Send(pages, title, () => progress.Set(), abandon.Token);
        }, TaskCreationOptions.LongRunning);
        var news = new[] { progress, ((IAsyncResult)printing).AsyncWaitHandle };
        int which;
        do
        {
            which = WaitHandle.WaitAny(news, patience);
        }
        while (which == 0);
        if (pages != null)
        {
            Journal.Note("pages", pages.Sizes.Length);
        }
        if (which == WaitHandle.WaitTimeout)
        {
            abandon.Cancel();
            throw new WordError(WordError.Failure,
                "Plus de réponse de l'imprimante depuis une minute : impression annulée. Des pages ont pu sortir.");
        }
        try
        {
            printing.GetAwaiter().GetResult();
        }
        catch (Exception exception) when (exception is not WordError)
        {
            string cause = "Windows n'a pas pu imprimer ce document : 0x" + exception.HResult.ToString("X8") + ".";
            throw new WordError(WordError.Failure, cause, exception);
        }
    }

    static void Send(WindowsPages pages, string title, Action advance, CancellationToken abandoned)
    {
        var printer = new PrinterSettings();
        if (!printer.IsValid)
        {
            throw new WordError(0x800A1460, "Windows n'a pas d'imprimante par défaut, ou elle ne répond pas.");
        }
        using var queue = new PrinterQueue(printer.PrinterName);
        if (queue.ReadPorts().Intersect(askingPorts, StringComparer.OrdinalIgnoreCase).Any())
        {
            throw new WordError(WordError.Refused,
                "L'imprimante demande un nom de fichier ou un numéro à l'écran : rien n'a été imprimé.");
        }
        printer.Copies = 1;
        printer.Collate = true;
        // Une fois par format, et non par page : une imprimante peut être longue à donner ses réglages.
        var sheets = pages.Sizes.Distinct().ToDictionary(page => page, page => ChooseSheet(printer, page));
        int unfit = Array.FindIndex(pages.Sizes, page => sheets[page] == null);
        if (unfit >= 0)
        {
            throw new WordError(WordError.Refused, $"La page {unfit + 1} n'a pas le format de la feuille par défaut de "
                + "l'imprimante : rien n'a été imprimé.");
        }
        pages.Print(printer, sheets, title, job =>
        {
            if (queue.IsBeingDeleted(job))
            {
                throw new WordError(WordError.Failure, "Le travail a été supprimé de la file de l'imprimante.");
            }
            advance();
        }, abandoned);
    }

    /// <summary>
    /// Donne la feuille par défaut, tournée dans le sens de la page, ou null si la page n'a pas son format. Les autres
    /// réglages, comme le recto verso, sont ceux de l'utilisateur.
    /// </summary>
    static PageSettings ChooseSheet(PrinterSettings printer, (double Width, double Height) page)
    {
        PaperSize sheet = printer.DefaultPageSettings.PaperSize;
        bool HasSize(double across, double down)
        {
            return Math.Abs(across - sheet.Width) <= Tolerance && Math.Abs(down - sheet.Height) <= Tolerance;
        }
        bool isUpright = HasSize(page.Width, page.Height);
        return isUpright || HasSize(page.Height, page.Width)
            ? new PageSettings(printer) { Landscape = !isUpright } : null;
    }
}
