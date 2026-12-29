using System;
using System.Collections.Generic;
using System.Drawing.Printing;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeComutator;

/// <summary>Comment imprimer les pages que donne le proxy.</summary>
sealed class PrintSettings
{
    public int Copies { get; set; }

    /// <summary>Un exemplaire entier après l'autre, et non chaque page autant de fois.</summary>
    public bool Collate { get; set; }

    /// <summary>Les pages à imprimer, dans l'ordre, par suites : la première, la dernière et le pas.</summary>
    public int[][] Pages { get; set; }

    /// <summary>Donne ces pages une à une, comptées à partir de 0.</summary>
    public int[] ListPages()
    {
        return Pages.SelectMany(run => Enumerable.Range(0, (run[1] - run[0]) / run[2] + 1)
            .Select(place => run[0] + place * run[2] - 1)).ToArray();
    }

    /// <summary>
    /// Donne ces pages pour tous les exemplaires, dans l'ordre où elles s'impriment. En recto verso, une feuille a deux
    /// côtés. Le second reste blanc quand la page suivante est d'un autre papier, ou commence un exemplaire.
    /// </summary>
    public IEnumerable<(int Page, bool IsBlank)> Arrange(bool isTwoSided, Func<int, string> paperOf)
    {
        // Un exemplaire, avec les côtés de chacune de ses feuilles.
        var copy = new List<(int Page, bool IsBlank)[]>();
        int[] pages = ListPages();
        for (int i = 0; i < pages.Length; i++)
        {
            int page = pages[i];
            bool hasBack = i + 1 < pages.Length && paperOf(pages[i + 1]) == paperOf(page);
            copy.Add(!isTwoSided ? new[] { (page, false) }
                : hasBack ? new[] { (page, false), (pages[++i], false) }
                : new[] { (page, false), (page, true) });
        }
        var all = Collate
            ? Enumerable.Repeat(copy, Copies).SelectMany(one => one)
            : copy.SelectMany(sides => Enumerable.Repeat(sides, Copies));
        return all.SelectMany(sides => sides);
    }
}

/// <summary>Imprime les pages d'un document sur une imprimante du poste. Aucune fenêtre ne s'ouvre.</summary>
static class Printing
{
    // Sans progrès pendant ce temps, l'impression est abandonnée.
    static readonly TimeSpan patience = TimeSpan.FromMinutes(1);

    // L'erreur de Word pour une imprimante qu'il ne trouve pas.
    const uint UnknownPrinter = 0x800A1460;

    // Avec ces ports, Windows demande à l'écran un nom de fichier ou un numéro de télécopie.
    static readonly string[] askingPorts = { "PORTPROMPT:", "FILE:", "XPSPort:", "SHRFAX:" };

    /// <summary>
    /// Renvoie le nom de l'imprimante que ce texte désigne dans Word : son nom, seul ou suivi de « on » et d'un de ses
    /// ports.
    /// </summary>
    public static string FindPrinter(string text)
    {
        string found = PrinterSettings.InstalledPrinters.Cast<string>().FirstOrDefault(name => IsNamed(text, name))
            ?? throw new WordError(UnknownPrinter, "Windows n'a pas d'imprimante de ce nom.");
        // Word garde les majuscules qu'on lui donne.
        return text.Substring(0, found.Length);
    }

    static bool IsNamed(string text, string name)
    {
        const string on = " on ";
        if (!text.StartsWith(name, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }
        string end = text.Substring(name.Length);
        return end == "" || (end.StartsWith(on, StringComparison.Ordinal) && HasPort(name, end.Substring(on.Length)));
    }

    static bool HasPort(string name, string port)
    {
        using var queue = new PrinterQueue(name);
        return queue.ReadPorts().Contains(port, StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>Donne les réglages d'une imprimante, ou de celle par défaut de Windows si `name` est null.</summary>
    public static PrinterSettings ReadSettings(string name)
    {
        var printer = new PrinterSettings { PrinterName = name };
        return printer.IsValid ? printer : throw new WordError(UnknownPrinter, name == null
            ? "Windows n'a pas d'imprimante par défaut, ou elle ne répond pas."
            : "L'imprimante choisie n'existe plus, ou ne répond pas.");
    }

    /// <summary>
    /// Imprime les pages choisies d'un PDF, et rend la main quand Windows les a toutes reçues. `title` s'affiche dans
    /// la file d'attente. Si `printer` est null, c'est celle de l'imprimante par défaut de Windows.
    /// </summary>
    public static void Print(byte[] pdf, PrintSettings settings, string title, string printer)
    {
        Journal.Note("pages", settings.ListPages().Length);
        Journal.Note("copies", settings.Copies);
        var progress = new AutoResetEvent(false);
        var abandon = new CancellationTokenSource();
        // Dans un autre fil, car un appel à Windows peut ne jamais revenir.
        Task printing = Task.Factory.StartNew(() =>
        {
            var pages = new WindowsPages(pdf);
            progress.Set();
            Send(pages, settings, title, ReadSettings(printer), () => progress.Set(), abandon.Token);
        }, TaskCreationOptions.LongRunning);
        var news = new[] { progress, ((IAsyncResult)printing).AsyncWaitHandle };
        int which;
        do
        {
            which = WaitHandle.WaitAny(news, patience);
        }
        while (which == 0);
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

    static void Send(WindowsPages pages, PrintSettings settings, string title, PrinterSettings printer, Action advance,
        CancellationToken abandoned)
    {
        using var queue = new PrinterQueue(printer.PrinterName);
        if (queue.ReadPorts().Intersect(askingPorts, StringComparer.OrdinalIgnoreCase).Any())
        {
            throw new WordError(WordError.Refused,
                "L'imprimante demande un nom de fichier ou un numéro à l'écran : rien n'a été imprimé.");
        }
        // Les exemplaires sont faits ici. Bien des pilotes n'en feraient qu'un, ou dans un autre ordre, sans erreur.
        printer.Copies = 1;
        printer.Collate = true;
        int[] chosen = settings.ListPages();
        // Une fois par format, et non par page : une imprimante peut être longue à donner ses réglages.
        var sheets = chosen.Select(page => pages.Sizes[page]).Distinct()
            .ToDictionary(size => size, size => Sheet.Choose(printer, size));
        Sheet SheetOf(int page) => sheets[pages.Sizes[page]];
        int unfit = Array.FindIndex(chosen, page => !SheetOf(page).IsLargeEnough);
        if (unfit >= 0)
        {
            throw new WordError(WordError.Refused, $"La page {chosen[unfit] + 1} est plus grande que la feuille par "
                + "défaut de l'imprimante, qui n'a pas ce format : rien n'a été imprimé.");
        }
        // Un seul exemplaire part tel quel, sans page blanche ajoutée.
        bool isTwoSided = settings.Copies > 1 && printer.Duplex is Duplex.Vertical or Duplex.Horizontal;
        var order = settings.Arrange(isTwoSided, page => SheetOf(page).Paper);
        pages.Print(printer, order, SheetOf, title, job =>
        {
            if (queue.IsBeingDeleted(job))
            {
                throw new WordError(WordError.Failure, "Le travail a été supprimé de la file de l'imprimante.");
            }
            advance();
        }, abandoned);
    }
}
