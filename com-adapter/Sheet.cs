using System;
using System.Drawing.Printing;
using System.Linq;

namespace OfficeComutator;

/// <summary>Une feuille de l'imprimante, et la place qu'y prend une page. En centièmes de pouce.</summary>
sealed class Sheet
{
    // Deux millimètres : l'écart permis entre une page et une feuille de son format.
    const double Tolerance = 8;

    static readonly PaperSize a4 = new PaperSize("A4", 827, 1169);
    static readonly PaperSize letter = new PaperSize("Lettre", 850, 1100);

    Sheet(PageSettings settings, (double Width, double Height) page, bool isReduced)
    {
        settings.Landscape = IsTurned(page, settings.PaperSize);
        Settings = settings;
        Paper = settings.PaperSize.PaperName;
        (Width, Height) = Turn(settings.PaperSize, settings.Landscape);
        Scale = isReduced ? Math.Min(Width / page.Width, Height / page.Height) : 1;
        // Ce qui reste de la feuille, à côté et au-dessous de la page.
        double width = Math.Max(0, Width - page.Width * Scale), height = Math.Max(0, Height - page.Height * Scale);
        if (isReduced)
        {
            (Left, Top) = (width / 2, height / 2);
        }
        else if (settings.Landscape)
        {
            // La feuille entre en hauteur dans l'imprimante, et son haut est alors un côté de la page.
            (Left, Top) = (settings.PrinterSettings.LandscapeAngle == 90 ? width : 0, height / 2);
        }
        else
        {
            (Left, Top) = (width / 2, 0);
        }
        IsLargeEnough = page.Width * Scale <= Width + Tolerance && page.Height * Scale <= Height + Tolerance;
    }

    /// <summary>Le papier et son sens. Les autres réglages, comme le recto verso, sont ceux de l'utilisateur.</summary>
    public PageSettings Settings { get; }

    /// <summary>Le nom du papier, le même dans les deux sens.</summary>
    public string Paper { get; }

    public double Width { get; }

    public double Height { get; }

    /// <summary>La taille de la page sur la feuille, où 1 est sa vraie taille.</summary>
    public double Scale { get; }

    public double Left { get; }

    public double Top { get; }

    /// <summary>Faux si la feuille couperait la page.</summary>
    public bool IsLargeEnough { get; }

    /// <summary>
    /// Choisit la feuille d'une page : une de son format, ou à défaut celle que l'imprimante prend d'elle-même. Une
    /// page plus petite que cette feuille y garde sa taille, au milieu et contre le bord qui entre le premier dans
    /// l'imprimante, comme dans Word.
    /// </summary>
    public static Sheet Choose(PrinterSettings printer, (double Width, double Height) page)
    {
        var settings = new PageSettings(printer);
        bool isReduced = IsReduced(page, settings.PaperSize);
        if (!isReduced && !HaveSameFormat(page, settings.PaperSize))
        {
            // Plusieurs papiers peuvent avoir le même format. Les plus courants ont les plus petits numéros.
            settings.PaperSize = printer.PaperSizes.Cast<PaperSize>()
                .Where(paper => HaveSameFormat(page, paper))
                .OrderBy(paper => GapBetween(page, paper)).ThenBy(paper => paper.RawKind)
                .FirstOrDefault() ?? settings.PaperSize;
        }
        return new Sheet(settings, page, isReduced);
    }

    /// <summary>
    /// Dit si Word réduit et centre cette page. Il le fait d'une page A4 quand l'imprimante prend du papier au format
    /// américain Lettre, et l'inverse, même si elle a les deux.
    /// </summary>
    static bool IsReduced((double Width, double Height) page, PaperSize paper)
    {
        (double, double) sheet = (paper.Width, paper.Height);
        return (HaveSameFormat(page, letter) && HaveSameFormat(sheet, a4))
            || (HaveSameFormat(page, a4) && HaveSameFormat(sheet, letter));
    }

    static bool HaveSameFormat((double Width, double Height) page, PaperSize paper)
    {
        return GapBetween(page, paper) <= Tolerance;
    }

    /// <summary>Le plus grand écart entre les côtés d'une page et ceux d'un papier, mis dans le même sens.</summary>
    static double GapBetween((double Width, double Height) page, PaperSize paper)
    {
        (double width, double height) = Turn(paper, IsTurned(page, paper));
        return Math.Max(Math.Abs(page.Width - width), Math.Abs(page.Height - height));
    }

    /// <summary>Dit si l'un est en hauteur et l'autre en largeur.</summary>
    static bool IsTurned((double Width, double Height) page, PaperSize paper)
    {
        return (page.Width - page.Height) * (paper.Width - paper.Height) < 0;
    }

    static (double Width, double Height) Turn(PaperSize paper, bool isTurned)
    {
        return isTurned ? (paper.Height, paper.Width) : (paper.Width, paper.Height);
    }
}
