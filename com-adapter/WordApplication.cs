using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;

namespace OfficeComutator;

/// <summary>L'objet Application de Word. Il ouvre une session dès sa création.</summary>
[Guid("1762140F-8029-4FD8-AB7F-DADEFFE8C068"), ClassInterface(ClassInterfaceType.None)]
public sealed class WordApplication : ComObject
{
    readonly Session session;

    // Word garde les réglages de Selection.Find d'un document à l'autre, même quand tout est fermé.
    readonly FindState selectionState = new FindState(isOfSelection: true);
    bool visible;
    int displayAlerts;

    public WordApplication() : base(typeof(_Application))
    {
        Program.Requested.Set();
        try
        {
            session = Journal.Record(ObjectName, "CreateInstance", () => new Session());
            Documents = new WordDocuments(this, session);
        }
        catch (WordError)
        {
            Program.Ended.Set();
            throw;
        }
        new Thread(StayUntilAbandoned) { IsBackground = true }.Start();
    }

    public bool Visible
    {
        get => visible;
        set
        {
            visible = value;
            if (visible)
            {
                Journal.Remark("Réglé à True : aucune fenêtre ne s'affiche.");
            }
        }
    }

    public int DisplayAlerts
    {
        get => displayAlerts;
        set => displayAlerts = value is 0 or -1 or -2
            ? value : throw new WordError(0x800A16D3, "DisplayAlerts ne peut valoir que 0, -1 ou -2.");
    }

    /// <summary>L'imprimante que l'application cliente a choisie, ou null : celle par défaut de Windows.</summary>
    internal string ChosenPrinter { get; private set; }

    /// <summary>Un choix ne vaut que pour cette session. Word changerait aussi l'imprimante de Windows.</summary>
    public string ActivePrinter
    {
        get => ChosenPrinter ?? Printing.ReadSettings(null).PrinterName;
        set => ChosenPrinter = value == "" ? null : Printing.FindPrinter(value);
    }

    /// <summary>Toujours 0 : quand PrintOut rend la main, il ne reste rien à envoyer à Windows.</summary>
    public int BackgroundPrintingStatus => 0;

    public WordOptions Options { get; } = new WordOptions();

    public WordDocuments Documents { get; }

    public WordDocument ActiveDocument =>
        Documents.Active ?? throw new WordError(0x800A1098, "Aucun document n'est actif.");

    /// <summary>La sélection du document actif, ou « Nothing » s'il n'y en a pas.</summary>
    public object Selection => Documents.Active is WordDocument active
        ? new WordSelection(active, selectionState) : new DispatchWrapper(null);

    /// <summary>La version de Word dont les réponses ont été relevées. Une application cliente peut l'exiger.</summary>
    public string Version => "16.0";

    /// <summary>Ne fait rien, faute de fenêtre. Comme dans Word, c'est une erreur si Visible vaut False.</summary>
    public void Activate(Dictionary<string, object> arguments)
    {
        if (!visible)
        {
            throw new WordError(0x800A11F9, "Word est caché : mettre d'abord Visible à True.");
        }
        Journal.Remark("Aucune fenêtre ne s'affiche.");
    }

    /// <summary>Imprime le document actif. Donner le nom d'un fichier à imprimer est refusé.</summary>
    public void PrintOut(Dictionary<string, object> arguments)
    {
        Files.RefuseName(arguments, "FileName");
        WordDocument active = Documents.Active ?? throw new WordError(0x800A11FD, "Aucun document n'est actif.");
        active.PrintOut(arguments);
    }

    public void Quit(Dictionary<string, object> arguments)
    {
        WordDocument.CompleteSaveChanges(arguments, Documents.AreSaved);
        session.Quit(arguments);
        Program.Ended.Set();
    }

    /// <summary>
    /// Garde la session tant que l'application cliente tient un objet, puis quitte à sa place si elle ne l'a pas fait.
    /// </summary>
    void StayUntilAbandoned()
    {
        while (!ClientLinks.Lost.WaitOne(TimeSpan.FromMinutes(1)))
        {
            StayAlive();
        }
        lock (Turn)
        {
            if (!Program.Ended.WaitOne(0))
            {
                QuitAbandoned();
            }
        }
    }

    void StayAlive()
    {
        try
        {
            session.StayAlive();
        }
        catch (Exception exception)
        {
            // Le programme continue. Si la panne dure, le prochain appel la dira à l'application cliente.
            Journal.Write(ObjectName, "StayAlive", WordError.From(exception));
        }
    }

    void QuitAbandoned()
    {
        try
        {
            Journal.Record<object>(ObjectName, "Quit", () =>
            {
                Journal.Remark("Abandonné par l'application cliente.");
                Quit(new Dictionary<string, object> { ["SaveChanges"] = 0 });
                return null;
            });
        }
        catch (WordError)
        {
            // Le journal a noté pourquoi. Le proxy oubliera la session de lui-même.
            Program.Ended.Set();
        }
    }
}
