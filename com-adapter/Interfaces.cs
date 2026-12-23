using System.Runtime.InteropServices;

// Les objets de Word tels que l'application cliente les voit : noms, numéros et ordre des arguments relevés dans
// docs/compatibility-matrix.md. Les identifiants d'interface ne sont pas ceux de Word : une application compilée avec
// sa bibliothèque de types reçoit ainsi une erreur nette.
namespace OfficeComutator;

[Guid("3F86164A-85D8-4EEE-AEE7-987E3D65E13F"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface _Application
{
    [DispId(23)]
    bool Visible { get; set; }

    [DispId(94)]
    int DisplayAlerts { get; set; }

    [DispId(1105)]
    void Quit([Optional] object SaveChanges, [Optional] object OriginalFormat, [Optional] object RouteDocument);
}
