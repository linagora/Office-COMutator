# Windows dessine lui-même les pages à imprimer

Le service n'atteint pas les imprimantes du poste : c'est l'adaptateur COM qui imprime. Il demande au proxy le rendu du document, un PDF, et le donne au lecteur de PDF de Windows (`Windows.Data.Pdf`), qui en dessine les pages pour l'imprimante, en tracés et non en images. Rien d'autre n'est à installer sur le poste. Trois versions de Windows ont ainsi imprimé dans un fichier 66 PDF des deux moteurs : comparées à leur PDF par carrés de 2 mm, les 98 impressions n'ont pas d'écart notable.

Décidé le 29 décembre 2026.

## Options écartées

- **PDFium, la bibliothèque libre de Chrome** : une DLL de 7,3 Mo compilée par un tiers, à livrer sur chaque poste et à tenir à jour, alors que l'adaptateur COM ne dépend que de Windows. Elle était aussi plus lente dans les essais, et assombrit les dégradés transparents. Elle reste la solution de secours.
- **Envoyer chaque page en image** : plus de quatre minutes pour 87 pages, contre moins d'une, avec un raccord visible dans certaines.
- **Lancer un autre lecteur de PDF** : à installer et à régler sur chaque poste.
- **Faire imprimer le service** : il lui faudrait joindre les imprimantes de chaque poste.

## Conséquences

- **Microsoft ne prévoit pas cet emploi.** `Windows.Data.Pdf` est [annoncé](https://learn.microsoft.com/en-us/windows/apps/desktop/modernize/winrt-api-desktop-app-support) pour les applications livrées en paquet MSIX, et sa fonction [`RenderPageToDeviceContext`](https://learn.microsoft.com/en-us/windows/win32/api/windows.data.pdf.interop/nf-windows-data-pdf-interop-ipdfrenderernative-renderpagetodevicecontext) pour les applications UWP. Une mise à jour de Windows pourrait donc arrêter l'impression. Les tests impriment dans un fichier à chaque changement, pour le voir aussitôt.
- **Aucune vraie imprimante n'a encore été essayée.** Le pilote que Windows donne à la plupart de celles du réseau, « Microsoft IPP Class Driver », accepte ces pages : une fausse imprimante les a reçues, avec le recto verso, le bac, et le choix entre couleur et noir et blanc. Si une vraie imprimante les refuse, PDFium les dessinera : ce travail doit donc rester à part dans l'adaptateur COM.
- **Windows écarte les polices des PDF des deux moteurs**, et met Arial à la place : leur table des caractères annonce toujours 256 entrées, quel que soit leur vrai nombre. Le service la corrige dans chaque PDF, tant que les moteurs ne le font pas ([proposé à Euro-Office](https://github.com/Euro-Office/core/pull/697), [signalé à ONLYOFFICE](https://github.com/ONLYOFFICE/DocumentServer/issues/4046)).
- **L'adaptateur COM fait lui-même les exemplaires**, en envoyant les pages autant de fois. Demandés à l'imprimante, ils perdaient leur ordre sans erreur dans les essais. « Microsoft Print to PDF » et « Microsoft IPP Class Driver » les sortent toujours l'un après l'autre. « Microsoft PS Class Driver » et « Microsoft PCL6 Class Driver » écrivent le même fichier dans les deux cas.
- Un document dont le PDF est refusé n'est pas imprimé non plus.
