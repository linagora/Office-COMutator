# Matrice de compatibilité

Ce que l'application cliente demande à Word, et ce que Word répond. Relevé le 22 décembre 2026 avec Word 16.0.20625 et pywin32 312, par `scripts/phase1.sh`. **Rien n'est encore pris en charge par un adaptateur** : cette liste est son cahier des charges.

## Appels de l'application cliente

72 appels pour trois patients, soit 23 par patient, plus 3 pour l'application.

| Appel | DISPID | Nature | Arguments transmis | Retour |
|---|---|---|---|---|
| `Application.Visible` | 23 | écriture | `False` | |
| `Application.DisplayAlerts` | 94 | écriture | `0` | |
| `Application.Documents` | 6 | lecture | | `Documents` |
| `Documents.Open` | 19 | méthode | `FileName`, `ConfirmConversions=False`, `ReadOnly=True` (3 sur 16) | `Document` |
| `Document.Content` | 41 | lecture | | `Range` |
| `Range.Find` | 262 | lecture | | `Find` |
| `Find.ClearFormatting` | 31 | méthode | | |
| `Find.Replacement` | 25 | lecture | | `Replacement` |
| `Replacement.ClearFormatting` | 20 | méthode | | |
| `Find.Execute` | 444 | méthode | de `FindText` à `Replace` (11 sur 15) | booléen |
| `Document.SaveAs2` | 568 | méthode | `FileName`, `FileFormat=12` (2 sur 17) | |
| `Document.ExportAsFixedFormat` | 552 | méthode | `OutputFileName`, `ExportFormat=17`, puis 12 valeurs par défaut (14 sur 15) | |
| `Document.Close` | 1105 | méthode | `SaveChanges=0` (1 sur 3) | |
| `Application.Quit` | 1105 | méthode | `SaveChanges=0` (1 sur 3) | |

L'application ne donne que deux arguments à `ExportAsFixedFormat` : pywin32 ajoute les valeurs par défaut lues dans la bibliothèque de types.

pywin32 trouve ces numéros dans la bibliothèque de types de Word, sans jamais appeler `GetIDsOfNames`. L'adaptateur devra donc décrire ses types, ou il faudra vérifier que pywin32 s'en passe.

| Interface | IID |
|---|---|
| `_Application` | `{00020970-0000-0000-C000-000000000046}` |
| `Documents` | `{0002096C-0000-0000-C000-000000000046}` |
| `_Document` | `{0002096B-0000-0000-C000-000000000046}` |
| `Range` | `{0002095E-0000-0000-C000-000000000046}` |
| `Find` | `{000209B0-0000-0000-C000-000000000046}` |
| `Replacement` | `{000209B1-0000-0000-C000-000000000046}` |
| Bibliothèque de types, version 8.7 | `{00020905-0000-0000-C000-000000000046}` |

## Erreurs

| Situation | HRESULT | Code de Word (`scode`) |
|---|---|---|
| Modèle absent | `0x80020009` | `0x800A1436` |
| Modèle corrompu | `0x80020009` | `0x800A1401` |
| Dossier de sortie absent | `0x80020009` | `0x800A1420` |
| Fichier de sortie verrouillé | `0x80020009` | `0x800A14E9` |
| Export PDF vers un dossier absent ou un fichier verrouillé | `0x80020009` | `0x80004005` |
| Format inconnu de `SaveAs2` | `0x80020009` | `0x800A1200` |
| Format inconnu de `ExportAsFixedFormat` | `0x80020009` | `0x80070057` |
| Valeur de remplacement de 256 caractères | `0x80020009` | `0x800A16DE` |
| Document déjà fermé | `0x80010108` | |
| Word déjà quitté | `0x800706BA` | |
| Membre inconnu | `AttributeError` levée par pywin32 | |

Ne sont pas des erreurs : un fichier de sortie existant est écrasé, et un repère absent donne `False`. Un enregistrement en PDF par `SaveAs2` ne change pas le nom du document ouvert.

## Remplacement : Word et les deux moteurs

ONLYOFFICE et Euro-Office se comportent de la même façon avec `SearchAndReplace`.

| Cas | Word, `Document.Content.Find` | Moteurs | Prévu en phase 2 |
|---|---|---|---|
| Corps, tableau imbriqué, contrôle de contenu, insertion suivie, repère à cheval sur plusieurs mises en forme | remplacé | remplacé | |
| Repère supprimé en suivi des modifications | remplacé, et la suppression disparaît | **remplacé, mais reste supprimé** | comme Word |
| Repère coupé par une suppression suivie | laissé tel quel | laissé tel quel | |
| En-tête, pied de page, note, zone de texte | **laissé tel quel** | **remplacé** | se limiter au corps |
| Casse différente, avec `MatchCase` | laissé tel quel | laissé tel quel | |
| Sans `MatchCase`, repère comme `{{Nom}}` | remplacé, valeur exacte | remplacé, valeur exacte | |
| Sans `MatchCase`, mot ordinaire | remplacé, casse de la valeur adaptée (`NOM` devient `DUPONT`) | non mesuré | erreur explicite |
| Valeur vide | repère supprimé | repère supprimé | |
| `^p` ou retour chariot (`\r`) dans la valeur | nouveau paragraphe | **perdu sans erreur** | comme Word |
| `^&` dans la valeur | texte trouvé | texte `^&` | comme Word |
| `^^` dans la valeur | `^` | `^` | |
| Apostrophe et guillemets droits | deviennent typographiques (`D’Angelo`) | conservés | garder la valeur exacte |
| Tabulation, saut de ligne de Word (`\v`) | tabulation, saut de ligne | comme Word | |
| `\n` dans la valeur | caractère brut, sans nouvelle ligne | comme Word | |
| Plus de 255 caractères | erreur | accepté | même erreur que Word |

## Piège de pywin32

En liaison tardive, pywin32 ignore sans erreur tout argument placé après un argument omis. `Find.Execute(FindText=…, ReplaceWith=…, Replace=2)` renvoie `True` et ne remplace rien ; `Documents.Open(FileName=…, ReadOnly=True)` ouvre en écriture. Constaté avec les versions 308, 310, 311 et 312 ; un correctif attend depuis 2023 ([pywin32#2150](https://github.com/mhammond/pywin32/pull/2150)). PowerShell n'a pas ce défaut.

L'application cliente de test passe donc tous ses arguments par position, sans en sauter. Une application réelle écrite avec pywin32 peut avoir ce défaut avec Word aussi : le vérifier avant d'accuser l'adaptateur.
