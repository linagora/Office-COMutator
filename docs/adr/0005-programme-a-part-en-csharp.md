# L'adaptateur COM est un programme à part, en C# sur .NET Framework

Windows lance `PocWord.exe` chaque fois qu'une application cliente demande un objet `Application`. Un processus ne sert qu'une session : s'il plante, il n'emporte qu'elle, et les applications de 32 et de 64 bits l'appellent de la même façon. Il est écrit en C# pour .NET Framework 4.8, qui fait partie de Windows : rien d'autre n'est à installer sur le poste. Roslyn, le compilateur libre du SDK de .NET, le compile sans télécharger de paquet.

## Options écartées

- **Une bibliothèque chargée dans l'application cliente** : il en faudrait une par architecture, et ses pannes feraient tomber l'application.
- **C++ avec MinGW-w64** : libre de bout en bout, mais toutes les réponses aux appels COM seraient à écrire.
- **Python et pywin32** : à installer sur chaque poste.
- **Le .NET libre, successeur de .NET Framework** : absent de Windows, il serait à installer sur chaque poste ou à livrer avec le programme.
- **Le compilateur `csc.exe` de Windows** : il n'est pas libre et s'arrête à C# 5.

## Conséquences

- .NET Framework n'est pas libre, pas plus que Windows, dont il fait partie.
- Compiler l'adaptateur COM demande un Windows avec le SDK de .NET. Le poste, lui, n'en a pas besoin.
- .NET Framework exécuterait une méthode que l'application cliente ne fait que lire, comme `Quit`. L'adaptateur COM reçoit donc lui-même les appels.
- Le programme est compilé en 32 bits : c'est la forme qui marche partout, d'après les [essais](../findings.md#adaptateur-com).
