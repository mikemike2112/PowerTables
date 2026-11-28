# Dipendenze di terze parti

Solo licenze MIT / Apache-2.0 / BSD. Licenze verificate sui metadati dei pacchetti NuGet prima dell'aggiunta.

| Pacchetto | Versione | Licenza | Uso |
|---|---|---|---|
| DocumentFormat.OpenXml | 3.5.1 | MIT | I/O OOXML (package, parti, relazioni) e `OpenXmlValidator` |
| PDFsharp | 6.2.4 | MIT | esportazione PDF (solo serie 6.2.x: dalla 6.5 la licenza passa ad AGPL, non aggiornare) |
| System.Security.Cryptography.Pkcs | 10.0.14 | MIT | dipendenza transitiva di PDFsharp/OpenXml, fissata esplicitamente: la 8.0.1 portata dalle dipendenze ha vulnerabilità note (GHSA-846f-f764-76mx, GHSA-2fmv-rv2c-59x7); `dotnet list package --vulnerable --include-transitive` è pulito |
| xunit | 2.9.3 | Apache-2.0 | test |
| xunit.runner.visualstudio | 3.1.4 | Apache-2.0 | esecuzione test |
| Microsoft.NET.Test.Sdk | 17.14.1 | MIT | esecuzione test |
| coverlet.collector | 6.0.4 | MIT | copertura (template del progetto di test) |

Il motore formule, il parser, il formattatore dei numeri, il grafo delle dipendenze e il rendering della griglia sono scritti nel progetto
(nessuna libreria di calcolo, nessun controllo griglia di terze parti). Nessun nome, logo o icona Microsoft nell'applicazione.

## Icona

L'icona dell'applicazione (`src/PowerTables.App/Assets/icon-source.png`, derivata `powertables.png` / `powertables.ico`) è fornita dall'autore del progetto; non proviene da terzi né da risorse Microsoft. Il colore d'accento `#46B862` è campionato dallo sfondo dell'icona.
