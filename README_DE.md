# EasyLife 365 OneNote Template Function

Diese Azure Function kopiert OneNote-Vorlagen automatisch in das neue OneNote-Notizbuch, das EasyLife 365 beim Erstellen einer Microsoft-365-Gruppe oder eines Teams anlegt.

Die Vorlage kann in einer SharePoint-Site oder in einer Microsoft-365-Gruppe liegen. Es können eine oder mehrere Sections inklusive ihrer Seiten kopiert werden. Die Zielgruppe muss nicht vorher bekannt sein: EasyLife sendet ihre ID nach der Bereitstellung an den Webhook.

**Autoren:** Andy Bui, uniQconsulting ag

## Was wird benötigt?

- Microsoft-365-Tenant mit einer OneNote-Vorlage
- Azure-Abonnement
- GitHub-Konto
- EasyLife 365 mit Berechtigung zum Erstellen einer Team-/Gruppen-Automation
- Azure Function App mit Node.js auf Flex Consumption oder einem anderen unterstützten Plan
- eine Microsoft-Entra-App-Registrierung für Microsoft Graph

## Schnellstart

1. Dieses Repository auf GitHub forken.
2. Im Fork unter **Settings → Secrets and variables → Actions** die drei Azure-Deployment-Secrets eintragen.
3. Im Azure Portal eine Function App mit GitHub Deployment Center verbinden oder den vorhandenen Workflow verwenden.
4. Die Microsoft-Graph-App-Registrierung und Function-App-Einstellungen konfigurieren.
5. Einen Function Key erzeugen.
6. In EasyLife einen aktiven OneNote-Automation-Step mit Webhook anlegen.
7. Eine Testgruppe provisionieren und das neue OneNote prüfen.

## 1. Repository forken

Öffne dieses Repository auf GitHub und wähle **Fork**. Verwende anschliessend deinen eigenen Fork als Quelle für das Deployment. Die weiteren Schritte beziehen sich auf den Fork, nicht auf das Original-Repository.

Lokal ist kein Klonen erforderlich. Falls du lokal arbeiten möchtest:

```powershell
git clone https://github.com/<organisation-oder-benutzer>/<dein-fork>.git
cd easylife-onenote-extension
npm install
npm run build
```

## 2. Azure Function App erstellen

Erstelle im Azure Portal eine Function App mit diesen Eckdaten:

- Runtime stack: **Node.js**
- Node-Version: **22 LTS** oder eine vom Repository unterstützte LTS-Version
- Region: nach deiner Umgebung
- Hosting: **Flex Consumption** ist möglich und benötigt OIDC-Deployment
- Betriebssystem: Linux

Danach öffnest du **Deployment Center** und verbindest die Function App mit deinem GitHub-Fork:

1. Source: **GitHub**
2. Organisation oder Benutzer auswählen
3. Repository auswählen
4. Branch: `main`
5. Build provider: **GitHub Actions**
6. Für Flex Consumption: **User-assigned identity** beziehungsweise OIDC verwenden

Azure erzeugt dabei normalerweise einen Workflow unter `.github/workflows/`. Dieser muss `azure/login@v2` mit OIDC verwenden. Der Workflow braucht die Berechtigung:

```yaml
permissions:
  id-token: write
  contents: read
```

Ein Publish Profile ist für Flex Consumption nicht geeignet, weil dort Kudu und ZipDeploy nicht verfügbar sind.

### GitHub Deployment Secrets

Der Workflow verwendet diese drei Secrets. Azure Deployment Center kann sie beim Verbinden automatisch anlegen. Falls du den Workflow manuell einrichtest, müssen sie im Fork unter **Settings → Secrets and variables → Actions** exakt so vorhanden sein:

| Secret | Inhalt |
|---|---|
| `AZURE_CLIENT_ID` | Client-ID der Deployment-Identität |
| `AZURE_TENANT_ID` | ID des Microsoft-Entra-Tenants |
| `AZURE_SUBSCRIPTION_ID` | ID des Azure-Abonnements |

Der Workflow deployt auf die Function App, die in der Repository-Variable `AZURE_FUNCTIONAPP_NAME` steht. Diese unter **Settings → Secrets and variables → Actions → Variables** im Fork anlegen, sonst zeigt der Workflow auf die Function App des Original-Repositories und das Deployment schlägt fehl.

| Variable | Wert |
|---|---|
| `AZURE_FUNCTIONAPP_NAME` | Name der eigenen Function App |

Wird die Function App stattdessen über das Azure Deployment Center verbunden, legt Azure einen eigenen Workflow mit eigenen Secret-Namen an. In dem Fall den hier mitgelieferten Workflow löschen oder deaktivieren, damit nicht beide laufen.

Die Deployment-Identität benötigt auf der Function App mindestens **Contributor** oder **Website Contributor**. Zusätzlich muss eine Federated Credential für deinen Fork und den Branch `main` existieren.

## 3. Microsoft Graph konfigurieren

Die Function benötigt eine separate Microsoft-Entra-App-Registrierung für Microsoft Graph. Die bestehende EasyLife-App-Registrierung wird für den Webhook mit Function Key nicht benötigt.

In **API permissions** → **Add a permission** → **Microsoft Graph** → **Application permissions** hinzufügen:

- `Sites.ReadWrite.All`
- `Group.Read.All`

Nur für das Anheften einer Teams-Registerkarte zusätzlich:

- `Channel.ReadBasic.All`
- `TeamsTab.Create`

Wird `removeTab` verwendet oder soll der Registerkartenname korrigiert werden, reicht `TeamsTab.Create` nicht aus. Stattdessen:

- `TeamsTab.ReadWriteForTeam.All`

Diese eine Berechtigung deckt Anlegen, Lesen, Umbenennen und Entfernen ab und ersetzt `TeamsTab.Create`.

Optional für den Versuch, die OneNote-Registerkarte vorzukonfigurieren:

- `Notes.Read.All`

Danach unbedingt **Grant admin consent** für den Tenant ausführen.

> **Warum nicht die OneNote-API?** Microsoft Graph lehnt App-only-Token für die OneNote-API ab (Fehler `40001`, seit 31.03.2025 erzwungen). Dieses Projekt kopiert OneNote-Sections deshalb als zugrunde liegende `.one`-Dateien über die SharePoint-Drive-API, die App-only weiterhin unterstützt. `Notes.ReadWrite.All` wird nicht benötigt.

Unter **Certificates & secrets** ein Client Secret erstellen. Den Secret-Wert direkt kopieren; er wird später nicht erneut vollständig angezeigt.

## 4. Function App konfigurieren

In Azure: **Function App → Settings → Environment variables**. Diese Werte als Application Settings eintragen:

| Einstellung | Wert |
|---|---|
| `GRAPH_TENANT_ID` | Tenant-ID des Microsoft-365-Tenants |
| `GRAPH_CLIENT_ID` | Client-ID der Graph-App-Registrierung |
| `GRAPH_CLIENT_SECRET` | Client-Secret der Graph-App-Registrierung |

### Provisorischer asynchroner Webhook

Standardmässig bleibt die bisherige synchrone Verarbeitung aktiv. Für einen Test kann `ONENOTE_ASYNC_ENABLED=true` gesetzt werden. Zusätzlich muss `AzureWebJobsStorage` als Storage-Account-**Connection String** konfiguriert sein; reine Identity-basierte `AzureWebJobsStorage__...`-Einstellungen werden von diesem Prototyp noch nicht unterstützt. Der Function-Host benötigt Zugriff auf Azure Queue Storage und Blob Storage des Accounts. Für lokale Tests kann Azurite mit `AzureWebJobsStorage=UseDevelopmentStorage=true` verwendet werden.

Der Webhook bestätigt einen gültigen Auftrag erst nach dem Speichern in der Queue `onenote-provisioning` mit HTTP `202` und einer `jobId`. `202` bedeutet **angenommen**, nicht erfolgreich kopiert. Bei einem Speicherfehler antwortet er mit `503`, damit EasyLife den Aufruf wiederholen kann. Der Hintergrund-Trigger kopiert die Sections; Notebook-Klonen mit `targetNotebookName` wird im asynchronen Modus ausdrücklich mit `400` abgelehnt.

Eine Blob-Lease verhindert gleichzeitige Verarbeitung derselben Gruppe über mehrere Instanzen hinweg. Abgeschlossene identische Aufträge werden anhand von Gruppen-ID, EasyLife-Request-ID (falls vorhanden) und den aufgelösten Parametern erkannt; ihre Statusmarker liegen im Container `onenote-provisioning-state`. Bei veränderten Parametern entsteht ein neuer Auftrag. Ohne Request-ID werden identische Aufträge für dieselbe Gruppe dauerhaft als derselbe Auftrag betrachtet. Marker nicht löschen, solange verspätete Wiederholungen möglich sind.

Fehlerhafte Nachrichten werden vom Functions-Host erneut versucht und nach zehn Zustellungen in `onenote-provisioning-poison` abgelegt. Das Ergebnis ist über die `jobId` in Application Insights / den Function-Logs sichtbar; es wird **nicht** nachträglich an EasyLife gemeldet. Die Poison-Queue muss überwacht und Fehler müssen manuell untersucht werden. Keine automatisierte Alarmierung ist im Prototyp enthalten.

**Einschränkung:** Queue und Kopiervorgang bilden keine gemeinsame Transaktion. Bei Absturz oder Verlust der Lease nach dem Kopieren, aber vor dem Speichern des Abschlussmarkers, kann ein Retry erneut kopieren und zwischenzeitliche Änderungen überschreiben. Auch unterschiedliche Aufträge für dieselbe Gruppe werden zwar serialisiert, können aber nacheinander denselben Abschnitt ersetzen. Vor produktivem Einsatz mit Test-Teams prüfen und eine sichere Wiederanlauf-/Wiederherstellungsstrategie festlegen.

### Vorlage aus einer SharePoint-Site

Für die Vorlage aus `https://<tenant>.sharepoint.com/sites/<site>`:

| Einstellung | Wert |
|---|---|
| `DEFAULT_TEMPLATE_SITE_URL` | Vollständige SharePoint-Site-URL |
| `DEFAULT_TEMPLATE_NOTEBOOK_NAME` | Name des OneNote-Notizbuchs, z. B. `Vorlage` |
| `DEFAULT_TEMPLATE_SECTION_NAMES` | Optional, kommagetrennt; leer bedeutet alle Sections |
| `DEFAULT_TARGET_SECTION_NAMES` | Optional, kommagetrennt; leer verwendet die Originalnamen |

Beispiel:

```text
DEFAULT_TEMPLATE_SITE_URL=https://uniqconsultingch.sharepoint.com/sites/T-int-M365
DEFAULT_TEMPLATE_NOTEBOOK_NAME=Vorlage
DEFAULT_TEMPLATE_SECTION_NAMES=Besprechungen,Dokumentation
DEFAULT_TARGET_SECTION_NAMES=Besprechungen,Dokumentation
```

### Vorlage aus einer Microsoft-365-Gruppe

Alternativ kann eine Vorlagen-Gruppe verwendet werden:

| Einstellung | Wert |
|---|---|
| `DEFAULT_TEMPLATE_GROUP_ID` | Gruppen-ID der Vorlagen-Gruppe |
| `DEFAULT_TEMPLATE_NOTEBOOK_NAME` | Optionaler Name des Vorlage-Notizbuchs |
| `DEFAULT_TEMPLATE_SECTION_NAMES` | Optional, kommagetrennt |
| `DEFAULT_TARGET_SECTION_NAMES` | Optional, kommagetrennt |

Die Vorlagen-Einstellungen dürfen leer bleiben, wenn sie vollständig in der Webhook-URL übergeben werden.

## 5. Webhook in EasyLife einrichten

In EasyLife 365 einen Automation Step vom Typ **Team & Group** öffnen oder erstellen und zu **OneNote** wechseln:

1. **OneNote** aktivieren.
2. Unter **Sections** mindestens eine Section definieren, zum Beispiel `Besprechungen`. Diese Section wird von EasyLife im neuen Notizbuch angelegt.
3. Unter **Naming** die Standard-Notebook-Bereitstellung aktiviert lassen.
4. Unter **Webhook** **Notify via webhook** aktivieren.
5. Bei **Authentication** **Code authentication** wählen.
6. Den Function Key bei **Authentication code** eintragen.
7. Den Automation Step mit **Activate and save** aktivieren und speichern.

Die Webhook-URL lautet:

```text
https://<function-app-name>.azurewebsites.net/api/onenote-template
```

Falls deine EasyLife-Version den Code nicht als Header `x-functions-key` sendet, akzeptiert die Function auch einen `code`-Query-Parameter. Bevorzugt wird das Feld **Authentication code**, weil Keys in URLs in Logs und Konfigurationsansichten auftauchen können.

Den Function Key findest du unter **Function App → Functions → provisionOneNoteTemplate → Function keys**.

### Vorlage pro Automation auswählen

Query-Parameter in der Webhook-URL überschreiben die Application Settings. Für ein SharePoint-Notebook `Vorlage`:

```text
https://<function-app-name>.azurewebsites.net/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FT-int-M365&templateNotebookName=Vorlage&templateSectionName=Besprechungen&targetSectionName=Besprechungen
```

Für alle Sections das Feld `templateSectionName` weglassen:

```text
https://<function-app-name>.azurewebsites.net/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FT-int-M365&templateNotebookName=Vorlage
```

Für mehrere Sections:

```text
...&templateSectionName=Besprechungen,Dokumentation,Traktandenliste
```

### Mehrere Vorlagen kombinieren

`templateNotebookName`, `templateSiteUrl` und `templateGroupId` akzeptieren kommagetrennte Listen. Mehrere Notizbücher derselben Site:

```text
...&templateNotebookName=Vorlage,Status%20meeting
```

Mehrere Sites:

```text
...&templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FA,https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FB
```

Ohne `templateNotebookName` werden alle Notizbücher der angegebenen Sites als Vorlage verwendet. Mit `templateSectionName` lässt sich daraus gezielt eine Section übernehmen, ohne das Notizbuch zu kennen:

```text
...&templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FT-int-M365&templateSectionName=Meeting%20Notes&targetSectionName=%40default
```

Kommt eine Section in mehreren Notizbüchern vor, gewinnt der erste Treffer. Ist eine Site oder ein Notizbuch nicht erreichbar, werden die übrigen Quellen trotzdem verarbeitet.

Jeder Parameter akzeptiert Einzel- und Mehrzahlschreibweise sowie mehrfach wiederholte Query-Parameter. `templateNotebook`, `templateNotebooks`, `templateNotebookName` und `templateNotebookNames` sind gleichwertig; dasselbe gilt für `templateSite`, `templateGroup`, `templateSection` und `targetSection`. Diese Varianten sind ebenfalls gültig:

```text
...&templateNotebooks=Vorlage,Status%20meeting
...&templateNotebook=Vorlage&templateNotebook=Status%20meeting
```

Wird gar kein Parameter gesetzt, werden alle Sections aller gefundenen Vorlage-Notizbücher 1:1 mit ihren Originalnamen kopiert.

### Ganzes Notizbuch klonen statt Abschnitte kopieren

Teams bindet die OneNote-Registerkarte eines Kanals fest an den Kanalabschnitt und blendet die Abschnittsleiste aus. Wer die Abschnitte der Vorlage mit ihren Namen sehen will, kopiert stattdessen das **ganze Notizbuch** in die Gruppen-Site und hängt es als eigene Registerkarte an.

Sobald `targetNotebookName` gesetzt ist, wird dieser Modus verwendet. Das von EasyLife erzeugte Notizbuch bleibt unverändert:

```text
...&templateNotebookName=Notes&targetNotebookName=Vorlage
```

Mit `createTeamsTab` wird das kopierte Notizbuch zusätzlich als Registerkarte im Standardkanal angeheftet. Ohne diesen Parameter wird **keine** Registerkarte angelegt:

```text
...&templateNotebookName=Notes&targetNotebookName=Vorlage&createTeamsTab=true
```

`createTeamsTab=true` übernimmt den Namen aus `targetNotebookName`. Ein abweichender Registerkartenname kann direkt angegeben werden:

```text
...&targetNotebookName=Vorlage&createTeamsTab=Besprechungen
```

`createTab`, `pinTab`, `addTab` und `tabName` sind gleichwertige Schreibweisen. `false`, `0`, `no` oder `nein` schalten das Anheften explizit ab.

#### Tab-Typ wählen

Teams bettet nur Registerkarten ein, für die es eine eigene App gibt. Eine Website-Registerkarte mit einer SharePoint-URL wird nie eingebettet, weil SharePoint das Rendern im Frame verbietet. `tabType` steuert deshalb, welche App verwendet wird:

| `tabType` | Verhalten |
|---|---|
| `onenote` (Standard) | eingebettete OneNote-Registerkarte; einmalig muss ein Anwender über **Registerkarte einrichten** das Notizbuch auswählen |
| `library` | eingebettete SharePoint-Dateiansicht auf den Notizbuchordner |
| `website` | öffnet im Browser statt eingebettet |

```text
...&targetNotebookName=Vorlage&createTeamsTab=true&tabType=onenote
```

Microsoft Graph erlaubt für OneNote-Registerkarten keine Konfiguration. Sie wird deshalb ohne Vorauswahl angeheftet, und der erste Anwender wählt das geklonte Notizbuch einmal aus. Danach ist die Ansicht vollständig eingebettet, inklusive Abschnittsleiste.

Die Function versucht vorher, das Notizbuch über die OneNote-API aufzulösen. Mit App-only-Token antwortet diese seit dem 31.03.2025 mit `40001`; der Fehler steht dann in der Antwort unter `oneNoteApiError`.

Mit `tabNotebookId=auto` wird die Notizbuch-ID stattdessen aus der SharePoint-Sourcedoc-ID abgeleitet und die Registerkarte direkt konfiguriert, sodass die Auswahl entfällt:

```text
...&createTeamsTab=true&tabType=onenote&tabNotebookId=auto
```

Das ist ein undokumentiertes Format. Erscheint die Registerkarte fehlerhaft, genügt es, den Parameter wieder wegzulassen.

#### Namen eindeutig machen

OneNote nummeriert Notizbücher, die für denselben Anwender gleich heissen. Wer in mehreren Teams ist, sieht die Registerkarte deshalb als `Vorlage (1)`, sobald er sie öffnet. Abhilfe schafft ein eindeutiger Notizbuchname über den Platzhalter `{group}`, der durch den Teamnamen ersetzt wird:

```text
...&targetNotebookName=CDC%20Vorlage%20%7Bgroup%7D&createTeamsTab=CDC%20Vorlage
```

Aus `CDC Vorlage {group}` wird dann zum Beispiel `CDC Vorlage Projekt Contoso`. Die Registerkarte kann weiterhin kurz `CDC Vorlage` heissen. Teams benennt sein eigenes Notizbuch aus genau demselben Grund `<Team> Notebook`.

`{groupName}` ist eine gleichwertige Schreibweise.

#### Registerkarten entfernen
`removeTab` entfernt Registerkarten des Standardkanals anhand ihres Namens, zum Beispiel das leere Notizbuch von EasyLife:

```text
...&createTeamsTab=true&removeTab=Notes
```

Mehrere Namen sind kommagetrennt möglich. Entfernt wird nur die Registerkarte; das Notizbuch selbst bleibt in SharePoint bestehen. Dafür wird die Berechtigung `TeamsTab.ReadWriteForTeam.All` benötigt.

#### Zielbibliothek wählen

Standardmässig wird das geklonte Notizbuch in dieselbe Bibliothek gelegt wie das Gruppen-Notizbuch, also üblicherweise **Site Assets**. Mit `targetLibrary` lässt sich eine andere Bibliothek der Team-Site wählen:

```text
...&targetNotebookName=Vorlage&targetLibrary=Documents
```

`Documents` ist die Bibliothek, die in Teams unter **Dateien** sichtbar ist. Das kann für Backup-Werkzeuge und für Anwender übersichtlicher sein.

Teams zeigt unter **Dateien** allerdings nicht die Wurzel der Bibliothek, sondern den Ordner des Kanals. Für den Standardkanal ist das `General`, unabhängig von der Anzeigesprache. Mit `targetFolder` landet das Notizbuch genau dort:

```text
...&targetNotebookName=Vorlage&targetLibrary=Documents&targetFolder=General
```

Ohne `targetFolder` liegt das Notizbuch in der Wurzel der Bibliothek und ist in Teams unter **Dateien** nicht sichtbar.

Die Registerkarte öffnet die SharePoint-Ansicht des Notizbuchs, in der die Abschnittsleiste sichtbar ist. Schlägt das Anheften fehl, zum Beispiel wegen fehlender Berechtigung, bleibt das kopierte Notizbuch trotzdem bestehen und die Antwort enthält `tabError`.

In diesem Modus werden `templateSectionName` und `targetSectionName` nicht verwendet, weil das Notizbuch samt aller Abschnitte übernommen wird.

### Zielabschnitt steuern

Standardmässig wird der Abschnitt der Vorlage übernommen: Im Ziel-Notizbuch entsteht ein eigener Abschnitt mit demselben Namen wie in der Vorlage. Dafür genügt es, `targetSectionName` wegzulassen.

`targetSectionName` steuert, wohin kopiert wird:

| Wert | Ergebnis |
|---|---|
| weggelassen oder `@source` | eigener Abschnitt mit dem Namen aus der Vorlage |
| `@default` | überschreibt den Standardabschnitt (`Allgemein`, `General`, ...) |
| beliebiger Name | eigener Abschnitt mit genau diesem Namen |

Der Abschnitt der Vorlage bleibt also erhalten:

```text
...&templateSectionName=Status%20meeting
```

Explizit derselbe Abschnitt wie in der Vorlage:

```text
...&templateSectionName=Status%20meeting&targetSectionName=%40source
```

Eigener Zielname:

```text
...&templateSectionName=Status%20meeting&targetSectionName=Besprechungen
```

Beides lässt sich pro Abschnitt mischen:

```text
...&templateSectionName=Status%20meeting,Dokumentation&targetSectionName=%40source,%40default
```

Die Teams-Registerkarte eines Kanals ist fest an den Standardabschnitt des Notizbuchs gebunden, dessen Name je nach Tenant-Sprache variiert (`General`, `Allgemein`, ...). Mit `@default` wird genau dieser Abschnitt überschrieben, damit die Vorlage dort erscheint, wo Anwender zuerst hinschauen. Dann entsteht aber kein eigener Abschnitt:

```text
...&templateSectionName=Status%20meeting&targetSectionName=%40default
```

Die Function sucht gezielt nach einem bekannten Standardabschnitt (`General`, `Allgemein`, `Meeting Notes` usw.). Sind mehrere vorhanden, verwendet sie den ersten gefundenen; eine eindeutige Bindung an die Teams-Registerkarte ist damit nicht garantiert. Ist kein bekannter Name vorhanden, bricht sie mit einem Fehler ab, statt eine beliebige Section zu überschreiben. Bei `@default` wird die Vorlage zuerst unter ihrem eigenen Dateinamen vollständig kopiert und geprüft. Danach wird der leere EasyLife-Standardabschnitt entfernt, sofern er nicht zugleich ein absichtlich gesetztes Ziel ist. Dadurch bleibt bei einer Vorlage genau ein Abschnitt mit Inhalt übrig.

Ein leerer, von EasyLife erzeugter Abschnitt kann nach dem Kopieren entfernt werden:

```text
...&removeTargetSection=General
```

Mehrere Abschnitte können kommagetrennt entfernt werden. `removeTargetSection` bezieht sich auf den Dateinamen im Ziel-Notizbuch und wird erst nach dem Kopieren aller Vorlagenabschnitte ausgeführt.

> **Anzeigename gegen Dateiname:** Die Function arbeitet auf den `.one`-Dateien. Der in OneNote angezeigte Abschnittsname steckt jedoch **innerhalb** der Datei. Wurde ein Abschnitt in OneNote umbenannt, können beide auseinanderlaufen: Die Datei heißt zum Beispiel `Status meeting.one`, OneNote zeigt aber `Meeting Notes`. Für `templateSectionName` gilt immer der **Dateiname**, den die Fehlermeldung unter `Available sections` auflistet. Der im Ziel angezeigte Name kommt weiterhin aus der Datei und bleibt deshalb `Meeting Notes`, unabhängig von `targetSectionName`.

Das Ziel wird nicht in der URL konfiguriert. EasyLife sendet die neue Gruppen-ID nach der Bereitstellung im Payload, normalerweise unter `group.id`.

### Rezepte: die passende URL bauen

Die folgenden Beispiele bauen aufeinander auf. Beginne mit Stufe 1 und ergänze nur, was du wirklich brauchst. Als Platzhalter dienen:

```text
<app>   = func-app-easylife365-onenote-extension.azurewebsites.net
<site>  = https://contoso.sharepoint.com/sites/Vorlagen
```

In allen Beispielen ist `<site>` URL-kodiert als `https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FVorlagen`. Leerzeichen werden zu `%20`, das Zeichen `@` zu `%40`.

#### Stufe 1: alles aus einer Vorlage übernehmen

Der kürzestmögliche Aufruf. Alle Abschnitte aller Notizbücher der Site werden unter ihren Originalnamen in das EasyLife-Notizbuch kopiert.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FVorlagen
```

#### Stufe 2: ein bestimmtes Notizbuch als Vorlage

Sinnvoll, sobald die Site mehrere Notizbücher enthält.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FVorlagen&templateNotebookName=Vorlage
```

#### Stufe 3: nur einen Abschnitt übernehmen

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FVorlagen&templateNotebookName=Vorlage&templateSectionName=Besprechungen
```

Mehrere Abschnitte kommagetrennt: `&templateSectionName=Besprechungen,Dokumentation`

#### Stufe 4: Inhalt sofort in der Teams-Registerkarte zeigen

Die Kanalregisterkarte **Notes** ist fest an den Standardabschnitt gebunden. `@default` überschreibt genau diesen, sodass Anwender den Inhalt ohne Klick sehen. Dafür entsteht kein eigener Abschnitt.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FVorlagen&templateNotebookName=Vorlage&templateSectionName=Besprechungen&targetSectionName=%40default
```

#### Stufe 5: eigenes Notizbuch mit eigener Registerkarte

Empfohlen, wenn die Abschnittsstruktur der Vorlage sichtbar bleiben soll. Das ganze Notizbuch wird geklont und als eingebettete OneNote-Registerkarte angeheftet. `tabNotebookId=auto` erspart den einmaligen Auswahldialog.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FVorlagen&templateNotebookName=Vorlage&targetNotebookName=Projektvorlage&createTeamsTab=true&tabType=onenote&tabNotebookId=auto
```

#### Stufe 6: leere EasyLife-Registerkarte ausblenden

Wie Stufe 5, zusätzlich wird die leere Registerkarte **Notes** entfernt. Das Notizbuch selbst bleibt in SharePoint erhalten.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FVorlagen&templateNotebookName=Vorlage&targetNotebookName=Projektvorlage&createTeamsTab=true&tabType=onenote&tabNotebookId=auto&removeTab=Notes
```

#### Stufe 7: Ablageort steuern

Legt das geklonte Notizbuch in die Bibliothek **Documents**, also dorthin, wo Teams unter **Dateien** hinzeigt.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FVorlagen&templateNotebookName=Vorlage&targetNotebookName=Projektvorlage&targetLibrary=Documents&createTeamsTab=true&tabType=onenote&tabNotebookId=auto&removeTab=Notes
```

### Welche Variante passt?

| Ziel | Empfohlene Stufe |
|---|---|
| Inhalt sofort sichtbar, kein zusätzlicher Tab | Stufe 4 mit `targetSectionName=@default` |
| Abschnittsnamen der Vorlage bleiben erhalten | Stufe 5 |
| Aufgeräumte Kanalleiste ohne leeres Notizbuch | Stufe 6 |
| Notizbuch soll unter **Dateien** auffindbar sein | Stufe 7 |
| Mehrere Vorlagen kombinieren | Stufe 3 mit kommagetrennten Listen |

### Parameterreferenz

| Parameter | Standard | Wirkung |
|---|---|---|
| `templateSiteUrl` | – | Site mit der Vorlage; Pflicht, sofern nicht `templateGroupId` gesetzt ist |
| `templateGroupId` | – | Alternative Quelle: Microsoft-365-Gruppe |
| `templateNotebookName` | alle Notizbücher | schränkt auf bestimmte Notizbücher ein |
| `templateSectionName` | alle Abschnitte | schränkt auf bestimmte Abschnitte ein; erwartet den **Dateinamen** |
| `targetSectionName` | `@source` | `@source`, `@default` oder ein eigener Name |
| `targetNotebookName` | – | schaltet auf Notizbuch-Klon um |
| `targetLibrary` | Bibliothek des Gruppen-Notizbuchs | Zielbibliothek für den Klon |
| `createTeamsTab` | aus | heftet eine Registerkarte an; akzeptiert `true` oder einen Namen |
| `tabType` | `onenote` | `onenote`, `library` oder `website` |
| `tabNotebookId` | – | `auto` konfiguriert die Registerkarte ohne Auswahldialog |
| `removeTab` | – | entfernt Registerkarten anhand ihres Namens |
| `removeTargetSection` | – | entfernt Zielabschnitte nach dem Kopieren anhand ihres Dateinamens |

Alle Parameter akzeptieren Einzahl- und Mehrzahlschreibweise sowie kommagetrennte Listen. Fehlt ein Parameter in der URL, greift die entsprechende Application Setting.

## 6. Testen

1. Prüfe, dass das Vorlage-Notizbuch existiert und die Vorlage-Sections mindestens eine Seite enthalten.
2. Prüfe, dass die Graph-App Admin Consent erhalten hat.
3. Prüfe, dass die Function App deployed und die Application Settings gespeichert sind.
4. Speichere den EasyLife-Step mit **Activate and save**.
5. Provisioniere eine Testgruppe.
6. Azure Portal: **Function App → Functions → provisionOneNoteTemplate → Invocations** öffnen.
7. Prüfe den HTTP-Ergebniscode und die kopierten Seiten im Ziel-OneNote.

Ein erfolgreicher Aufruf sieht ungefähr so aus:

```json
{
  "status": "ok",
  "sectionsCopied": [{ "from": "vorlage", "to": "allgemein" }],
  "templateNotebooks": ["Site Assets/T-int-M365 Notebook"],
  "targetNotebook": "Site Assets/Projekt Contoso Notebook",
  "filesInTargetNotebook": ["Allgemein.one", "Projekt Contoso Notebook.onetoc2"]
}
```

## Fehlerbehebung

| Ergebnis | Ursache oder Lösung |
|---|---|
| `401` | Function Key fehlt oder ist falsch. In EasyLife **Code authentication** und den aktuellen Function Key verwenden. |
| `400` | EasyLife-Payload enthält keine Gruppen-ID oder es fehlt `templateSiteUrl` beziehungsweise `templateGroupId`. |
| `403` | Der Graph-App fehlt `Sites.ReadWrite.All` oder der Admin Consent. |
| `Notebook "..." not found` | Name des **Notizbuchs** verwenden, nicht den des Abschnitts. Die Fehlermeldung listet alle geprüften Bibliotheken und Ordner auf. |
| Section nicht gefunden | Exakten Abschnittsnamen aus dem Vorlage-Notizbuch verwenden. Ohne Angabe werden alle Abschnitte kopiert. |
| Abschnitte erscheinen nicht in OneNote | Siehe unten. |

### Abschnitte erscheinen nicht in OneNote

Die Function wartet bis zu 150 Sekunden auf die Bestätigung von Microsoft Graph und prüft, ob jede `.one`-Datei im Ziel dieselbe Grösse wie die Vorlagendatei hat. Meldet Graph einen Fehler, kann der Status nicht geprüft werden oder stimmen die Dateien vor Ablauf des Zeitlimits nicht überein, antwortet der Webhook mit einem Fehler statt mit Erfolg. EasyLife kann den fehlgeschlagenen Lauf dann anzeigen oder wiederholen.

Nach bestätigtem Kopieren muss OneNote die Abschnittsdateien noch in sein Inhaltsverzeichnis (`.onetoc2`) aufnehmen, wenn das Notizbuch geöffnet und synchronisiert wird. Neu kopierte Abschnitte können daher weiterhin verzögert erscheinen.

Prüfe zuerst das Aufrufergebnis. `filesInTargetNotebook` zeigt, was physisch im Zielordner liegt:

```json
{ "filesInTargetNotebook": ["Open Notebook.onetoc2", "Vorlage.one"] }
```

Sind die `.one`-Dateien aufgeführt, hat das Kopieren funktioniert und es liegt an der OneNote-Indizierung:

1. Notizbuch in Teams schliessen und erneut öffnen.
2. Notizbuch einmal in der OneNote-Desktop-App öffnen; das erzwingt einen erneuten Scan des Ordners.
3. In SharePoint unter **Site Assets → &lt;Gruppe&gt; Notebook** prüfen, ob die Dateien vorhanden sind.

EasyLife wiederholt fehlgeschlagene Webhooks mehrfach; identische Fehlermeldungen kurz nacheinander sind daher normal.

## Sicherheit

- Niemals Client Secrets, Function Keys oder GitHub Secrets in Git, README-Dateien oder Screenshots speichern.
- `local.settings.json` ist lokal und wird durch `.gitignore` nicht versioniert.
- Für produktive Umgebungen Secrets regelmässig erneuern oder Zertifikate beziehungsweise Managed Identity verwenden.
- Die Function kopiert nur in die neu von EasyLife gemeldete Zielgruppe; diese ID wird nicht vorher konfiguriert.

## Entwicklung

```powershell
npm install
npm run build
```

Für die lokale Ausführung mit Azure Functions Core Tools:

```powershell
func start
```

Die HTTP-Function ist in [src/functions/provisionOneNoteTemplate.ts](src/functions/provisionOneNoteTemplate.ts) definiert. Die Graph- und OneNote-Logik befindet sich in [src/services](src/services).

## Lizenz und Eigentum

Dieses Projekt wurde für uniQconsulting ag erstellt. Lizenzierung und Weiterverwendung sind mit uniQconsulting ag zu klären.
