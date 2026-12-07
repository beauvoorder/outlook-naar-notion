# Naar Notion – Outlook add-in

Deze repository bevat de Outlook-add-in (GitHub Pages) en de Cloudflare Worker API (map `worker/`).

## Wat deze versie doet
- Leest onderwerp, afzender, item-aanmaaktijd, tekstinhoud en gewone bestandsbijlagen van de geopende e-mail via Office.js.
- Verstuurt die gegevens pas na een bewuste klik op **Verzenden naar Notion**.
- De Worker uploadt bijlagen naar Notion en maakt één rij in de bestaande database **Email inbox**.
- Dubbele import van hetzelfde Outlook-bericht wordt herkend.
- De bijlagen gaan als multipart/form-data naar de Worker; ze worden niet als grote Base64-JSON-payload verpakt.

## Beperkingen van de eerste versie
- Maximaal 10 bestanden, 8 MiB per bestand en 15 MiB totaal.
- Alleen normale Base64-bestandsbijlagen. Cloudbijlagen/OneDrive-links en Outlook-itembijlagen zijn niet rechtstreeks ondersteund.
- Outlook levert via deze Office.js-eigenschap `dateTimeCreated` (aanmaaktijd van het item), niet een gegarandeerde ontvangsttijd.
- E-mailbody wordt als platte tekst opgeslagen; ingewikkelde HTML-opmaak en tabellen worden niet behouden.

## Beveiliging
- Zet NOOIT Notion API tokens of `APP_SHARED_SECRET` in deze repository.
- Stel deze uitsluitend in als Cloudflare Worker Secrets.
- De persoonlijke toegangssleutel wordt door de gebruiker in het Outlook-paneel ingevoerd en blijft alleen in het geheugen van het paneel.
- De eerste versie gebruikt een persoonlijk gedeeld geheim als Worker-authenticatie. Dit is bedoeld voor persoonlijk gebruik; deel de sleutel niet.
- Origin-controle is aanvullende bescherming, geen vervanging van de bearer sleutel.

## GitHub Pages
Publiceer vanuit branch `main`, map `/ (root)`.

## Cloudflare Worker
1. Importeer deze GitHub-repository als **Worker** in Cloudflare Workers Builds.
2. Stel de root directory in op `worker`.
3. De entrypoint is `index.js`; configbestand is `wrangler.toml`.
4. Voeg in Worker Settings → Variables and Secrets twee Secrets toe:
   - `NOTION_API_KEY`: interne Notion-integratiesleutel met toegang tot de database Email inbox en Insert content.
   - `APP_SHARED_SECRET`: willekeurige geheime waarde van minimaal 32 tekens.
5. Deploy de Worker en test `https://<worker>.workers.dev/health`.
6. Vul in Outlook het Worker-adres en dezelfde APP_SHARED_SECRET in.

## Notion-doel
De Worker gebruikt de data source:
`42fa62a4-cecc-8080-8232-000b8796a0a4`
en de eigenschappen Onderwerp, Afzender, Datum, Outlook ID en Bestanden en media.

## Licentie
Gebruik en wijziging voor persoonlijk gebruik.
