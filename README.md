# Naar Notion – Outlook add-in

Deze repository bevat:
- De Outlook-add-in, gepubliceerd via GitHub Pages.
- Een Cloudflare Worker-backend in de map `worker/`.

## Functionaliteit
- Leest onderwerp, afzender, datum, tekstinhoud en gewone bestandsbijlagen van de geopende e-mail via Office.js.
- Verstuurt pas na een bewuste klik op **Verzenden naar Notion**.
- De Worker uploadt gewone bestanden naar Notion en maakt één rij in de bestaande database **Email inbox**.
- Dubbele import van hetzelfde Outlook-ID wordt herkend.
- De e-mailtekst wordt als inhoud van de Notion-pagina opgeslagen.

## Beperkingen van de eerste gratis versie
- Maximaal 10 gewone bijlagen.
- Maximaal 3 MB per bestand en 4 MB totaal per e-mail.
- Inline afbeeldingen worden overgeslagen.
- Cloudbijlagen die Outlook als URL levert, en bijlagen via **Upload and share**, worden niet als bestand gekopieerd.
- Outlook-itembijlagen (.eml/.icalendar) zijn niet inbegrepen.

## Beveiliging
- Zet NOOIT Notion API tokens of `APP_SHARED_SECRET` in deze repository.
- Stel deze uitsluitend in als Cloudflare Worker Secrets.
- De persoonlijke toegangssleutel wordt door de gebruiker in het Outlook-paneel ingevoerd en blijft alleen in het geheugen van dat paneel.
- De eerste versie gebruikt een persoonlijk gedeeld geheim als Worker-authenticatie. Dit is voor persoonlijk gebruik; deel de sleutel niet.
- Origin-controle is aanvullende bescherming, geen vervanging van de bearer sleutel.
- De publieke repository bevat geen API-tokens of geheimen.

## GitHub Pages
Publiceer vanuit branch `main`, map `/ (root)`.

## Cloudflare Worker
1. Meld je aan bij Cloudflare en open **Workers & Pages**.
2. Kies **Create application → Workers → Connect to Git** (of de beschikbare Git-integratie).
3. Koppel deze GitHub-repository.
4. Stel de root directory in op `worker`.
5. Wrangler-config: `wrangler.toml`; entrypoint: `index.js`.
6. Deploy de Worker.
7. Open Worker → Settings → Variables and Secrets en voeg als **Secrets** toe:
   - `NOTION_API_KEY`: interne Notion-integratiesleutel met lees- en invoegrechten.
   - `APP_SHARED_SECRET`: willekeurige, privé gehouden waarde van minstens 32 tekens.
8. Deploy opnieuw na het toevoegen van de secrets.
9. Test `https://<worker-naam>.<account>.workers.dev/health`.
10. Vul in Outlook het Worker-adres en dezelfde APP_SHARED_SECRET in.

## Notion-toegang
De interne Notion-integratie moet gedeeld zijn met de database **Email inbox**. Schakel de mogelijkheden in om inhoud te lezen en inhoud in te voegen/bij te werken.

## Notion-doel
Data source:
`42fa62a4-cecc-8080-8232-000b8796a0a4`

Eigenschappen:
- Onderwerp
- Afzender
- Datum
- Outlook ID
- Bestanden en media

De bestaande standaardstatus **Nieuw** blijft door Notion ingesteld. Selecteren, Type, HVAC-projecten en Taken blijven handmatig beschikbaar.

## Licentie
Gebruik en wijziging voor persoonlijk gebruik.
