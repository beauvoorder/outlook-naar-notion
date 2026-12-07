/* Naar Notion - eerste testversie
 * Leest alleen de geselecteerde e-mail uit Outlook.
 * Er wordt nog niets verzonden naar Power Automate of Notion.
 */
(() => {
  const byId = (id) => document.getElementById(id);
  const setText = (id, value) => { byId(id).textContent = value || "—"; };

  function showError(message) {
    setText("status", "E-mail kon niet worden gelezen.");
    setText("detail", message);
  }

  Office.onReady((info) => {
    if (info.host !== Office.HostType.Outlook) {
      showError("Deze add-in moet vanuit Outlook worden geopend.");
      return;
    }

    const item = Office.context.mailbox.item;
    if (!item) {
      showError("Open eerst een e-mail en start daarna Naar Notion.");
      return;
    }

    setText("status", "E-mail gevonden. Dit is een lokale test; er wordt nog niets verstuurd.");
    setText("subject", item.subject || "(geen onderwerp)");
    setText("sender", item.from ? `${item.from.displayName || ""} <${item.from.emailAddress || ""}>` : "Niet beschikbaar");

    const id = item.itemId || "";
    setText("messageId", id ? `${id.slice(0, 28)}${id.length > 28 ? "…" : ""}` : "Niet beschikbaar");
    byId("sendButton").disabled = true;
    setText("detail", "Volgende stap: de beveiligde Power Automate-aanroep koppelen en de juiste Outlook-ID testen.");
  });
})();
