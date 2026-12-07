/* Naar Notion - Outlook add-in
 * Leest e-mailtekst en gewone bestandsbijlagen via Office.js.
 * Verstuurt pas na een bewuste klik naar de beveiligde Worker.
 */
(() => {
  const $ = (id) => document.getElementById(id);
  let currentItem = null;
  let currentAttachments = [];

  function status(message, detail = "") {
    $("status").textContent = message;
    $("detail").textContent = detail;
  }

  function officeAsync(run) {
    return new Promise((resolve, reject) => {
      run((result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
        else reject(new Error(result.error?.message || "Outlook kon de gegevens niet ophalen."));
      });
    });
  }

  async function getAttachmentFile(attachment) {
    const value = await officeAsync((callback) =>
      currentItem.getAttachmentContentAsync(attachment.id, callback)
    );

    const format = String(value?.format || "").toLowerCase();
    if (format !== "base64") {
      const reason = format === "url"
        ? "Dit is een cloudbijlage/OneDrive-link. Outlook geeft hiervoor een URL in plaats van bestandsinhoud."
        : "Dit bijlagetype wordt niet als gewone bestandsinhoud aangeboden (formaat: " + (format || "onbekend") + ").";
      throw new Error("Bijlage '" + attachment.name + "' kan niet rechtstreeks worden geüpload. " + reason);
    }

    const binary = atob(value.content);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);

    return new File(
      [bytes],
      attachment.name || "bijlage",
      { type: attachment.contentType || "application/octet-stream" }
    );
  }

  async function loadEmail() {
    if (!window.Office) {
      status("Outlook Office.js is niet beschikbaar.", "Open deze add-in vanuit Outlook.");
      return;
    }

    await new Promise((resolve) => Office.onReady(resolve));
    currentItem = Office.context.mailbox?.item;
    if (!currentItem) {
      status("Geen e-mail geselecteerd.", "Open eerst een e-mail en start Naar Notion opnieuw.");
      return;
    }

    $("subject").textContent = currentItem.subject || "(geen onderwerp)";
    const from = currentItem.from;
    $("sender").textContent = from
      ? ((from.displayName || "") + " <" + (from.emailAddress || "") + ">")
      : "Niet beschikbaar";

    currentAttachments = Array.from(currentItem.attachments || []);
    $("attachments").textContent = currentAttachments.length
      ? currentAttachments.map(a => a.name).join(", ")
      : "Geen bijlagen";

    $("sendButton").disabled = false;
    status("E-mail herkend.", "Controleer de verbindingsinstellingen en klik op Verzenden naar Notion.");
  }

  async function sendEmail() {
    const endpoint = $("workerUrl").value.trim().replace(/\/$/, "");
    const accessKey = $("accessKey").value;
    if (!/^https:\/\//i.test(endpoint)) {
      status("Vul eerst het HTTPS-adres van de Worker in.");
      return;
    }
    if (accessKey.length < 32) {
      status("De toegangssleutel lijkt te kort.", "Gebruik een willekeurige sleutel van minstens 32 tekens.");
      return;
    }
    if (!currentItem) {
      status("Geen e-mail beschikbaar.");
      return;
    }

    $("sendButton").disabled = true;
    $("sendButton").textContent = "Bezig met verzenden…";

    try {
      const bodyText = await officeAsync((callback) =>
        currentItem.body.getAsync(Office.CoercionType.Text, callback)
      );

      const form = new FormData();
      let totalBytes = 0;
      let includedAttachments = 0;

      for (const attachment of currentAttachments) {
        if (attachment.isInline) continue;
        const file = await getAttachmentFile(attachment);
        totalBytes += file.size;
        if (file.size > 8 * 1024 * 1024 || totalBytes > 15 * 1024 * 1024) {
          throw new Error("De bijlagen zijn te groot voor deze eerste versie (maximum 8 MB per bestand en 15 MB totaal).");
        }
        form.append("attachments", file, file.name);
        includedAttachments++;
      }

      const messageId = currentItem.internetMessageId || currentItem.itemId || "";
      if (!messageId) throw new Error("Outlook heeft geen bericht-ID teruggegeven.");

      const metadata = {
        messageId,
        subject: currentItem.subject || "(geen onderwerp)",
        senderName: currentItem.from?.displayName || "",
        senderAddress: currentItem.from?.emailAddress || "",
        itemCreatedAt: currentItem.dateTimeCreated
          ? new Date(currentItem.dateTimeCreated).toISOString()
          : new Date().toISOString(),
        bodyText: String(bodyText || ""),
        attachmentCount: includedAttachments
      };
      form.append("metadata", JSON.stringify(metadata));

      const response = await fetch(endpoint + "/api/import", {
        method: "POST",
        headers: {
          "Authorization": "Bearer " + accessKey
        },
        body: form
      });

      const result = await response.json().catch(() => ({}));
      if (!response.ok) {
        throw new Error(result.error || ("Backendfout: HTTP " + response.status));
      }

      status(
        result.duplicate ? "Deze e-mail stond al in Notion." : "E-mail succesvol naar Notion verzonden.",
        result.url ? "Notion-pagina: " + result.url : "De Notion-pagina is aangemaakt."
      );
      $("sendButton").textContent = result.duplicate ? "Al opgeslagen" : "Opgeslagen in Notion";
      $("accessKey").value = "";
    } catch (error) {
      status("Verzenden is mislukt.", error.message || String(error));
      $("sendButton").textContent = "Opnieuw proberen";
      $("sendButton").disabled = false;
    }
  }

  $("sendButton").addEventListener("click", sendEmail);
  loadEmail().catch((error) => status("Initialisatie mislukt.", error.message));
})();
