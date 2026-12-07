/* Naar Notion - Outlook add-in
 * Leest e-mailtekst en bijlagen via Office.js.
 * Verstuurt uitsluitend na expliciete klik naar de beveiligde Worker.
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

  function attachmentContent(attachment) {
    return officeAsync((callback) =>
      currentItem.getAttachmentContentAsync(attachment.id, callback)
    ).then((value) => {
      if (!value || typeof value.content !== "string") {
        throw new Error("Geen leesbare inhoud voor bijlage: " + attachment.name);
      }
      // Office.js levert FileAttachment-content in Base64.
      return {
        name: attachment.name || "bijlage",
        contentType: attachment.contentType || "application/octet-stream",
        content: value.content
      };
    });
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

      const attachments = [];
      let totalBytes = 0;
      for (const attachment of currentAttachments) {
        if (attachment.isInline) continue;
        const item = await attachmentContent(attachment);
        const byteLength = Math.floor(item.content.length * 3 / 4);
        totalBytes += byteLength;
        if (byteLength > 8 * 1024 * 1024 || totalBytes > 15 * 1024 * 1024) {
          throw new Error("De bijlagen zijn samen te groot voor deze eerste versie (maximum 15 MB).");
        }
        attachments.push(item);
      }

      const messageId = currentItem.itemId || "";
      if (!messageId) throw new Error("Outlook heeft geen bericht-ID teruggegeven.");

      const payload = {
        messageId,
        subject: currentItem.subject || "(geen onderwerp)",
        senderName: currentItem.from?.displayName || "",
        senderAddress: currentItem.from?.emailAddress || "",
        receivedAt: currentItem.dateTimeCreated
          ? new Date(currentItem.dateTimeCreated).toISOString()
          : new Date().toISOString(),
        bodyText: String(bodyText || ""),
        attachments
      };

      const response = await fetch(endpoint + "/api/import", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Authorization": "Bearer " + accessKey
        },
        body: JSON.stringify(payload)
      });

      const result = await response.json().catch(() => ({}));
      if (!response.ok) {
        throw new Error(result.error || ("Backendfout: HTTP " + response.status));
      }

      status("E-mail succesvol naar Notion verzonden.", result.url ? "Notion-pagina: " + result.url : "De Notion-pagina is aangemaakt.");
      $("sendButton").textContent = "Opgeslagen in Notion";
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
