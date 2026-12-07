/* Naar Notion - Outlook add-in
 * Leest e-mailtekst en bestandsbijlagen via Office.js.
 * Verstuurt uitsluitend na expliciete klik naar de beveiligde Cloudflare Worker.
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

  function mimeTypeFromName(name) {
    const ext = (String(name || "").split(".").pop() || "").toLowerCase();
    const types = {
      pdf: "application/pdf",
      doc: "application/msword",
      docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      xls: "application/vnd.ms-excel",
      xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      ppt: "application/vnd.ms-powerpoint",
      pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      csv: "text/csv",
      txt: "text/plain",
      rtf: "application/rtf",
      html: "text/html",
      htm: "text/html",
      xml: "application/xml",
      json: "application/json",
      zip: "application/zip",
      png: "image/png",
      jpg: "image/jpeg",
      jpeg: "image/jpeg",
      gif: "image/gif",
      webp: "image/webp",
      tif: "image/tiff",
      tiff: "image/tiff",
      bmp: "image/bmp",
      eml: "message/rfc822",
      ics: "text/calendar"
    };
    return types[ext] || "application/octet-stream";
  }

  function attachmentContent(attachment) {
    return officeAsync((callback) =>
      currentItem.getAttachmentContentAsync(attachment.id, callback)
    ).then((value) => {
      if (!value || typeof value.content !== "string") {
        throw new Error("Geen leesbare inhoud voor bijlage: " + attachment.name);
      }
      const format = String(value.format || "").toLowerCase();
      if (format !== "base64") {
        if (format === "url") {
          throw new Error("De bijlage '" + attachment.name + "' is een cloudlink. Outlook geeft hiervoor geen bestandinhoud door.");
        }
        throw new Error("De bijlage '" + attachment.name + "' is geen normaal bestand (formaat: " + (format || "onbekend") + ").");
      }
      return {
        name: attachment.name || "bijlage",
        contentType: mimeTypeFromName(attachment.name),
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
    if (Office.context.host !== Office.HostType.Outlook) {
      status("Deze add-in moet vanuit Outlook worden geopend.");
      return;
    }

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
      ? currentAttachments.filter(a => !a.isInline).map(a => a.name).join(", ") || "Alleen inline afbeeldingen"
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
      const fileAttachments = currentAttachments.filter(a => !a.isInline);
      if (fileAttachments.length > 10) {
        throw new Error("Deze eerste versie ondersteunt maximaal 10 gewone bijlagen per e-mail.");
      }

      for (const attachment of fileAttachments) {
        const file = await attachmentContent(attachment);
        const byteLength = Math.floor(file.content.length * 3 / 4);
        totalBytes += byteLength;
        if (byteLength > 3 * 1024 * 1024 || totalBytes > 4 * 1024 * 1024) {
          throw new Error("De bijlagen zijn te groot voor de gratis eerste versie. Limiet: 3 MB per bestand en 4 MB samen.");
        }
        attachments.push(file);
      }

      const messageId = currentItem.internetMessageId || currentItem.itemId || "";
      if (!messageId) throw new Error("Outlook heeft geen bericht-ID teruggegeven.");

      const created = currentItem.dateTimeCreated instanceof Date
        ? currentItem.dateTimeCreated
        : new Date(currentItem.dateTimeCreated || Date.now());

      const payload = {
        messageId,
        subject: currentItem.subject || "(geen onderwerp)",
        senderName: currentItem.from?.displayName || "",
        senderAddress: currentItem.from?.emailAddress || "",
        receivedAt: created.toISOString(),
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

      status(
        result.duplicate ? "Deze e-mail stond al in Notion." : "E-mail succesvol naar Notion verzonden.",
        result.url ? "Notion-pagina: " + result.url : (result.uploadedAttachments || 0) + " bijlage(n) toegevoegd."
      );
      $("sendButton").textContent = result.duplicate ? "Reeds opgeslagen" : "Opgeslagen in Notion";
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
