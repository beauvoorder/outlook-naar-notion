const NOTION_VERSION = "2026-03-11";
const DATA_SOURCE_ID = "42fa62a4-cecc-8080-8232-000b8796a0a4";
const ALLOWED_ORIGIN = "https://beauvoorder.github.io";
const MAX_TOTAL_BYTES = 15 * 1024 * 1024;
const MAX_FILE_BYTES = 8 * 1024 * 1024;

function cors(origin) {
  return {
    "Access-Control-Allow-Origin": origin === ALLOWED_ORIGIN ? ALLOWED_ORIGIN : "null",
    "Access-Control-Allow-Methods": "POST, GET, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type, Authorization",
    "Access-Control-Max-Age": "86400",
    "Vary": "Origin"
  };
}
function json(data, status, origin) {
  return new Response(JSON.stringify(data), {
    status,
    headers: { "Content-Type": "application/json; charset=utf-8", ...cors(origin) }
  });
}
function constantTimeEqual(a, b) {
  if (!a || !b || a.length !== b.length) return false;
  let mismatch = 0;
  for (let i = 0; i < a.length; i++) mismatch |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return mismatch === 0;
}
async function notionRequest(path, token, body) {
  const response = await fetch("https://api.notion.com/v1" + path, {
    method: "POST",
    headers: {
      "Authorization": "Bearer " + token,
      "Notion-Version": NOTION_VERSION,
      "Content-Type": "application/json"
    },
    body: JSON.stringify(body)
  });
  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const message = data.message || data.error || ("Notion API HTTP " + response.status);
    throw new Error(message);
  }
  return data;
}
function richText(value) {
  const text = String(value || "").slice(0, 2000);
  return text ? [{ type: "text", text: { content: text } }] : [];
}
function textBlocks(text) {
  const value = String(text || "").replace(/\r/g, "").trim();
  if (!value) return [];
  const paragraphs = value.split(/\n{2,}/).slice(0, 60);
  return paragraphs.map(p => ({
    object: "block",
    type: "paragraph",
    paragraph: { rich_text: richText(p.slice(0, 2000)) }
  })).filter(b => b.paragraph.rich_text.length);
}
async function uploadToNotion(file, token) {
  const create = await notionRequest("/file_uploads", token, {
    mode: "single_part",
    filename: file.name,
    content_type: file.type || "application/octet-stream"
  });

  const uploadForm = new FormData();
  uploadForm.append("file", file, file.name);
  const send = await fetch("https://api.notion.com/v1/file_uploads/" + create.id + "/send", {
    method: "POST",
    headers: {
      "Authorization": "Bearer " + token,
      "Notion-Version": NOTION_VERSION
    },
    body: uploadForm
  });
  const result = await send.json().catch(() => ({}));
  if (!send.ok || result.status !== "uploaded") {
    throw new Error(result.message || "Upload van bijlage mislukt: " + file.name);
  }
  return { id: create.id, name: file.name };
}
export default {
  async fetch(request, env) {
    const origin = request.headers.get("Origin") || "";
    if (request.method === "OPTIONS") {
      return new Response(null, { status: 204, headers: cors(origin) });
    }
    const url = new URL(request.url);
    if (request.method === "GET" && url.pathname === "/health") {
      return json({ ok: true, service: "Naar Notion API" }, 200, origin);
    }
    if (request.method !== "POST" || url.pathname !== "/api/import") {
      return json({ error: "Niet gevonden." }, 404, origin);
    }
    if (origin !== ALLOWED_ORIGIN) {
      return json({ error: "Ongeldige herkomst." }, 403, origin);
    }
    const auth = request.headers.get("Authorization") || "";
    const supplied = auth.startsWith("Bearer ") ? auth.slice(7) : "";
    if (!constantTimeEqual(supplied, env.APP_SHARED_SECRET || "")) {
      return json({ error: "Niet geautoriseerd. Controleer de persoonlijke toegangssleutel." }, 401, origin);
    }
    if (!env.NOTION_API_KEY) {
      return json({ error: "De Notion API-sleutel is niet ingesteld op de Worker." }, 500, origin);
    }

    try {
      const form = await request.formData();
      const rawMetadata = form.get("metadata");
      if (typeof rawMetadata !== "string") {
        return json({ error: "Metadata ontbreekt." }, 400, origin);
      }
      const payload = JSON.parse(rawMetadata);
      const required = ["messageId", "subject", "senderAddress"];
      for (const field of required) {
        if (!payload[field]) return json({ error: "Ontbrekend veld: " + field }, 400, origin);
      }

      const files = form.getAll("attachments").filter(value => value instanceof File);
      if (files.length > 10) return json({ error: "Maximaal 10 bijlagen per e-mail in deze versie." }, 413, origin);

      let totalBytes = 0;
      for (const file of files) {
        totalBytes += file.size;
        if (file.size > MAX_FILE_BYTES) {
          return json({ error: "Bijlage overschrijdt de limiet van 8 MB: " + file.name }, 413, origin);
        }
      }
      if (totalBytes > MAX_TOTAL_BYTES) {
        return json({ error: "Bijlagen overschrijden samen de limiet van 15 MB." }, 413, origin);
      }

      // Idempotency: voorkom dubbele databasepagina's voor hetzelfde Outlook-bericht.
      const existing = await notionRequest("/data_sources/" + DATA_SOURCE_ID + "/query", env.NOTION_API_KEY, {
        filter: {
          property: "Outlook ID",
          rich_text: { equals: payload.messageId }
        },
        page_size: 1
      });
      if (existing.results && existing.results.length) {
        return json({
          ok: true,
          duplicate: true,
          url: existing.results[0].url
        }, 200, origin);
      }

      const uploaded = [];
      for (const file of files) {
        uploaded.push(await uploadToNotion(file, env.NOTION_API_KEY));
      }

      const properties = {
        "Onderwerp": { title: richText(payload.subject) },
        "Afzender": { rich_text: richText(
          (payload.senderName ? payload.senderName + " " : "") + "<" + payload.senderAddress + ">"
        ) },
        "Datum": { date: { start: payload.itemCreatedAt || new Date().toISOString() } },
        "Outlook ID": { rich_text: richText(payload.messageId) }
      };
      if (uploaded.length) {
        properties["Bestanden en media"] = {
          files: uploaded.map(file => ({
            name: file.name,
            type: "file_upload",
            file_upload: { id: file.id }
          }))
        };
      }

      const children = textBlocks(payload.bodyText);
      const page = await notionRequest("/pages", env.NOTION_API_KEY, {
        parent: { type: "data_source_id", data_source_id: DATA_SOURCE_ID },
        properties,
        children
      });

      return json({
        ok: true,
        duplicate: false,
        pageId: page.id,
        url: page.url,
        uploadedAttachments: uploaded.length
      }, 200, origin);
    } catch (error) {
      return json({ error: error.message || "Interne fout bij verwerken van de e-mail." }, 500, origin);
    }
  }
};
