import { ensureCalendarSchema, hasCalendarDb } from "../../_lib/d1-calendar.js";
import { sha256Hex } from "../../_lib/automation-import.js";
import {
  DDH_CONTACT_LIST_SOURCE_ID,
  MMC_CONTACT_LIST_SOURCE_ID,
  VHH_CONTACT_LIST_SOURCE_ID,
  contactExtractHasExpired,
  contactOperationalDate,
  normaliseContactListExtract,
} from "../../../public/static/contact-allocations.js";
import { contactAllocationValue, publishFacilityContactExtract } from "../../_lib/facility-contact-cache.js";
import { facilityBuildSources } from "../../_lib/facility-rollout.js";
import { contactAutomationPausedResponse, contactAutomationSourceEnabled } from "../../_lib/contact-automation-guard.js";

const MAX_BODY_BYTES = 512 * 1024;

// Receives the small, doctors-only result from the Excel Office Script. This
// intentionally has a separate endpoint from the legacy workbook uploads.
export async function onRequestPost(context) {
  if (!hasValidAutomationToken(
    context.request,
    context.env.ROSTER_AUTOMATION_TOKEN,
    context.env.DDH_CONTACT_AUTOMATION_TOKEN,
  )) {
    return Response.json({ error: "Unauthorized." }, { status: 401 });
  }
  try {
    const contentLength = Number(context.request.headers.get("content-length") || "0");
    if (Number.isFinite(contentLength) && contentLength > MAX_BODY_BYTES) {
      return Response.json({ error: "Contact-list extract is too large." }, { status: 413 });
    }
    let payload = await context.request.json();
    if ([MMC_CONTACT_LIST_SOURCE_ID, VHH_CONTACT_LIST_SOURCE_ID].includes(String(payload?.sourceId || ""))) {
      const sourceDate = automationSourceDate(payload?.sourceDate);
      if (sourceDate) payload = { ...payload, sourceDate };
    }
    if (String(payload?.sourceId || "") === DDH_CONTACT_LIST_SOURCE_ID) {
      const operationalDate = contactOperationalDate(new Date(String(payload?.providerModifiedAt || "")));
      if (operationalDate) payload = { ...payload, sourceDate: operationalDate };
    }
    return ingestContactExtract(context, payload);
  } catch (error) {
    console.error("Contact-list extract ingestion failed", error);
    return Response.json({ error: "Contact-list extract could not be stored." }, { status: 422 });
  }
}

export async function ingestContactExtract(context, payload) {
  const extract = normaliseContactListExtract(payload);
  if (!extract) return Response.json({ error: "Invalid doctor contact extract." }, { status: 400 });
  const sourceId = extract.sourceId;
  const fileName = extract.fileName;
  if (!contactAutomationSourceEnabled(context.env, sourceId)) return contactAutomationPausedResponse();
  if (!hasCalendarDb(context.env) || !context.env.ROSTER_FILES?.put) {
    return Response.json({ error: "Contact-list storage is unavailable." }, { status: 503 });
  }

  const bytes = new TextEncoder().encode(JSON.stringify(extract));
  if (bytes.byteLength > MAX_BODY_BYTES) {
    return Response.json({ error: "Contact-list extract is too large." }, { status: 413 });
  }

  const db = context.env.ROSTER_DB;
  await ensureCalendarSchema(db);
  const providerVersion = String(payload?.providerVersion || "").trim();
  // SharePoint/Excel may update provider metadata when a read-only Office
  // Script runs or while a workbook is being autosaved. Deduplicate on the
  // clinical allocation itself so metadata-only changes cannot create a new
  // D1 row, R2 source object or published contact revision.
  const contentHash = await sha256Hex(contactAllocationBytes(extract));
  const matchingRows = await db.prepare(`
    SELECT id, received_at FROM contact_list_files
    WHERE source_id = ? AND content_hash = ?
    ORDER BY received_at DESC
    LIMIT 1
  `).bind(sourceId, contentHash).all();
  const matchingHash = matchingRows.results?.[0];
  if (matchingHash?.id) {
    if (contactPublicationEnabled(context.env, sourceId)) {
      await publishFacilityContactExtract(context.env.ROSTER_FILES, extract, {
        providerModifiedAt: extract.providerModifiedAt,
        receivedAt: String(matchingHash.received_at || ""),
      });
    }
    return Response.json({
      ok: true,
      status: "unchanged",
      sourceId,
      sourceDate: extract.sourceDate,
      contactCount: extract.contacts.filter((contact) => contact.isPopulated).length,
      fileId: String(matchingHash.id),
    });
  }

  const existing = await db.prepare(`
    SELECT id, object_key, received_at FROM contact_list_files
    WHERE source_id = ?
    ORDER BY received_at DESC
    LIMIT 9
  `).bind(sourceId).all();

  const now = new Date().toISOString();
  const fileId = `contact:${sourceId}:${contentHash.slice(0, 24)}`;
  const objectKey = `contact-lists/${sourceId}/${contentHash}.json`;
  await context.env.ROSTER_FILES.put(objectKey, bytes, {
    httpMetadata: { contentType: "application/json; charset=utf-8" },
  });
  await db.prepare(`
    INSERT INTO contact_list_files (
      id, source_id, name, size, last_modified, object_key, content_type,
      content_hash, provider_version, provider_modified_at, received_at
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
  `).bind(
    fileId, sourceId, fileName, bytes.byteLength,
    Date.parse(extract.providerModifiedAt) || Date.now(), objectKey,
    "application/json; charset=utf-8", contentHash, providerVersion,
    extract.providerModifiedAt, now,
  ).run();

  if (contactPublicationEnabled(context.env, sourceId)) {
    await publishFacilityContactExtract(context.env.ROSTER_FILES, extract, {
      providerModifiedAt: extract.providerModifiedAt,
      receivedAt: now,
    });
  }

  await pruneStoredContactExtracts(context, existing.results, { replaceDate: extract.sourceDate, maximumDeletes: 4 });
  return Response.json({
    ok: true,
    status: "stored",
    sourceId,
    sourceDate: extract.sourceDate,
    contactCount: extract.contacts.filter((contact) => contact.isPopulated).length,
    fileId,
    receivedAt: now,
  });
}

function contactAllocationBytes(extract) {
  return new TextEncoder().encode(JSON.stringify(contactAllocationValue(extract)));
}

function contactPublicationEnabled(env, sourceId) {
  if (String(env.FACILITY_SHARED_CONTACTS_BUILD_ENABLED || "").toLowerCase() !== "true") return false;
  const sources = sourceId === DDH_CONTACT_LIST_SOURCE_ID ? ["ddh"] : sourceId === MMC_CONTACT_LIST_SOURCE_ID ? ["mmc", "mch"] : sourceId === VHH_CONTACT_LIST_SOURCE_ID ? ["vhh"] : [];
  return facilityBuildSources(env, sources).length > 0;
}

export function automationSourceDate(value) {
  const input = String(value || "").trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(input)) return input;
  const match = input.match(/(\d{1,2})(?:st|nd|rd|th)?\s+([a-z]+)\s+(\d{4})/i);
  if (!match) return "";
  const months = {
    january: "01", february: "02", march: "03", april: "04", may: "05", june: "06",
    july: "07", august: "08", september: "09", october: "10", november: "11", december: "12",
  };
  const month = months[match[2].toLowerCase()];
  return month ? `${match[3]}-${month}-${match[1].padStart(2, "0")}` : "";
}

async function pruneStoredContactExtracts(context, entries, { keepId = "", replaceDate = "", maximumDeletes = 4 } = {}) {
  let deleted = 0;
  for (const entry of entries || []) {
    if (deleted >= Math.max(0, Math.min(Number(maximumDeletes || 0), 4))) break;
    if (keepId && String(entry.id) === keepId) continue;
    let remove = true;
    try {
      const object = entry.object_key ? await context.env.ROSTER_FILES.get(String(entry.object_key)) : null;
      const stored = object ? normaliseContactListExtract(JSON.parse(await object.text())) : null;
      // Keep a different operational day's small JSON while it is still valid.
      remove = !stored || stored.sourceDate === replaceDate || contactExtractHasExpired(stored.sourceDate);
    } catch {
      remove = true;
    }
    if (!remove) continue;
    if (entry.object_key) await context.env.ROSTER_FILES.delete(String(entry.object_key));
    await context.env.ROSTER_DB.prepare("DELETE FROM contact_list_files WHERE id = ?").bind(String(entry.id)).run();
    deleted += 1;
  }
}

function hasValidAutomationToken(request, ...configuredTokens) {
  const provided = String(request.headers.get("authorization") || "").replace(/^Bearer\s+/i, "");
  if (!provided) return false;
  return configuredTokens.some((configuredToken) => {
    const token = String(configuredToken || "");
    if (!token || token.length !== provided.length) return false;
    let mismatch = 0;
    for (let index = 0; index < token.length; index += 1) mismatch |= token.charCodeAt(index) ^ provided.charCodeAt(index);
    return mismatch === 0;
  });
}
