import {contactSyncHealth} from '../../public/static/contact-sync-status.js';
import {
  DDH_CONTACT_LIST_SOURCE_ID,
  MMC_CONTACT_LIST_SOURCE_ID,
  VHH_CONTACT_LIST_SOURCE_ID,
  contactAreaForSource,
  contactExtractHasExpired,
  contactsAfterShiftChange,
  melbourneDateTime,
  mmcContactRosterPeriods,
  normaliseContactListExtract,
  shouldCarryPreviousNightContacts,
  shouldUseCurrentExtractForPreviousNight,
} from "../../public/static/contact-allocations.js";
import {
  inferMmcContactBlock,
  loadMmcContactRosterComparison,
  mmcContactBlockChangedForDate,
} from "./mmc-contact-roster.js";

const SCHEMA_VERSION = 1;

export function facilityContactManifestKey(sourceId) {
  return `facility-overview/v1/contacts/${safePart(sourceId)}/manifest.json`;
}

export function facilityContactObjectKey(sourceId, sourceDate, revision) {
  return `facility-overview/v1/contacts/${safePart(sourceId)}/${sourceDate}/${revision}.json`;
}

export function facilityContactResolutionKey(sourceId, sourceDate) {
  return `facility-overview/v1/contacts/${safePart(sourceId)}/${sourceDate}/resolutions.json`;
}

export function facilityContactHealthKey(sourceId) {
  return `facility-overview/v1/contacts/${safePart(sourceId)}/health.json`;
}
async function recordContactSyncSuccess(r2, sourceId, sourceDate) {
  const key=facilityContactHealthKey(sourceId), current=await readJsonObject(r2,key), now=new Date();
  // Coalesce duplicate deliveries, but record an unchanged successful scheduled
  // check. This small R2 heartbeat contains no names and performs no D1 work.
  if (now.getTime()-Date.parse(current.data?.lastSuccessAt||'') < 4*60*1000) return;
  try { await putJson(r2,key,{lastSuccessAt:now.toISOString(),sourceDate},
    {onlyIf:current.etag?{etagMatches:current.etag}:{etagDoesNotMatch:'*'}}); }
  catch(error) { if(!/precondition|condition|412/i.test(String(error.message)))throw error; }
}

export async function publishFacilityContactExtract(r2, extractValue, metadata = {}) {
  const extract = normaliseContactListExtract(extractValue);
  if (!r2?.get || !r2?.put || !extract) return { ok: false, unavailable: true };
  const sourceId = extract.sourceId;
  const sourceDate = extract.sourceDate;
  const payload = { schemaVersion: SCHEMA_VERSION, sourceId, sourceDate, extract };
  // Provider timestamps and versions describe the workbook, not the clinical
  // allocation. SharePoint autosave may change them without changing a single
  // contact. Keep the published revision stable for the same allocation so a
  // metadata-only automation run performs no R2 writes.
  const revision = await digest(contactAllocationValue(extract));
  if (sourceId === MMC_CONTACT_LIST_SOURCE_ID) return publishMmcContactExtract(r2, payload, revision, metadata);
  const objectKey = facilityContactObjectKey(sourceId, sourceDate, revision);
  const manifestKey = facilityContactManifestKey(sourceId);
  const currentObject = await readJsonObject(r2, manifestKey);
  const current = currentObject.data || { schemaVersion: SCHEMA_VERSION, sourceId, dates: {} };
  if (current.dates?.[sourceDate]?.revision === revision) { await recordContactSyncSuccess(r2,sourceId,sourceDate); return { ok: true, unchanged: true, revision }; }
  await putJson(r2, objectKey, payload);
  const dates = { ...(current.dates || {}), [sourceDate]: {
    key: objectKey,
    revision,
    providerModifiedAt: extract.providerModifiedAt || String(metadata.providerModifiedAt || ""),
    receivedAt: String(metadata.receivedAt || ""),
  } };
  const liveDates = Object.fromEntries(Object.entries(dates).filter(([date]) => !contactExtractHasExpired(date)));
  const manifest = { schemaVersion: SCHEMA_VERSION, sourceId, dates: liveDates, revision: await digest({ sourceId, dates: liveDates }), publishedAt: new Date().toISOString() };
  await putJson(r2, manifestKey, manifest, { onlyIf: currentObject.etag ? { etagMatches: currentObject.etag } : { etagDoesNotMatch: "*" } });
  await recordContactSyncSuccess(r2,sourceId,sourceDate);
  return { ok: true, changed: true, revision };
}

async function publishMmcContactExtract(r2, payload, revision, metadata) {
  const { sourceId, sourceDate, extract } = payload;
  const now = new Date();
  const today = melbourneDateTime(now).date;
  const manifestKey = facilityContactManifestKey(sourceId);
  const key = facilityContactObjectKey(sourceId, sourceDate || "undated", revision);
  const providerModifiedAt = extract.providerModifiedAt || String(metadata.providerModifiedAt || "");
  let objectStored = false;
  for (let attempt = 0; attempt < 3; attempt += 1) {
    const { data: current, etag } = await readJsonObject(r2, manifestKey);
    const previous = current?.latest;
    const dated = current?.dates?.[sourceDate];
    let receivedAt = metadata.receivedAt || (dated?.revision === revision && dated.receivedAt) || now.toISOString();
    const previousReceivedTime = Date.parse(previous?.receivedAt);
    const modifiedTime = Date.parse(providerModifiedAt);
    // A recently modified workbook can legitimately repeat an older extract
    // that D1 already knows. A delayed retry of that extract has the old time.
    if (Date.parse(receivedAt) <= previousReceivedTime && modifiedTime > previousReceivedTime && modifiedTime <= now.getTime()) {
      receivedAt = now.toISOString();
    }
    if (previous?.revision === revision || Date.parse(receivedAt) <= previousReceivedTime) {
      await recordContactSyncSuccess(r2, sourceId, previous.sourceDate);
      return { ok: true, unchanged: true, revision };
    }

    const blocks = {};
    // Ignore sheet date and non-allocations so a label change or an autosave
    // cannot make untouched shift contacts look newly entered.
    const contacts = contactAllocationValue(extract).contacts.filter((contact) => contact.isPopulated);
    const groups = new Map(Object.keys(previous?.blocks || {}).map((block) => [block, []]));
    for (const contact of contacts) {
      const block = mmcBlockKey(contact.area, contact.shift);
      const rows = groups.get(block) || [];
      rows.push(contact);
      groups.set(block, rows);
    }
    for (const [block, rows] of groups) {
      const signature = await digest(rows);
      blocks[block] = { signature, changedAt: previous?.blocks?.[block]?.signature === signature
        ? previous.blocks[block].changedAt : receivedAt };
    }

    const pointer = { key, revision, providerModifiedAt, receivedAt };
    const latest = { ...pointer, sourceDate, blocks };
    const dates = Object.fromEntries(Object.entries(current?.dates || {})
      .filter(([date]) => date <= today && !contactExtractHasExpired(date, now)));
    if (sourceDate && sourceDate <= today && !contactExtractHasExpired(sourceDate, now)) dates[sourceDate] = pointer;
    if (!objectStored && dated?.revision !== revision) {
      await putJson(r2, key, payload);
      objectStored = true;
    }

    const manifest = { schemaVersion: SCHEMA_VERSION, sourceId, dates, latest, revision: await digest({ sourceId, dates, latest }), publishedAt: now.toISOString() };
    try {
      const result = await putJson(r2, manifestKey, manifest, { onlyIf: etag ? { etagMatches: etag } : { etagDoesNotMatch: "*" } });
      if (result === null) continue;
    } catch (error) {
      if (/precondition|condition|412/i.test(error?.message || "")) continue;
      throw error;
    }
    await recordContactSyncSuccess(r2, sourceId, sourceDate);
    return { ok: true, changed: true, revision };
  }
  throw new Error("MMC contact publication changed during sync. The next scheduled extract can retry.");
}

function mmcBlockKey(area, shift) {
  return `${area}|${shift}`;
}

export function contactAllocationValue(extractValue) {
  const extract = normaliseContactListExtract(extractValue);
  if (!extract) return null;
  const contacts = extract.contacts.map((contact) => ({
    area: String(contact.area || ""),
    shift: String(contact.shift || ""),
    role: String(contact.role || ""),
    name: String(contact.name || ""),
    phone: String(contact.phone || ""),
    isPopulated: contact.isPopulated === true,
  })).sort((left, right) => JSON.stringify(left).localeCompare(JSON.stringify(right)));
  return {
    sourceId: String(extract.sourceId || ""),
    sourceDate: String(extract.sourceDate || ""),
    contacts,
  };
}

export async function publishFacilityContactResolutions(r2, sourceId, sourceDate, resolutions = []) {
  if (!r2?.put || !sourceId || !sourceDate) return { ok: false, unavailable: true };
  const key = facilityContactResolutionKey(sourceId, sourceDate);
  // Publication can finish out of order after concurrent human saves. Merge
  // monotonic per-contact revisions and use R2's conditional write; an older
  // snapshot must never resurrect a rejected allocation. No additional D1 read.
  for (let attempt = 0; attempt < 3; attempt += 1) {
    const current = await readJsonObject(r2, key);
    const merged = new Map((current.data?.resolutions || []).map((resolution) => [resolution.contactKey, resolution]));
    for (const resolution of resolutions) {
      if (Number(resolution.revision || 0) >= Number(merged.get(resolution.contactKey)?.revision || 0)) merged.set(resolution.contactKey, resolution);
    }
    const stable = { schemaVersion: SCHEMA_VERSION, sourceId, sourceDate,
      resolutions: [...merged.values()].sort((left, right) => String(left.contactKey).localeCompare(String(right.contactKey))) };
    const revision = await digest(stable);
    if (revision === current.data?.revision) return { ok: true, revision, unchanged: true };
    try {
      const result = await putJson(r2, key, { ...stable, revision, publishedAt: new Date().toISOString() }, {
        onlyIf: current.etag ? { etagMatches: current.etag } : { etagDoesNotMatch: "*" },
      });
      if (result !== null) return { ok: true, revision };
    } catch (error) {
      if (!/precondition|condition|412/i.test(error?.message || "")) throw error;
    }
  }
  throw new Error("Contact corrections changed during publication. Please retry the save.");
}

export async function loadPublishedFacilityContacts(r2, { date, facilityKeys = [], now = new Date() } = {}) {
  if (!r2?.get) return { status: "unavailable", reason: "storage-unavailable" };
  const sourceIds = new Set(facilityKeys.map(contactSourceForFacility).filter(Boolean));
  if (sourceIds.size !== 1) return { status: "unavailable", reason: "multiple-sources" };
  const sourceId = [...sourceIds][0];
  const manifest = (await readJsonObject(r2, facilityContactManifestKey(sourceId))).data;
  if (!manifest) return { status: "unavailable", reason: "no-extract" };
  const health=(await readJsonObject(r2,facilityContactHealthKey(sourceId))).data;
  const syncHealth={status:contactSyncHealth(health?.lastSuccessAt,now),lastSuccessAt:health?.lastSuccessAt||''};
  const latest = sourceId === MMC_CONTACT_LIST_SOURCE_ID ? manifest.latest : null;
  const lastSourceDate = latest?.sourceDate ?? (Object.keys(manifest.dates || {}).sort().at(-1) || health?.sourceDate || "");
  const entries = Object.entries(manifest.dates || {})
    .filter(([sourceDate]) => !contactExtractHasExpired(sourceDate, now))
    .sort(([a], [b]) => b.localeCompare(a));
  let selected = entries.find(([sourceDate]) => sourceDate === date);
  let carryMode = "";
  if (sourceId === VHH_CONTACT_LIST_SOURCE_ID) {
    const today = new Intl.DateTimeFormat("en-CA", { timeZone: "Australia/Melbourne", year: "numeric", month: "2-digit", day: "2-digit" }).format(now);
    const yesterday = new Date(`${today}T12:00:00Z`); yesterday.setUTCDate(yesterday.getUTCDate() - 1);
    selected = date === today || date === yesterday.toISOString().slice(0, 10) ? entries.find(([sourceDate]) => sourceDate === today) : null;
    if (!selected) return { status: "not-current", sourceId, contacts: [], resolutions: [], syncHealth,lastSourceDate,revision: `not-current:${syncHealth.status}` };
  }
  if (!selected && sourceId !== MMC_CONTACT_LIST_SOURCE_ID) {
    selected = entries.find(([sourceDate]) => shouldUseCurrentExtractForPreviousNight(sourceDate, date, now));
    carryMode = selected ? "current-for-previous" : "";
  }
  if (!selected && sourceId !== MMC_CONTACT_LIST_SOURCE_ID) {
    selected = entries.find(([sourceDate]) => shouldCarryPreviousNightContacts(sourceDate, date, now));
    carryMode = selected ? "previous-night" : "";
  }
  const { periods: replacedPeriods, contacts: inferred, unverifiedPeriods } = await loadInferredMmcContacts(r2, latest, { date, facilityKeys, now, datedPointer: selected?.[1] });
  if (!selected && !inferred.length) {
    const fallback = entries[0];
    return fallback || latest ? {
      status: "not-current", revision: latest ? `not-current:${latest.revision}:${unverifiedPeriods.join(",")}:${syncHealth.status}` : fallback[1].revision || "",
      sourceId, sourceDate: latest?.sourceDate ?? fallback?.[0] ?? "", contacts: [], resolutions: [],
      syncHealth, lastSourceDate, ...(unverifiedPeriods.length ? { unverifiedPeriods } : {}),
    }
      : { status: "unavailable", reason: "no-extract",syncHealth,lastSourceDate,revision:`unavailable:${syncHealth.status}` };
  }
  const pointer = selected?.[1] || latest;
  const payload = selected ? (await readJsonObject(r2, pointer.key)).data : null;
  const extract = normaliseContactListExtract(payload?.extract);
  if (!extract && !inferred.length) return { status: "unavailable", reason: "object-missing",syncHealth,lastSourceDate,revision:`missing:${syncHealth.status}` };
  const operationalExtract = carryMode ? normaliseContactListExtract({ ...extract, sourceDate: date, contacts: extract.contacts.filter((contact) => contact.shift === "Night") }) : extract;
  const allowedAreas = new Set(facilityKeys.map(contactAreaForSource).filter(Boolean));
  const contacts = (operationalExtract?.contacts || []).filter((contact) => allowedAreas.has(contact.area));
  const resolutionDate = operationalExtract?.sourceDate || date;
  const resolutionPayload = (await readJsonObject(r2, facilityContactResolutionKey(sourceId, resolutionDate))).data;
  let visibleContacts = sourceId === VHH_CONTACT_LIST_SOURCE_ID || carryMode ? contacts : contactsAfterShiftChange(contacts, { date, now });
  if (sourceId === MMC_CONTACT_LIST_SOURCE_ID && visibleContacts.some((contact) => contact.shift === "Night")) {
    const local = melbourneDateTime(now);
    if (date === local.date && local.hour < 23) visibleContacts = visibleContacts.filter((contact) => contact.shift !== "Night");
  }
  if (replacedPeriods.size) {
    visibleContacts = [...visibleContacts.filter((contact) => !replacedPeriods.has(contact.shift)), ...inferred];
  }
  const visibleRevision = latest && replacedPeriods.size
    ? [latest.sourceDate, unverifiedPeriods, visibleContacts.map((contact) => [contact.contactKey, contact.inferredRosterDate, contact.inferredReviewReason])]
    : visibleContacts.map((contact) => contact.contactKey);
  return {
    status: "available",
    // Handover changes visibility even if the workbook hasn't changed. A token
    // refresh must deliver the newly visible Night block after 23:00.
    revision: `${pointer.revision || ""}:${resolutionPayload?.revision || ""}:${await digest(visibleRevision)}:${syncHealth.status}`,
    syncHealth,lastSourceDate,
    sourceId,
    sourceDate: resolutionDate,
    ...(replacedPeriods.size ? { worksheetDate: latest.sourceDate } : {}),
    ...(unverifiedPeriods.length ? { unverifiedPeriods } : {}),
    providerModifiedAt: (replacedPeriods.size ? latest : pointer).providerModifiedAt || extract?.providerModifiedAt || "",
    receivedAt: (replacedPeriods.size ? latest : pointer).receivedAt || "",
    contacts: visibleContacts,
    resolutions: resolutionPayload?.resolutions || [],
  };
}

async function loadInferredMmcContacts(r2, latest, { date, facilityKeys, now, datedPointer }) {
  const periods = new Set();
  if (!latest?.key || latest.revision === datedPointer?.revision || facilityKeys.length !== 1) return { periods, contacts: [], unverifiedPeriods: [] };
  const area = contactAreaForSource(facilityKeys[0]);
  for (const shift of mmcContactRosterPeriods(date, now)) {
    const changedAt = latest.blocks?.[mmcBlockKey(area, shift)]?.changedAt;
    if ((!datedPointer?.receivedAt || Date.parse(changedAt) > Date.parse(datedPointer.receivedAt))
      && mmcContactBlockChangedForDate(changedAt, date, shift, now)) periods.add(shift);
  }
  if (!periods.size) return { periods, contacts: [], unverifiedPeriods: [] };
  const source = String(facilityKeys[0]).toLowerCase();
  const [{ data: payload }, comparison] = await Promise.all([
    readJsonObject(r2, latest.key),
    loadMmcContactRosterComparison(r2, source, date),
  ]);
  const extract = payload?.extract?.sourceId === MMC_CONTACT_LIST_SOURCE_ID
    ? normaliseContactListExtract({ ...payload.extract, sourceDate: date }) : null;
  if (!extract || !comparison) return { periods, contacts: [], unverifiedPeriods: [...periods] };
  const contacts = [];
  const unverifiedPeriods = [];
  for (const shift of periods) {
    const block = inferMmcContactBlock(extract.contacts.filter((contact) => contact.area === area && contact.shift === shift), comparison, date, now);
    contacts.push(...block.contacts);
    if (!block.verified) unverifiedPeriods.push(shift);
  }
  return { periods, contacts, unverifiedPeriods };
}

function contactSourceForFacility(value) {
  const code = String(value || "").trim().toUpperCase();
  if (code === "VHH") return VHH_CONTACT_LIST_SOURCE_ID;
  if (code === "DDH") return DDH_CONTACT_LIST_SOURCE_ID;
  if (code === "MMC" || code === "MCH") return MMC_CONTACT_LIST_SOURCE_ID;
  return "";
}

async function readJsonObject(r2, key) {
  try {
    const object = await r2.get(key);
    if (!object) return { data: null, etag: "" };
    const text = typeof object.text === "function"
      ? await object.text()
      : new TextDecoder().decode(await object.arrayBuffer());
    return { data: JSON.parse(text), etag: String(object.etag || object.httpEtag || "") };
  } catch {
    return { data: null, etag: "" };
  }
}

function putJson(r2, key, value, options = {}) {
  return r2.put(key, new TextEncoder().encode(JSON.stringify(value)), { ...options, httpMetadata: { contentType: "application/json; charset=utf-8" } });
}

async function digest(value) {
  const bytes = new TextEncoder().encode(JSON.stringify(value));
  const result = await crypto.subtle.digest("SHA-256", bytes);
  return [...new Uint8Array(result)].map((part) => part.toString(16).padStart(2, "0")).join("");
}

function safePart(value) {
  return String(value || "").trim().toLowerCase().replace(/[^a-z0-9_-]+/g, "-");
}
