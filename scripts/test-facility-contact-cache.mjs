import assert from "node:assert/strict";
import {
  attachContactAllocations,
  contactOperationalDate,
  contactRosterAssignments,
  normaliseContactListExtract,
  validateContactResolutionSelection,
} from "../public/static/contact-allocations.js";
import {
  facilityContactManifestKey,
  loadPublishedFacilityContacts,
  publishFacilityContactExtract,
  publishFacilityContactResolutions,
} from "../functions/_lib/facility-contact-cache.js";
import { issueFacilityContactAccessToken } from "../functions/_lib/facility-contact-access.js";
import { facilityMetadataManifestKey } from "../functions/_lib/facility-overview-cache.js";
import { onRequestPost as requestState } from "../functions/api/state.js";

class LocalR2 {
  constructor() { this.objects = new Map(); this.gets = 0; this.puts = 0; this.version = 0; }
  async get(key) {
    this.gets += 1;
    const item = this.objects.get(key);
    if (!item) return null;
    return { etag: item.etag, text: async () => item.text, arrayBuffer: async () => new TextEncoder().encode(item.text).buffer };
  }
  async put(key, value, options = {}) {
    const current = this.objects.get(key);
    if (options.onlyIf?.etagMatches && current?.etag !== options.onlyIf.etagMatches) throw new Error("Precondition failed");
    if (options.onlyIf?.etagDoesNotMatch === "*" && current) throw new Error("Precondition failed");
    this.puts += 1;
    this.version += 1;
    this.objects.set(key, { text: typeof value === "string" ? value : new TextDecoder().decode(value), etag: `local-${this.version}` });
  }
}

const r2 = new LocalR2();
const sourceDate = contactOperationalDate();
const extract = {
  sourceId: "mmc-shift-allocations",
  sourceDate,
  providerModifiedAt: new Date().toISOString(),
  contacts: [{ area: "Adult Emergency", shift: "AM", role: "Consultant", name: "Alex Example", phone: "555-0100", isPopulated: true }],
};
const first = await publishFacilityContactExtract(r2, extract, { receivedAt: new Date().toISOString() });
assert.equal(first.changed, true);
const firstWrites = r2.puts;
const repeated = await publishFacilityContactExtract(r2, extract);
assert.equal(repeated.unchanged, true);
assert.equal(r2.puts, firstWrites, "an unchanged contact extract must write no R2 objects");
const metadataOnly = await publishFacilityContactExtract(r2, {
  ...extract,
  providerModifiedAt: new Date(Date.now() + 60_000).toISOString(),
  providerVersion: "metadata-only-change",
});
assert.equal(metadataOnly.unchanged, true);
assert.equal(r2.puts, firstWrites, "changed provider metadata must write no R2 objects");

const loaded = await loadPublishedFacilityContacts(r2, { date: sourceDate, facilityKeys: ["MMC"] });
assert.equal(loaded.status, "available");
assert.equal(loaded.sourceId, "mmc-shift-allocations");
assert.ok(loaded.revision);

await publishFacilityContactResolutions(r2, loaded.sourceId, sourceDate, [{ contactKey: "test", doctorKey: "ALEX EXAMPLE", active: true, revision: 1 }]);
const resolved = await loadPublishedFacilityContacts(r2, { date: sourceDate, facilityKeys: ["MMC"] });
assert.equal(resolved.resolutions.length, 1);
assert.notEqual(resolved.revision, loaded.revision, "a correction must independently change the contact overlay revision");

const readsBeforeRefreshes = r2.gets;
const visiblePageRefreshes = 50 * 12 * 60;
for (let refresh = 0; refresh < visiblePageRefreshes; refresh += 1) {
  const response = await loadPublishedFacilityContacts(r2, { date: sourceDate, facilityKeys: ["MMC"] });
  assert.equal(response.revision, resolved.revision);
}
assert.equal(r2.gets - readsBeforeRefreshes, visiblePageRefreshes * 4,
  "50 visible pages refreshing every minute for 12 hours should remain four bounded R2 reads per refresh");
assert.equal(r2.puts, firstWrites + 1, "36,000 unchanged refreshes must not write storage");
console.log("Shared contact publication passed: 36,000 unchanged refreshes used zero D1 reads and zero writes.");

const vhhR2 = new LocalR2();
const vhhExtract = { sourceId: "vhh-shift-phone-allocations", sourceDate,
  doctors: [{ role: "SSU Dr", phone: "12018", name: "Alex" }] };
await publishFacilityContactExtract(vhhR2, vhhExtract);
const vhhCivilNoon = new Date(`${sourceDate}T01:00:00Z`);
const vhhLoaded = await loadPublishedFacilityContacts(vhhR2, { date: sourceDate, facilityKeys: ["VHH"], now: vhhCivilNoon });
assert.equal(vhhLoaded.status, "available");
assert.equal(vhhLoaded.contacts[0].shift, "Current");
const previousDay = new Date(`${sourceDate}T12:00:00Z`); previousDay.setUTCDate(previousDay.getUTCDate() - 1);
const previousDate = previousDay.toISOString().slice(0, 10);
const vhhNight = await loadPublishedFacilityContacts(vhhR2, { date: previousDate, facilityKeys: ["VHH"], now: new Date(`${previousDate}T16:00:00Z`) });
assert.equal(vhhNight.contacts.length, 1, "current civil-date sheet is available to the prior day's continuing Night roster");
assert.equal(vhhNight.contacts[0].sourceDate, sourceDate, "the contact retains its actual sheet date");
const vhhFuture = await loadPublishedFacilityContacts(vhhR2, { date: sourceDate, facilityKeys: ["VHH"], now: new Date(`${previousDate}T01:00:00Z`) });
assert.equal(vhhFuture.contacts.length, 0, "a future-dated contact sheet cannot establish a current holder");
const vhhPutCount = vhhR2.puts;
assert.equal((await publishFacilityContactExtract(vhhR2, vhhExtract)).unchanged, true);
assert.equal(vhhR2.puts, vhhPutCount);
console.log("VHH R2 reader and repeat-publication fixtures passed.");

const rosterDate = "2026-12-01";
const olderDate = "2026-11-30";
const badLabel = "2026-10-01";
const realDate = globalThis.Date;
const melbourne = (day, time) => new realDate(`${day}T${time}:00+11:00`);
let clock = melbourne(olderDate, "09:00");
globalThis.Date = class extends realDate {
  constructor(...args) { super(...(args.length ? args : [clock.getTime()])); }
  static now() { return clock.getTime(); }
};

const mmcSource = "mmc-shift-allocations";
const adult = "Adult Emergency";
const paeds = "Paediatric Emergency";
const row = (name, phone, shift = "AM", area = adult) => ({ area, shift, role: "Registrar", name, phone, isPopulated: true });
const dayRows = (names, date, shift = "AM", source = "mmc") => {
  const times = { AM: ["08:00", "16:00"], PM: ["15:00", "23:00"], Night: ["23:00", "09:00"] };
  return names.map((name) => ({
    sourceType: source,
    doctorKey: name.toUpperCase(),
    displayName: name,
    event: {
      title: `Green ${shift}`, start: `${date}T${times[shift][0]}:00`,
      end: `${shift === "Night" ? new realDate(Date.parse(date) + 86_400_000).toISOString().slice(0, 10) : date}T${times[shift][1]}:00`,
    },
  }));
};
const mmcStore = new LocalR2();
const currentRows = [
  ...dayRows(["Alex Example", "Blair Current", "Casey Carry", "Quinn Leave"], rosterDate),
  ...dayRows(["Ari Evening", "Jaime Evening"], rosterDate, "PM"),
  ...dayRows(["Drew Night", "Emery Night"], rosterDate, "Night"),
];
currentRows.find((entry) => entry.displayName === "Quinn Leave").event.title = "Annual Leave";
const previousRows = [
  ...dayRows(["Older One", "Older Two", "Casey Carry"], olderDate),
  ...dayRows(["Old Evening"], olderDate, "PM"),
  ...dayRows(["Old Night"], olderDate, "Night"),
];
async function publishRoster(store, source, current, previous) {
  const days = {};
  for (const [date, rows] of [[rosterDate, current], [olderDate, previous]]) {
    const key = `fixture/mmc-roster/${source}/${date}`;
    await store.put(key, JSON.stringify({ date, sourceType: source, rows }));
    days[date] = { key };
  }
  await store.put(facilityMetadataManifestKey(source), JSON.stringify({ days }));
}
const submitMmc = (store, sourceDate, contacts, receivedAt = clock) => publishFacilityContactExtract(
  store, { sourceId: mmcSource, sourceDate, contacts }, { receivedAt: receivedAt.toISOString() },
);
const readMmc = (store, date = rosterDate, facility = "MMC") => loadPublishedFacilityContacts(store, { date, facilityKeys: [facility] });

try {
  await publishRoster(mmcStore, "mmc", currentRows, previousRows);
  await publishRoster(mmcStore, "mch", dayRows(["Peta Paediatric", "Sydney Paediatric"], rosterDate, "AM", "mch"),
    dayRows(["Old Paediatric"], olderDate, "AM", "mch"));
  const old = [row("Older One", "25110"), row("Older Two", "25111")];
  await submitMmc(mmcStore, badLabel, old);
  clock = melbourne(rosterDate, "10:00");
  assert.equal((await submitMmc(mmcStore, badLabel, old)).unchanged, true);
  assert.equal((await readMmc(mmcStore)).status, "not-current", "an unchanged sync does not refresh old allocations");

  const adultAM = [
    row("Alex Example", "25112"), row("Blair Current", "25113"), row("Casey Carry", "25114"),
    row("Quinn Leave", "25115"), { ...row("", "25199"), role: "Sepsis", isPopulated: false },
  ];
  const mixedSheet = [
    ...adultAM, row("Peta Paediatric", "25116", "AM", paeds),
    row("Ari Evening", "25117", "PM"), row("Jaime Evening", "25118", "PM"),
    row("Drew Night", "25119", "Night"), row("Emery Night", "25120", "Night"),
  ];
  await submitMmc(mmcStore, badLabel, mixedSheet);
  const beforeFallback = [mmcStore.gets, mmcStore.puts];
  const fallback = await readMmc(mmcStore);
  assert.deepEqual([mmcStore.gets - beforeFallback[0], mmcStore.puts - beforeFallback[1]], [7, 0],
    "the fallback loads one roster manifest and two bounded day snapshots with no writes");
  assert.equal(fallback.status, "available");
  assert.equal(fallback.sourceDate, rosterDate, "decisions are keyed to the roster date");
  assert.equal(fallback.worksheetDate, badLabel);
  assert.ok(fallback.contacts.every((contact) => contact.area === adult && contact.shift === "AM"));
  const paedsReview = await readMmc(mmcStore, rosterDate, "MCH");
  assert.deepEqual(paedsReview.unverifiedPeriods, ["AM"], "adult evidence cannot approve paediatric rows");
  assert.ok(paedsReview.contacts[0].inferredReviewReason, "one strong match is available for review without attaching a number");
  assert.equal((await readMmc(mmcStore, "2026-12-02")).contacts.length, 0, "future rosters cannot use inference");

  const assignments = contactRosterAssignments(currentRows);
  const matched = attachContactAllocations(assignments, fallback.contacts, [], { now: clock });
  assert.equal(matched.matchedCount, 2);
  assert.equal(matched.serviceContacts.length, 0);
  assert.ok(matched.assignments.every((assignment) => !assignment.contactAllocation || assignment.contactAllocation.uncertain));
  assert.match(matched.unmatched.find((contact) => contact.name === "Casey Carry").reviewReason, /previous shift/);
  assert.ok(matched.unmatched.some((contact) => contact.name === "Quinn Leave"));
  const contact = fallback.contacts.find((entry) => entry.name === "Alex Example");
  assert.match(contact.contactKey, /\|2026-12-01\|/);
  assert.equal(validateContactResolutionSelection(assignments, fallback.contacts, [], { contact, doctorKey: "ALEX EXAMPLE", now: clock }).target.person.doctorKey, "ALEX EXAMPLE");
  await publishFacilityContactResolutions(mmcStore, mmcSource, rosterDate, [{ contactKey: contact.contactKey, doctorKey: "ALEX EXAMPLE", active: true, revision: 1 }]);
  const reviewed = await readMmc(mmcStore);
  assert.notEqual(reviewed.revision, fallback.revision);
  assert.equal(attachContactAllocations(assignments, reviewed.contacts, reviewed.resolutions, { now: clock })
    .assignments[0].contactAllocation.matchMethod, "manual");

  const secret = "mmc-fixture-contact-token-secret-with-32-characters";
  const contactAccessToken = await issueFacilityContactAccessToken(secret, { facilityKey: "MMC" });
  const tokenRefresh = (contactRevision, facilityKey = "MMC") => requestState({
    request: new Request("https://example.test/api/state", {
      method: "POST",
      body: JSON.stringify({ action: "queryFacilityOverviewContactList", contactAccessToken, contactRevision, date: rosterDate, facilityKey }),
    }),
    env: {
      ROSTER_FILES: mmcStore, FACILITY_CONTACT_ACCESS_SECRET: secret, FACILITY_SHARED_CONTACTS_ENABLED: "true",
      FACILITY_OVERVIEW_MAINTENANCE_MODE: "false", FACILITY_SHARED_ROLLOUT_ACTIVE: "true", FACILITY_SHARED_EMERGENCY_PAUSED: "false",
      FACILITY_SHARED_READER_SOURCE_ALLOWLIST: "mmc,mch", FACILITY_SHARED_CONTACTS_SOURCE_ALLOWLIST: "mmc,mch",
      ROSTER_DB: { prepare() { throw new Error("Contact refresh must not access D1"); } },
    },
  });
  const tokenResponse = await tokenRefresh("");
  const tokenData = await tokenResponse.json();
  assert.equal(tokenResponse.status, 200, tokenData.error);
  assert.equal(tokenData.contactList.revision, reviewed.revision);
  assert.equal((await (await tokenRefresh(reviewed.revision)).json()).unchanged, true);
  assert.equal((await tokenRefresh("", "MCH")).status, 403);

  const readManifest = async () => JSON.parse(await (await mmcStore.get(facilityContactManifestKey(mmcSource))).text());
  const beforeLabelEdit = await readManifest();
  const revisedSheet = [...mixedSheet, row("Sydney Paediatric", "25121", "AM", paeds)];
  clock = melbourne(rosterDate, "10:05");
  await submitMmc(mmcStore, "", revisedSheet);
  const afterLabelEdit = await readManifest();
  assert.equal(afterLabelEdit.latest.blocks[`${adult}|AM`].changedAt, beforeLabelEdit.latest.blocks[`${adult}|AM`].changedAt);
  assert.equal((await readMmc(mmcStore)).worksheetDate, "");
  assert.equal((await readMmc(mmcStore, rosterDate, "MCH")).contacts.length, 2);
  assert.equal((await submitMmc(mmcStore, badLabel, mixedSheet, melbourne(rosterDate, "10:00"))).unchanged, true,
    "an older ingest retry cannot replace the newest pointer");
  assert.equal((await readMmc(mmcStore)).worksheetDate, "");
  assert.equal(normaliseContactListExtract({ sourceId: mmcSource, sourceDate: "2026-02-30", contacts: adultAM }).sourceDate, "");

  clock = melbourne(rosterDate, "14:59");
  assert.ok((await readMmc(mmcStore)).contacts.every((entry) => entry.shift === "AM"));
  clock = melbourne(rosterDate, "15:00");
  assert.equal((await readMmc(mmcStore)).contacts.filter((entry) => entry.shift === "PM").length, 2);
  clock = melbourne(rosterDate, "22:59");
  assert.ok((await readMmc(mmcStore)).contacts.every((entry) => entry.shift !== "Night"));
  clock = melbourne(rosterDate, "23:00");
  const afterNight = await readMmc(mmcStore);
  assert.equal(afterNight.contacts.filter((entry) => entry.shift === "Night").length, 2);
  clock = melbourne("2026-12-02", "07:29");
  assert.equal((await readMmc(mmcStore)).revision, afterNight.revision);
  clock = melbourne("2026-12-02", "07:30");
  assert.ok((await readMmc(mmcStore)).contacts.every((entry) => entry.shift === "Night"));
  assert.equal(attachContactAllocations(assignments, afterNight.contacts, [], { now: clock }).matchedCount, 2,
    "even a cached result displays only Night after morning rollover");
  assert.equal((await readMmc(mmcStore, "2026-12-02")).contacts.length, 0);
  clock = melbourne("2026-12-02", "09:00");
  assert.equal((await readMmc(mmcStore)).contacts.length, 0);
  assert.equal(attachContactAllocations(assignments, afterNight.contacts, [], { now: clock }).matchedCount, 0);

  const partialStore = new LocalR2();
  await publishRoster(partialStore, "mmc", currentRows, previousRows);
  clock = melbourne(rosterDate, "10:00");
  await submitMmc(partialStore, rosterDate, adultAM);
  clock = melbourne(rosterDate, "15:30");
  await submitMmc(partialStore, badLabel, [...adultAM, row("Ari Evening", "25117", "PM"), row("Jaime Evening", "25118", "PM")]);
  const merged = await readMmc(partialStore);
  assert.equal(merged.contacts.find((entry) => entry.name === "Alex Example").inferredRosterDate, undefined);
  assert.equal(merged.contacts.find((entry) => entry.name === "Ari Evening").inferredRosterDate, rosterDate);
  clock = melbourne(rosterDate, "15:35");
  await submitMmc(partialStore, badLabel, [...old, row("Ari Evening", "25117", "PM"), row("Jaime Evening", "25118", "PM")]);
  const badUpdate = await readMmc(partialStore);
  assert.ok(badUpdate.contacts.every((entry) => entry.shift === "PM"));
  assert.deepEqual(badUpdate.unverifiedPeriods, ["AM"], "an unverified changed block cannot revive superseded handsets");

  clock = melbourne(rosterDate, "15:37");
  await submitMmc(partialStore, badLabel, [row("Casey Carry", "25130")]);
  const recurring = await readMmc(partialStore);
  assert.ok(recurring.contacts[0].inferredReviewReason);
  assert.equal(attachContactAllocations(assignments, recurring.contacts, [], { now: clock }).matchedCount, 0,
    "a handset edit alone does not establish the date of a recurring clinician's allocation");

  clock = melbourne(rosterDate, "15:40");
  await publishFacilityContactExtract(partialStore, {
    sourceId: mmcSource, sourceDate: rosterDate, contacts: adultAM, providerModifiedAt: melbourne(rosterDate, "15:39").toISOString(),
  }, { receivedAt: melbourne(rosterDate, "10:00").toISOString() });
  assert.equal((await readMmc(partialStore)).contacts.find((entry) => entry.name === "Alex Example").inferredRosterDate, undefined,
    "a newer provider edit can legitimately return to a previously stored allocation");

  const raceStore = new LocalR2();
  await Promise.all([
    submitMmc(raceStore, badLabel, adultAM, melbourne(rosterDate, "15:38")),
    submitMmc(raceStore, "", revisedSheet, melbourne(rosterDate, "15:39")),
  ]);
  const raceManifest = JSON.parse(await (await raceStore.get(facilityContactManifestKey(mmcSource))).text());
  assert.equal(raceManifest.latest.sourceDate, "", "out-of-order conditional publication retains the newest observation");

  const preparedStore = new LocalR2();
  await publishRoster(preparedStore, "mmc", currentRows, previousRows);
  clock = melbourne(olderDate, "16:00");
  await submitMmc(preparedStore, rosterDate, adultAM);
  assert.equal((await readMmc(preparedStore)).contacts.length, 0, "a future worksheet date cannot enable a future roster");
  clock = melbourne(rosterDate, "10:00");
  assert.equal((await readMmc(preparedStore)).contacts[0].inferredRosterDate, rosterDate,
    "a block filled in advance can be verified after handover");
} finally {
  globalThis.Date = realDate;
}
console.log("MMC roster fallback passed: bad and missing labels, independent sites and periods, freshness, confirmations, and overnight handover.");
