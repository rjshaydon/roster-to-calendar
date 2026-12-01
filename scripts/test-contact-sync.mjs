import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";

import { onRequestPost as rejectBinaryContactUpload } from "../functions/api/automation/contact-list-binary.js";
import { onRequestPost as rejectLegacyContactUpload } from "../functions/api/automation/contact-list.js";
import { automationSourceDate, onRequestPost as acceptContactExtract } from "../functions/api/automation/contact-list-extract.js";
import { onRequestPost as acceptContactWorkbook } from "../functions/api/automation/contact-workbook-extract.js";

assert.equal(automationSourceDate("Tuesday 25th AUGUST 2026"), "2026-08-25");
assert.equal(automationSourceDate("2026-08-25"), "2026-08-25");

const vhhCredential = await acceptContactExtract({
  request: new Request("https://example.test/api/automation/contact-list-extract", {
    method: "POST",
    headers: { authorization: "Bearer vhh-only-token", "content-type": "application/json" },
    body: JSON.stringify({ sourceId: "mmc-shift-allocations", sourceDate: "2026-08-25", contacts: [] }),
  }),
  env: { ROSTER_AUTOMATION_TOKEN: "roster-token", DDH_CONTACT_AUTOMATION_TOKEN: "ddh-token", VHH_AUTOMATION_TOKEN: "vhh-only-token" },
});
assert.equal(vhhCredential.status, 401, "the VHH roster credential must not authorize any contact-list submission");

const authorized = await rejectBinaryContactUpload({
  request: new Request("https://example.test/api/automation/contact-list-binary", {
    method: "POST",
    headers: { authorization: "Bearer test-token" },
    body: "not-a-workbook",
  }),
  env: { ROSTER_AUTOMATION_TOKEN: "test-token" },
});
assert.equal(authorized.status, 410, "authenticated full-workbook MMC uploads must be disabled");
assert.equal((await authorized.json()).endpoint, "/api/automation/contact-list-extract");

const vhhWorkbookCredential = await acceptContactWorkbook({
  request: new Request("https://example.test/api/automation/contact-workbook-extract", {
    method: "POST",
    headers: {
      authorization: "Bearer vhh-only-token",
      "content-type": "application/octet-stream",
      "x-contact-source-id": "mmc-shift-allocations",
      "x-contact-file-name": "SHIFT ALLOCATIONS.xlsx",
    },
    body: "not-a-workbook",
  }),
  env: { ROSTER_AUTOMATION_TOKEN: "roster-token", DDH_CONTACT_AUTOMATION_TOKEN: "ddh-token", VHH_AUTOMATION_TOKEN: "vhh-only-token" },
});
assert.equal(vhhWorkbookCredential.status, 401, "the VHH roster credential must not authorize contact workbook submission");

const unauthorized = await rejectBinaryContactUpload({
  request: new Request("https://example.test/api/automation/contact-list-binary", { method: "POST", body: "x" }),
  env: { ROSTER_AUTOMATION_TOKEN: "test-token" },
});
assert.equal(unauthorized.status, 401, "the retired endpoint must not disclose automation details without a valid token");

const legacyWorkbook = await rejectLegacyContactUpload({
  request: new Request("https://example.test/api/automation/contact-list", {
    method: "POST", headers: { authorization: "Bearer test-token" }, body: "not-a-workbook",
  }),
  env: { ROSTER_AUTOMATION_TOKEN: "test-token" },
});
assert.equal(legacyWorkbook.status, 410, "the original full-workbook route must also be disabled");
assert.equal((await legacyWorkbook.json()).endpoint, "/api/automation/contact-list-extract");

const contactExtractSource = await readFile(new URL("../functions/api/automation/contact-list-extract.js", import.meta.url), "utf8");
const stateSource = await readFile(new URL("../functions/api/state.js", import.meta.url), "utf8");
const appSource = await readFile(new URL("../public/static/app.js", import.meta.url), "utf8");

assert.doesNotMatch(contactExtractSource, /WHERE source_id = \? AND provider_version = \?/,
  "a repeated provider version must not hide changed JSON contacts");
assert.match(contactExtractSource, /WHERE source_id = \? AND content_hash = \?[\s\S]*LIMIT 1[\s\S]*\.all\(\)/,
  "contact ingestion should deduplicate identical extracts with one indexed lookup");
assert.match(contactExtractSource, /if \(matchingHash\?\.id\)[\s\S]*status: "unchanged"[\s\S]*SELECT id, object_key, received_at[\s\S]*LIMIT 9/,
  "the nine-row retention query should run only for a genuinely new extract");
assert.match(contactExtractSource, /automationSourceDate[\s\S]*st\|nd\|rd\|th/,
  "the JSON boundary should normalize the date label emitted by the existing MMC Office Script");
assert.match(contactExtractSource, /pruneStoredContactExtracts[\s\S]*contactExtractHasExpired/,
  "the previous operational day's JSON should be retained until its testing-window expiry");
assert.doesNotMatch(contactExtractSource, /VHH_AUTOMATION_TOKEN/,
  "VHH roster credentials must remain outside the general contact endpoint");
assert.match(stateSource, /action === "queryFacilityOverviewContactList"[\s\S]*loadLiveContactListForOnShift/,
  "the UI should have a lightweight contact-only refresh action");
const accountStateHandler = stateSource.slice(stateSource.indexOf("async function handleAccountStateRequest"));
assert.ok(
  accountStateHandler.includes('action === "queryFacilityOverviewContactList" && body?.contactAccessToken')
    && accountStateHandler.indexOf('action === "queryFacilityOverviewContactList" && body?.contactAccessToken') < accountStateHandler.indexOf("await verifyD1Account"),
  "short-lived contact refresh tokens must be handled before D1 account authentication",
);
assert.match(stateSource, /refreshPublishedFacilityContactsWithToken[\s\S]*verifyFacilityContactAccessToken[\s\S]*loadPublishedFacilityContacts/,
  "token refreshes should validate their facility scope and load only the published contact object");
assert.match(stateSource, /content_type[\s\S]*reason: "legacy-workbook"/,
  "stored full workbooks must produce an explicit legacy-feed status");
assert.match(stateSource, /LIMIT 8[\s\S]*extract\.sourceDate === date/,
  "On shift should select the retained JSON extract for the requested operational date");
assert.match(stateSource, /code === "DDH"[\s\S]*DDH_CONTACT_LIST_SOURCE_ID[\s\S]*code === "MMC" \|\| code === "MCH"[\s\S]*MMC_CONTACT_LIST_SOURCE_ID/,
  "MMC, MCH and DDH must retain their established contact-feed mappings");
assert.doesNotMatch(
  stateSource.match(/async function loadLiveContactListForOnShift[\s\S]*?function sanitizeFindmyshiftHistoricalRange/)?.[0] || "",
  /code === "VHH"/,
  "VHH must not expose contact details in On shift until its mapping is explicitly approved",
);
assert.match(appSource, /FACILITY_OVERVIEW_CONTACT_REFRESH_MS = 60_000[\s\S]*refreshFacilityOverviewContactList[\s\S]*queryFacilityOverviewContactList/,
  "an open On shift view should poll the small JSON contact feed every 60 seconds");
const contactRefreshSource = appSource.match(/async function refreshFacilityOverviewContactList\(\)[\s\S]*?\n}\n/)?.[0] || "";
assert.match(contactRefreshSource, /contactAccessToken: facilityOverviewState\.contactAccessToken/,
  "contact-only refreshes should use their in-memory facility token");
assert.doesNotMatch(contactRefreshSource, /password:|targetEmail:|email:/,
  "contact-only refreshes must not send credentials or trigger account authentication");
assert.match(appSource, /facilityOverviewContactRefreshIsActive[\s\S]*Boolean\(facilityOverviewState\.contactAccessToken\)/,
  "polling must stop when no valid contact token is available");
assert.match(appSource, /document\.hidden\)[\s\S]*stopFacilityOverviewContactRefresh[\s\S]*scheduleFacilityOverviewContactRefresh\(0\)/,
  "hidden pages must stop polling and visible pages must refresh immediately");
assert.match(stateSource, /FACILITY_SHARED_CONTACTS_ENABLED[\s\S]*loadPublishedFacilityContacts/,
  "the shared contact reader must remain behind its disabled-by-default flag");
const {contactSyncWarning}=await import('../public/static/contact-sync-status.js');
assert.match(contactSyncWarning({status:'unavailable',reason:'legacy-workbook'},{live:true,admin:true}),/full Excel workbook instead of the doctors-only JSON extract/);

console.log("Contact sync safeguards passed.");
