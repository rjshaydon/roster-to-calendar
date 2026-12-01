import {
  CONTACT_MATCH_POLICY,
  addDays,
  attachContactAllocations,
  contactAllocationCandidates,
  contactRosterAssignments,
  isMmcContactRosterEvent,
  melbourneDateTime,
} from "../../public/static/contact-allocations.js";
import { loadCachedSnapshot } from "./d1-calendar.js";
import { FACILITY_PUBLICATION_LIMITS, facilityMetadataManifestKey } from "./facility-overview-cache.js";

export function mmcContactBlockChangedForDate(changedAt, date, shift, now) {
  const changed = new Date(changedAt);
  if (!(changed <= now)) return false;
  const local = melbourneDateTime(changed);
  // Allow updates prepared before handover, after the previous comparable
  // block normally stops being updated.
  const earliest = {
    AM: [addDays(date, -1), 15],
    PM: [addDays(date, -1), 23],
    Night: [date, 9],
  }[shift];
  return Boolean(earliest && (local.date > earliest[0] || (local.date === earliest[0] && local.hour >= earliest[1])));
}

export async function loadMmcContactRosterComparison(r2, source, date) {
  const previousDate = addDays(date, -1);
  const manifest = await loadCachedSnapshot(r2, facilityMetadataManifestKey(source));
  const [current, previous] = await Promise.all([date, previousDate].map(async (rosterDate) => {
    const pointer = manifest?.days?.[rosterDate];
    if (!pointer?.key) return null;
    const day = await loadCachedSnapshot(r2, pointer.key);
    if (day?.date !== rosterDate || day.sourceType !== source
      || !Array.isArray(day.rows) || day.rows.length > FACILITY_PUBLICATION_LIMITS.dayRows) return null;
    const rows = day.rows.filter((row) => row.sourceType === source && isMmcContactRosterEvent(row.event, source, rosterDate));
    return contactRosterAssignments(rows, source);
  }));
  return current && previous ? { current, previous } : null;
}

export function inferMmcContactBlock(contacts, comparison, date, now) {
  const named = contacts.filter((contact) => contact.isPopulated);
  if (!named.length) return { verified: false, contacts: [] };
  const shift = named[0].shift;
  const current = comparison.current.filter((assignment) => assignment.period === shift);
  const previous = comparison.previous.filter((assignment) => assignment.period === shift);
  if (!current.length || !previous.length) return { verified: false, contacts: [] };
  const evidence = (assignments) => {
    const { assignments: matches } = attachContactAllocations(assignments, contacts, [], { now });
    return new Map(matches.filter((row) => row.contactAllocation && !row.contactAllocation.uncertain
      && row.contactAllocation.matchMethod !== "service-role")
      .map((row) => [row.contactAllocation.contactKey, row.person.doctorKey]));
  };
  const currentMatches = evidence(current);
  const previousMatches = evidence(previous);
  const plausiblyOnRoster = (assignments, contact) => contactAllocationCandidates(assignments, contact, { now })
    .some((candidate) => candidate.nameScore >= CONTACT_MATCH_POLICY.minimumNameScore);
  const currentOnly = new Set();
  const previousOnly = new Set();
  const previousKeys = new Set();
  for (const contact of named) {
    const key = contact.contactKey;
    if (plausiblyOnRoster(previous, contact)) previousKeys.add(key);
    if (currentMatches.has(key) && !previousKeys.has(key)) currentOnly.add(currentMatches.get(key));
    if (previousMatches.has(key) && !plausiblyOnRoster(current, contact)) previousOnly.add(previousMatches.get(key));
  }
  const verified = currentOnly.size >= 2 && currentOnly.size > previousOnly.size;
  return {
    verified,
    contacts: (verified ? contacts : named.filter((contact) => currentMatches.has(contact.contactKey))).map((contact) => ({
      ...contact,
      inferredRosterDate: date,
      inferredReviewReason: !verified ? "The shift could not be verified. Confirm the handset before assigning it."
        : previousKeys.has(contact.contactKey) ? "Name may belong to the previous shift. Confirm the handset before assigning it."
        : contact.isPopulated ? "" : "The worksheet date could not establish a holder for this handset.",
    })),
  };
}
