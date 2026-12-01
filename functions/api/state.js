import {readStaffHistoryView,staffHistoryAccessAllowed,staffHistoryEnabledFor,scheduleStaffHistoryBuild} from '../_lib/staff-history-cache.js';
import {requestIdentityPublication} from '../_lib/identity-publication-dispatch.js';
import {allowLegacyStateDuringRollout,requireLegacyCredentialNotPending} from '../_lib/authentication-rollout.js';
import { serverMelbourneDateKey as australianDateKey } from '../_lib/melbourne-clock.js';
import { registerAccount } from '../_lib/account-registration.js';
import { reserveAccountEmailCapacity } from '../_lib/account-email.js';
import { finishAccountAuthenticationDeletion } from '../_lib/account-auth-deletions.js';
import { loadRosterComparison, loadRosterComparisonDoctors } from '../_lib/roster-comparison.js';
import { comparisonWorkingEvent } from '../../public/static/comparison-policy.js';
import {loadCalendarPresentationInputs} from '../_lib/d1-calendar.js';
import {legacyCoverageKey,legacyHistoryIsCovered} from '../_lib/legacy-calendar-coverage.js';
import {normalizeEmail} from "../_lib/email.js";
import { AuthenticationError } from '../_lib/supabase-auth.js';
import { accountSessionsEnabled, hasSessionCookie, readAccountSession, requireExpectedAccount, requireSameOrigin, requireRecentAuthentication } from '../_lib/account-sessions.js';
export {normalizeEmail} from "../_lib/email.js";
import {identityTermHistory} from '../_lib/identity-term-history.js';
import { onShiftLaunchWindow } from "../../public/static/shift-launch-policy.js";
import { initializePublishedIdentityBatch, auditIdentityBatch, queryIdentityCandidates, rejectIdentityCandidate, restoreIdentityCandidate } from '../_lib/identity-discovery.js';
import { previewIdentityOperation, commitIdentityOperation, previewIdentityReversal, reverseIdentityOperation, queryIdentityPeople, queryIdentityPerson, expandApprovedIdentityAliases, accountIdentityAliases, calendarIdentityAliases } from '../_lib/doctor-identity.js';
import { FACILITY_ACCESS_VERSION, isAllSiteSeniority, facilityAccessKeys, facilityAccessAllows, restrictedFacilityScope, validFacilityDateRange, nextFacilityDate, filterFacilityRowsBySegments } from "../../public/static/facility-access-policy.js";
import { publishedIdentityDirectory, publishedIdentityAuditDirectory, publishedClaimSeniorities, availableIdentitySuggestions, saveBoundedAccountClaims, MAX_ACCOUNT_CLAIMS } from '../_lib/bounded-identity.js';
import { handleManualRosterImport, deactivateManualRosterFiles } from "../_lib/manual-roster-management.js";
import { refreshAccountMaintenanceBudget } from "./automation/account-budget.js";
import { onRequestPost as processFacilityRefresh } from "./automation/facility-refresh.js";
import { saveSessionSettings } from "../_lib/session-settings.js";
import { loadPublishedDoctorCalendar, filterSnapshotByIdentityAliases } from "../_lib/published-doctor-calendar.js";
import { validateCachedInsightOptions, loadCachedRosterInsights } from "../_lib/cached-roster-insights.js";
import { applyEventOverrides, customEventsToEvents, defaultSettings, filterCalendarRosterEvents, inspectImportRecord, isClinicalSupportRosterEvent, isIgnoredRosterIssueValue, normalizeRosterName, previewSummary } from "../_lib/roster.js";
import { AUTOMATION_SOURCES } from "../_lib/automation-import.js";
import { reserveRosterMaintenanceBudget, maintenanceBudgetDeferredError } from "../_lib/roster-maintenance-budget.js";
import { automaticFacilityPublicationEnabled, facilityRefreshStatements } from "../_lib/facility-refresh-queue.js";
import { DDH_CONTACT_LIST_SOURCE_ID, MMC_CONTACT_LIST_SOURCE_ID, contactRosterAssignments, validateContactResolutionSelection, contactAreaForSource, contactExtractHasExpired, contactOperationalDate, contactsAfterShiftChange, normaliseContactListExtract, shouldCarryPreviousNightContacts, shouldUseCurrentExtractForPreviousNight } from "../../public/static/contact-allocations.js";
import { requestQueuedRosterProcessing } from "../_lib/automation-dispatch.js";
import { advancedRosterMaintenanceEnabled, reviewedRosterFactLimit, rosterStatusSummaryEnabled, rosterWritesExplicitlyPaused, rosterWritePausedResponse } from "../_lib/roster-automation-guard.js";
import { guardedFetch, localFeatureDisabledResponse } from "../_lib/outbound-network.js";
import { loadPublishedRosterDoctors, loadPublishedFacilityDays, loadPublishedPreviousDdhNight, loadPublishedFacilityMetadata, loadPublishedFacilityTerms, loadPublishedFacilityRange, loadPublishedFacilityStaff, publishFacilityDays, publishFacilityStaffMetadata } from "../_lib/facility-overview-cache.js";
import {loadRosterDeliveryWarnings} from '../_lib/roster-delivery-health.js';
import { loadPublishedFacilityContacts, publishFacilityContactResolutions } from "../_lib/facility-contact-cache.js";
import { issueFacilityContactAccessToken, verifyFacilityContactAccessToken } from "../_lib/facility-contact-access.js";
import { facilityBuildSources, facilityContactReaderSources, facilityLegacyReadsPaused, facilityOverviewAutomaticLaunchEnabled, onShiftForAllEnabled, facilityOverviewMaintenanceForViewer, facilityOverviewMaintenanceMode, facilityReaderSources, facilityReaderSelection, facilityReadRoute, facilityRolloutCohortEligible } from "../_lib/facility-rollout.js";
import { creatorDirectoryEnabled, creatorStartupHydrationEnabled } from "../_lib/creator-startup-guard.js";
import { extractShiftRows, findmyshiftConfiguredRosterRange, findmyshiftDandenongAssignmentExceptions, findmyshiftLastModified, findmyshiftReportDiagnostics, findmyshiftShiftReport } from "../_lib/findmyshift.js";
import {
  buildPreviewFromDerivedEvents,
  accountMirrorStatus,
  appendConsoleMessage,
  deleteAccountMirror,
  deleteDerivedRosterFile,
  deleteDoctorProfileMirror,
  deleteRetainedRosterSource,
  deleteCachedSnapshotsForOwner,
  deleteSnapshotRegistryEntriesForOwner,
  ensureCalendarSchema,
  hasCalendarDb,
  applyAccountHospitalLocations,
  loadAccountHospitalLocations,
  loadCachedSnapshot,
  mergeHospitalLocationsIntoSettings,
  listAccountMirrors,
  listAccountDirectoryPage,
  listConsoleMessages,
  listRosterSources,
  loadRosterSource,
  listLatestRosterSyncRuns,
  listRosterSyncRuns,
  listActiveRetainedRosterFiles,
  createRosterSyncRun,
  findQueuedRosterSyncByHash,
  loadLatestRosterDispatch,
  loadAccountMirror,
  memoizeSnapshotReads,
  loadAccountStateMirror,
  loadDoctorProfileMirror,
  loadSnapshotRegistryEntry,
  listSnapshotRegistryWarmupCandidates,
  loadRawRosterFile,
  loadRosterFileStatusSummary,
  queryCoworkerEventsFromEvents,
  queryFacilityOverviewOnShift,
  queryFacilityOverviewAccessEvents,
  queryFacilityOverviewCatalog,
  queryFacilityOverviewRange,
  queryFacilityOverviewStaff,
  queryContactAllocationResolutions,
  saveContactAllocationResolution,
  setFacilityStaffDesignation,
  clearFacilityStaffDesignation,
  setFacilityStaffSeniorityOverride,
  setFacilityStaffSeniorityOverrides,
  reconcileFacilityStaffDesignationsForRosterFile,
  queryOverlapDoctorsFromEvents,
  queryClaimedAccounts,
  queryClaimedAccountsForRosterDoctors,
  queryDoctorProfileMirrors,
  queryDoctorEvents,
  dedupeEventsByIdentity,
  queryDoctorIssues,
  queryAccountCustomEvents,
  queryCanonicalDoctors,
  queryUnresolvedRosterShiftIssueRows,
  queryActiveRosterFileRefs,
  queryCalendarRevision,
  queryDoctorEventsForFileDoctorPairs,
  queryDoctorIssuesForFileDoctorPairs,
  queryRosterFileDoctors,
  queryRosterFileDoctorsForKeys,
  queryRosterFileRefsForDoctors,
  queryBoundedClaimFileRefs,
  queryRosterFileStatusSummaries,
  queryRawRosterFiles,
  queryRosterFiles,
  queryRosterFileRanges,
  querySourceTypesForFileIds,
  queryRosterDoctors,
  replaceDerivedRosterFile,
  startDerivedRosterFileSave,
  appendDerivedRosterFileEvents,
  australianTermEndForStart,
  activateDerivedRosterFile,
  promoteVerifiedStagedRosterFile,
  rebuildDailyPresenceForFile,
  populateDailyPresenceForFile,
  rebuildDailyPresenceForActiveFiles,
  refreshFacilityOverviewMaterializationForFile,
  replaceAccountCustomEvents,
  replaceCanonicalDoctors,
  snapshotArtifactKey,
  snapshotRegistryRangeKey,
  storeCachedSnapshot,
  trimDerivedRosterFileOverlap,
  upsertSnapshotRegistryEntry,
  upsertAccountHospitalLocations,
  setDerivedRosterFileActive,
  upsertAccountMirror,
  upsertDoctorProfileMirror,
  upsertDerivedRosterFile,
  upsertRawRosterFile,
  verifyRosterFilesPurged,
} from "../_lib/d1-calendar.js";

const CREATOR_EMAIL = "rhaydon@gmail.com";
const OWNER_DOCTOR_KEY = "RICHARD HAYDON";
const SNAPSHOT_SCHEMA_VERSION = 5;
const DOCTOR_PROFILE_SNAPSHOT_VERSION = 2;
const SNAPSHOT_BUILDING_RETRY_MS = 15 * 60 * 1000;
const DOCTOR_PROFILE_SNAPSHOT_BUILDING_RETRY_MS = 2 * 60 * 1000;
const SNAPSHOT_GLOBAL_WARMUP_LIMIT = 25;
const FACILITY_OVERVIEW_STREAM_SENIORITIES = new Set(["SMS", "CMO", "Senior Registrar", "Transitional/Intermediate Registrar", "Junior Registrar", "HMO", "Intern", "NP", "Physio", "Unknown", "ALL"]);
const FACILITY_OVERVIEW_MAINTENANCE_ACTIONS = new Set([
  "queryFacilityOverviewLaunchWindow",
  "queryFacilityOverviewTerms",
  "queryFacilityOverviewMetadata",
  "queryFacilityOverviewByStream",
  "queryFacilityOverviewOnShift",
  "queryFacilityOverviewContactList",
  "queryFacilityOverviewStaff",
  "queryFacilityStaffHistory",
  "queryFacilityOverviewWorkingTogether",
  "queryFacilityOverviewTogetherContext",
  "setContactAllocationResolution",
  "setFacilityStaffDesignation",
  "clearFacilityStaffDesignation",
  "setFacilityStaffSeniorityOverride",
  "setFacilityStaffSeniorityOverrides",
]);
const FACILITY_OVERVIEW_MAINTENANCE_MESSAGE = "At a glance is currently unavailable.";
const IDENTITY_DISCOVERY_MAINTENANCE_MESSAGE = "Roster name matching is currently unavailable. Existing roster links are unchanged.";
const CREATOR_DIRECTORY_MAINTENANCE_MESSAGE = "The user list is currently unavailable. Existing accounts are unchanged.";

function identityDiscoveryEnabled(env = {}) {
  return String(env.IDENTITY_DISCOVERY_ENABLED || "").trim().toLowerCase() === "true";
}

function accountSnapshotBuildEnabled(env = {}) {
  return String(env.ACCOUNT_SNAPSHOT_BUILD_ENABLED || "").trim().toLowerCase() === "true";
}

function identityDiscoveryPausedResponse() {
  return Response.json({ ok: false, unavailable: true, reason: "identity-discovery-disabled", error: IDENTITY_DISCOVERY_MAINTENANCE_MESSAGE }, { status: 503 });
}

function creatorDirectoryPausedResponse() {
  return Response.json({
    ok: true,
    unavailable: true,
    reason: "creator-directory-disabled",
    message: CREATOR_DIRECTORY_MAINTENANCE_MESSAGE,
    users: [],
    availableDoctors: [],
    identityDiscoveryUnavailable: true,
  }, { headers: { "Cache-Control": "no-store" } });
}

function rosterStatusPausedResponse(env = {}) {
  return Response.json({
    ok: true,
    unavailable: true,
    paused: rosterWritesExplicitlyPaused(env),
    reason: "roster-status-summary-disabled",
    total: 0,
    populated: 0,
    partial: 0,
    remaining: 0,
    eventCount: 0,
    files: [],
    rosterSourceStatuses: [],
  }, { headers: { "Cache-Control": "no-store" } });
}

function facilityOverviewMaintenanceResponse() {
  return Response.json({
    ok: false,
    unavailable: true,
    maintenance: true,
    retryable: false,
    error: FACILITY_OVERVIEW_MAINTENANCE_MESSAGE,
  }, {
    status: 503,
    headers: { "Cache-Control": "no-store" },
  });
}

function serverTimingHeader(timing = {}) {
  return [
    ["auth", timing.authMs],
    ["prepare", timing.prepareMs],
    ["facility-access", timing.facilityAccessMs],
    ["revision", timing.revisionMs],
    ["registry", timing.registryLookupMs],
    ["r2", timing.r2ReadMs],
    ["snapshot", timing.snapshotLookupMs],
    ["total", timing.serverTotalMs],
  ]
    .map(([name, duration]) => `${name};dur=${Math.max(0, Number(duration || 0)).toFixed(1)}`)
    .join(", ");
}

export async function onRequestGet(context) {
  return Response.json({ error: "Use POST for account requests." }, { status: 405 });
}

export async function onRequestPost(context) {
  try {
    const response = context.data?.stateAction === 'queryFacilityStaffHistory'
      ? await handleStaffHistoryRequest(context)
      : context.data?.stateAction === 'loadCalendarEvents'
      ? await handleCalendarEventsRequest(context)
      : context.data?.stateAction === 'loadAccountContext' && accountSessionsEnabled(context.env)
        ? await handleAccountContextRequest(context) : await handleAccountStateRequest(context);
    if (!context.data?.cookieAccount) return response;
    const headers = new Headers(response.headers);
    headers.set('Cache-Control', 'no-store'); headers.set('Vary', 'Cookie');
    headers.set('X-Roster-Authentication', 'cookie');
    return new Response(response.body, { status: response.status, headers, encodeBody:headers.has('Content-Encoding')?'manual':'automatic' });
  } catch (error) {
    if (!(error instanceof AuthenticationError)) throw error;
    return Response.json({ error: error.message, code: error.code }, { status: error.status, headers: { 'Cache-Control': 'no-store' } });
  }
}

async function cookieAccountForRequest(context, body) {
  if (!accountSessionsEnabled(context.env)) return null;
  if (!hasSessionCookie(context.request) && allowLegacyStateDuringRollout(context.env,context.request,body)) return null;
  if (!hasSessionCookie(context.request)) throw new AuthenticationError('auth-session-expired','Please sign in again using the updated app.',401);
  requireSameOrigin(context.request);
  if(!hasCalendarDb(context.env))throw new AuthenticationError('auth-unavailable','Sign-in is currently unavailable. Please try again later.');
  const session = await readAccountSession(context.env.ROSTER_DB, context.request);
  requireExpectedAccount(session,body.expectedAccount);
  if (body.email && normalizeEmail(body.email) !== session.email) {
    throw new AuthenticationError('auth-identity-mismatch', 'Sign in using the current account.', 403);
  }
  const record = await loadAccountMirror(context.env.ROSTER_DB, session.email);
  if (!record) throw new AuthenticationError('auth-session-expired', 'Please sign in again.', 401);
  // Keep the session's actor even when Creator supplies targetEmail for review.
  const account = { record, role: record.role || roleForEmail(record.email), created: false };
  const sensitive = ['updateAccount', 'deleteAccount', 'adminCreateUser', 'adminSendInvite',
    'setAccountRosterClaims', 'removeRosterClaim', 'setUserInsightsEnabled', 'setUserFacilityOverviewEnabled', 'setUserDirectorViewEnabled'];
  if (sensitive.includes(body.action) || body.action === 'identity' && ['commit', 'reverse'].includes(body.operation)) {
    requireRecentAuthentication(session);
  }
  context.data ||= {}; context.data.cookieAccount = account;
  return account;
}

async function handleCalendarEventsRequest(context){
  context.env={...context.env,ROSTER_FILES:memoizeSnapshotReads(context.env.ROSTER_FILES)};
  try{
    const body=await context.request.json().catch(()=>null);
    if(body?.action!=='loadCalendarEvents')return Response.json({error:'Invalid calendar action.'},{status:400});
    const cookieAccount=await cookieAccountForRequest(context,body);
    const email=cookieAccount?.record.email||normalizeEmail(body.email),password=String(body.password||'');
    if(!email)return Response.json({error:'Email address is required.'},{status:400});
    if(!hasCalendarDb(context.env))return Response.json({error:'D1 database is not configured.'},{status:503});
    const account=cookieAccount||await verifyD1Account(context.env.ROSTER_DB,email,password,{secureAuthentication:accountSessionsEnabled(context.env)}),targetEmail=normalizeEmail(body.targetEmail);
    const targetRecord=targetEmail&&['creator','owner'].includes(account.role)?await loadAccountMirror(context.env.ROSTER_DB,targetEmail):account.record;
    const prepared=await prepareLightweightAccountResponse(targetRecord,{db:context.env.ROSTER_DB,includeImportRefs:false,recordStateCurrent:true,calendarOnly:true});
    const range=boundedCalendarEventRange(body),params={targetRecord,prepared,startDate:range.startDate,endDate:range.endDate,doctorKey:normalizeRosterName(body.doctorKey||''),cachedRevision:body.cachedRevision||'',allowInlineBuild:body.allowInlineBuild!==false,skipRebuild:body.skipRebuild===true,diagnosticsRequested:body.diagnostics===true,reason:'loadCalendarEvents'};
    const payload=body.responseMode==='fast'&&body.allowInlineBuild===false?await loadFastAccountSnapshotPayload(context,params):await loadAccountSnapshotPayload(context,params);
    return Response.json(payload);
  }catch(error){
    if(error instanceof AuthenticationError)throw error;
    if(['d1-statement-budget-exceeded','d1-request-deadline-exceeded'].includes(error?.code))throw error;
    const message=error.message||'Calendar request failed.',failure=classifyD1Failure(message);
    return Response.json(failure?{error:failure.message,errorType:failure.errorType,phase:String(context.data?.d1OperationPhase||'')}:{error:message},{status:failure?503:message==='Incorrect password.'||message.startsWith('Account not found')?401:400});
  }
}

// Keep this common startup path out of the large mutation dispatcher. The
// cookie verifier and the response builder remain shared with the legacy path.
function contextMaterializedAccessFor(env, actor, subject) {
  return facilityLegacyReadsPaused(env)
    || (String(env.FACILITY_ACCESS_MATERIALIZATION_ENABLED || '').toLowerCase() === 'true'
      && facilityAccessMaterializedForRecords(env, actor, subject));
}

async function accountContextResponse(context, account, targetEmail) {
  const targetRecord = targetEmail && (account.role === "creator" || account.role === "owner")
    ? await loadAccountMirror(context.env.ROSTER_DB, targetEmail)
    : account.record;
  if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
  const targetClaims = sanitizeClaims(targetRecord.claims);
  const discoveryEnabled = identityDiscoveryEnabled(context.env);
  const targetRole = targetRecord.role || roleForEmail(targetRecord.email);
  const creatorStartupContained = (targetRole === "creator" || targetRole === "owner")
    && !creatorStartupHydrationEnabled(context.env);
  const prepared = creatorStartupContained
    ? await prepareFastLoginEnvelope(targetRecord, {
        db: context.env.ROSTER_DB,
        identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === "true",
        facilityAccessMaterialized: contextMaterializedAccessFor(context.env, account.record, targetRecord),
      })
    : await prepareAccountContextResponse(targetRecord, {
        db: context.env.ROSTER_DB,
        identityDiscoveryEnabled: discoveryEnabled, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === "true",
        r2: context.env.ROSTER_FILES,
        facilityAccessMaterialized: contextMaterializedAccessFor(context.env, account.record, targetRecord),
        includeAvailableDoctors: targetRole === "creator"
          || targetRole === "owner"
          || !targetClaims.length,
      });
  return Response.json({
    ok: true,
    responseMode: "context",
    claims: prepared.claims,
    role: prepared.role,
    realName: prepared.realName,
    subscription: prepared.subscription,
    insightsEnabled: prepared.insightsEnabled,
    facilityOverviewEnabled: prepared.facilityOverviewEnabled,
    facilityOverviewMaintenance: facilityOverviewMaintenanceForRecords(context.env, account.record, targetRecord),
    facilityOverviewAutomaticLaunchEnabled: facilityOverviewAutomaticLaunchEnabled(context.env),
    onShiftForAllEnabled: onShiftForAllEnabled(context.env),
    facilityOverviewAccess: prepared.facilityOverviewAccess,
    nonClinical: prepared.nonClinical,
    directorViewEnabled: prepared.directorViewEnabled,
    nameMatches: prepared.nameMatches,
    suggestedClaims: prepared.nameMatches,
    availableDoctors: prepared.availableDoctors,
    issueConfig: prepared.issueConfig,
    identityDiscoveryUnavailable: prepared.identityDiscoveryUnavailable ?? !discoveryEnabled,
    advancedRosterMaintenanceEnabled: advancedRosterMaintenanceEnabled(context.env),
    creatorStartupHydrationEnabled: creatorStartupHydrationEnabled(context.env),
  });
}

async function handleAccountContextRequest(context) {
  const body = await context.request.json().catch(() => null);
  if (body?.action !== 'loadAccountContext') return Response.json({ error: 'Invalid account action.' }, { status: 400 });
  const account = await cookieAccountForRequest(context, body);
  const email=normalizeEmail(body.email);
  if(!account&&!email)return Response.json({error:'Email address is required.'},{status:400});
  const verified=account||await verifyD1Account(context.env.ROSTER_DB,email,String(body.password||''),{secureAuthentication:accountSessionsEnabled(context.env)});
  return accountContextResponse(context, verified, normalizeEmail(body.targetEmail));
}

// Keep the cache reader out of the large legacy account action function: its
// cold compilation is unnecessary for a small, authenticated R2-only response.
async function handleStaffHistoryRequest(context) {
  if(facilityOverviewMaintenanceMode(context.env))return facilityOverviewMaintenanceResponse();
  const body=await context.request.json().catch(()=>null);
  if(body?.action!=='queryFacilityStaffHistory')return Response.json({error:'Invalid staff history request.'},{status:400});
  const actor=await cookieAccountForRequest(context,body);
  if(!actor)throw new AuthenticationError('auth-session-expired','Please sign in again.',401);
  let subject=actor;
  const target=normalizeEmail(body.targetEmail);
  if(target&&target!==normalizeEmail(actor.record.email)) {
    if(!['creator','owner'].includes(actor.role))return facilityOverviewAccessDeniedResponse();
    const record=await loadAccountMirror(context.env.ROSTER_DB,target);
    subject=record?{record,role:record.role||roleForEmail(record.email)}:null;
  }
  if(!subject||!facilityOverviewEnabledForRecord({...subject.record,role:subject.role}))return facilityOverviewAccessDeniedResponse();
  const accessOptions={materializedOnly:facilityLegacyReadsPaused(context.env)||(String(context.env.FACILITY_ACCESS_MATERIALIZATION_ENABLED||'').toLowerCase()==='true'&&facilityAccessMaterializedForRecords(context.env,actor.record,subject.record))};
  const accessRecord={...subject.record,role:subject.role};
  // Creator access is already role-authorized; expanding their roster aliases
  // cannot change it. Entered clinical accounts still use their own evidence.
  const access=['creator','owner'].includes(subject.role)
    ? await resolveFacilityOverviewAccess(context.env.ROSTER_DB,accessRecord,accessOptions)
    : await resolveEffectiveFacilityIdentityAccess(context.env,accessRecord,accessOptions);
  const sharedFacilityMetadataEnabled=String(context.env.FACILITY_SHARED_METADATA_ENABLED||'').toLowerCase()==='true';
  const sharedFacilityDaysEnabled=sharedFacilityMetadataEnabled&&String(context.env.FACILITY_SHARED_DAYS_ENABLED||'').toLowerCase()==='true';
  const scopedAccess={...access,
    readerFacilityKeys:facilityReaderSources(context.env).filter(source=>facilityAccessAllows(access,source)).map(source=>source.toUpperCase()),
    readerRevision:await sha256(JSON.stringify([facilityReaderSources(context.env),sharedFacilityMetadataEnabled,sharedFacilityDaysEnabled,facilityRolloutCohortEligible(context.env,{actorRole:actor.role,actorEmail:actor.record.email,subjectEmail:subject.record.email})])),
  };
  return staffHistoryResponse(context,body,{...subject.record,role:subject.role},scopedAccess);
}
export async function staffHistoryResponse(context,body,subject,access) {
  setRequestOperationPhase(context,body?.mode==='histories'?'histories':'names');
  if(!facilityOverviewEnabledForRecord(subject)||!staffHistoryAccessAllowed(subject,access))return facilityOverviewAccessDeniedResponse(access);
  if(!staffHistoryEnabledFor(context.env,subject))return Response.json({error:'Staff history is not enabled.'},{status:503});
  try {
    const result=await readStaffHistoryView(memoizeSnapshotReads(context.env.ROSTER_FILES),body,australianDateKey(),{streamNames:true});
    if(result instanceof Response){
      const headers=new Headers(result.headers);headers.set('X-Roster-Facility-Access',JSON.stringify(access));headers.set('X-Roster-Access-Expires',access.expiresAt||'');
      return new Response(result.body,{status:result.status,headers,encodeBody:'manual'});
    }
    if(result.preparing||result.stale)scheduleStaffHistoryBuild(context);
    return Response.json({...result,facilityOverviewAccess:access,accessExpiresAt:access.expiresAt},{headers:{'Cache-Control':'private, no-store'}});
  }catch{return Response.json({error:'Staff history could not be loaded.'},{status:503});}
}

async function handleAccountStateRequest(context) {
  context.env = { ...context.env, ROSTER_FILES: memoizeSnapshotReads(context.env.ROSTER_FILES) };
  const requestStartedAt = Date.now();
  try {
    const body = await context.request.json().catch(() => null);
    let email = normalizeEmail(body?.email);
    const password = String(body?.password || "");
    const action = String(body?.action || "login");
    if (["queryFacilityOverviewTogetherContext", "queryFacilityOverviewWorkingTogether"].includes(action)) {
      console.info(JSON.stringify({ event: "facility-together-read", action, stage: "start" }));
    }
    const mode = String(body?.mode || "login");
    if (String(context.env.LOCAL_ONLY || "").toLowerCase() === "true") {
      console.info(JSON.stringify({ event: "local-api-action", action }));
    }
    // This gate intentionally precedes email/password validation, D1 binding
    // checks, expired-invite cleanup and authentication. Old clients and
    // direct requests therefore cannot spend a D1 or R2 operation while the
    // user-facing workspace is in maintenance.
    if (FACILITY_OVERVIEW_MAINTENANCE_ACTIONS.has(action) && facilityOverviewMaintenanceMode(context.env)) {
      return facilityOverviewMaintenanceResponse();
    }
    // These paused Creator surfaces are also gated before authentication.
    // A stale client cannot turn an automatic startup request into even an
    // account lookup, let alone a roster-wide query.
    if (action === "listUsers" && !creatorDirectoryEnabled(context.env)) {
      return creatorDirectoryPausedResponse();
    }
    if (action === "calendarStoreStatus" && !rosterStatusSummaryEnabled(context.env)) {
      return rosterStatusPausedResponse(context.env);
    }
    if (action === "listRosterDoctors" && !creatorDirectoryEnabled(context.env)) {
      return identityDiscoveryPausedResponse();
    }
    // Contact refreshes use the short-lived facility-scoped token issued by
    // the authenticated On shift request. Keep this before account validation
    // so an unchanged visible page performs no D1 work.
    if (action === "queryFacilityOverviewContactList" && body?.contactAccessToken) {
      return refreshPublishedFacilityContactsWithToken(context, body);
    }
    // Keep provider password verification out of the calendar/envelope request.
    // Old clients get a closed upgrade path; the new transport exchanges once
    // then repeats this request using the HttpOnly cookie.
    if (action === 'acceptInvite' && accountSessionsEnabled(context.env))return Response.json({error:'Please use the updated invitation flow.',code:'auth-upgrade-required'},{status:409,headers:{'Cache-Control':'no-store'}});
    if (action === 'login' && accountSessionsEnabled(context.env) && !allowLegacyStateDuringRollout(context.env,context.request,body) && (!hasSessionCookie(context.request) || Boolean(body?.password))) {
      return Response.json({ error: 'Please use the updated sign-in.', code: 'auth-upgrade-required' }, { status: 409, headers: { 'Cache-Control': 'no-store' } });
    }
    if(accountSessionsEnabled(context.env)&&!hasSessionCookie(context.request)&&!allowLegacyStateDuringRollout(context.env,context.request,body))throw new AuthenticationError('auth-session-expired','Please sign in again using the updated app.',401);

    const responseMode = String(body?.responseMode || "full").trim().toLowerCase() === "fast" ? "fast" : "full";
    const cookieAccount = await cookieAccountForRequest(context, body || {});
    email = cookieAccount?.record.email || email;
    const realName = String(body?.realName || "").trim();
    const targetEmail = normalizeEmail(body?.targetEmail);
    if (!email && action !== "acceptInvite") {
      return Response.json({ error: "Email address is required." }, { status: 400 });
    }
    if (!hasCalendarDb(context.env)) {
      return Response.json({ error: "D1 database is not configured." }, { status: 503 });
    }
    const facilityAccessMaterializationEnabled = String(context.env.FACILITY_ACCESS_MATERIALIZATION_ENABLED || "").toLowerCase() === "true";
    const sharedFacilityMetadataEnabled = String(context.env.FACILITY_SHARED_METADATA_ENABLED || "").toLowerCase() === "true";
    const sharedFacilityDaysEnabled = sharedFacilityMetadataEnabled
      && String(context.env.FACILITY_SHARED_DAYS_ENABLED || "").toLowerCase() === "true";
    const sharedFacilityContactsEnabled = String(context.env.FACILITY_SHARED_CONTACTS_ENABLED || "").toLowerCase() === "true";
    const materializedAccessFor = (actorRecord, subjectRecord = actorRecord) => facilityLegacyReadsPaused(context.env)
      || (facilityAccessMaterializationEnabled && facilityAccessMaterializedForRecords(context.env, actorRecord, subjectRecord));
    // Invitation cleanup is intentionally restricted to the explicit Creator
    // invitation workflow; ordinary requests must not perform maintenance.
    if (action === "acceptInvite") {
      const inviteToken = String(body?.inviteToken || "").trim();
      const invitePassword = String(body?.newPassword || "");
      if (!inviteToken || !invitePassword) {
        return Response.json({ error: "Your invitation link and a new password are required." }, { status: 400 });
      }
      await ensureInviteSchema(context.env.ROSTER_DB);
      const now = new Date().toISOString();
      const invite = await context.env.ROSTER_DB.prepare(`
        SELECT email, expires_at FROM account_invites
        WHERE token_hash = ? AND accepted_at = '' AND revoked_at = ''
      `).bind(await sha256(inviteToken)).first();
      if (!invite || String(invite.expires_at || "") <= now) {
        return Response.json({ error: "This invitation link has expired or has already been used." }, { status: 400 });
      }
      const invitedEmail = normalizeEmail(invite.email);
      const existing = await loadAccountMirror(context.env.ROSTER_DB, invitedEmail);
      if (!existing) return Response.json({ error: "The invited account could not be found." }, { status: 404 });
      const passwordRecord = await hashPassword(invitePassword);
      await upsertAccountMirror(context.env.ROSTER_DB, { ...existing, ...passwordRecord, updatedAt: now });
      await context.env.ROSTER_DB.prepare("UPDATE account_invites SET accepted_at = ?, updated_at = ? WHERE token_hash = ?")
        .bind(now, now, await sha256(inviteToken)).run();
      return Response.json({ ok: true, email: invitedEmail });
    }
    if (!password && !cookieAccount) {
      return Response.json({ error: "Password is required." }, { status: 400 });
    }
    if (action === "login") {
      const authStartedAt = Date.now();
      const account = cookieAccount || await loadOrCreateD1Account(context.env.ROSTER_DB, email, password, { mode, realName, secureAuthentication: accountSessionsEnabled(context.env) });
      const discoveryEnabled = identityDiscoveryEnabled(context.env);
      let loginRecord = account.record;
      let loginDirectory;
      if (discoveryEnabled && loginRecord.nonClinical !== true
          && !["creator", "owner"].includes(loginRecord.role || roleForEmail(loginRecord.email))
          && !sanitizeClaims(loginRecord.claims).length) {
        loginDirectory = await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey());
        loginRecord = await automaticallyLinkClearRosterName(context.env.ROSTER_DB, loginRecord, loginDirectory, context.env.IDENTITY_REVIEW_ENABLED === "true");
      }
      const loginRole = loginRecord.role || roleForEmail(loginRecord.email);
      const loginResponseMode = (loginRole === "creator" || loginRole === "owner")
        && !creatorStartupHydrationEnabled(context.env)
        ? "fast"
        : responseMode;
      const authMs = Date.now() - authStartedAt;
      const prepareStartedAt = Date.now();
      const prepared = loginResponseMode === "fast"
        ? await prepareFastLoginEnvelope(loginRecord, { db: context.env.ROSTER_DB, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED==='true', facilityAccessMaterialized: materializedAccessFor(loginRecord) })
        : await prepareAccountResponse(null, loginRecord, {
            db: context.env.ROSTER_DB,
            identityDiscoveryEnabled: discoveryEnabled, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === "true",
            r2: context.env.ROSTER_FILES, publishedDirectory: loginDirectory,
            facilityAccessMaterialized: materializedAccessFor(loginRecord),
            includeAvailableDoctors: (loginRecord.role || roleForEmail(loginRecord.email)) === "creator"
              || (loginRecord.role || roleForEmail(loginRecord.email)) === "owner"
              || !sanitizeClaims(loginRecord.claims).length,
          });
      // Unlinked clinicians need name discovery before their first shell paint.
      // Read only the bounded published staff directory, never roster events.
      if (loginResponseMode === "fast" && discoveryEnabled && loginRecord.nonClinical !== true
          && !["creator", "owner"].includes(loginRole) && !sanitizeClaims(loginRecord.claims).length) {
        const directory = loginDirectory || await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey());
        prepared.availableDoctors = directory.doctors;
        prepared.nameMatches = await availableIdentitySuggestions(context.env.ROSTER_DB,
          matchDoctorClaims(directory.doctors, loginRecord.realName || "", loginRecord.email), loginRecord.email);
        prepared.identityDiscoveryUnavailable = directory.preparing;
      }
      const prepareMs = Date.now() - prepareStartedAt;
      // Creation/first linking and parsing all site-month publications must
      // not share the free Worker's CPU allowance. The authenticated client
      // already requests the calendar automatically after this envelope.
      const firstLinkedLogin = account.created || !sanitizeClaims(account.record.claims).length && sanitizeClaims(loginRecord.claims).length > 0;
      const snapshotPayload = loginResponseMode === "fast" && (firstLinkedLogin || context.env.BOUNDED_MANUAL_ROSTER_ENABLED === "true")
        ? { snapshot: null, snapshotAvailable: false, snapshotCurrent: false, snapshotStale: false,
            snapshotBuiltAt: "", snapshotStatus: "missing", snapshotSource: firstLinkedLogin ? "first-login-deferred" : "login-deferred", calendarRevision: "" }
        : loginResponseMode === "fast" || !accountSnapshotBuildEnabled(context.env)
        ? await loadFastAccountSnapshotPayload(context, {
            targetRecord: loginRecord,
            prepared,
            cachedRevision: body?.cachedRevision,
            reason: "login",
          })
        : await loadAccountSnapshotPayload(context, {
            targetRecord: loginRecord,
            prepared,
            cachedRevision: body?.cachedRevision,
            allowInlineBuild: accountSnapshotBuildEnabled(context.env),
            skipRebuild: !accountSnapshotBuildEnabled(context.env),
            reason: "login",
          });
      const loginTiming = {
        authMs,
        prepareMs,
        facilityAccessMs: Number(prepared.facilityOverviewAccess?.lookupMs || 0),
        revisionMs: Number(snapshotPayload.revisionMs || 0),
        registryLookupMs: Number(snapshotPayload.registryLookupMs || 0),
        r2ReadMs: Number(snapshotPayload.r2ReadMs || 0),
        snapshotLookupMs: Number(snapshotPayload.snapshotLookupMs || 0),
        snapshotBuildMs: Number(snapshotPayload.snapshotBuildMs || 0),
        serverTotalMs: Date.now() - requestStartedAt,
        snapshotBytes: Number(snapshotPayload.snapshotBytes || 0),
        skippedRevision: snapshotPayload.revisionSkipped === true,
        validationDeferred: snapshotPayload.validationDeferred === true,
        skippedInlineBuild: loginResponseMode === "fast",
        snapshotSource: snapshotPayload.snapshotSource || "",
        responseMode: loginResponseMode,
      };
      const responsePayload = {
        ok: true,
        cloudAvailable: true,
        created: account.created,
        responseMode: loginResponseMode,
        role: prepared.role,
        realName: prepared.realName,
        state: prepared.state,
        claims: prepared.claims,
        subscription: prepared.subscription,
        calendarRevision: snapshotPayload.calendarRevision,
        snapshot: snapshotPayload.snapshot,
        snapshotCurrent: snapshotPayload.snapshotCurrent === true,
        snapshotAvailable: snapshotPayload.snapshotAvailable,
        snapshotStale: snapshotPayload.snapshotStale,
        snapshotBuiltAt: snapshotPayload.snapshotBuiltAt,
        snapshotStatus: snapshotPayload.snapshotStatus,
        snapshotSource: snapshotPayload.snapshotSource,
        snapshotRevision: snapshotPayload.snapshotRevision,
        stale: snapshotPayload.stale,
        ...viewedAccountPayload(loginRecord, loginRecord, prepared),
        defaultDoctorKey: prepared.defaultDoctorKey || "",
        insightsEnabled: prepared.insightsEnabled,
        facilityOverviewEnabled: prepared.facilityOverviewEnabled,
        facilityOverviewMaintenance: facilityOverviewMaintenanceForRecords(context.env, loginRecord),
        facilityOverviewAutomaticLaunchEnabled: facilityOverviewAutomaticLaunchEnabled(context.env),
        onShiftForAllEnabled: onShiftForAllEnabled(context.env),
        facilityOverviewAccess: prepared.facilityOverviewAccess,
        nonClinical: prepared.nonClinical,
        directorViewEnabled: prepared.directorViewEnabled,
        identityDiscoveryUnavailable: prepared.identityDiscoveryUnavailable ?? !discoveryEnabled,
        identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === 'true',
        advancedRosterMaintenanceEnabled: advancedRosterMaintenanceEnabled(context.env),
        creatorStartupHydrationEnabled: creatorStartupHydrationEnabled(context.env),
        snapshotOwnerType: snapshotPayload.snapshot?.ownerType || snapshotOwnerTypeForRecord(loginRecord, prepared.role),
        snapshotOwnerId: snapshotPayload.snapshot?.ownerId || normalizeEmail(loginRecord.email),
      };
      if ((prepared.role === "creator" || prepared.role === "owner") && Array.isArray(prepared.availableDoctors) && prepared.availableDoctors.length) {
        responsePayload.availableDoctors = prepared.availableDoctors;
      }
      if (loginResponseMode !== "fast" || (prepared.availableDoctors || []).length && !["creator", "owner"].includes(loginRole)) {
        responsePayload.nameMatches = prepared.nameMatches;
        responsePayload.suggestedClaims = prepared.nameMatches;
        responsePayload.availableDoctors = prepared.availableDoctors;
        responsePayload.issueConfig = prepared.issueConfig;
      } else if (body?.diagnostics !== false) {
        responsePayload.diagnostics = {
          login: loginTiming,
        };
      }
      return Response.json(responsePayload, {
        headers: {
          "Server-Timing": serverTimingHeader(loginTiming),
          "Timing-Allow-Origin": "*",
        },
      });
    }

    if(action==='identity' && context.env.IDENTITY_REVIEW_ENABLED!=='true') return Response.json({error:'Identity review is not enabled in this deployment.'},{status:503});
    const account = cookieAccount || await verifyD1Account(context.env.ROSTER_DB, email, password,{secureAuthentication:accountSessionsEnabled(context.env)});
    if (action === 'identity') {
      if (!['creator','owner'].includes(account.role)) return Response.json({error:'Creator access is required.'},{status:403});
      if (context.env.IDENTITY_REVIEW_ENABLED !== 'true') return Response.json({error:'Identity review is not enabled in this deployment.'},{status:503});
      const db=context.env.ROSTER_DB, operation=String(body.operation||''), input={...(body.input||{}),actor:email};
      try {
        if(operation==='list') return Response.json({ok:true,...await queryIdentityPeople(db,input)});
        if(operation==='candidates') return Response.json({ok:true,...await queryIdentityCandidates(db,input)});
        if(operation==='audit'&&context.env.IDENTITY_EXTERNAL_AUDIT_ENABLED==='true'){
          const {handleExternalIdentityAudit}=await import('./automation/identity-audit.js');
          const response=await handleExternalIdentityAudit(context,{mode:'check'});
          return Response.json({ok:response.ok,...await response.json()},{status:response.status});
        }
        if(['audit','initialize'].includes(operation)) {
          const directory=await publishedIdentityAuditDirectory(db,context.env.ROSTER_FILES,australianDateKey());
          if(directory.preparing || directory.missingSources?.length) return Response.json({error:'Wait for all published site directories before auditing identities.'},{status:503});
          if(context.env.ROSTER_ACCOUNT_BUDGET_ENABLED==='true') {
            const admission=await (await refreshAccountMaintenanceBudget(context)).json();
            if(admission.deferred || !await reserveRosterMaintenanceBudget(db,4096,8192)) return Response.json({error:'Identity audit deferred by the account usage safeguard.'},{status:503});
          }
          return Response.json({ok:true,...await (operation==='initialize'?initializePublishedIdentityBatch:auditIdentityBatch)(db,directory.doctors,{runId:input.runId,actor:email,sourceTypes:input.sourceTypes||[]})});
        }
        if(operation==='reject') return Response.json({ok:true,...await rejectIdentityCandidate(db,{...input,actor:email})});
        if(operation==='restore-suggestion') return Response.json({ok:true,...await restoreIdentityCandidate(db,input)});
        if(operation==='person-terms'){const person=await queryIdentityPerson(db,String(input.personId||''));return Response.json({ok:true,...await identityTermHistory(context.env.ROSTER_FILES,person.aliases,australianDateKey(),input.after||0)});}
        if(operation==='person') return Response.json({ok:true,...await queryIdentityPerson(db,String(input.personId||''))});
        if(operation==='preview') return Response.json({ok:true,preview:await previewIdentityOperation(db,input)});
        if(operation==='preview-reversal') return Response.json({ok:true,preview:await previewIdentityReversal(db,String(input.operationId||''))});
        if(operation==='retry-publication') {
          const response=await requestIdentityPublication(context,String(input.operationId||''));
          return Response.json({ok:response.ok,...await response.json().catch(()=>({error:'Calendar refresh is unavailable.',status:'deferred'}))},{status:response.status});
        }
        if(!['commit','reverse'].includes(operation)) return Response.json({error:'Unknown identity operation.'},{status:400});
        const recent=await db.prepare('SELECT operation_id FROM roster_identity_operations WHERE actor=? AND created_at>? LIMIT 1').bind(email,new Date(Date.now()-2000).toISOString()).first();
        if(recent) return Response.json({error:'Please wait before another identity change.'},{status:429});
        if(context.env.ROSTER_ACCOUNT_BUDGET_ENABLED==='true') {
          const admission=await (await refreshAccountMaintenanceBudget(context)).json();
          if(admission.deferred || !await reserveRosterMaintenanceBudget(db,1024,2048)) return Response.json({error:'Identity change deferred by the account usage safeguard.'},{status:503});
        }
        const result=await (operation==='commit'?commitIdentityOperation(db,input):reverseIdentityOperation(db,input));
        context.waitUntil(requestIdentityPublication(context,result.operationId).then(response=>{if(!response.ok)console.warn('Identity publication deferred',{operationId:result.operationId});}).catch(()=>console.warn('Identity publication deferred',{operationId:result.operationId})));
        return Response.json({ok:true,...result});
      } catch(error) { return Response.json({error:error.message,code:error.code||'IDENTITY_ERROR'},{status:error.code==='IDENTITY_INPUT'?400:409}); }
    }
    // A Creator may enter another account from the switcher.  At a glance
    // requests must then be authorised as that entered account, rather than
    // inheriting the Creator's all-site access.
    let facilityOverviewSubject = account;
    if (targetEmail && targetEmail !== normalizeEmail(account.record?.email)) {
      if (account.role !== "creator" && account.role !== "owner") {
        facilityOverviewSubject = null;
      } else {
        const targetRecord = await loadAccountMirror(context.env.ROSTER_DB, targetEmail);
        facilityOverviewSubject = targetRecord
          ? { record: targetRecord, role: targetRecord.role || roleForEmail(targetRecord.email) }
          : null;
      }
    }
    const facilityOverviewEnabled = () => Boolean(
      facilityOverviewSubject
      && facilityOverviewEnabledForRecord({ ...facilityOverviewSubject.record, role: facilityOverviewSubject.role }),
    );
    let facilityOverviewAccessPromise = null;
    const facilityOverviewAccess = () => {
      if (!facilityOverviewAccessPromise) {
        facilityOverviewAccessPromise = facilityOverviewSubject
          ? resolveEffectiveFacilityIdentityAccess(context.env, { ...facilityOverviewSubject.record, role: facilityOverviewSubject.role }, {
              materializedOnly: materializedAccessFor(account.record, facilityOverviewSubject.record),
            }).then(async access => ({ ...access,
              readerFacilityKeys: facilityReaderSources(context.env).filter(source => facilityAccessAllows(access, source)).map(source => source.toUpperCase()),
              readerRevision: await sha256(JSON.stringify([facilityReaderSources(context.env), sharedFacilityMetadataEnabled, sharedFacilityDaysEnabled, facilityRolloutCohortEligible(context.env, { actorRole: account.role, actorEmail: email, subjectEmail: facilityOverviewSubject.record.email })])),
            }))
          : Promise.resolve({ mode: "denied", isSms: false, workingToday: false, facilityKey: "", today: australianDateKey() });
      }
      return facilityOverviewAccessPromise;
    };
    const sharedReadRouteFor = (sources) => facilityReadRoute(context.env, {
      actorRole: account.role,
      actorEmail: account.record?.email || email,
      subjectEmail: facilityOverviewSubject?.record?.email || "",
      sources,
    });
    const sharedRouteUnavailable = async () => facilityOverviewPreparingResponse({
      error: "This At a glance view is not available during the controlled rollout.",
      readerUnavailable: true, facilityOverviewAccess: await facilityOverviewAccess(),
    });
    const readerSelectionFor = (sources, allowPartial = false) => facilityReaderSelection(context.env, {
      actorRole: account.role, actorEmail: account.record?.email || email,
      subjectEmail: facilityOverviewSubject?.record?.email || "",
    }, sources, allowPartial);
    const publishedReadRevision = (published, selection, access, capabilities = []) => sha256(JSON.stringify([published.revision, published.missing || [], selection.missing, access.readerRevision, ...capabilities]));
    if (action === "testFindmyshiftConnection") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const localDisabled = localFeatureDisabledResponse(context.env, "FindMyShift connection testing");
      if (localDisabled) return localDisabled;
      const apiKey = String(context.env.FINDMYSHIFT_API_KEY || "").trim();
      const teamId = String(context.env.FINDMYSHIFT_TEAM_ID || "").trim();
      if (!apiKey || !teamId) {
        return Response.json({ error: "FindMyShift API key or team ID is not configured." }, { status: 422 });
      }
      try {
        const providerModifiedAt = await findmyshiftLastModified(apiKey, teamId, { env: context.env });
        const range = findmyshiftDiagnosticTermRange(context.env);
        // The report itself has names and the roster rows.  Keep this
        // read-only diagnostic to two serial API calls; staff/facility detail
        // lookups are needed only when a real import has been authorised.
        const report = await findmyshiftShiftReport(apiKey, teamId, range, { env: context.env });
        const diagnostics = findmyshiftReportDiagnostics(report, range);
        console.log("FindMyShift report read-only diagnostic succeeded", JSON.stringify({
          responseFormat: diagnostics.responseFormat,
          recognisedShiftCount: diagnostics.recognisedShiftCount,
          staffCount: diagnostics.staffCount,
          dateRange: diagnostics.dateRange,
          recognisedFields: diagnostics.recognisedFields,
          flatShiftRows: diagnostics.flatShiftRows,
          responseShape: diagnostics.responseShape,
        }));
        return Response.json({ ok: true, connected: true, providerModifiedAt, report: diagnostics });
      } catch (error) {
        const diagnostic = safeFindmyshiftFailureDiagnostic(error);
        console.error("FindMyShift report read-only diagnostic failed", JSON.stringify(diagnostic));
        return Response.json({
          error: `FindMyShift report diagnostic failed (${diagnostic.code}${diagnostic.status ? `, HTTP ${diagnostic.status}` : ""}${diagnostic.contentType ? `, ${diagnostic.contentType}` : ""}${diagnostic.responseBytes ? `, ${diagnostic.responseBytes} bytes` : ""}).`,
          diagnostic,
        }, { status: diagnostic.status === 429 ? 429 : 422 });
      }
    }
    if (action === "syncFindmyshift") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const localDisabled = localFeatureDisabledResponse(context.env, "FindMyShift synchronisation");
      if (localDisabled) return localDisabled;
      if (body?.confirmation !== "sync-findmyshift") {
        return Response.json({ error: "Explicit sync confirmation is required." }, { status: 400 });
      }
      const processorTarget = String(context.env.ROSTER_AUTOMATION_WORKFLOW_TARGET || "production").trim().toLowerCase();
      const required = [
        "FINDMYSHIFT_API_KEY",
        "FINDMYSHIFT_TEAM_ID",
        "ROSTER_AUTOMATION_TOKEN",
        "GITHUB_ACTIONS_TOKEN",
      ].filter((name) => !String(context.env[name] || "").trim());
      if (processorTarget === "preview") {
        required.push(...[
          "ROSTER_AUTOMATION_BASE_URL",
          "ROSTER_GITHUB_WORKFLOW_REF",
        ].filter((name) => !String(context.env[name] || "").trim()));
      }
      if (required.length) {
        return Response.json({ error: `Controlled FindMyShift sync is not configured: ${required.join(", ")}.` }, { status: 422 });
      }
      if (processorTarget !== "preview" && processorTarget !== "production") {
        return Response.json({ error: "Controlled FindMyShift sync has an invalid processor target." }, { status: 422 });
      }
      const response = await guardedFetch(context.env, new URL("/api/automation/findmyshift-check", context.request.url), {
        method: "POST",
        headers: { Authorization: `Bearer ${String(context.env.ROSTER_AUTOMATION_TOKEN).trim()}` },
      }, { label: "FindMyShift automation request" });
      const result = await response.json().catch(() => ({}));
      if (!response.ok || !result?.ok) {
        const diagnostic = publicFindmyshiftDiagnostic(result?.diagnostic);
        return Response.json({
          error: findmyshiftFailureMessage(result?.error || "Controlled FindMyShift sync could not be queued.", diagnostic),
          status: String(result?.status || "failed"),
          diagnostic,
        }, { status: 422 });
      }
      return Response.json({
        ok: true,
        status: String(result.status || "queued"),
        providerModifiedAt: String(result.providerModifiedAt || ""),
        queue: result.queue && typeof result.queue === "object"
          ? { runId: String(result.queue.runId || ""), dispatched: result.queue.dispatched === true }
          : null,
      });
    }
    if (action === "refreshAutomatedRosterSource") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const localDisabled = localFeatureDisabledResponse(context.env, "Automated roster refresh");
      if (localDisabled) return localDisabled;
      const sourceId = String(body?.sourceId || "").trim();
      const source = AUTOMATION_SOURCES[sourceId];
      if (!source) return Response.json({ error: "Unknown automated roster source." }, { status: 422 });

      // FindMyShift is the only source whose provider credentials live in
      // Pages, so it can check the remote version before deciding whether to
      // download or reuse the retained workbook.  SharePoint remains
      // push-only: its Microsoft 365 credentials stay in Power Automate.
      if (source.provider === "findmyshift") {
        const historicalRange = sanitizeFindmyshiftHistoricalRange(body?.range);
        if (body?.range && !historicalRange) {
          return Response.json({ error: "A historical FindMyShift range must be valid and no longer than one term." }, { status: 422 });
        }
        const response = await guardedFetch(context.env, new URL("/api/automation/findmyshift-check", context.request.url), {
          method: "POST",
          headers: {
            Authorization: `Bearer ${String(context.env.ROSTER_AUTOMATION_TOKEN || "").trim()}`,
            "Content-Type": "application/json",
          },
          body: JSON.stringify({ force: true, ...(historicalRange ? { range: historicalRange } : {}) }),
        }, { label: "FindMyShift refresh request" });
        const result = await response.json().catch(() => ({}));
        if (!response.ok || !result?.ok) {
          const diagnostic = publicFindmyshiftDiagnostic(result?.diagnostic);
          return Response.json({
            error: findmyshiftFailureMessage(result?.error || "FindMyShift could not be refreshed.", diagnostic),
            status: String(result?.status || "failed"),
            diagnostic,
          }, { status: 422 });
        }
        return Response.json({
          ok: true,
          sourceId,
          status: String(result.status || "queued"),
          providerModifiedAt: String(result.providerModifiedAt || ""),
          queue: result.queue && typeof result.queue === "object" ? result.queue : null,
        });
      }

      const reprocess = await queueAutomatedSourceReprocess(context.env, sourceId);
      if (!reprocess.queued) {
        return Response.json({ error: "No retained roster file is available to reprocess." }, { status: 422 });
      }
      return Response.json({ ok: true, sourceId, status: "reprocess-queued", queue: reprocess });
    }
    if (action === "downloadFindmyshiftExceptions") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const localDisabled = localFeatureDisabledResponse(context.env, "FindMyShift exception download");
      if (localDisabled) return localDisabled;
      const apiKey = String(context.env.FINDMYSHIFT_API_KEY || "").trim();
      const teamId = String(context.env.FINDMYSHIFT_TEAM_ID || "").trim();
      if (!apiKey || !teamId) {
        return Response.json({ error: "FindMyShift API key or team ID is not configured." }, { status: 422 });
      }
      try {
        const range = findmyshiftConfiguredRosterRange(context.env);
        const report = await findmyshiftShiftReport(apiKey, teamId, range, { env: context.env });
        const exceptions = findmyshiftDandenongAssignmentExceptions(extractShiftRows(report));
        return Response.json({
          ok: true,
          fileName: `FindMyShift-Dandenong-exceptions-${range.from}-to-${range.to}.csv`,
          csv: findmyshiftExceptionCsv(exceptions),
          exceptionCount: exceptions.length,
        });
      } catch (error) {
        const diagnostic = safeFindmyshiftFailureDiagnostic(error);
        return Response.json({
          error: diagnostic.status === 429
            ? "FindMyShift is rate-limiting report requests. Please wait and try the exception download again."
            : "FindMyShift exception review could not be generated.",
        }, { status: diagnostic.status === 429 ? 429 : 422 });
      }
    }
    if (action === "adminCreateUser") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const targetPassword = String(body?.targetPassword || "");
      const targetRealName = String(body?.targetRealName || body?.realName || "").trim();
      const nonClinical = body?.nonClinical === true;
      const directorViewEnabled = body?.directorViewEnabled === true;
      if (!targetEmail) {
        return Response.json({ error: "New account email is required." }, { status: 400 });
      }
      if (!targetRealName) {
        return Response.json({ error: "New account real name is required." }, { status: 400 });
      }
      if (!targetPassword) {
        return Response.json({ error: "New account password is required." }, { status: 400 });
      }
      let created;
      if(accountSessionsEnabled(context.env)){
        await registerAccount(context.env,{email:targetEmail,password:targetPassword,realName:targetRealName,origin:new URL(context.request.url).origin});
        const record=await loadAccountMirror(context.env.ROSTER_DB,targetEmail);
        created={record:{...record,nonClinical,directorViewEnabled}};
        await upsertAccountMirror(context.env.ROSTER_DB,created.record,{syncClaims:false,syncState:false,syncLocations:false,syncSubscription:false});
      }else created = await loadOrCreateD1Account(context.env.ROSTER_DB, targetEmail, targetPassword, {
        mode: "create", realName: targetRealName, nonClinical, directorViewEnabled,
      });
      const discoveryEnabled = identityDiscoveryEnabled(context.env);
      const createdRecord = directorViewEnabled ? { ...created.record, facilityOverviewEnabled: true } : created.record;
      if (directorViewEnabled) await upsertAccountMirror(context.env.ROSTER_DB, createdRecord, {
        syncClaims: false, syncState: false, syncLocations: false, syncSubscription: false,
      });
      const createdClaims = sanitizeClaims(createdRecord.claims);
      const createdRole = createdRecord.role || roleForEmail(targetEmail);
      const createdDirectory = discoveryEnabled ? await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey()) : { doctors: [] };
      const createdSeniorities = publishedClaimSeniorities(createdClaims, createdDirectory.doctors);
      return Response.json({
        ok: true,
        cloudAvailable: true,
        created: true,
        user: {
          email: targetEmail,
          realName: createdRecord.realName || "",
          role: createdRole,
          sites: [...new Set(createdClaims.map((claim) => claim.sourceType.toUpperCase()))].sort(),
          seniorities: createdSeniorities,
          claims: createdClaims,
          suggestedClaims: [],
          insightsEnabled: insightsEnabledForRecord({ ...createdRecord, role: createdRole }),
          facilityOverviewEnabled: facilityOverviewEnabledForRecord({ ...createdRecord, role: createdRole }),
          nonClinical: createdRecord.nonClinical === true,
          directorViewEnabled: createdRecord.directorViewEnabled === true,
          createdAt: created.record.createdAt || "",
          updatedAt: created.record.updatedAt || "",
        },
      });
    }

    if (action === "adminSendInvite") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const localDisabled = localFeatureDisabledResponse(context.env, "Email invitations");
      if (localDisabled) return localDisabled;
      await cleanupExpiredInvitedAccounts(context.env.ROSTER_DB);
      const targetRealName = String(body?.targetRealName || "").trim();
      const nonClinical = body?.nonClinical === true;
      const directorViewEnabled = body?.directorViewEnabled === true;
      if (!targetEmail || !targetRealName) {
        return Response.json({ error: "An invited user's name and email are required." }, { status: 400 });
      }
      if(accountSessionsEnabled(context.env))await reserveAccountEmailCapacity(context.env);
      let existing = await loadAccountMirror(context.env.ROSTER_DB, targetEmail);
      const pendingProvisionedInvite = existing
        ? await context.env.ROSTER_DB.prepare(`
          SELECT 1 FROM account_invites
          WHERE email = ? AND created_account = 1 AND accepted_at = '' AND revoked_at = ''
          LIMIT 1
        `).bind(targetEmail).first()
        : null;
      const createdAccount = !existing || Boolean(pendingProvisionedInvite);
      if (!existing) {
        const passwordRecord = await hashPassword(randomInviteToken());
        await upsertAccountMirror(context.env.ROSTER_DB, {
          email: targetEmail, realName: targetRealName, role: "user", claims: [],
          nonClinical, directorViewEnabled, facilityOverviewEnabled: directorViewEnabled, ...passwordRecord,
        });
      } else if (directorViewEnabled && !existing.facilityOverviewEnabled) {
        existing = { ...existing, directorViewEnabled: true, facilityOverviewEnabled: true };
        await upsertAccountMirror(context.env.ROSTER_DB, existing);
      }
      const token = randomInviteToken();
      const tokenHash = await sha256(token);
      const now = new Date();
      const expiresAt = new Date(now.getTime() + 7 * 24 * 60 * 60 * 1000).toISOString();
      await ensureInviteSchema(context.env.ROSTER_DB);
      await context.env.ROSTER_DB.prepare("UPDATE account_invites SET revoked_at = ?, updated_at = ? WHERE email = ? AND accepted_at = '' AND revoked_at = ''")
        .bind(now.toISOString(), now.toISOString(), targetEmail).run();
      await context.env.ROSTER_DB.prepare(`
        INSERT INTO account_invites (token_hash, email, created_by, created_account, expires_at, created_at, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?)
      `).bind(tokenHash, targetEmail, account.record.email, createdAccount ? 1 : 0, expiresAt, now.toISOString(), now.toISOString()).run();
      const postmarkToken = String(context.env.POSTMARK_API_TOKEN || "").trim();
      if (!postmarkToken) return Response.json({ error: "Postmark is not configured." }, { status: 422 });
      const inviteUrl = `${new URL(context.request.url).origin}/${accountSessionsEnabled(context.env) ? "#" : "?"}invite=${encodeURIComponent(token)}`;
      const send = await guardedFetch(context.env, "https://api.postmarkapp.com/email", {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-Postmark-Server-Token": postmarkToken },
        body: JSON.stringify({
          From: "Roster Converter <invites@curiousmind.app>", To: targetEmail,
          Subject: "You have been invited to Roster Converter",
          TextBody: `Hello ${targetRealName},\n\nYou have been invited to Roster Converter. Use this one-time link to choose your password and activate your account:\n${inviteUrl}\n\nThis link expires in seven days.`,
          HtmlBody: `<p>Hello ${escapeHtml(targetRealName)},</p><p>You have been invited to Roster Converter.</p><p><a href="${inviteUrl}">Choose your password and activate your account</a></p><p>This one-time link expires in seven days.</p>`,
          MessageStream: "outbound",
        }),
      }, { label: "Postmark email delivery" });
      if (!send.ok) {
        const message = await send.text();
        console.error("Postmark invite failed", send.status, message);
        return Response.json({ error: "Postmark could not send this invitation." }, { status: 502 });
      }
      const user = await loadAccountMirror(context.env.ROSTER_DB, targetEmail);
      return Response.json({ ok: true, user: await userSummaryFromRecord(targetEmail, user, { db: context.env.ROSTER_DB, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === 'true', publishedDoctors: (await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey())).doctors }) });
    }

    if (action === "resolveAccountClaims") {
      const targetRecord = targetEmail && (account.role === "creator" || account.role === "owner")
        ? await loadAccountMirror(context.env.ROSTER_DB, targetEmail)
        : account.record;
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const discoveryEnabled = identityDiscoveryEnabled(context.env);
      const resolved = targetRecord;
      const resolvedClaims = sanitizeClaims(resolved.claims);
      const prepared = await prepareAccountResponse(null, resolved, {
        db: context.env.ROSTER_DB,
        identityDiscoveryEnabled: discoveryEnabled, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === "true",
        r2: context.env.ROSTER_FILES,
        facilityAccessMaterialized: materializedAccessFor(account.record, resolved),
        includeAvailableDoctors: resolved.role !== "creator" && resolved.role !== "owner" && !resolvedClaims.length,
      });
      return Response.json({
        ok: true,
        cloudAvailable: true,
        role: prepared.role,
        realName: prepared.realName,
        state: prepared.state,
        claims: prepared.claims,
        nameMatches: prepared.nameMatches,
        suggestedClaims: prepared.nameMatches,
        availableDoctors: prepared.availableDoctors,
        subscription: prepared.subscription,
        insightsEnabled: prepared.insightsEnabled,
        facilityOverviewEnabled: prepared.facilityOverviewEnabled,
        facilityOverviewMaintenance: facilityOverviewMaintenanceForRecords(context.env, account.record, targetRecord),
        facilityOverviewAutomaticLaunchEnabled: facilityOverviewAutomaticLaunchEnabled(context.env),
        onShiftForAllEnabled: onShiftForAllEnabled(context.env),
        facilityOverviewAccess: prepared.facilityOverviewAccess,
        nonClinical: prepared.nonClinical,
        directorViewEnabled: prepared.directorViewEnabled,
        ...viewedAccountPayload(account.record, targetRecord, prepared),
        defaultDoctorKey: prepared.defaultDoctorKey || "",
        snapshotOwnerType: snapshotOwnerTypeForRecord(targetRecord, prepared.role),
        snapshotOwnerId: normalizeEmail(targetRecord.email),
        issueConfig: prepared.issueConfig,
        identityDiscoveryUnavailable: prepared.identityDiscoveryUnavailable ?? !discoveryEnabled,
      });
    }

    if (action === "adminLoadUser") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const target = await loadAccountMirror(context.env.ROSTER_DB, targetEmail);
      if (!target) return Response.json({ error: "Account not found." }, { status: 404 });
      const discoveryEnabled = identityDiscoveryEnabled(context.env);
      const targetClaims = sanitizeClaims(target.claims);
      // The switcher uses the fast envelope first.  Building the full account
      // response (and a snapshot) here can traverse a large roster twice and
      // exceed a Worker request's CPU budget before the calendar is shown.
      const prepared = responseMode === "fast"
        ? await prepareFastLoginEnvelope(target, { db: context.env.ROSTER_DB, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED==='true', facilityAccessMaterialized: materializedAccessFor(account.record, target) })
        : await prepareAccountResponse(null, target, {
            db: context.env.ROSTER_DB,
            identityDiscoveryEnabled: discoveryEnabled, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === "true",
            r2: context.env.ROSTER_FILES,
            facilityAccessMaterialized: materializedAccessFor(account.record, target),
            includeAvailableDoctors: !targetClaims.length,
          });
      const snapshotPayload = responseMode === "fast" && context.env.BOUNDED_MANUAL_ROSTER_ENABLED === "true"
        ? { snapshot: null, snapshotAvailable: false, snapshotCurrent: false, snapshotStale: false, snapshotSource: "account-switch-deferred" }
        : responseMode === "fast" || !accountSnapshotBuildEnabled(context.env)
        ? await loadFastAccountSnapshotPayload(context, {
            targetRecord: target,
            prepared,
            cachedRevision: body?.cachedRevision || "",
          })
        : await loadAccountSnapshotPayload(context, {
            targetRecord: target,
            prepared,
            cachedRevision: body?.cachedRevision || "",
            allowInlineBuild: accountSnapshotBuildEnabled(context.env) && body?.allowInlineBuild !== false,
            skipRebuild: !accountSnapshotBuildEnabled(context.env),
            reason: "adminLoadUser",
          });
      return Response.json({
        ok: true,
        cloudAvailable: true,
        role: prepared.role,
        realName: prepared.realName,
        state: prepared.state,
        claims: prepared.claims,
        nameMatches: prepared.nameMatches,
        suggestedClaims: prepared.nameMatches,
        availableDoctors: prepared.availableDoctors,
        subscription: prepared.subscription,
        insightsEnabled: prepared.insightsEnabled,
        facilityOverviewEnabled: prepared.facilityOverviewEnabled,
        facilityOverviewMaintenance: facilityOverviewMaintenanceForRecords(context.env, account.record, target),
        facilityOverviewAutomaticLaunchEnabled: facilityOverviewAutomaticLaunchEnabled(context.env),
        onShiftForAllEnabled: onShiftForAllEnabled(context.env),
        facilityOverviewAccess: prepared.facilityOverviewAccess,
        nonClinical: prepared.nonClinical,
        directorViewEnabled: prepared.directorViewEnabled,
        calendarRevision: snapshotPayload.calendarRevision,
        snapshot: snapshotPayload.snapshot,
        snapshotAvailable: snapshotPayload.snapshotAvailable,
        snapshotStale: snapshotPayload.snapshotStale,
        snapshotBuiltAt: snapshotPayload.snapshotBuiltAt,
        snapshotStatus: snapshotPayload.snapshotStatus,
        snapshotSource: snapshotPayload.snapshotSource,
        snapshotRevision: snapshotPayload.snapshotRevision,
        stale: snapshotPayload.stale,
        ...viewedAccountPayload(account.record, target, prepared),
        defaultDoctorKey: prepared.defaultDoctorKey || "",
        snapshotOwnerType: snapshotPayload.snapshot?.ownerType || snapshotOwnerTypeForRecord(target, prepared.role),
        snapshotOwnerId: snapshotPayload.snapshot?.ownerId || normalizeEmail(target.email),
        issueConfig: prepared.issueConfig,
        identityDiscoveryUnavailable: prepared.identityDiscoveryUnavailable ?? !discoveryEnabled,
      });
    }

    if (action === "loadAccountContext") {
      return accountContextResponse(context, account, targetEmail);
    }

    if (action === "claimRosterName") {
      if (!identityDiscoveryEnabled(context.env)) return identityDiscoveryPausedResponse();
      const claimEmail = targetEmail && (account.role === "creator" || account.role === "owner") ? targetEmail : email;
      const targetRecord = claimEmail === email ? account.record : await loadAccountMirror(context.env.ROSTER_DB, claimEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const directory = await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey());
      if (directory.preparing) return Response.json({ unavailable: true, error: "Roster name suggestions are temporarily unavailable. Existing links have been retained." }, { status: 503 });
      const doctorCandidates = directory.doctors;
      const claim = findDoctorClaimCandidate(doctorCandidates, body?.claim);
      if (!claim) {
        return Response.json({ error: "Roster name was not found." }, { status: 400 });
      }
      const claims = mergeClaims(targetRecord.claims, [{ ...claim, matchedAt: new Date().toISOString() }]);
      const updatedAdminIssues = sanitizeClaims(targetRecord.claims).some(existing => sameClaim(existing, claim)) || claimMatchesAccountIdentity(claim, targetRecord.realName || "", targetRecord.email)
        ? targetRecord.adminIssues
        : mergeAdminIssues(targetRecord.adminIssues, [manualRosterClaimIssue(targetRecord, claim)]);
      const updated = await saveBoundedAccountClaims(context.env.ROSTER_DB, targetRecord, claims, { adminIssues: updatedAdminIssues });
      const prepared = await prepareAccountResponse(null, updated, {
        db: context.env.ROSTER_DB, r2: context.env.ROSTER_FILES, identityDiscoveryEnabled: true, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === "true",
        facilityAccessMaterialized: materializedAccessFor(account.record, updated),
      });
      return Response.json({
        ok: true,
        cloudAvailable: true,
        role: prepared.role,
        realName: prepared.realName,
        state: prepared.state,
        claims: prepared.claims,
        nameMatches: prepared.nameMatches,
        suggestedClaims: prepared.nameMatches,
        availableDoctors: prepared.availableDoctors,
        subscription: prepared.subscription,
        insightsEnabled: prepared.insightsEnabled,
        facilityOverviewEnabled: prepared.facilityOverviewEnabled,
        facilityOverviewMaintenance: facilityOverviewMaintenanceForRecords(context.env, account.record, updated),
        facilityOverviewAutomaticLaunchEnabled: facilityOverviewAutomaticLaunchEnabled(context.env),
        onShiftForAllEnabled: onShiftForAllEnabled(context.env),
        facilityOverviewAccess: prepared.facilityOverviewAccess,
        nonClinical: prepared.nonClinical,
        directorViewEnabled: prepared.directorViewEnabled,
        ...viewedAccountPayload(account.record, updated, prepared),
        issueConfig: prepared.issueConfig,
      });
    }

    if (action === "listUsers") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const globalParserExtensions = await loadD1ParserExtensionRules(context.env.ROSTER_DB);
      const page = await listAccountDirectoryPage(context.env.ROSTER_DB, body?.cursor);
      const published = await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey());
      const identityLinks = new Map();
      if (context.env.IDENTITY_REVIEW_ENABLED === 'true' && page.records.length) {
        const emails = page.records.map(record => record.email);
        const result = await context.env.ROSTER_DB.prepare(`SELECT a.email,r.source_type,r.doctor_key,r.display_name
          FROM account_people a JOIN roster_people p ON p.person_id=a.person_id AND p.status='active'
          LEFT JOIN roster_person_aliases r ON r.person_id=a.person_id AND r.review_state='approved'
          WHERE a.email IN (${emails.map(() => '?').join(',')}) ORDER BY a.email,r.source_type,r.doctor_key LIMIT 1601`)
          .bind(...emails).all();
        if ((result.results || []).length > 1600) throw new Error('Account identity directory exceeds the link limit.');
        for (const row of result.results || []) {
          if (!identityLinks.has(row.email)) identityLinks.set(row.email, []);
          if (row.doctor_key) identityLinks.get(row.email).push({ sourceType:row.source_type, key:row.doctor_key, displayName:row.display_name });
        }
      }
      return Response.json({
        ok: true,
        users: await Promise.all(page.records.map(record => userSummaryFromRecord(record.email, record, { globalParserExtensions, publishedDoctors: published.doctors, rosterLinks: identityLinks.get(record.email) }))),
        nextCursor: page.nextCursor,
        ...(!body?.cursor ? { availableDoctors: published.doctors, doctorDirectoryUnavailable: published.preparing, missingSources: published.missingSources } : {}),
        identityDiscoveryUnavailable: !identityDiscoveryEnabled(context.env) || published.preparing,
      });
    }

    if (action === "listUnresolvedShiftCodes") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!hasCalendarDb(context.env)) {
        return Response.json({ ok: true, unavailable: true, unresolvedShiftCodes: [] });
      }
      return Response.json({
        ok: true,
        unresolvedShiftCodes: await listUnresolvedRosterShiftCodes(context.env.ROSTER_DB),
      });
    }

    if (action === "calendarStoreStatus") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!hasCalendarDb(context.env)) {
        return Response.json({ ok: false, unavailable: true, total: 0, populated: 0, remaining: 0 });
      }
      // Missing configuration fails closed before any roster repository read.
      // The legacy status implementation is never a fallback.
      if (!rosterStatusSummaryEnabled(context.env)) {
        return rosterStatusPausedResponse(context.env);
      }
      const status = await calendarStoreStatus(null, context.env.ROSTER_DB, {
        doctorKey: body?.selectedDoctorKey || body?.doctorKey || OWNER_DOCTOR_KEY,
        expectedFileIds: sanitizeRepositoryFileIds(body?.expectedFileIds),
        lightweight: body?.lightweight === true,
        statusRevision: String(body?.statusRevision || ""),
      });
      const response = { ok: true, ...status };
      if (body?.lightweight !== true) {
        response.accounts = await accountMirrorStatus(context.env.ROSTER_DB).catch(() => ({ unavailable: true, profiles: 0, claims: 0, states: 0 }));
      }
      return Response.json(response);
    }

    if (action === "listRosterDoctors") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const published = await loadPublishedRosterDoctors(context.env.ROSTER_FILES, australianDateKey());
      return Response.json({ ok: true, unavailable: published.preparing, availableDoctors: published.doctors, missingSources: published.missingSources });
    }

    if (action === "syncRosterRepository") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!hasCalendarDb(context.env)) {
        return Response.json({ ok: false, unavailable: true });
      }
      if (!advancedRosterMaintenanceEnabled(context.env)) return rosterWritePausedResponse("Advanced roster repair is not enabled.");
      try {
        const syncResult = await syncRosterRepositoryToKeepFileIds(
          context,
          sanitizeRepositoryFileIds(body?.keepFileIds),
          {
            reason: "syncRosterRepository",
            doctorKey: body?.selectedDoctorKey || body?.doctorKey || OWNER_DOCTOR_KEY,
          },
        );
        return Response.json({ ok: true, ...syncResult });
      } catch (error) {
        return Response.json({ error: error?.message || "Could not sync roster repository." }, { status: 503 });
      }
    }

    if (action === "refreshManualRosterBudget" || action === "refreshManualRosterViews") {
      if (account.role !== "creator" && account.role !== "owner") return Response.json({ error: "Creator access is required." }, { status: 403 });
      if (context.env.BOUNDED_MANUAL_ROSTER_ENABLED !== "true") return rosterWritePausedResponse();
      if (action === "refreshManualRosterBudget") return refreshAccountMaintenanceBudget(context);
      const sources = { mmc: "monash-adults", mch: "monash-paeds", ddh: "dandenong-findmyshift", vhh: "vhh-active-medical-roster" };
      if (!sources[body.sourceType]) return Response.json({ error: "A supported site is required." }, { status: 400 });
      return processFacilityRefresh({ ...context, request: new Request(context.request.url, { method: "POST", headers: { "Content-Type": "application/json", Authorization: `Bearer ${context.env.ROSTER_AUTOMATION_TOKEN}` }, body: JSON.stringify({ sourceId: sources[body.sourceType] }) }) });
    }

    if (action === "removeRosterImports") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!hasCalendarDb(context.env)) {
        return Response.json({ ok: false, unavailable: true });
      }
      if (context.env.BOUNDED_MANUAL_ROSTER_ENABLED === "true") {
        try { return Response.json(await deactivateManualRosterFiles(context, body.removedImportIds)); }
        catch (error) { return Response.json({ error: error.message }, { status: 409 }); }
      }
      if (rosterWritesExplicitlyPaused(context.env)) return rosterWritePausedResponse();
      const removedIds = sanitizeRepositoryFileIds(body?.removedImportIds);
      if (!removedIds.length) {
        return Response.json({ error: "Roster file ids are required." }, { status: 400 });
      }
      try {
        const db = context.env.ROSTER_DB;
        const activeFiles = await queryRosterFiles(db, { includeInactive: true }).catch(() => []);
        const rawFiles = await queryRawRosterFiles(db).catch(() => []);
        const allIds = [...new Set([
          ...activeFiles.map((file) => file.id),
          ...rawFiles.map((file) => file.id),
        ].filter(Boolean))];
        const removedSet = new Set(removedIds);
        const keepFileIds = allIds.filter((id) => !removedSet.has(id));
        const syncResult = await syncRosterRepositoryToKeepFileIds(context, keepFileIds, {
          reason: "removeRosterImports",
          doctorKey: body?.selectedDoctorKey || body?.doctorKey || OWNER_DOCTOR_KEY,
        });
        return Response.json({
          ok: true,
          removedImportIds: syncResult.removedFileIds,
          ...syncResult,
        });
      } catch (error) {
        return Response.json({ error: error?.message || "Could not remove roster files." }, { status: 503 });
      }
    }

    if (action === "appendConsoleMessage") {
      if (!hasCalendarDb(context.env)) return Response.json({ ok: false, unavailable: true });
      await appendConsoleMessage(context.env.ROSTER_DB, {
        actorEmail: email,
        message: body?.message,
        isError: body?.isError === true,
      });
      return Response.json({ ok: true });
    }

    if (action === "consoleMessages") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!hasCalendarDb(context.env)) return Response.json({ ok: false, unavailable: true, messages: [] });
      return Response.json({ ok: true, messages: await listConsoleMessages(context.env.ROSTER_DB, 50) });
    }

    if (action === "saveDerivedCalendarFile") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required to import roster files." }, { status: 403 });
      }
      if (!hasCalendarDb(context.env)) {
        return Response.json({ ok: false, unavailable: true });
      }
      if (context.env.BOUNDED_MANUAL_ROSTER_ENABLED === "true") {
        try { return Response.json(await handleManualRosterImport(context, body, email)); }
        catch (error) { return Response.json({ error: error.message, resumable: true }, { status: 422 }); }
      }
      if (rosterWritesExplicitlyPaused(context.env)) return rosterWritePausedResponse();
      const savePhase = String(body?.phase || "complete").toLowerCase();
      const derivedPayloadIssue = validateDerivedCalendarPayload(body?.doctors, body?.eventsByDoctor, { phase: savePhase, issuesByDoctor: body?.issuesByDoctor });
      if (derivedPayloadIssue) {
        return Response.json({ error: derivedPayloadIssue }, { status: 422 });
      }
      const selectedDoctorKey = normalizeRosterName(body?.selectedDoctorKey || body?.doctorKey || OWNER_DOCTOR_KEY);
      const filePayload = {
        ...(body?.file || {}),
        uploadedBy: email,
        uploadedAt: new Date().toISOString(),
      };
      const saveJob = {
        file: filePayload,
        doctors: body?.doctors || [],
        eventsByDoctor: body?.eventsByDoctor || {},
        issuesByDoctor: body?.issuesByDoctor || {},
        email,
        reason: "saveDerivedCalendarFile",
        phase: savePhase,
        indexedEventCount: Number(body?.indexedEventCount || 0),
        expectedEventCount: Number(body?.eventCount || 0),
      };
      try {
        const saveResult = await runCoreDerivedRosterSave(context, saveJob);
        const persistedEvents = Number(saveResult?.result?.events || 0);
        const persistedDoctors = Number(saveResult?.result?.doctors || 0);
        const fileStatus = {
          id: String(filePayload.id || ""),
          name: String(filePayload.name || "roster.xlsx"),
          sourceType: String(filePayload.sourceType || "").toLowerCase(),
          indexedDoctors: persistedDoctors,
          eventCount: persistedEvents,
          status: savePhase === "start" || savePhase === "events"
            ? "indexing"
            : (persistedEvents > 0 ? "populated" : "missing"),
        };
        if (body?.skipStatus === true) {
          return Response.json({
            ok: true,
            phase: savePhase,
            indexing: savePhase === "complete" || savePhase === "finish" ? "complete" : "in-progress",
            result: saveResult?.result || null,
            supersession: saveResult?.supersession || null,
            fileStatus,
          });
        }
        const status = await calendarStoreStatus(null, context.env.ROSTER_DB, {
          doctorKey: selectedDoctorKey,
          expectedFileIds: sanitizeRepositoryFileIds(body?.expectedFileIds),
        });
        return Response.json({
          ok: true,
          phase: savePhase,
          indexing: savePhase === "complete" || savePhase === "finish" ? "complete" : "in-progress",
          result: saveResult?.result || null,
          supersession: saveResult?.supersession || null,
          ...status,
          fileStatus,
        });
      } catch (error) {
        return Response.json({
          error: error?.message || "Could not save roster file to D1.",
          phase: savePhase,
          fileId: String(filePayload.id || ""),
        }, { status: 503 });
      }
    }

    if (action === "uploadRawRosterFile") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required to retain roster files." }, { status: 403 });
      }
      if (!hasCalendarDb(context.env)) return Response.json({ ok: false, unavailable: true });
      if (rosterWritesExplicitlyPaused(context.env) && context.env.BOUNDED_MANUAL_ROSTER_ENABLED !== "true") return rosterWritePausedResponse();
      const file = body?.file || {};
      const dataUrl = String(body?.dataUrl || "");
      if (!file?.id || !dataUrl) return Response.json({ error: "Roster source file is required." }, { status: 400 });
      if (context.env.BOUNDED_MANUAL_ROSTER_ENABLED === "true") {
        if (!/^manual:[a-f0-9-]{36}$/.test(file.id) || dataUrl.length > 20 * 1024 * 1024 || !context.env.ROSTER_FILES?.put) return Response.json({ error: "A bounded source file and object storage are required." }, { status: 422 });
        const existingSource = await context.env.ROSTER_DB.prepare("SELECT active FROM roster_files WHERE id=?").bind(file.id).first();
        if (existingSource?.active) return Response.json({ error: "Create a new import to replace an active source file." }, { status: 409 });
        if (!await reserveRosterMaintenanceBudget(context.env.ROSTER_DB, 64, 256)) return Response.json({ error: "Roster maintenance is deferred; existing calendars remain available." }, { status: 503 });
      }
      const objectKey = rawRosterObjectKey(file.id);
      if (context.env.ROSTER_FILES?.put) {
        await context.env.ROSTER_FILES.put(objectKey, dataUrlToBytes(dataUrl), {
          httpMetadata: { contentType: String(body?.type || file.type || "application/octet-stream") },
        });
      }
      await upsertRawRosterFile(context.env.ROSTER_DB, file, {
        objectKey: context.env.ROSTER_FILES?.put ? objectKey : "",
        dataUrl: context.env.ROSTER_FILES?.put ? "" : dataUrl,
        type: body?.type || file.type,
        uploadedAt: new Date().toISOString(),
      });
      return Response.json({ ok: true, objectKey, retainedIn: context.env.ROSTER_FILES?.put ? "r2" : "d1" });
    }

    if (action === "fetchRawRosterFile") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const fileId = String(body?.fileId || "").trim();
      if (!fileId) return Response.json({ error: "Roster file is required." }, { status: 400 });
      const raw = await readRetainedRawRosterFile(context.env, fileId);
      if (!raw?.dataUrl) return Response.json({ error: "Retained roster source was not found." }, { status: 404 });
      return Response.json({ ok: true, fileId, type: raw.type, dataUrl: raw.dataUrl });
    }

    if (action === "resetDerivedCalendarFile") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!hasCalendarDb(context.env)) {
        return Response.json({ ok: false, unavailable: true });
      }
      if (!advancedRosterMaintenanceEnabled(context.env)) return rosterWritePausedResponse("Advanced roster repair is not enabled.");
      const fileId = String(body?.fileId || "").trim();
      if (!fileId) {
        return Response.json({ error: "Roster file is required." }, { status: 400 });
      }
      try {
        const sourceTypes = await querySourceTypesForFileIds(context.env.ROSTER_DB, [fileId]).catch(() => []);
        await deleteDerivedRosterFile(context.env.ROSTER_DB, fileId);
        await deleteRetainedRosterSource(context.env.ROSTER_DB, context.env.ROSTER_FILES, fileId);
        await refreshCanonicalDoctors(context.env.ROSTER_DB);
        scheduleSnapshotWarmupForSourceTypes(context, sourceTypes, { reason: "resetDerivedCalendarFile" });
        scheduleFacilityDayRepublish(context, sourceTypes);
      } catch (error) {
        return Response.json({ error: error?.message || "Could not reset roster file." }, { status: 503 });
      }
      const status = await calendarStoreStatus(null, context.env.ROSTER_DB, { doctorKey: OWNER_DOCTOR_KEY });
      return Response.json({ ok: true, reset: fileId, ...status });
    }

    if (action === "replaceActiveRosterFiles") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!advancedRosterMaintenanceEnabled(context.env)) return rosterWritePausedResponse("Advanced roster repair is not enabled.");
      if (String(body?.confirmation || "") !== "REBUILD") {
        return Response.json({ error: "Advanced rebuild confirmation is required." }, { status: 400 });
      }
      const pendingAutomationRuns = (await listRosterSyncRuns(context.env.ROSTER_DB, { limit: 100 }))
        .filter((run) => ["queued", "processing"].includes(run.status));
      if (pendingAutomationRuns.length) {
        return Response.json({ error: "Wait for queued roster updates to finish before rebuilding." }, { status: 409 });
      }
      const keepFileIds = sanitizeRepositoryFileIds(body?.keepFileIds);
      if (!keepFileIds.length) {
        return Response.json({ error: "Rebuild requires at least one retained roster file." }, { status: 400 });
      }
      try {
        const syncResult = await syncRosterRepositoryToKeepFileIds(context, keepFileIds, {
          reason: "replaceActiveRosterFiles",
          doctorKey: body?.selectedDoctorKey || body?.doctorKey || OWNER_DOCTOR_KEY,
          lightweight: false,
        });
        return Response.json({ ok: true, ...syncResult });
      } catch (error) {
        return Response.json({ error: error?.message || "Could not remove roster files." }, { status: 503 });
      }
    }

    if (action === "updateAccount") {
      const saveEmail = targetEmail && (account.role === "creator" || account.role === "owner") ? targetEmail : email;
      const targetRecord = saveEmail === email ? account.record : await loadAccountMirror(context.env.ROSTER_DB, saveEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const nextRealName = String(body?.realName ?? targetRecord.realName ?? "").trim();
      const nextPassword = String(body?.newPassword || "");
      if(nextPassword&&accountSessionsEnabled(context.env))return Response.json({error:"Change your password through the secure account password action.",code:"auth-password-route"},{status:409});
      const passwordRecord = nextPassword ? await hashPassword(nextPassword) : {};
      const updated = {
        ...targetRecord,
        email: saveEmail,
        realName: nextRealName,
        ...passwordRecord,
        updatedAt: new Date().toISOString(),
      };
      const profileChanged = nextRealName !== String(targetRecord.realName || "") || Boolean(nextPassword);
      if (profileChanged) await upsertAccountMirror(context.env.ROSTER_DB, updated, {
        syncClaims: false,
        syncIdentity: false,
        syncState: false,
        syncLocations: false,
        syncSubscription: false,
      });
      const prepared = await prepareAccountResponse(null, updated, {
        db: context.env.ROSTER_DB, r2: context.env.ROSTER_FILES,
        identityDiscoveryEnabled: identityDiscoveryEnabled(context.env), identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === "true",
        facilityAccessMaterialized: materializedAccessFor(account.record, updated),
        includeAvailableDoctors: !sanitizeClaims(updated.claims).length,
      });
      return Response.json({
        ok: true,
        realName: prepared.realName,
        claims: prepared.claims,
        nameMatches: prepared.nameMatches,
        suggestedClaims: prepared.nameMatches,
        user: await userSummaryFromRecord(saveEmail, { ...updated, claims: prepared.claims }, { db: context.env.ROSTER_DB, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === 'true', publishedDoctors: (await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey())).doctors }),
      });
    }

    if (action === "setAccountRosterClaims") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!targetEmail) {
        return Response.json({ error: "Target account is required." }, { status: 400 });
      }
      if (!identityDiscoveryEnabled(context.env)) return identityDiscoveryPausedResponse();
      const targetRecord = await loadAccountMirror(context.env.ROSTER_DB, targetEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      if (!Array.isArray(body?.claims) || body.claims.length > MAX_ACCOUNT_CLAIMS) {
        return Response.json({ error: "Link at most 16 roster names per account." }, { status: 400 });
      }
      const directory = await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey());
      // Existing historical links may be retained even when their term is no longer visible.
      const candidates = [...directory.doctors, ...sanitizeClaims(targetRecord.claims)];
      const requested = body.claims.map(claim => findDoctorClaimCandidate(candidates, claim));
      if (requested.some(claim => !claim)) return Response.json({ error: "A requested roster name is not available. Reload the directory." }, { status: 400 });
      const updated = await saveBoundedAccountClaims(context.env.ROSTER_DB, targetRecord,
        requested.map(claim => ({ ...claim, matchedAt: new Date().toISOString() })));
      const claims = updated.claims;
      return Response.json({
        ok: true,
        user: await userSummaryFromRecord(targetEmail, updated, { db: context.env.ROSTER_DB, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === 'true', publishedDoctors: (await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey())).doctors }),
        claims,
      });
    }

    if (action === "removeRosterClaim") {
      const claimEmail = targetEmail && (account.role === "creator" || account.role === "owner") ? targetEmail : email;
      const targetRecord = claimEmail === email ? account.record : await loadAccountMirror(context.env.ROSTER_DB, claimEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const rawClaim = {
        sourceType: String(body?.claim?.sourceType || "").toLowerCase(),
        key: normalizeRosterName(body?.claim?.key || ""),
      };
      const claims = sanitizeClaims(targetRecord.claims).filter((claim) => !(claim.sourceType === rawClaim.sourceType && claim.key === rawClaim.key));
      const updated = await saveBoundedAccountClaims(context.env.ROSTER_DB, targetRecord, claims);
      return Response.json({ ok: true, claims, user: await userSummaryFromRecord(claimEmail, updated, { db: context.env.ROSTER_DB, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === 'true', publishedDoctors: (await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey())).doctors }) });
    }

    if (action === "reportRosterIdentityIssue") {
      const reportEmail = targetEmail && (account.role === "creator" || account.role === "owner") ? targetEmail : email;
      const targetRecord = reportEmail === email ? account.record : await loadAccountMirror(context.env.ROSTER_DB, reportEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const issue = sanitizeAdminIssues([{
        id: `identity:${Date.now()}`,
        message: String(body?.message || "Roster name match needs review.").trim(),
        source: "MMC",
        seniority: "Unknown",
        rawValue: String(body?.rawValue || `Identity review: ${targetRecord.realName || reportEmail}`),
        fingerprint: `MMC::Unknown::Identity review: ${reportEmail}::${Date.now()}`,
        firstSeenAt: new Date().toISOString(),
        lastSeenAt: new Date().toISOString(),
        count: 1,
      }])[0];
      const updated = {
        ...targetRecord,
        adminIssues: mergeAdminIssues(targetRecord.adminIssues, [issue]),
        updatedAt: new Date().toISOString(),
      };
      await upsertAccountMirror(context.env.ROSTER_DB, updated);
      return Response.json({ ok: true, user: await userSummaryFromRecord(reportEmail, updated, { db: context.env.ROSTER_DB, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === 'true', publishedDoctors: (await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey())).doctors }) });
    }

    if (action === "resolveDoctorAccount") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const resolution = await resolveDoctorAccount(null, body?.doctor, context.env.ROSTER_DB);
      return Response.json({
        ok: true,
        ...resolution,
      });
    }

    if (action === "setUserInsightsEnabled") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!targetEmail) {
        return Response.json({ error: "Target account is required." }, { status: 400 });
      }
      const targetRecord = await loadAccountMirror(context.env.ROSTER_DB, targetEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const targetRole = targetRecord.role || roleForEmail(targetEmail);
      if (targetRole === "creator" || targetRole === "owner") {
        return Response.json({ error: "Creator insights cannot be disabled." }, { status: 400 });
      }
      const updated = {
        ...targetRecord,
        insightsEnabled: body?.insightsEnabled === true,
        updatedAt: new Date().toISOString(),
      };
      await context.env.ROSTER_DB.prepare("UPDATE account_profiles SET insights_enabled = ?, updated_at = ? WHERE email = ?").bind(updated.insightsEnabled ? 1 : 0, updated.updatedAt, targetEmail).run();
      return Response.json({
        ok: true,
        user: await userSummaryFromRecord(targetEmail, updated, { db: context.env.ROSTER_DB, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === 'true', publishedDoctors: (await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey())).doctors }),
      });
    }

    if (action === "setUserFacilityOverviewEnabled") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!targetEmail) {
        return Response.json({ error: "Target account is required." }, { status: 400 });
      }
      const targetRecord = await loadAccountMirror(context.env.ROSTER_DB, targetEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const targetRole = targetRecord.role || roleForEmail(targetEmail);
      if (targetRole === "creator" || targetRole === "owner") {
        return Response.json({ error: "Creator overview access cannot be disabled." }, { status: 400 });
      }
      const updated = {
        ...targetRecord,
        facilityOverviewEnabled: body?.facilityOverviewEnabled === true,
        updatedAt: new Date().toISOString(),
      };
      await context.env.ROSTER_DB.prepare("UPDATE account_profiles SET facility_overview_enabled = ?, updated_at = ? WHERE email = ?").bind(updated.facilityOverviewEnabled ? 1 : 0, updated.updatedAt, targetEmail).run();
      return Response.json({
        ok: true,
        user: await userSummaryFromRecord(targetEmail, updated, { db: context.env.ROSTER_DB, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === 'true', publishedDoctors: (await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey())).doctors }),
      });
    }

    if (action === "setUserDirectorViewEnabled") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!targetEmail) {
        return Response.json({ error: "Target account is required." }, { status: 400 });
      }
      const targetRecord = await loadAccountMirror(context.env.ROSTER_DB, targetEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const targetRole = targetRecord.role || roleForEmail(targetEmail);
      if (targetRole === "creator" || targetRole === "owner") {
        return Response.json({ error: "Creator Director access is always enabled." }, { status: 400 });
      }
      const updated = {
        ...targetRecord,
        directorViewEnabled: body?.directorViewEnabled === true,
        facilityOverviewEnabled: body?.directorViewEnabled === true ? true : targetRecord.facilityOverviewEnabled === true,
        updatedAt: new Date().toISOString(),
      };
      await context.env.ROSTER_DB.prepare("UPDATE account_profiles SET director_view_enabled = ?, facility_overview_enabled = CASE WHEN ? = 1 THEN 1 ELSE facility_overview_enabled END, updated_at = ? WHERE email = ?").bind(updated.directorViewEnabled ? 1 : 0, updated.directorViewEnabled ? 1 : 0, updated.updatedAt, targetEmail).run();
      return Response.json({
        ok: true,
        user: await userSummaryFromRecord(targetEmail, updated, { db: context.env.ROSTER_DB, identityReviewEnabled: context.env.IDENTITY_REVIEW_ENABLED === 'true', publishedDoctors: (await publishedIdentityDirectory(context.env.ROSTER_FILES, australianDateKey())).doctors }),
      });
    }

    if (action === "reportUserError") {
      const reportEmail = targetEmail && (account.role === "creator" || account.role === "owner") ? targetEmail : email;
      const targetRecord = reportEmail === email ? account.record : await loadAccountMirror(context.env.ROSTER_DB, reportEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const issue = sanitizeAdminIssues([{
        id: String(body?.errorId || "").trim(),
        message: body?.message,
        source: body?.issue?.source,
        seniority: body?.issue?.seniority,
        date: body?.issue?.date || body?.issue?.startDay,
        rawValue: body?.issue?.rawValue,
        code: body?.issue?.code,
        timeLabel: body?.issue?.timeLabel,
        suggestedTitle: body?.issue?.suggestedTitle,
        fingerprint: body?.issue?.fingerprint,
        firstSeenAt: new Date().toISOString(),
        lastSeenAt: new Date().toISOString(),
        count: 1,
      }])[0];
      if (!issue) {
        return Response.json({ error: "Structured issue details are required." }, { status: 400 });
      }
      const dismissed = new Set();
      const ignored = new Set();
      if (dismissed.has(issue.fingerprint) || ignored.has(issue.fingerprint) || await isIssueResolvedByParserRules(null, reportEmail, issue, context.env.ROSTER_DB)) {
        return Response.json({ ok: true, ignored: true });
      }
      const nextIssues = mergeAdminIssues(targetRecord.adminIssues, [{
        ...issue,
      }]);
      const updated = {
        ...targetRecord,
        adminIssues: nextIssues,
        updatedAt: new Date().toISOString(),
      };
      await upsertAccountMirror(context.env.ROSTER_DB, updated);
      return Response.json({ ok: true, issuesCount: nextIssues.length });
    }

    if (action === "clearUserError") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const clearEmail = normalizeEmail(targetEmail);
      if (!clearEmail) {
        return Response.json({ error: "Target account is required." }, { status: 400 });
      }
      const targetRecord = await loadAccountMirror(context.env.ROSTER_DB, clearEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const errorId = String(body?.errorId || "").trim();
      const existingIssues = sanitizeAdminIssues(targetRecord.adminIssues);
      const fingerprintsToDismiss = errorId
        ? existingIssues.filter((issue) => issue.id === errorId || issue.fingerprint === errorId).map((issue) => issue.fingerprint)
        : existingIssues.map((issue) => issue.fingerprint);
      const nextIssues = errorId
        ? existingIssues.filter((issue) => issue.id !== errorId && issue.fingerprint !== errorId)
        : [];
      await upsertAccountMirror(context.env.ROSTER_DB, {
        ...targetRecord,
        adminIssues: nextIssues,
        updatedAt: new Date().toISOString(),
      });
      return Response.json({ ok: true });
    }

    if (action === "ignoreUserErrorForever") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const ignoreFingerprint = sanitizeIssueFingerprint(body?.fingerprint || issueFingerprint(body?.source, body?.rawValue));
      if (!ignoreFingerprint) {
        return Response.json({ error: "Issue fingerprint is required." }, { status: 400 });
      }
      await clearIssueFromAllUsers(context.env.ROSTER_DB, ignoreFingerprint);
      return Response.json({ ok: true, fingerprint: ignoreFingerprint });
    }

    if (action === "saveParserExtensionRule") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const rules = (Array.isArray(body?.rules) ? body.rules : [body?.rule])
        .map((item) => sanitizeParserExtensionRule(item))
        .filter(Boolean);
      if (!rules.length) {
        return Response.json({ error: "A valid shift-code rule is required." }, { status: 400 });
      }
      const rule = rules[0];
      const previousCode = String(body?.previousCode || "").trim().toUpperCase();
      const previousSeniority = sanitizeRuleSeniority(body?.previousSeniority || rule.seniority);
      let parserExtensions = await loadD1ParserExtensionRules(context.env.ROSTER_DB);
      const replacementTargets = Array.isArray(body?.replacementTargets)
        ? body.replacementTargets.map((item) => sanitizeParserRuleRemoval(item)).filter(Boolean)
        : [];
      const nextKeys = new Set(rules.map((item) => `${item.source}|${item.seniority}|${item.code}`));
      for (const target of replacementTargets) {
        if (nextKeys.has(`${target.source}|${target.seniority}|${target.code}`)) continue;
        parserExtensions = removeParserExtensionRuleByKey(parserExtensions, target);
        await deleteD1ParserExtensionRule(context.env.ROSTER_DB, target);
      }
      if (!replacementTargets.length && previousCode && (previousCode !== rule.code || previousSeniority !== rule.seniority)) {
        parserExtensions = removeParserExtensionRuleByKey(parserExtensions, {
          source: rule.source,
          seniority: previousSeniority,
          code: previousCode,
        });
        await deleteD1ParserExtensionRule(context.env.ROSTER_DB, {
          source: rule.source,
          seniority: previousSeniority,
          code: previousCode,
        });
      }
      for (const item of rules) {
        parserExtensions = upsertParserExtensionRule(parserExtensions, item);
        await saveD1ParserExtensionRule(context.env.ROSTER_DB, item);
        await clearIssuesResolvedByParserRule(context.env.ROSTER_DB, item);
      }
      const reparse = await queueActiveParserRuleReparse(context.env, rules.map((item) => item.source));
      return Response.json({ ok: true, parserExtensions, reparse });
    }

    if (action === "deleteParserExtensionRule") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const target = sanitizeParserRuleRemoval(body?.rule || body);
      if (!target) {
        return Response.json({ error: "A valid shift-code rule is required." }, { status: 400 });
      }
      const parserExtensions = removeParserExtensionRuleByKey(await loadD1ParserExtensionRules(context.env.ROSTER_DB), target);
      await deleteD1ParserExtensionRule(context.env.ROSTER_DB, target);
      const reparse = await queueActiveParserRuleReparse(context.env, [target.source]);
      return Response.json({ ok: true, parserExtensions, reparse });
    }

    if (action === "saveLocalParserExtensionRule") {
      const saveEmail = targetEmail && (account.role === "creator" || account.role === "owner") ? targetEmail : email;
      const targetRecord = saveEmail === email ? account.record : await loadAccountMirror(context.env.ROSTER_DB, saveEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const rule = sanitizeParserExtensionRule(body?.rule);
      if (!rule) {
        return Response.json({ error: "A valid shift-code rule is required." }, { status: 400 });
      }
      const localParserExtensions = upsertParserExtensionRule(targetRecord.localParserExtensions, rule);
      const suggestion = sanitizeParserRuleSuggestion({
        email: saveEmail,
        realName: targetRecord.realName || "",
        fingerprint: body?.fingerprint || issueFingerprint(rule.source, rule.code, rule.seniority),
        rawValue: body?.rawValue || rule.code,
        rule,
        status: "pending",
        createdAt: new Date().toISOString(),
        updatedAt: new Date().toISOString(),
      });
      await upsertAccountMirror(context.env.ROSTER_DB, {
        ...targetRecord,
        localParserExtensions,
        updatedAt: new Date().toISOString(),
      });
      await clearIssuesResolvedByParserRuleForUser(context.env.ROSTER_DB, saveEmail, rule);
      if (suggestion && rule.ignore !== true) {
        const suggestions = await loadParserRuleSuggestions(null, context.env.ROSTER_DB);
        await saveParserRuleSuggestions(null, upsertParserRuleSuggestion(suggestions, suggestion), context.env.ROSTER_DB);
      }
      return Response.json({
        ok: true,
        issueConfig: await buildIssueConfig(null, saveEmail, context.env.ROSTER_DB),
      });
    }

    if (action === "decideParserRuleSuggestion") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const suggestionId = String(body?.suggestionId || "").trim();
      const decision = String(body?.decision || "").trim();
      if (!["approveGlobal", "approveUser", "reject"].includes(decision)) {
        return Response.json({ error: "Unsupported suggestion decision." }, { status: 400 });
      }
      const suggestions = await loadParserRuleSuggestions(null, context.env.ROSTER_DB);
      const suggestion = suggestions.find((item) => item.id === suggestionId);
      if (!suggestion) return Response.json({ error: "Suggestion not found." }, { status: 404 });
      const rule = sanitizeParserExtensionRule(body?.rule || suggestion.rule);
      if (!rule) return Response.json({ error: "A valid shift-code rule is required." }, { status: 400 });
      if (decision === "approveGlobal") {
        await saveD1ParserExtensionRule(context.env.ROSTER_DB, rule);
        await clearIssuesResolvedByParserRule(context.env.ROSTER_DB, rule);
      } else if (decision === "approveUser") {
        const target = await loadAccountMirror(context.env.ROSTER_DB, suggestion.email);
        if (target) {
          await upsertAccountMirror(context.env.ROSTER_DB, {
            ...target,
            localParserExtensions: upsertParserExtensionRule(target.localParserExtensions, rule),
            updatedAt: new Date().toISOString(),
          });
          await clearIssuesResolvedByParserRuleForUser(context.env.ROSTER_DB, suggestion.email, rule);
        }
      }
      await saveParserRuleSuggestions(null, suggestions.filter((item) => item.id !== suggestionId), context.env.ROSTER_DB);
      return Response.json({
        ok: true,
        parserExtensions: await loadD1ParserExtensionRules(context.env.ROSTER_DB),
        suggestions: await loadParserRuleSuggestions(null, context.env.ROSTER_DB),
      });
    }

    if (action === "deleteAccount") {
      const deleteEmail = targetEmail && (account.role === "creator" || account.role === "owner") ? targetEmail : email;
      if (deleteEmail === CREATOR_EMAIL) {
        return Response.json({ error: "The creator account cannot be deleted." }, { status: 400 });
      }
      if (deleteEmail !== email && account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const record = await loadAccountMirror(context.env.ROSTER_DB, deleteEmail).catch(() => null);
      if(accountSessionsEnabled(context.env))await deleteAccountMirror(context.env.ROSTER_DB, deleteEmail);
      else await deleteAccountMirror(context.env.ROSTER_DB, deleteEmail).catch(() => null);
      const authenticationCleanup=accountSessionsEnabled(context.env)?await finishAccountAuthenticationDeletion(context.env,deleteEmail):{pending:false};
      await deleteSnapshotRegistryEntriesForOwner(context.env.ROSTER_DB, "user-account", deleteEmail).catch(() => null);
      await deleteCachedSnapshotsForOwner(context.env.ROSTER_CACHE, "user-account", deleteEmail).catch(() => null);
      await deleteSnapshotRegistryEntriesForOwner(context.env.ROSTER_DB, "claimed-account", deleteEmail).catch(() => null);
      await deleteCachedSnapshotsForOwner(context.env.ROSTER_CACHE, "claimed-account", deleteEmail).catch(() => null);
      await clearDeletedAccountClaimMetadata(context.env.ROSTER_DB, deleteEmail, record);
      return Response.json({ ok: true, deletedEmail: deleteEmail, authenticationCleanupPending: authenticationCleanup.pending });
    }

    if (action === "saveSessionSettings") {
      if (context.env.SESSION_SETTINGS_SAVE_ENABLED !== "true") return Response.json({ error: "Settings saving is temporarily unavailable." }, { status: 503 });
      const saveEmail = targetEmail && (account.role === "creator" || account.role === "owner") ? targetEmail : email;
      if (targetEmail && targetEmail !== email && account.role !== "creator" && account.role !== "owner") return Response.json({ error: "Creator access is required." }, { status: 403 });
      let profile = null;
      if (body?.profile) {
        if (account.role !== "creator" && account.role !== "owner") return Response.json({ error: "Creator access is required." }, { status: 403 });
        profile = sanitizeDoctorProfile({ profileId: body.profile.id, doctorKey: body.profile.doctorKey, displayName: body.profile.displayName, sourceTypes: body.profile.sourceTypes, state: { session: {} } });
        if (!profile?.profileId || !profile.doctorKey || !profile.sourceTypes.length) return Response.json({ error: "A doctor profile is required." }, { status: 400 });
      } else if (saveEmail !== email && !await loadAccountMirror(context.env.ROSTER_DB, saveEmail)) return Response.json({ error: "Account not found." }, { status: 404 });
      try {
        return Response.json(await saveSessionSettings(context.env.ROSTER_DB, { email: saveEmail, profile, changes: body.changes, sanitizeCustomEvents: sanitizeSnapshotCustomEvents }));
      } catch (error) {
        return Response.json({ error: error.message, conflict: error.code === "SESSION_SETTINGS_CONFLICT" }, { status: error.code === "SESSION_SETTINGS_CONFLICT" ? 409 : 422 });
      }
    }

    if (action === "save") {
      const saveEmail = targetEmail && (account.role === "creator" || account.role === "owner") ? targetEmail : email;
      const targetRecord = saveEmail === email ? account.record : await loadAccountMirror(context.env.ROSTER_DB, saveEmail);
      if (!targetRecord) return Response.json({ error: "Account not found." }, { status: 404 });
      const targetRole = targetRecord.role || roleForEmail(saveEmail);
      const state = sanitizeState(body?.state);
      if (!null && state.imports.some((item) => item?.dataUrl)) {
        return Response.json({ error: "Raw roster file storage is not configured. Upload persistence requires object storage." }, { status: 503 });
      }
      state.imports = state.imports.map(repositoryImportRef);
      const claims = sanitizeClaims(targetRecord.claims);
      const removedImportIds = sanitizeRepositoryFileIds(body?.removedImportIds);
      if (removedImportIds.length && rosterWritesExplicitlyPaused(context.env)) return rosterWritePausedResponse();
      let removedRosterSourceTypes = [];
      const repositoryAlreadySynced = body?.repositorySynced === true;
      if ((targetRole === "creator" || targetRole === "owner") && saveEmail === email && removedImportIds.length && !repositoryAlreadySynced) {
        const removedIds = [...new Set(removedImportIds)];
        try {
          const activeFiles = await queryRosterFiles(context.env.ROSTER_DB, { includeInactive: true }).catch(() => []);
          const rawFiles = await queryRawRosterFiles(context.env.ROSTER_DB).catch(() => []);
          const allIds = [...new Set([
            ...activeFiles.map((file) => file.id),
            ...rawFiles.map((file) => file.id),
          ].filter(Boolean))];
          const removedSet = new Set(removedIds);
          const keepFileIds = allIds.filter((id) => !removedSet.has(id));
          const syncResult = await syncRosterRepositoryToKeepFileIds(context, keepFileIds, {
            reason: "save-removeImports",
            doctorKey: OWNER_DOCTOR_KEY,
          });
          removedRosterSourceTypes = syncResult.sourceTypes || [];
        } catch (error) {
          return Response.json({ error: error?.message || "Could not remove roster files." }, { status: 503 });
        }
        state.imports = state.imports.filter((item) => {
          const repoId = item.repoId || item.repositoryId || item.id;
          return !removedIds.includes(repoId);
        });
      }
      const nextCustomEvents = sanitizeSnapshotCustomEvents(state.session?.customEvents, saveEmail);
      const existingCustomEvents = await queryAccountCustomEvents(context.env.ROSTER_DB, saveEmail).catch(() => []);
      if (stableJsonStringify(nextCustomEvents) !== stableJsonStringify(sanitizeSnapshotCustomEvents(existingCustomEvents, saveEmail))) {
        await replaceAccountCustomEvents(context.env.ROSTER_DB, saveEmail, nextCustomEvents);
      }
      const durableState = {
        ...state,
        session: stripRelationalCustomEventsFromSession(state.session),
      };
      const updatedRecord = {
        ...targetRecord,
        email: saveEmail,
        role: targetRole,
        realName: targetRecord.realName || "",
        claims,
        state: durableState,
        updatedAt: new Date().toISOString(),
      };
      const existingSession = stripRelationalCustomEventsFromSession(sanitizeState(targetRecord.state).session);
      if (stableJsonStringify(existingSession) !== stableJsonStringify(durableState.session)) {
        await upsertAccountMirror(context.env.ROSTER_DB, updatedRecord, {
          syncProfile: false,
          syncClaims: false,
          syncIdentity: false,
          syncState: true,
          syncLocations: true,
        });
      }
      // Keep the client's existing revision. Computing a whole-account
      // revision on every UI-state save is unrelated to the mutation and can
      // touch several shared tables.
      const calendarRevision = "";
      if (removedImportIds.length) {
        scheduleSnapshotWarmupForSourceTypes(context, removedRosterSourceTypes, { reason: "save-removeImports" });
      }
      return Response.json({ ok: true, role: targetRole, claims, calendarRevision });
    }

    if (action === "loadDoctorProfile") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const profileId = String(body?.profileId || "").trim();
      if (!profileId) {
        return Response.json({ error: "Doctor profile is required." }, { status: 400 });
      }
      setRequestOperationPhase(context, "profile-registry");
      const profile = await loadDoctorProfileState(null, context.env.ROSTER_DB, profileId) || sanitizeDoctorProfile({
        profileId,
        doctorKey: body?.doctorKey,
        displayName: body?.displayName,
        sourceTypes: body?.sourceTypes,
        state: sanitizeState(null),
      });
      const requestedAliases = sanitizeDoctorAccountResolutionInput({ aliases: body?.aliases }).aliases;
      // Do not treat a matching browser-wide revision as sufficient here.
      // A doctor-profile snapshot has its own cache record and can predate a
      // retained-file reparse even when the browser has a current revision
      // from another profile. loadSnapshotPayloadFromRegistry verifies both.
      const snapshotInfo = await loadDoctorProfileSnapshotPayload(context, {
        ...profile,
        aliases: requestedAliases,
      }, email, {
        cachedRevision: body?.cachedRevision,
        allowInlineBuild: body?.allowInlineBuild !== false,
        skipRebuild: body?.skipRebuild === true,
      });
      setRequestOperationPhase(context, "complete");
      return Response.json({
        ok: true,
        cloudAvailable: true,
        profile,
        snapshot: snapshotInfo.snapshot,
        snapshotAvailable: snapshotInfo.snapshotAvailable,
        snapshotStale: snapshotInfo.snapshotStale,
        snapshotBuiltAt: snapshotInfo.snapshotBuiltAt,
        snapshotStatus: snapshotInfo.snapshotStatus,
        snapshotSource: snapshotInfo.snapshotSource,
        snapshotRevision: snapshotInfo.snapshotRevision,
        stale: snapshotInfo.stale,
        calendarRevision: snapshotInfo.calendarRevision || "",
        issueConfig: await buildIssueConfig(null, ""),
      });
    }

    if (action === "queryDoctorProfileFacilityOverviewAccess") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const profile = sanitizeDoctorProfile({
        profileId: body?.profileId,
        doctorKey: body?.doctorKey,
        displayName: body?.displayName,
        sourceTypes: body?.sourceTypes,
      });
      if (!profile?.doctorKey) return Response.json({ error: "Doctor profile is required." }, { status: 400 });
      const aliases = sanitizeDoctorAccountResolutionInput({ aliases: body?.aliases }).aliases;
      const resolvedAccount = await resolveDoctorAccount(null, { ...profile, aliases }, context.env.ROSTER_DB);
      const profileAccount = resolvedAccount.mode === "claimed-account"
        ? await loadAccountMirror(context.env.ROSTER_DB, resolvedAccount.email)
        : null;
      const profileRole = profileAccount?.role || roleForEmail(profileAccount?.email || "");
      const facilityOverviewEnabled = Boolean(
        profileAccount && facilityOverviewEnabledForRecord({ ...profileAccount, role: profileRole }),
      );
      const facilityOverviewAccess = facilityOverviewEnabled
        ? await resolveFacilityOverviewAccess(context.env.ROSTER_DB, { ...profileAccount, role: profileRole }, { materializedOnly: materializedAccessFor(account.record, profileAccount) })
        : { mode: "denied", isSms: false, workingToday: false, facilityKey: "", today: australianDateKey() };
      return Response.json({
        ok: true,
        facilityOverviewAccountEmail: normalizeEmail(profileAccount?.email),
        facilityOverviewEnabled,
        facilityOverviewMaintenance: facilityOverviewMaintenanceForRecords(context.env, account.record, profileAccount),
        facilityOverviewAutomaticLaunchEnabled: facilityOverviewAutomaticLaunchEnabled(context.env),
        onShiftForAllEnabled: onShiftForAllEnabled(context.env),
        facilityOverviewAccess,
      });
    }

    if (action === "saveDoctorProfile") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      const profileId = String(body?.profileId || "").trim();
      const doctorKey = normalizeRosterName(body?.doctorKey || "");
      const displayName = String(body?.displayName || "").trim();
      const sourceTypes = sanitizeSourceTypes(body?.sourceTypes);
      const state = sanitizeState(body?.state);
      if (!profileId || !doctorKey || !displayName || !sourceTypes.length) {
        return Response.json({ error: "Doctor profile details are incomplete." }, { status: 400 });
      }
      if (!hasDoctorProfileState(state)) {
        await deleteDoctorProfileMirror(context.env.ROSTER_DB, profileId).catch(() => null);
        await deleteSnapshotRegistryEntriesForOwner(context.env.ROSTER_DB, "doctor-profile", profileId).catch(() => null);
        await deleteCachedSnapshotsForOwner(context.env.ROSTER_CACHE, "doctor-profile", profileId).catch(() => null);
        return Response.json({ ok: true, deleted: true });
      }
      const existing = await loadDoctorProfileState(null, context.env.ROSTER_DB, profileId);
      const next = {
        profileId,
        doctorKey,
        displayName,
        sourceTypes,
        state,
        createdAt: existing?.createdAt || new Date().toISOString(),
        updatedAt: new Date().toISOString(),
      };
      await upsertDoctorProfileMirror(context.env.ROSTER_DB, next).catch(() => null);
      const calendarRevision = await queryDoctorProfileCalendarRevision(context.env.ROSTER_DB, next, email).catch(() => "");
      scheduleDoctorProfileSnapshotWarmup(context, next, email, { reason: "saveDoctorProfile" });
      return Response.json({ ok: true, profile: next, calendarRevision });
    }

    if (action === "loadImports") {
      return Response.json({ error: "Raw roster import loading has been removed. Calendar data is served from D1; re-upload roster files if D1 has no rows." }, { status: 410 });
    }

    if (action === "loadDoctorProfileImports") {
      return Response.json({ error: "Raw doctor profile import loading has been removed. Doctor profile calendars are served from D1." }, { status: 410 });
    }

    if (action === "loadImportRefs") {
      return Response.json({ error: "Raw roster import refs have been removed. Calendar data is served from D1." }, { status: 410 });
    }

    if (action === "repairRosterDailyPresence") {
      if (account.role !== "creator" && account.role !== "owner") {
        return Response.json({ error: "Creator access is required." }, { status: 403 });
      }
      if (!advancedRosterMaintenanceEnabled(context.env)) return rosterWritePausedResponse("Advanced roster repair is not enabled.");
      const startedAt = Date.now();
      const limit = Math.max(1, Math.min(Number.parseInt(body?.limit ?? 10, 10) || 10, 25));
      const offset = Math.max(0, Number.parseInt(body?.offset ?? 0, 10) || 0);
      const repaired = await rebuildDailyPresenceForActiveFiles(context.env.ROSTER_DB, { limit, offset });
      return Response.json({ ok: true, repaired, queryMs: Date.now() - startedAt });
    }

    if (action === "setFacilityStaffDesignation") {
      if ((account.role !== "creator" && account.role !== "owner") || targetEmail) {
        return Response.json({ error: "Creator access on the Creator profile is required." }, { status: 403 });
      }
      try {
        const termStart = String(body?.termStart || "").slice(0, 10);
        const termEnd = String(body?.termEnd || "").slice(0, 10);
        if (!/^\d{4}-\d{2}-\d{2}$/.test(termStart) || !/^\d{4}-\d{2}-\d{2}$/.test(termEnd) || termEnd < termStart) {
          return Response.json({ error: "A valid medical term is required." }, { status: 400 });
        }
        const designation = await setFacilityStaffDesignation(context.env.ROSTER_DB, {
          sourceType: body?.facilityKey,
          doctorKey: normalizeRosterName(body?.doctorKey || ""),
          displayName: body?.displayName,
          seniority: body?.seniority,
          designation: body?.designation,
          termStart,
          termEnd,
          createdBy: account.record?.email || email,
        });
        scheduleSnapshotWarmupForSourceTypes(context, [designation?.sourceType].filter(Boolean), { reason: "facilityStaffDesignation" });
        scheduleFacilityStaffMetadataPublish(context, [designation?.sourceType]);
        return Response.json({ ok: true, designation });
      } catch (error) {
        return Response.json({ error: error?.message || "Could not save the staff designation." }, { status: 400 });
      }
    }

    if (action === "clearFacilityStaffDesignation") {
      if ((account.role !== "creator" && account.role !== "owner") || targetEmail) {
        return Response.json({ error: "Creator access on the Creator profile is required." }, { status: 403 });
      }
      const designation = await clearFacilityStaffDesignation(context.env.ROSTER_DB, body?.designationId, { reason: "creator-undo" });
      if (!designation) return Response.json({ error: "Staff designation was not found." }, { status: 404 });
      scheduleSnapshotWarmupForSourceTypes(context, [designation.sourceType].filter(Boolean), { reason: "clearFacilityStaffDesignation" });
      scheduleFacilityStaffMetadataPublish(context, [designation.sourceType]);
      return Response.json({ ok: true, designation });
    }

    if (action === "setFacilityStaffSeniorityOverride") {
      if ((account.role !== "creator" && account.role !== "owner") || targetEmail) {
        return Response.json({ error: "Creator access on the Creator profile is required." }, { status: 403 });
      }
      try {
        const termStart = String(body?.termStart || "").slice(0, 10);
        if (!/^\d{4}-\d{2}-\d{2}$/.test(termStart)) return Response.json({ error: "A valid medical term is required." }, { status: 400 });
        const override = await setFacilityStaffSeniorityOverride(context.env.ROSTER_DB, {
          sourceType: body?.facilityKey,
          doctorKey: normalizeRosterName(body?.doctorKey || ""),
          displayName: body?.displayName,
          seniority: body?.seniority,
          useRosterSeniority: body?.useRosterSeniority === true,
          termStart,
          createdBy: account.record?.email || email,
        });
        scheduleSnapshotWarmupForSourceTypes(context, [override?.sourceType].filter(Boolean), { reason: "facilityStaffSeniorityOverride" });
        scheduleFacilityStaffMetadataPublish(context, [override?.sourceType]);
        return Response.json({ ok: true, override });
      } catch (error) {
        return Response.json({ error: error?.message || "Could not save the staff designation." }, { status: 400 });
      }
    }

    if (action === "setFacilityStaffSeniorityOverrides") {
      if ((account.role !== "creator" && account.role !== "owner") || targetEmail) {
        return Response.json({ error: "Creator access on the Creator profile is required." }, { status: 403 });
      }
      try {
        const termStart = String(body?.termStart || "").slice(0, 10);
        const staff = Array.isArray(body?.staff) ? body.staff : [];
        if (!/^\d{4}-\d{2}-\d{2}$/.test(termStart)) return Response.json({ error: "A valid medical term is required." }, { status: 400 });
        if (!staff.length || staff.length > 100) return Response.json({ error: "Choose between 1 and 100 staff members." }, { status: 400 });
        const overrides = await setFacilityStaffSeniorityOverrides(context.env.ROSTER_DB, {
          sourceType: body?.facilityKey,
          staff: staff.map((person) => ({ ...person, doctorKey: normalizeRosterName(person?.doctorKey || "") })),
          seniority: body?.seniority,
          useRosterSeniority: body?.useRosterSeniority === true,
          termStart,
          createdBy: account.record?.email || email,
        });
        scheduleSnapshotWarmupForSourceTypes(context, [...new Set(overrides.map((override) => override?.sourceType).filter(Boolean))], { reason: "facilityStaffSeniorityOverrides" });
        scheduleFacilityStaffMetadataPublish(context, overrides.map((override) => override?.sourceType));
        return Response.json({ ok: true, overrides });
      } catch (error) {
        return Response.json({ error: error?.message || "Could not save the staff designations." }, { status: 400 });
      }
    }

    const onShiftOnlyEligible = () => Boolean(onShiftForAllEnabled(context.env)
      && facilityOverviewSubject && facilityOverviewSubject.record.nonClinical !== true);
    let ownPublishedShiftWindowPromise = null;
    const ownPublishedShiftWindow = () => {
      if (ownPublishedShiftWindowPromise) return ownPublishedShiftWindowPromise;
      ownPublishedShiftWindowPromise = (async () => {
        if (!facilityOverviewSubject || facilityOverviewSubject.record.nonClinical === true || !sharedFacilityDaysEnabled) return null;
        const record = facilityOverviewSubject.record;
        const rawClaims = sanitizeClaims(record.claims);
        const claims = sanitizeClaims(context.env.IDENTITY_REVIEW_ENABLED === "true"
          ? await accountIdentityAliases(context.env.ROSTER_DB, record.email, rawClaims) : rawClaims);
        if (!claims.length || claims.length > MAX_ACCOUNT_CLAIMS) return null;
        const selection = readerSelectionFor([...new Set(claims.map(claim => claim.sourceType))], true);
        if (selection.route !== "shared") return null;
        const today = australianDateKey();
        const days = await Promise.all([-1, 0, 1].map(offset => loadPublishedFacilityDays(
          context.env.ROSTER_FILES, selection.sources, isoDateKey(addUtcDays(today, offset)), today)));
        if (days.every(day => day.preparing)) return null;
        const identities = new Set(claims.map(claim => `${claim.sourceType}|${normalizeRosterName(claim.key)}`));
        const events = days.flatMap(day => day.rows || []).filter(row => identities.has(`${row.sourceType}|${row.doctorKey}`))
          .map(row => ({ ...row.event, sourceType: row.sourceType }));
        return onShiftLaunchWindow(events);
      })();
      return ownPublishedShiftWindowPromise;
    };
    const shiftWindowForRequestedRoster = async (date, facilityKey) => {
      if (facilityKey === "ALL" || ![australianDateKey(), isoDateKey(addUtcDays(australianDateKey(), -1)), isoDateKey(addUtcDays(australianDateKey(), 1))].includes(date)) return null;
      const window = await ownPublishedShiftWindow();
      return window?.facilityKey === facilityKey && window.rosterDate === date ? window : null;
    };

    if (action === "queryFacilityOverviewLaunchWindow") {
      if (!facilityOverviewEnabled() && !onShiftOnlyEligible()) return facilityOverviewAccessDeniedResponse();
      return Response.json({ ok: true, shiftWindow: await ownPublishedShiftWindow() });
    }

    if (action === "queryFacilityOverviewTerms") {
      if (!facilityOverviewEnabled()) return facilityOverviewAccessDeniedResponse();
      const access = await facilityOverviewAccess();
      const selection = readerSelectionFor(["mmc", "ddh", "casey", "mch", "vhh"], true);
      if (selection.route !== "shared" || !sharedFacilityMetadataEnabled) return sharedRouteUnavailable();
      const directoryTerms = await loadPublishedFacilityTerms(context.env.ROSTER_FILES, selection.sources, australianDateKey());
      let terms = directoryTerms;
      if (access.mode !== "all") {
        const claims = sanitizeClaims(facilityOverviewSubject.record.claims);
        if (!claims.length || claims.length > MAX_ACCOUNT_CLAIMS) terms = [];
        else {
          const pairs = claims.map(() => "(c.source_type = ? AND c.doctor_key = ?)").join(" OR ");
          const rows = await context.env.ROSTER_DB.prepare(`
            SELECT c.source_type, c.term_start FROM facility_term_staff_contributions c
            INNER JOIN roster_files f ON f.id = c.file_id AND f.active = 1
            WHERE (${pairs}) ORDER BY c.source_type,c.doctor_key,c.term_start LIMIT 1025
          `).bind(...claims.flatMap(claim => [claim.sourceType, normalizeRosterName(claim.key)])).all();
          if ((rows.results || []).length > 1024) return facilityOverviewAccessDeniedResponse();
          const memberships = new Set((rows.results || []).map(row => `${row.source_type}|${row.term_start}`));
          terms = directoryTerms.filter(term => memberships.has(`${term.sourceType}|${term.termStart}`));
        }
      }
      return Response.json({ ok: true, terms, directoryTerms, directoryFacilityKeys: selection.sources.map(source => source.toUpperCase()), facilityOverviewAccess: access });
    }

    if (action === "queryFacilityOverviewMetadata") {
      if (!facilityOverviewEnabled()) {
        return Response.json({ ok: false, unavailable: true, preferredFacility: null, facilities: [], catalogEvents: [] }, { status: 403 });
      }
      const access = await facilityOverviewAccess();
      if (access.mode === "denied") return facilityOverviewAccessDeniedResponse(access);
      const today = australianDateKey();
      const term = facilityOverviewTermRange(today);
      // An all-site viewer must discover every source explicitly opened by the
      // shared-reader rollout, even when their currently selected doctor is
      // linked to only a subset of hospitals. This is an environment lookup;
      // it adds no D1 work and cannot expose unpublished or disabled sources.
      const catalogSources = constrainFacilityOverviewSourceTypes(access, ["mmc", "ddh", "casey", "mch", "vhh"]);
      try {
        const selection = readerSelectionFor(catalogSources, true);
        const readRoute = selection.route;
        if (readRoute === "blocked") return sharedRouteUnavailable();
        if (readRoute === "shared") {
          if (!sharedFacilityMetadataEnabled) return sharedRouteUnavailable();
          const published = await loadPublishedFacilityMetadata(context.env.ROSTER_FILES, selection.sources, today);
          const revision = await publishedReadRevision(published, selection, access);
          if (published.preparing) return facilityOverviewPreparingResponse({ facilities: [], catalogEvents: [] });
          if (body?.cachedRevision === revision) return Response.json({ ok: true, unchanged: true, revision, facilityOverviewAccess: access, accessExpiresAt: access.expiresAt || "" });
          return Response.json({ ok: true, today, termStart: term.startDate, termEnd: term.endDate, facilities: published.facilities, catalogEvents: published.catalogEvents, missing: [...selection.missing, ...(published.missing || [])], revision, facilityOverviewAccess: access, accessExpiresAt: access.expiresAt || "" });
        }
        const catalog = await queryFacilityOverviewCatalog(context.env.ROSTER_DB, { startDate: term.startDate, endDate: term.endDate, sourceTypes: catalogSources });
        return Response.json({
          ok: true,
          today,
          termStart: term.startDate,
          termEnd: term.endDate,
          facilities: catalog.coverage || [],
          catalogEvents: (catalog.events || []).filter((row) => isFacilityOverviewWorkingEvent(row.event, { facilityKey: row.sourceType, includeClinicalSupport: true })),
        });
      } catch (error) {
        console.error("queryFacilityOverviewMetadata failed", { error: error?.message || String(error) });
        return Response.json({ ok: false, unavailable: true, facilities: [], catalogEvents: [] }, { status: 503 });
      }
    }

    if (action === "queryFacilityOverviewByStream") {
      if (!facilityOverviewEnabled()) {
        return Response.json({ ok: false, unavailable: true, events: [], coverage: [] }, { status: 403 });
      }
      const startDate = String(body?.startDate || "").slice(0, 10);
      const endDate = String(body?.endDate || "").slice(0, 10);
      const rawSelections = Array.isArray(body?.selections) ? body.selections : [];
      const selections = rawSelections.slice(0, 8);
      const start = new Date(`${startDate}T00:00:00Z`);
      const end = new Date(`${endDate}T00:00:00Z`);
      const rangeDays = Math.round((end.getTime() - start.getTime()) / 86400000);
      const normalizedSelections = selections.map((selection, index) => ({
        id: String(selection?.id || `selection-${index + 1}`).slice(0, 80),
        facilityKey: sanitizeSourceTypes([selection?.facilityKey])[0] || "",
        streamKey: String(selection?.streamKey || "").trim().toLowerCase().slice(0, 80),
        seniority: String(selection?.seniority || "ALL").trim().slice(0, 80),
      })).filter((selection) => selection.facilityKey && selection.streamKey && selection.seniority);
      const uniqueSelections = [];
      const selectionKeys = new Set();
      for (const selection of normalizedSelections) {
        const key = `${selection.facilityKey}|${selection.streamKey}|${selection.seniority}`;
        if (selectionKeys.has(key)) continue;
        selectionKeys.add(key);
        uniqueSelections.push(selection);
      }
      const access = await facilityOverviewAccess();
      if (!facilityOverviewOrdinaryRangeAllowed(access, startDate, endDate)) return facilityOverviewAccessDeniedResponse(access);
      if (access.mode === "denied" || uniqueSelections.some((selection) => !facilityAccessAllows(access, selection.facilityKey))) {
        return facilityOverviewAccessDeniedResponse(access);
      }
      if (!/^\d{4}-\d{2}-\d{2}$/.test(startDate) || !/^\d{4}-\d{2}-\d{2}$/.test(endDate) || !Number.isFinite(rangeDays) || rangeDays < 0 || rangeDays > 370 || rawSelections.length > 8 || !uniqueSelections.length || uniqueSelections.some((selection) => !FACILITY_OVERVIEW_STREAM_SENIORITIES.has(selection.seniority))) {
        return Response.json({ error: "Choose between 1 and 6 different streams and a valid date range of up to one year." }, { status: 400 });
      }
      const startedAt = Date.now();
      try {
        const sourceTypes = [...new Set(uniqueSelections.map((selection) => selection.facilityKey))];
        const readRoute = sharedReadRouteFor(sourceTypes);
        if (readRoute === "blocked") return sharedRouteUnavailable();
        if (readRoute === "shared") {
          if (!sharedFacilityDaysEnabled) return sharedRouteUnavailable();
          const result = await loadPublishedFacilityRange(context.env.ROSTER_FILES, sourceTypes, startDate, endDate, australianDateKey(), { cachedRevision: body?.cachedRevision });
          if (result.preparing) return facilityOverviewPreparingResponse({ events: [], coverage: [] });
          if (result.unchanged) return Response.json({ ok: true, unchanged: true, revision: result.revision, startDate, endDate, selections: uniqueSelections, facilityOverviewAccess: access, accessExpiresAt: access.expiresAt || "" });
          const events = result.events.filter((row) => isFacilityOverviewWorkingEvent(row.event, { facilityKey: row.sourceType, includeClinicalSupport: true }));
          return Response.json({ ok: true, startDate, endDate, selections: uniqueSelections, events, coverage: result.coverage, missing: result.missing, revision: result.revision, facilityOverviewAccess: access, accessExpiresAt: access.expiresAt || "", queryMs: Date.now() - startedAt });
        }
        const result = await queryFacilityOverviewRange(context.env.ROSTER_DB, { startDate, endDate, sourceTypes });
        const events = (result.events || []).filter((row) => isFacilityOverviewWorkingEvent(row.event, { facilityKey: row.sourceType, includeClinicalSupport: true }));
        return Response.json({ ok: true, startDate, endDate, selections: uniqueSelections, events, coverage: result.coverage || [], queryMs: Date.now() - startedAt });
      } catch (error) {
        console.error("queryFacilityOverviewByStream failed", { startDate, endDate, error: error?.message || String(error) });
        return Response.json({ ok: false, unavailable: true, events: [], coverage: [] }, { status: 503 });
      }
    }

    if (action === "queryFacilityOverviewOnShift") {
      const restrictedOnShift = !facilityOverviewEnabled();
      if (restrictedOnShift && !onShiftOnlyEligible()) {
        return Response.json({ ok: false, unavailable: true, events: [] }, { status: 403 });
      }
      const date = String(body?.date || "").slice(0, 10);
      const requestedFacility = String(body?.facilityKey || "").trim().toUpperCase();
      // Temporary access never invokes term membership or ordinary overview access.
      let access = restrictedOnShift
        ? { mode: "denied", facilityKey: "", today: australianDateKey() }
        : await facilityOverviewAccess();
      const ordinarilyAllowed = !restrictedOnShift && facilityOverviewOrdinaryRangeAllowed(access, date, date)
        && access.mode !== "denied" && (requestedFacility === "ALL" ? facilityAccessKeys(access).length || access.mode === "all" : facilityAccessAllows(access, requestedFacility));
      const shiftWindow = ordinarilyAllowed ? null : await shiftWindowForRequestedRoster(date, requestedFacility);
      if (!ordinarilyAllowed && !shiftWindow) return facilityOverviewAccessDeniedResponse(access);
      if (shiftWindow) access = { ...access, expiresAt: new Date(Math.min(Date.now() + 15 * 60 * 1000, shiftWindow.end + 60 * 60 * 1000)).toISOString() };
      const facilityKeys = requestedFacility === "ALL" ? constrainFacilityOverviewSourceTypes(access, ["mmc", "ddh", "casey", "mch", "vhh"]) : sanitizeSourceTypes([requestedFacility]);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !facilityKeys.length) {
        return Response.json({ error: "A valid ED and date are required." }, { status: 400 });
      }
      const startedAt = Date.now();
      try {
        const selection = readerSelectionFor(facilityKeys, requestedFacility === "ALL");
        const readRoute = selection.route;
        if (readRoute === "blocked" || (restrictedOnShift && readRoute !== "shared")) return sharedRouteUnavailable();
        if (readRoute === "shared") {
          if (!sharedFacilityDaysEnabled) return sharedRouteUnavailable();
          const contactReadable = sharedFacilityContactsEnabled
            && facilityKeys.length === 1
            && facilityContactReaderSources(context.env).includes(facilityKeys[0]);
          // Independent bounded R2 readers. Keep the
          // authenticated access checks above and avoid any extra SQL or retry.
          const [published, contactList, deliveryWarnings] = await Promise.all([
            loadPublishedFacilityDays(context.env.ROSTER_FILES, selection.sources, date, australianDateKey()),
            contactReadable
              ? loadPublishedFacilityContacts(context.env.ROSTER_FILES, { date, facilityKeys })
              : { status: "unavailable", contacts: [], revision: "" },
            loadRosterDeliveryWarnings(context.env.ROSTER_FILES,selection.sources),
          ]);
          if (published.preparing) return facilityOverviewPreparingResponse({ events: [] });
          const events = published.rows.filter((row) => isFacilityOverviewWorkingEvent(row.event, {
            facilityKey: row.sourceType,
            includeClinicalSupport: body?.includeClinicalSupport === true,
          }));
          const contactAccessToken = contactReadable
            ? await issueFacilityContactAccessToken(context.env.FACILITY_CONTACT_ACCESS_SECRET, {
                facilityKey: facilityKeys[0],
                date: restrictedOnShift ? date : undefined,
                expiresAt: access.expiresAt,
              })
            : "";
          const missing = [...selection.missing, ...(published.missing || [])];
          const revision = await publishedReadRevision(published, selection, access);
          const rosterUnchanged = !missing.length && body?.cachedRevision === revision;
          const previousNightRoster = contactReadable && facilityKeys[0] === "ddh"
            ? await loadPublishedPreviousDdhNight(context.env.ROSTER_FILES, date) : null;
          return Response.json({ ok: true, date, facilityKey: requestedFacility === "ALL" ? "ALL" : facilityKeys[0], events: rosterUnchanged ? undefined : events, rosterUnchanged, missing, deliveryWarnings, revision, facilityOverviewAccess: access, accessExpiresAt: access.expiresAt || "", contactAccessToken, contactList, previousNightRoster, shiftWindow: restrictedOnShift ? shiftWindow : undefined, queryMs: Date.now() - startedAt });
        }
        const [eventGroups, contactList] = await Promise.all([
          Promise.all(facilityKeys.map((facilityKey) => queryFacilityOverviewOnShift(context.env.ROSTER_DB, { date, facilityKey }))),
          loadLiveContactListForOnShift(context, { date, facilityKeys }),
        ]);
        const events = eventGroups
          .flat()
          .filter((row) => isFacilityOverviewWorkingEvent(row.event, {
            facilityKey: row.sourceType,
            includeClinicalSupport: body?.includeClinicalSupport === true,
          }));
        return Response.json({ ok: true, date, facilityKey: requestedFacility === "ALL" ? "ALL" : facilityKeys[0], events, contactList, queryMs: Date.now() - startedAt });
      } catch (error) {
        console.error("queryFacilityOverviewOnShift failed", {
          date,
          facilityKey: requestedFacility,
          queryMs: Date.now() - startedAt,
          error: error?.message || String(error),
        });
        return Response.json({ ok: false, unavailable: true, events: [] }, { status: 503 });
      }
    }

    if (action === "queryFacilityOverviewContactList") {
      if (!facilityOverviewEnabled()) return facilityOverviewAccessDeniedResponse();
      const date = String(body?.date || "").slice(0, 10);
      const requestedFacility = String(body?.facilityKey || "").trim().toUpperCase();
      const access = await facilityOverviewAccess();
      const ordinarilyAllowed = access.mode !== "denied" && (requestedFacility === "ALL" ? facilityAccessKeys(access).length || access.mode === "all" : facilityAccessAllows(access, requestedFacility));
      if (!ordinarilyAllowed && !await shiftWindowForRequestedRoster(date, requestedFacility)) return facilityOverviewAccessDeniedResponse(access);
      const facilityKeys = sanitizeSourceTypes([requestedFacility]);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || facilityKeys.length !== 1) {
        return Response.json({ error: "A single ED and valid date are required." }, { status: 400 });
      }
      const readRoute = sharedReadRouteFor(facilityKeys);
      if (readRoute === "blocked") return sharedRouteUnavailable();
      const contactList = readRoute === "shared"
        ? (sharedFacilityContactsEnabled ? await loadPublishedFacilityContacts(context.env.ROSTER_FILES, { date, facilityKeys }) : { status: "unavailable", contacts: [], revision: "" })
        : await loadLiveContactListForOnShift(context, { date, facilityKeys });
      if (body?.contactRevision && String(body.contactRevision) === String(contactList.revision || "")) {
        return Response.json({ ok: true, date, facilityKey: facilityKeys[0], unchanged: true, contactRevision: contactList.revision });
      }
      return Response.json({ ok: true, date, facilityKey: facilityKeys[0], contactList });
    }

    if (action === "setContactAllocationResolution") {
      if (!facilityOverviewEnabled()) return facilityOverviewAccessDeniedResponse();
      const date = String(body?.date || "").slice(0, 10);
      const requestedFacility = String(body?.facilityKey || "").trim().toUpperCase();
      const contactKey = String(body?.contactKey || "").trim();
      const doctorKey = normalizeRosterName(body?.doctorKey || "");
      const expectedRevision = Math.max(0, Number(body?.expectedRevision || 0));
      const access = await facilityOverviewAccess();
      if (access.mode === "denied" || (requestedFacility === "ALL" ? !facilityAccessKeys(access).length && access.mode !== "all" : !facilityAccessAllows(access, requestedFacility))) return facilityOverviewAccessDeniedResponse(access);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !sanitizeSourceTypes([requestedFacility]).length || !contactKey) {
        return Response.json({ error: "A current contact allocation is required." }, { status: 400 });
      }
      const readRoute = sharedReadRouteFor([requestedFacility]);
      if (readRoute === "blocked") return sharedRouteUnavailable();
      const contactList = readRoute === "shared"
        ? (sharedFacilityContactsEnabled ? await loadPublishedFacilityContacts(context.env.ROSTER_FILES, { date, facilityKeys: [requestedFacility] }) : { status: "unavailable", contacts: [], revision: "" })
        : await loadLiveContactListForOnShift(context, { date, facilityKeys: [requestedFacility] });
      const contact = (contactList.contacts || []).find((item) => String(item.contactKey || "") === contactKey);
      if (contactList.status !== "available" || !contact) return Response.json({ error: "This contact allocation is no longer current." }, { status: 409 });
      const decision = String(body?.decision || (doctorKey ? "assigned" : "cleared"));
      if (!["assigned", "cleared", "rejected"].includes(decision) || (decision === "assigned" ? !doctorKey : Boolean(doctorKey))) {
        return Response.json({ error: "Choose a valid contact allocation decision." }, { status: 400 });
      }
      let target = null;
      if (decision !== "cleared") {
        const roster = readRoute === "shared"
          ? (await loadPublishedFacilityDays(context.env.ROSTER_FILES, [requestedFacility], date, australianDateKey())).rows
          : await queryFacilityOverviewOnShift(context.env.ROSTER_DB, { date, facilityKey: requestedFacility });
        // Same single resolution lookup as the existing assignment save. Include
        // rejected/cleared decisions so stale published overlays cannot win.
        const active = await queryContactAllocationResolutions(context.env.ROSTER_DB, {
          sourceId: contactList.sourceId, sourceDate: contactList.sourceDate, includeInactive: true,
        });
        const validation = validateContactResolutionSelection(contactRosterAssignments(roster, requestedFacility), contactList.contacts || [], active, {
          contact, doctorKey, decision, now: new Date(),
        });
        if (validation.error) return Response.json({ error: validation.error }, { status: validation.status });
        target = validation.target;
      }
      let savedResolution = null;
      try {
        const resolution = await saveContactAllocationResolution(context.env.ROSTER_DB, {
          sourceId: contactList.sourceId, sourceDate: contactList.sourceDate, contactKey,
          sourceType: requestedFacility.toLowerCase(), doctorKey, displayName: target?.person?.displayName || "", decision,
          expectedRevision, actorEmail: account.record?.email || email,
        });
        savedResolution = resolution;
        if (String(context.env.FACILITY_SHARED_CONTACTS_BUILD_ENABLED || "").toLowerCase() === "true" && facilityBuildSources(context.env, [requestedFacility]).length) {
          const resolutions = await queryContactAllocationResolutions(context.env.ROSTER_DB, {
            sourceId: contactList.sourceId, sourceDate: contactList.sourceDate, includeInactive: true,
          });
          const publication = await publishFacilityContactResolutions(context.env.ROSTER_FILES, contactList.sourceId, contactList.sourceDate, resolutions);
          if (!publication.ok) throw new Error("Shared contact publication is unavailable.");
        }
        return Response.json({ ok: true, resolution });
      } catch (error) {
        if (error?.code === "contact-allocation-conflict") return Response.json({ error: error.message, conflict: true, resolutions: error.resolutions || [] }, { status: 409 });
        if (savedResolution) return Response.json({ error: "The decision was saved, but the shared update could not be published. Please retry to share it.", resolution: savedResolution, publicationPending: true }, { status: 503 });
        return Response.json({ error: error?.message || "Could not save the temporary contact allocation." }, { status: 400 });
      }
    }

    if (action === "queryFacilityStaffHistory") {
      return staffHistoryResponse(context,body,facilityOverviewSubject && {...facilityOverviewSubject.record,role:facilityOverviewSubject.role},await facilityOverviewAccess());
    }

    if (action === "queryFacilityOverviewStaff") {
      if (!facilityOverviewEnabled()) {
        return Response.json({ ok: false, unavailable: true, members: [], events: [], coverage: [], designations: [] }, { status: 403 });
      }
      const termStart = String(body?.termStart || "").slice(0, 10);
      const termEnd = String(body?.termEnd || "").slice(0, 10);
      if (body?.facilityKey && String(body.facilityKey).toLowerCase() !== "all" && !sanitizeSourceTypes([body.facilityKey]).length) {
        return Response.json({ error: "Choose a valid hospital." }, { status: 400 });
      }
      const facilityKey = body?.facilityKey === "all" ? "" : sanitizeSourceTypes([body?.facilityKey])[0] || "";
      const access = await facilityOverviewAccess();
      const staffHistoryEnabled = staffHistoryEnabledFor(context.env,{role:facilityOverviewSubject?.role}) && staffHistoryAccessAllowed({...facilityOverviewSubject?.record,role:facilityOverviewSubject?.role},access);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(termStart) || !/^\d{4}-\d{2}-\d{2}$/.test(termEnd) || termEnd < termStart) {
        return Response.json({ error: "A valid term is required." }, { status: 400 });
      }
      try {
        const sourceTypes = facilityKey ? [facilityKey] : ["mmc", "ddh", "casey", "mch", "vhh"];
        const selection = readerSelectionFor(sourceTypes, !facilityKey);
        const readRoute = selection.route;
        if (readRoute === "blocked") return sharedRouteUnavailable();
        if (readRoute === "shared") {
          if (!sharedFacilityMetadataEnabled) return sharedRouteUnavailable();
          let published = await loadPublishedFacilityStaff(context.env.ROSTER_FILES, selection.sources, termStart, australianDateKey());
          published = facilityStaffDirectoryForAccess(published, access);
          const missing = [...selection.missing, ...(published.missing || [])];
          const revision = await publishedReadRevision(published, selection, access, [staffHistoryEnabled]);
          if (published.preparing) return facilityOverviewPreparingResponse({ members: [], events: [], coverage: [], designations: [], seniorityOverrides: [], missing });
          if (!missing.length && body?.cachedRevision === revision) return Response.json({ ok: true, unchanged: true, revision, facilityOverviewAccess: access, accessExpiresAt: access.expiresAt || "" });
          return Response.json({ ok: true, termStart, termEnd, facilityKey: facilityKey || "all", staffHistoryEnabled, ...published, missing, partial: missing.length > 0, revision, facilityOverviewAccess: access, accessExpiresAt: access.expiresAt || "" });
        }
        const results = await Promise.all(sourceTypes.map(source => queryFacilityOverviewStaff(context.env.ROSTER_DB, { termStart, termEnd, facilityKey: source })));
        const result = facilityStaffDirectoryForAccess({ members: results.flatMap(item => item.members || []), events: results.flatMap(item => item.events || []), coverage: results.flatMap(item => item.coverage || []), designations: results.flatMap(item => item.designations || []), seniorityOverrides: results.flatMap(item => item.seniorityOverrides || []) }, access);
        return Response.json({ ok: true, termStart, termEnd, facilityKey: facilityKey || "all", staffHistoryEnabled, ...result });
      } catch (error) {
        console.error("queryFacilityOverviewStaff failed", { termStart, termEnd, facilityKey, error: error?.message || String(error) });
        return Response.json({ ok: false, unavailable: true, members: [], events: [], coverage: [], designations: [] }, { status: 503 });
      }
    }

    if (["queryFacilityOverviewWorkingTogether", "queryFacilityOverviewTogetherContext"].includes(action)) {
      if (!facilityOverviewEnabled()) return facilityOverviewAccessDeniedResponse();
      const startDate = String(body?.startDate || "").slice(0, 10);
      const endDate = String(body?.endDate || "").slice(0, 10);
      if (!validFacilityDateRange(startDate, endDate)) return Response.json({ error: "Choose a valid date range of up to one year." }, { status: 400 });
      const access = await facilityOverviewAccess();
      const rangeAccess = await resolveFacilityOverviewRangeAccess(context.env.ROSTER_DB, { ...facilityOverviewSubject.record, role: facilityOverviewSubject.role }, access, {
        startDate, endDate, sourceTypes: body?.sourceTypes || [], ...(body?.comparison === true ? { availableSources: facilityReaderSources(context.env) } : {}),
      });
      if (rangeAccess.invalid) return Response.json({ error: "Choose valid hospitals and dates." }, { status: 400 });
      if (rangeAccess.mode === "denied") return facilityOverviewAccessDeniedResponse(rangeAccess);
      const selection = readerSelectionFor(rangeAccess.sourceTypes, !(body?.sourceTypes || []).length);
      const sourceTypes = selection.sources;
      const segments = rangeAccess.segments.filter(segment => sourceTypes.includes(segment.sourceType));
      const scopeRevision = body?.comparison === true
        ? await rosterComparisonScopeRevision(facilityOverviewSubject.record, segments, sourceTypes, selection.missing)
        : await sha256(JSON.stringify([rangeAccess.revision, sourceTypes, selection.missing, access.readerRevision]));
      const readRoute = selection.route;
      if (readRoute === "blocked") return sharedRouteUnavailable();
      const contextOnly = action === "queryFacilityOverviewTogetherContext";
      console.info(JSON.stringify({ event: "facility-together-read", action, stage: "authorised", segments: segments.length }));
      const doctorKeys = [...new Set((Array.isArray(body?.doctorKeys) ? body.doctorKeys : []).map(normalizeRosterName).filter(Boolean))];
      if (doctorKeys.length > 40) return Response.json({ error: "Choose up to 40 roster identities." }, { status: 400 });
      try {
        if (contextOnly) {
          if (readRoute === "shared" && !sharedFacilityMetadataEnabled) return sharedRouteUnavailable();
          const members = [];
          const missing = [...selection.missing];
          for (const segment of segments) {
            const staff = readRoute === "shared"
              ? await loadPublishedFacilityStaff(context.env.ROSTER_FILES, [segment.sourceType], segment.termStart, australianDateKey())
              : await queryFacilityOverviewStaff(context.env.ROSTER_DB, { termStart: segment.termStart, termEnd: facilityOverviewTermRange(segment.termStart).endDate, facilityKey: segment.sourceType });
            if (staff.preparing) missing.push({ ...segment, reason: "staff-unavailable" });
            else members.push(...(staff.members || []).map(member => ({ ...member, sourceType: segment.sourceType })));
          }
          console.info(JSON.stringify({ event: "facility-together-read", action, stage: "directory-ready", members: members.length }));
          return Response.json({ ok: true, sourceTypes, segments, members, missing,
            scopeRevision, facilityOverviewAccess: access, accessExpiresAt: rangeAccess.expiresAt });
        }
        if (readRoute === "shared" && !sharedFacilityDaysEnabled) return sharedRouteUnavailable();
        if (body?.comparison === true && context.env.ROSTER_COMPARISON_ENABLED === 'true' && readRoute === 'shared' && doctorKeys.length) {
          const result = await loadRosterComparison(context.env.ROSTER_FILES, { startDate, endDate, sourceTypes, authorisedSegments: segments,
            doctorKeys, doctorIdentities: body.doctorIdentities, scopeRevision, cachedRevision: body.cachedRevision, cachedPersonRevisions: body.cachedPersonRevisions }, australianDateKey(), event => isFacilityOverviewWorkingEvent(event, { includeClinicalSupport: true }));
          return Response.json({ ...result, startDate, endDate, sourceTypes, segments, missing: [...selection.missing, ...(result.missing || [])],
            facilityOverviewAccess: access, accessExpiresAt: rangeAccess.expiresAt }, { status: result.invalid ? 400 : result.ok ? 200 : 503 });
        }
        const rows = [];
        const revisions = [];
        const missing = [...selection.missing];
        for (const segment of segments) {
          if (readRoute === "shared") {
            const result = await loadPublishedFacilityRange(context.env.ROSTER_FILES, [segment.sourceType], segment.startDate, segment.endDate, australianDateKey());
            const firstDay = await loadPublishedFacilityDays(context.env.ROSTER_FILES, [segment.sourceType], segment.startDate, australianDateKey());
            if (!firstDay.preparing) { rows.push(...firstDay.rows); revisions.push(firstDay.revision); }
            else missing.push({ ...segment, endDate: segment.startDate, reason: "overnight-unavailable" });
            missing.push(...(firstDay.missing || []));
            missing.push(...(result.missing || []));
            if (result.preparing) { if (!result.missing?.length) missing.push({ ...segment, reason: "history-unavailable" }); continue; }
            rows.push(...result.events);
            revisions.push(result.revision);
          } else {
            // Date-first searches have no selected doctors and use the scoped range.
            const result = await queryFacilityOverviewRange(context.env.ROSTER_DB, { startDate: segment.startDate, endDate: segment.endDate, sourceTypes: [segment.sourceType] });
            rows.push(...(result.events || []));
          }
          if (rows.length > 50000) return facilityOverviewPreparingResponse({ events: [], error: "This search is too large. Choose a shorter period." });
        }
        const wanted = new Set(doctorKeys);
        const wantedRows = wanted.size ? rows.filter(row => wanted.has(normalizeRosterName(row.doctorKey))) : rows;
        const events = filterFacilityRowsBySegments(wantedRows, rangeAccess.segments)
          .filter(row => isFacilityOverviewWorkingEvent(row.event, { includeClinicalSupport: true }));
        const uniqueEvents = [...new Map(events.map(row => [`${row.sourceType}|${row.doctorKey}|${row.event.id}|${row.event.start}|${row.event.end}`, row])).values()];
        const revision = await sha256(JSON.stringify([scopeRevision, revisions, missing]));
        if (!missing.length && readRoute === "shared" && body?.cachedRevision === revision) return Response.json({ ok: true, unchanged: true, revision, scopeRevision, facilityOverviewAccess: access, accessExpiresAt: rangeAccess.expiresAt });
        return Response.json({ ok: true, startDate, endDate, sourceTypes, events: uniqueEvents, missing,
          segments, revision, scopeRevision, facilityOverviewAccess: access, accessExpiresAt: rangeAccess.expiresAt });
      } catch (error) {
        if (error?.code === "d1-statement-budget-exceeded") throw error;
        console.error("Working together unavailable", { action, error: error.message });
        return facilityOverviewPreparingResponse({ events: [], members: [] });
      }
    }

    if (["queryRosterInsights", "queryRosterOverlapDoctors"].includes(action)) {
      const doctorsOnly = action === "queryRosterOverlapDoctors";
      const empty = doctorsOnly ? { doctors: [] } : { coworkers: [] };
      if (!facilityOverviewSubject || !insightsEnabledForRecord({ ...facilityOverviewSubject.record, role: facilityOverviewSubject.role })) return Response.json({ ok: false, unavailable: true, ...empty }, { status: 403 });
      if (!sharedFacilityDaysEnabled) return Response.json({ ok: false, unavailable: true, ...empty }, { status: 503 });
      const startDate = String(body?.startDate || body?.date || "").slice(0, 10);
      const endDate = String(body?.endDate || body?.date || startDate).slice(0, 10);
      const sourceTypes = sanitizeSourceTypes(body?.sourceTypes || []);
      const insightRecord = { ...facilityOverviewSubject.record, role: facilityOverviewSubject.role, facilityOverviewEnabled: true };
      const insightAccess = await resolveFacilityOverviewAccess(context.env.ROSTER_DB, insightRecord, { materializedOnly: materializedAccessFor(account.record, insightRecord) });
      const rangeAccess = await resolveFacilityOverviewRangeAccess(context.env.ROSTER_DB, insightRecord, insightAccess, { startDate, endDate, sourceTypes, ...(body?.comparison === true ? { availableSources: facilityReaderSources(context.env) } : {}) });
      if (rangeAccess.invalid) return Response.json({ error: "Choose valid hospitals and dates." }, { status: 400 });
      if (rangeAccess.mode === "denied") return facilityOverviewAccessDeniedResponse(rangeAccess);
      const selection = readerSelectionFor(rangeAccess.sourceTypes, !sourceTypes.length);
      const queryOptions = { startDate, endDate, sourceTypes: selection.sources, authorisedSegments: rangeAccess.segments.filter(segment => selection.sources.includes(segment.sourceType)) };
      for (const field of ["doctorKeys", "excludeDoctorKeys", "overlapDoctorKeys"]) queryOptions[field] = (Array.isArray(body?.[field]) ? body[field] : []).map(normalizeRosterName).filter(Boolean);
      if (selection.route !== "shared") return Response.json({ ok: false, unavailable: true, ...empty }, { status: 503 });
      if (doctorsOnly && !queryOptions.overlapDoctorKeys.length) return Response.json({ ok: true, doctors: [], source: "published-roster" });
      const invalid = validateCachedInsightOptions(queryOptions);
      if (invalid) return Response.json({ ok: false, invalid: true, error: invalid, ...empty }, { status: 400 });
      const startedAt = Date.now();
      try {
        const scopeRevision = await rosterComparisonScopeRevision(facilityOverviewSubject.record, queryOptions.authorisedSegments, selection.sources, selection.missing);
        const comparisonStatus = { scopeRevision, accessExpiresAt: rangeAccess.expiresAt, sourceTypes: selection.sources };
        if (body?.comparison === true && context.env.ROSTER_COMPARISON_ENABLED === 'true' && (doctorsOnly || queryOptions.doctorKeys.length)) {
          const options = { ...queryOptions, doctorIdentities: body.doctorIdentities, scopeRevision, cachedRevision: body.cachedRevision, cachedPersonRevisions: body.cachedPersonRevisions };
          const result = doctorsOnly
            ? await loadRosterComparisonDoctors(context.env.ROSTER_FILES, options, australianDateKey())
            : await loadRosterComparison(context.env.ROSTER_FILES, options, australianDateKey(), event => isFacilityOverviewWorkingEvent(event, { includeClinicalSupport: true }));
          const { events, ...status } = result;
          return Response.json({ ...status, ...comparisonStatus, ...(events ? { coworkers: events } : {}), missing: [...selection.missing, ...(status.missing || [])], queryMs: Date.now()-startedAt },
            { status: result.invalid ? 400 : result.ok ? 200 : 503 });
        }
        const result = await loadCachedRosterInsights(context.env.ROSTER_FILES, queryOptions, australianDateKey(),
          (event, sourceType) => isFacilityOverviewWorkingEvent(event, { facilityKey: sourceType, includeClinicalSupport: true }));
        const { coworkers, doctors, ...status } = result;
        return Response.json({ ...status, ...comparisonStatus, missing: [...selection.missing, ...(status.missing || [])], ...(doctorsOnly ? { doctors } : { coworkers }), queryMs: Date.now()-startedAt },
          { status: result.invalid ? 400 : result.ok ? 200 : 503 });
      } catch (error) {
        console.error("Cached roster insight unavailable", { action, error: error.message });
        return Response.json({ ok: false, unavailable: true, ...empty }, { status: 503 });
      }
    }

    if (action === "loadCalendarEvents") {
      if (!hasCalendarDb(context.env)) {
        return Response.json({ ok: false, unavailable: true, snapshot: null });
      }
      const targetRecord = targetEmail && (account.role === "creator" || account.role === "owner")
        ? await loadAccountMirror(context.env.ROSTER_DB, targetEmail)
        : account.record;
      const prepared = await prepareLightweightAccountResponse(targetRecord, { db: context.env.ROSTER_DB, includeImportRefs: false, recordStateCurrent:true, calendarOnly:true });
      const requestedRange = boundedCalendarEventRange({
        startDate: body?.startDate,
        endDate: body?.endDate,
      });
      // A Creator account switch is a quota-sensitive read. When the browser
      // forbids an inline build, use only the exact registry row and its R2
      // artifact; calculating a live revision first can exhaust the request's
      // D1 statement guard before the saved snapshot is returned.
      const payload = body?.responseMode === "fast" && body?.allowInlineBuild === false
        ? await loadFastAccountSnapshotPayload(context, {
            targetRecord,
            prepared,
            startDate: requestedRange.startDate,
            endDate: requestedRange.endDate,
            doctorKey: normalizeRosterName(body?.doctorKey || ""),
            cachedRevision: body?.cachedRevision || "",
          })
        : await loadAccountSnapshotPayload(context, {
            targetRecord,
            prepared,
            startDate: requestedRange.startDate,
            endDate: requestedRange.endDate,
            doctorKey: normalizeRosterName(body?.doctorKey || ""),
            cachedRevision: body?.cachedRevision || "",
            allowInlineBuild: body?.allowInlineBuild !== false,
            skipRebuild: body?.skipRebuild === true,
            diagnosticsRequested: body?.diagnostics === true,
            reason: "loadCalendarEvents",
          });
      return Response.json(payload);
    }

    if (action === "loadInsightImports") {
      return Response.json({ error: "Insight import hydration has been removed. Insights query D1 directly." }, { status: 410 });
    }

    return Response.json({ error: "Unsupported account action." }, { status: 400 });
  } catch (error) {
    if (error instanceof AuthenticationError) throw error;
    if (error?.code === "d1-statement-budget-exceeded") throw error;
    if (error?.code === "IDENTITY_CLAIM_CONFLICT") return Response.json({ error: error.message, conflict: true }, { status: 409 });
    const message = error.message || "Account request failed.";
    const d1Failure = classifyD1Failure(message);
    if (d1Failure) {
      return Response.json({
        error: d1Failure.message,
        errorType: d1Failure.errorType,
        phase: String(context?.data?.d1OperationPhase || ""),
      }, { status: 503 });
    }
    const status = message === "Incorrect password." || message.startsWith("Account not found") ? 401 : 400;
    return Response.json({ error: message }, { status });
  }
}


async function resolveEffectiveFacilityIdentityAccess(env,record,options) {
  const claims=env.IDENTITY_REVIEW_ENABLED==='true'?await accountIdentityAliases(env.ROSTER_DB,record.email,sanitizeClaims(record.claims)):record.claims;
  return resolveFacilityOverviewAccess(env.ROSTER_DB,{...record,claims},options);
}

function setRequestOperationPhase(context, phase) {
  if (!context.data || typeof context.data !== "object") context.data = {};
  context.data.d1OperationPhase = String(phase || "").trim().slice(0, 48);
}

export function classifyD1Failure(message) {
  const value = String(message || "");
  if (/exceeded D1(?:'s)? free tier daily row (?:read|write) limit/i.test(value)) {
    return { errorType: "account-daily-quota", message: "The database daily allowance is temporarily unavailable." };
  }
  if (/\bD1_(?:ERROR|EXEC_ERROR|TYPE_ERROR)\b|\bD1 error\b/i.test(value)) {
    return { errorType: "native-d1-error", message: "The database could not complete this request." };
  }
  return null;
}

async function refreshPublishedFacilityContactsWithToken(context, body) {
  if (String(context.env.FACILITY_SHARED_CONTACTS_ENABLED || "").toLowerCase() !== "true") {
    return Response.json({ error: "Live contact allocations are temporarily unavailable." }, { status: 503 });
  }
  const claims = await verifyFacilityContactAccessToken(
    context.env.FACILITY_CONTACT_ACCESS_SECRET,
    body?.contactAccessToken,
  );
  const date = String(body?.date || "").slice(0, 10);
  const facilityKeys = sanitizeSourceTypes([body?.facilityKey]);
  if (!claims || facilityKeys.length !== 1 || claims.facilityKey !== facilityKeys[0].toUpperCase()
      || (claims.date && (claims.date !== date || !onShiftForAllEnabled(context.env)))) {
    return Response.json({ error: "Contact access has expired." }, { status: 403 });
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
    return Response.json({ error: "A single ED and valid date are required." }, { status: 400 });
  }
  if (!facilityContactReaderSources(context.env).includes(facilityKeys[0])) {
    return Response.json({ error: "At a glance is not available for this site." }, { status: 403 });
  }
  const contactList = await loadPublishedFacilityContacts(context.env.ROSTER_FILES, { date, facilityKeys });
  const previousNightRoster = facilityKeys[0] === "ddh" && String(body?.previousNightRosterDate || "") !== date
    ? await loadPublishedPreviousDdhNight(context.env.ROSTER_FILES, date) : undefined;
  if (body?.contactRevision && String(body.contactRevision) === String(contactList.revision || "")) {
    return Response.json({ ok: true, date, facilityKey: facilityKeys[0], unchanged: true, contactRevision: contactList.revision, previousNightRoster }, {
      headers: { "Cache-Control": "no-store" },
    });
  }
  return Response.json({ ok: true, date, facilityKey: facilityKeys[0], contactList, previousNightRoster }, {
    headers: { "Cache-Control": "no-store" },
  });
}

async function loadLiveContactListForOnShift(context, { date, facilityKeys = [] } = {}) {
  if (!context.env.ROSTER_DB?.prepare || !context.env.ROSTER_FILES?.get) {
    return { status: "unavailable", reason: "storage-unavailable" };
  }
  try {
    const sourceIds = new Set(facilityKeys.map((facility) => {
      const code = String(facility || "").trim().toUpperCase();
      if (code === "DDH") return DDH_CONTACT_LIST_SOURCE_ID;
      if (code === "MMC" || code === "MCH") return MMC_CONTACT_LIST_SOURCE_ID;
      return "";
    }).filter(Boolean));
    if (sourceIds.size !== 1) return { status: "unavailable", reason: "multiple-sources" };
    const sourceId = [...sourceIds][0];
    const rows = await context.env.ROSTER_DB.prepare(`
      SELECT id, name, object_key, content_type, provider_modified_at, received_at
      FROM contact_list_files
      WHERE source_id = ?
      ORDER BY received_at DESC
      LIMIT 8
    `).bind(sourceId).all();
    if (!rows.results?.length) return { status: "unavailable", reason: "no-extract" };
    let selected = null;
    let nightCarryover = null;
    let currentExtractNight = null;
    let fallback = null;
    let legacy = null;
    let missingObject = false;
    let invalidExtract = false;
    for (const row of rows.results) {
      const objectName = String(row.name || "").toLowerCase();
      const contentType = String(row.content_type || "").toLowerCase();
      if (!objectName.endsWith(".json") && !contentType.includes("json")) {
        legacy ||= row;
        continue;
      }
      const object = row.object_key ? await context.env.ROSTER_FILES.get(String(row.object_key)) : null;
      if (!object) {
        missingObject = true;
        continue;
      }
      let extract = normaliseContactListExtract(JSON.parse(await object.text()));
      if (!extract) {
        invalidExtract = true;
        continue;
      }
      // Undated MMC extracts are resolved against published roster days by the
      // shared reader. The legacy reader must not delete them as expired.
      if (!extract.sourceDate) continue;
      // Older DDH flow runs used midnight as the date boundary. Correct those
      // already-stored JSON extracts as well as new ingestion.
      if (sourceId === DDH_CONTACT_LIST_SOURCE_ID) {
        const correctedDate = contactOperationalDate(new Date(extract.providerModifiedAt || String(row.provider_modified_at || "")));
        if (correctedDate && correctedDate !== extract.sourceDate) {
          extract = normaliseContactListExtract({ ...extract, sourceDate: correctedDate });
        }
      }
      if (contactExtractHasExpired(extract.sourceDate)) {
        await context.env.ROSTER_FILES.delete(String(row.object_key));
        await context.env.ROSTER_DB.prepare("DELETE FROM contact_list_files WHERE id = ?").bind(String(row.id)).run();
        continue;
      }
      const candidate = { row, extract };
      fallback ||= candidate;
      if (extract.sourceDate === date) {
        selected = candidate;
        break;
      }
      if (!nightCarryover && shouldCarryPreviousNightContacts(extract.sourceDate, date)) {
        nightCarryover = candidate;
      }
      if (!currentExtractNight && shouldUseCurrentExtractForPreviousNight(extract.sourceDate, date)) {
        currentExtractNight = candidate;
      }
    }
    selected ||= currentExtractNight || nightCarryover;
    if (!selected) {
      if (fallback) return {
        status: "not-current",
        revision: String(fallback.row.id || ""),
        sourceId,
        sourceDate: fallback.extract.sourceDate,
        providerModifiedAt: fallback.extract.providerModifiedAt || String(fallback.row.provider_modified_at || ""),
        receivedAt: String(fallback.row.received_at || ""),
        contacts: [],
        resolutions: [],
      };
      if (legacy) return {
        status: "unavailable", reason: "legacy-workbook", revision: String(legacy.id || ""),
        providerModifiedAt: String(legacy.provider_modified_at || ""), receivedAt: String(legacy.received_at || ""),
      };
      return { status: "unavailable", reason: missingObject ? "object-missing" : invalidExtract ? "invalid-extract" : "no-extract" };
    }
    const { row, extract } = selected;
    const isNightCarryover = extract.sourceDate !== date;
    const datedExtract = isNightCarryover ? normaliseContactListExtract({
      ...extract,
      sourceDate: date,
      contacts: extract.contacts.filter((contact) => contact.shift === "Night"),
    }) : extract;
    const resolutions = await queryContactAllocationResolutions(context.env.ROSTER_DB, { sourceId, sourceDate: datedExtract.sourceDate, includeInactive: true }).catch(() => []);
    const allowedAreas = new Set(facilityKeys.map(contactAreaForSource).filter(Boolean));
    const areaContacts = datedExtract.contacts.filter((contact) => allowedAreas.has(contact.area));
    return {
      status: "available",
      revision: String(row.id || ""),
      sourceId,
      sourceDate: datedExtract.sourceDate,
      providerModifiedAt: extract.providerModifiedAt || String(row.provider_modified_at || ""),
      receivedAt: String(row.received_at || ""),
      contacts: isNightCarryover ? areaContacts : contactsAfterShiftChange(areaContacts, { date }),
      resolutions,
    };
  } catch (error) {
    console.warn("MMC contact allocation is unavailable", error);
    return { status: "unavailable", reason: "load-error" };
  }
}

function sanitizeFindmyshiftHistoricalRange(value) {
  if (!value || typeof value !== "object") return null;
  const from = String(value.from || "").trim();
  const to = String(value.to || "").trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || from > to) return null;
  const durationDays = Math.round((new Date(`${to}T00:00:00Z`).getTime() - new Date(`${from}T00:00:00Z`).getTime()) / 86_400_000) + 1;
  return durationDays > 0 && durationDays <= 100 ? { from, to } : null;
}

export function validateDerivedCalendarPayload(doctors, eventsByDoctor, options = {}) {
  const phase = String(options.phase || "complete").toLowerCase();
  const safeDoctors = Array.isArray(doctors) ? doctors.filter((doctor) => doctor?.key) : [];
  const maximumDoctors = Math.max(1, Math.min(Number(options.maximumDoctors || 512), 512));
  const maximumEvents = Math.max(1, Math.min(Number(options.maximumEvents || 25000), 25000));
  const maximumIssues = Math.max(1, Math.min(Number(options.maximumIssues || 5000), 5000));
  if (phase === "finish") return "";
  if (!safeDoctors.length) {
    return "Roster indexing produced no doctors. The uploaded file was not saved to D1.";
  }
  if (safeDoctors.length > maximumDoctors) {
    return `Roster indexing produced ${safeDoctors.length} doctors, above the ${maximumDoctors}-doctor safety limit.`;
  }
  const eventCount = safeDoctors.reduce((count, doctor) => (
    count + (Array.isArray(eventsByDoctor?.[doctor.key]) ? eventsByDoctor[doctor.key].length : 0)
  ), 0);
  const issueCount = Object.values(options.issuesByDoctor || {}).reduce((count, issues) => count + (Array.isArray(issues) ? issues.length : 0), 0);
  if (eventCount > maximumEvents) return `Roster indexing produced ${eventCount} events, above the ${maximumEvents}-event safety limit.`;
  if (issueCount > maximumIssues) return `Roster indexing produced ${issueCount} issues, above the ${maximumIssues}-issue safety limit.`;
  if (phase === "start") return "";
  if (!eventCount) {
    return phase === "events"
      ? "Roster event chunk was empty. The uploaded file was not saved to D1."
      : "Roster indexing produced no events. The uploaded file was not saved to D1.";
  }
  if (phase === "events") return "";
  if (eventCount < safeDoctors.length) {
    return `Roster indexing produced only ${eventCount} events for ${safeDoctors.length} doctors. The uploaded file was not saved to D1.`;
  }
  return "";
}

async function loadDoctorProfileState(store, db, profileId) {
  return sanitizeDoctorProfile(await loadDoctorProfileMirror(db, profileId).catch(() => null));
}


function roleForEmail(email) {
  return email === CREATOR_EMAIL ? "creator" : "user";
}

async function loadOrCreateD1Account(db, email, password, options = {}) {
  const mode = options.mode || "login";
  const realName = String(options.realName || "").trim();
  const existing = await loadAccountMirror(db, email);
  if (!existing) {
    if(options.secureAuthentication)throw new AuthenticationError("auth-upgrade-required","Please use the updated sign-in.",409);
    const canBootstrapCreator = email === CREATOR_EMAIL && mode === "login";
    if (!canBootstrapCreator && (mode !== "create" || !realName)) {
      throw new Error("Account not found. Create an account first.");
    }
    const passwordRecord = await hashPassword(password);
    const now = new Date().toISOString();
    const record = {
      email,
      realName: realName || (email === CREATOR_EMAIL ? "Richard Haydon" : ""),
      role: roleForEmail(email),
      ...passwordRecord,
      state: sanitizeState(null),
      claims: [],
      adminIssues: [],
      localParserExtensions: [],
      facilityOverviewEnabled: roleForEmail(email) === "creator",
      nonClinical: options.nonClinical === true,
      directorViewEnabled: options.directorViewEnabled === true,
      subscriptionToken: randomSubscriptionToken(),
      createdAt: now,
      updatedAt: now,
    };
    await upsertAccountMirror(db, record);
    return {
      created: true,
      role: record.role,
      realName: record.realName,
      state: record.state,
      record,
    };
  }
  if (mode === "create") {
    throw new Error("An account already exists for that email. Use log in.");
  }
  if (!existing.passwordHash || !existing.passwordSalt) {
    // A blank legacy hash may mean authentication has migrated. It must never
    // permit an arbitrary submitted password to become the account password.
    // Uninitialized legacy accounts need a reviewed invite/recovery instead.
    if(options.secureAuthentication)throw new AuthenticationError("auth-upgrade-required","Please use the updated sign-in.",409);
    throw new Error("Incorrect password.");
  }
  if(options.secureAuthentication)await requireLegacyCredentialNotPending(db,email);
  const ok = await verifyPassword(password, existing.passwordSalt, existing.passwordHash);
  if (!ok) {
    throw new Error("Incorrect password.");
  }
  let updated = existing;
  if (realName && !existing.realName) {
    updated = {
      ...existing,
      realName,
      updatedAt: new Date().toISOString(),
    };
    await upsertAccountMirror(db, updated, { preserveExistingState: false });
  }
  return {
    created: false,
    role: updated.role || roleForEmail(email),
    realName: updated.realName || "",
    state: sanitizeState(updated.state),
    record: updated,
  };
}

async function verifyD1Account(db, email, password, options = {}) {
  const record = await loadAccountMirror(db, email);
  if (!record?.passwordHash || !record?.passwordSalt) {
    if(options.secureAuthentication)throw new AuthenticationError(record?'auth-upgrade-required':'invalid-credentials',record?'Please use the updated sign-in.':'Check your email and password.',record?409:401);
    throw new Error("Account not found.");
  }
  if(options.secureAuthentication)await requireLegacyCredentialNotPending(db,email);
  const ok = await verifyPassword(password, record.passwordSalt, record.passwordHash);
  if (!ok) {
    if(options.secureAuthentication)throw new AuthenticationError('invalid-credentials','Check your email and password.',401);
    throw new Error("Incorrect password.");
  }
  return {
    record,
    role: record.role || roleForEmail(email),
  };
}

async function listD1Users(db, options = {}) {
  const records = await listAccountMirrors(db);
  const globalParserExtensions = sanitizeParserExtensionRules(options.globalParserExtensions);
  const users = [];
  for (const record of records) {
    users.push(await userSummaryFromRecord(record.email, record, { db, globalParserExtensions }));
  }
  return users.sort((a, b) => a.email.localeCompare(b.email));
}

async function calendarStoreStatus(store, db, options = {}) {
  const expectedFileIds = sanitizeRepositoryFileIds(options.expectedFileIds).slice(0, 100);
  const summaries = await queryRosterFileStatusSummaries(db, { expectedFileIds, limit: 100 });
  const rosterSources = await listRosterSources(db, { limit: 16 }).catch(() => []);
  const syncRuns = await listLatestRosterSyncRuns(db, rosterSources.map((source) => source.id)).catch(() => []);
  const latestDispatch = await loadLatestRosterDispatch(db).catch(() => null);
  const selectedDoctorKey = normalizeRosterName(options.doctorKey || "");
  const files = summaries.map((file) => ({
    ...file,
    addedAt: file.uploadedAt,
    selectedDoctorEventCount: null,
    selectedDoctor: null,
    retainedSourceOnly: file.derivedState === "retained",
    status: file.derivedState === "retained"
      ? "retained"
      : file.derivedState !== "ready" || file.eventCount <= 0
      ? "missing"
      : file.expectedDoctors > 0 && file.indexedDoctors < file.expectedDoctors
        ? "partial"
        : "populated",
  }));
  const populated = files.filter((file) => file.status === "populated").length;
  const partial = files.filter((file) => file.status === "partial").length;
  const expectedFiles = summarizeExpectedRosterFiles(files, expectedFileIds);
  const statusRevision = await sha256(files.map((file) => `${file.id}:${file.statusRevision}`).sort().join("|") || "empty-roster-status");
  return {
    total: files.length,
    populated,
    partial,
    remaining: Math.max(0, files.length - populated),
    eventCount: files.reduce((total, file) => total + file.eventCount, 0),
    selectedDoctorKey,
    selectedDoctorEventCount: null,
    selectedDoctorFiles: [],
    statusRevision,
    unchanged: Boolean(options.statusRevision && options.statusRevision === statusRevision),
    rosterSourceStatuses: rosterSourceStatuses(files, rosterSources, syncRuns, latestDispatch),
    expectedFiles,
    nextFile: files.find((file) => file.status !== "populated") || null,
    files,
  };
}

function rosterSourceStatuses(files = [], storedSources = [], syncRuns = [], latestDispatch = null) {
  const sourcesById = new Map((storedSources || []).map((source) => [source.id, source]));
  const sourceFiles = new Map();
  for (const file of files || []) {
    const sourceId = String(file.sourceId || "").trim();
    if (!sourceId) continue;
    if (!sourceFiles.has(sourceId)) sourceFiles.set(sourceId, []);
    sourceFiles.get(sourceId).push(file);
  }
  const latestRunBySource = new Map();
  for (const run of syncRuns || []) {
    if (run?.status === "superseded") continue;
    if (run?.sourceId && !latestRunBySource.has(run.sourceId)) latestRunBySource.set(run.sourceId, run);
  }
  const automated = Object.entries(AUTOMATION_SOURCES).map(([id, definition]) => {
    const source = sourcesById.get(id);
    const activeFiles = activeSourceFiles(sourceFiles.get(id));
    const activeFile = findActiveSourceFile(activeFiles, source?.activeFileId);
    const latestRun = latestRunBySource.get(id) || null;
    const recentRuns = (syncRuns || [])
      .filter((run) => run?.sourceId === id && run?.status !== "superseded")
      .slice(0, 24)
      .map((run) => ({
        id: String(run.id || ""),
        status: String(run.status || ""),
        message: String(run.message || ""),
      }));
    const pendingState = ["queued", "processing"].includes(latestRun?.status) ? latestRun.status : "";
    // A source-level failure can occur before a sync run exists (for example,
    // when a provider report is rejected as ambiguous).  It must remain
    // visible to creators even if the most recent historical queue run was a
    // success whose derived data has since been removed.
    const failed = Boolean(String(source?.lastError || "").trim())
      && (!source?.lastSuccessAt || latestRun?.status === "failed"
        && String(latestRun.completedAt || latestRun.startedAt) >= String(source.lastSuccessAt));
    return {
      id,
      label: definition.label,
      provider: definition.provider,
      sourceType: definition.sourceType,
      mode: "automated",
      state: !source ? "not-configured" : pendingState || (failed ? "failed" : source.lastSuccessAt ? "received" : "waiting"),
      providerVersion: String(source?.providerVersion || latestRun?.providerVersion || ""),
      providerModifiedAt: String(source?.providerModifiedAt || ""),
      lastReceivedAt: String(source?.lastCheckedAt || ""),
      lastSuccessAt: String(source?.lastSuccessAt || ""),
      lastError: failed ? String(source?.lastError || latestRun?.message || "") : "",
      activeFileId: String(source?.activeFileId || activeFile?.id || ""),
      activeFileName: String(activeFile?.name || ""),
      activeFileNames: activeFiles.map((file) => String(file.name || "")).filter(Boolean),
      latestRun: latestRun ? {
        status: latestRun.status,
        startedAt: latestRun.startedAt,
        completedAt: latestRun.completedAt,
        fileId: latestRun.fileId,
        message: latestRun.message,
        doctorCount: latestRun.doctorCount,
        eventCount: latestRun.eventCount,
      } : null,
      recentRuns,
      processorDispatch: pendingState ? latestDispatch : null,
    };
  });
  const caseyFiles = (files || []).filter((file) => file.sourceType === "casey" && file.active !== false);
  const latestCasey = [...caseyFiles].sort((left, right) => String(right.uploadedAt || right.addedAt || "").localeCompare(String(left.uploadedAt || left.addedAt || "")))[0] || null;
  return [...automated, {
    id: "casey-manual",
    label: "Casey",
    provider: "manual",
    sourceType: "casey",
    mode: "manual",
    state: latestCasey ? "manual-current" : "manual-missing",
    providerVersion: "",
    providerModifiedAt: "",
    lastReceivedAt: "",
    lastSuccessAt: String(latestCasey?.uploadedAt || latestCasey?.addedAt || ""),
    lastError: "",
    activeFileId: String(latestCasey?.id || ""),
    activeFileName: String(latestCasey?.name || ""),
    latestRun: null,
  }];
}

function findActiveSourceFile(files = [], activeFileId = "") {
  const activeId = String(activeFileId || "").trim();
  const active = (files || []).filter((file) => file?.active !== false);
  return active.find((file) => file.id === activeId)
    || [...active].sort((left, right) => String(right.uploadedAt || right.addedAt || "").localeCompare(String(left.uploadedAt || left.addedAt || "")))[0]
    || null;
}

function activeSourceFiles(files = []) {
  return [...(files || [])]
    .filter((file) => file?.active !== false)
    .sort((left, right) => {
      const leftNamedDate = rosterFileNameDate(left?.name);
      const rightNamedDate = rosterFileNameDate(right?.name);
      if (leftNamedDate !== rightNamedDate) return rightNamedDate.localeCompare(leftNamedDate);
      return String(right?.uploadedAt || right?.addedAt || "").localeCompare(String(left?.uploadedAt || left?.addedAt || ""));
    });
}

function summarizeExpectedRosterFiles(allFiles = [], expectedFileIds = []) {
  const expectedIds = sanitizeRepositoryFileIds(expectedFileIds);
  const filesById = new Map((allFiles || []).map((file) => [file.id, file]));
  const persistedFileIds = expectedIds.filter((id) => filesById.has(id));
  const populatedFileIds = persistedFileIds.filter((id) => Number(filesById.get(id)?.eventCount || 0) > 0);
  const activeFileIds = populatedFileIds.filter((id) => filesById.get(id)?.active !== false);
  return {
    expectedCount: expectedIds.length,
    expectedFileIds: expectedIds,
    persistedCount: persistedFileIds.length,
    populatedCount: populatedFileIds.length,
    activeCount: activeFileIds.length,
    persistedFileIds,
    populatedFileIds,
    activeFileIds,
    missingFileIds: expectedIds.filter((id) => !filesById.has(id)),
  };
}

export async function reconcileRosterFileSupersession(db, savedFile = {}, options = {}) {
  if (!db?.prepare) return { deactivated: [], ambiguous: [] };
  const files = (await queryRosterFileRanges(db, { includeInactive: false }).catch(() => []))
    .filter((file) => file.active && file.eventCount > 0 && file.startDate && file.endDate);
  const savedId = String(savedFile?.id || "").trim();
  const savedSourceType = String(savedFile?.sourceType || "").toLowerCase();
  const savedSourceId = String(savedFile?.sourceId || "").trim();
  const saved = files.find((file) => file.id === savedId) || null;
  if (saved && savedSourceId) {
    return await reconcileAuthoritativeAutomatedRoster(db, saved, files);
  }
  if (saved && !savedSourceId) {
    const automatedOverlaps = files.filter((file) => (
      file.id !== saved.id
      && file.sourceType === saved.sourceType
      && file.sourceId
      && dateRangesOverlap(file, saved)
    ));
    if (automatedOverlaps.length) {
      const reconciled = [];
      let savedTrimmed = false;
      for (const automatic of automatedOverlaps) {
        const automaticRange = authoritativeRosterRange(automatic);
        const trimmed = await trimDerivedRosterFileOverlap(db, saved.id, automaticRange.startDate, automaticRange.endDate);
        savedTrimmed = savedTrimmed || trimmed.removedEvents > 0;
        reconciled.push(authoritativeReconciliationSummary(saved, automatic, trimmed));
        if (trimmed.deleted) break;
      }
      return { deactivated: [], ambiguous: [], reconciled, savedTrimmed };
    }
  }
  const affected = files.filter((file) => !savedId || file.id === savedId || (
    file.sourceType === savedSourceType
    && (!savedSourceId || !file.sourceId || file.sourceId === savedSourceId)
  ));
  const deactivated = [];
  const ambiguous = [];
  for (let leftIndex = 0; leftIndex < affected.length; leftIndex += 1) {
    for (let rightIndex = leftIndex + 1; rightIndex < affected.length; rightIndex += 1) {
      const left = affected[leftIndex];
      const right = affected[rightIndex];
      if (
        left.sourceType !== right.sourceType
        || !sameSupersessionSource(left, right)
        || !sameRosterRevisionSlot(left, right)
        || !dateRangesOverlap(left, right)
      ) continue;
      const winner = chooseLatestRosterFile(left, right);
      if (!winner) {
        ambiguous.push({ left, right });
        continue;
      }
      const loser = winner.id === left.id ? right : left;
      if (deactivated.some((file) => file.id === loser.id)) continue;
      await setDerivedRosterFileActive(db, loser.id, false);
      deactivated.push(loser);
    }
  }
  if (ambiguous.length) {
    await reportSupersessionAmbiguity(db, ambiguous, options.uploaderEmail || "");
  }
  return {
    deactivated: deactivated.map((file) => ({ id: file.id, name: file.name, sourceType: file.sourceType })),
    ambiguous: ambiguous.map(({ left, right }) => ({
      sourceType: left.sourceType,
      files: [left, right].map((file) => ({ id: file.id, name: file.name, startDate: file.startDate, endDate: file.endDate })),
    })),
  };
}

export async function reconcileRosterFileSupersessionAndRefresh(context, savedFile = {}, options = {}) {
  const result = await reconcileRosterFileSupersession(context?.env?.ROSTER_DB, savedFile, options);
  const changed = Boolean(
    result?.deactivated?.length
    || result?.reconciled?.some((entry) => entry?.deleted || Number(entry?.removedEvents || 0) > 0)
  );
  if (changed) {
    await refreshCanonicalDoctors(context.env.ROSTER_DB);
    scheduleSnapshotWarmupForSourceTypes(
      context,
      [String(savedFile?.sourceType || "").toLowerCase()].filter(Boolean),
      { reason: options.reason || "reconcileRosterFileSupersession" },
    );
  }
  return result;
}

async function reconcileAuthoritativeAutomatedRoster(db, saved, files = []) {
  const reconciled = [];
  let savedTrimmed = false;
  for (const candidate of files) {
    if (
      candidate.id === saved.id
      || candidate.sourceType !== saved.sourceType
      || !dateRangesOverlap(candidate, saved)
      || (candidate.sourceId && candidate.sourceId !== saved.sourceId)
    ) continue;
    if (!candidate.sourceId) {
      const savedRange = authoritativeRosterRange(saved);
      const trimmed = await trimDerivedRosterFileOverlap(
        db,
        candidate.id,
        savedRange.startDate,
        savedRange.endDate,
      );
      reconciled.push(authoritativeReconciliationSummary(candidate, saved, trimmed));
      continue;
    }
    const winner = chooseLatestRosterFile(saved, candidate) || saved;
    const loser = winner.id === saved.id ? candidate : saved;
    const winnerRange = authoritativeRosterRange(winner);
    const trimmed = await trimDerivedRosterFileOverlap(
      db,
      loser.id,
      winnerRange.startDate,
      winnerRange.endDate,
    );
    savedTrimmed = savedTrimmed || (loser.id === saved.id && trimmed.removedEvents > 0);
    reconciled.push(authoritativeReconciliationSummary(loser, winner, trimmed));
    if (loser.id === saved.id) break;
  }
  return { deactivated: [], ambiguous: [], reconciled, savedTrimmed };
}

function authoritativeReconciliationSummary(deprecated, authoritative, trimmed) {
  return {
    deprecatedFileId: deprecated.id,
    authoritativeFileId: authoritative.id,
    removedEvents: Number(trimmed?.removedEvents || 0),
    remainingEvents: Number(trimmed?.remainingEvents || 0),
    deleted: trimmed?.deleted === true,
    reason: "automated-source-replaced-overlap",
  };
}

function sameSupersessionSource(left, right) {
  const leftId = String(left?.sourceId || "").trim();
  const rightId = String(right?.sourceId || "").trim();
  return !leftId || !rightId || leftId === rightId;
}

function sameRosterRevisionSlot(left, right) {
  const leftTerm = rosterFileTermSlot(left?.name);
  const rightTerm = rosterFileTermSlot(right?.name);
  if (!leftTerm && !rightTerm) return true;
  return Boolean(leftTerm && rightTerm && leftTerm === rightTerm);
}

function rosterFileTermSlot(name = "") {
  const match = String(name || "").match(/term\s*([1-4])\D+(\d{4})/i);
  return match ? `${match[2]}-term-${match[1]}` : "";
}

function dateRangesOverlap(left, right) {
  const leftRange = authoritativeRosterRange(left);
  const rightRange = authoritativeRosterRange(right);
  return leftRange.startDate <= rightRange.endDate && rightRange.startDate <= leftRange.endDate;
}

function chooseLatestRosterFile(left, right) {
  if (Number(left.lastModified || 0) && Number(right.lastModified || 0) && Number(left.lastModified) !== Number(right.lastModified)) {
    return Number(left.lastModified) > Number(right.lastModified) ? left : right;
  }
  const leftNamedDate = rosterFileNameDate(left.name);
  const rightNamedDate = rosterFileNameDate(right.name);
  if (leftNamedDate && rightNamedDate && leftNamedDate !== rightNamedDate) {
    return leftNamedDate > rightNamedDate ? left : right;
  }
  // An upload timestamp is only a trustworthy tie-breaker for two revisions
  // from the same automated source. Manual uploads acquire a timestamp as they
  // arrive, so using it would silently discard one of two otherwise identical
  // rosters merely because it was saved a few milliseconds earlier.
  const leftSourceId = String(left.sourceId || "").trim();
  const rightSourceId = String(right.sourceId || "").trim();
  if (leftSourceId !== rightSourceId && Boolean(leftSourceId) !== Boolean(rightSourceId) && sameRosterCoverage(left, right)) {
    return leftSourceId ? left : right;
  }
  if (leftSourceId && leftSourceId === rightSourceId) {
    const leftImportedAt = String(left.uploadedAt || left.addedAt || "");
    const rightImportedAt = String(right.uploadedAt || right.addedAt || "");
    if (leftImportedAt && rightImportedAt && leftImportedAt !== rightImportedAt) {
      return leftImportedAt > rightImportedAt ? left : right;
    }
  }
  return null;
}

function sameRosterCoverage(left, right) {
  const leftRange = authoritativeRosterRange(left);
  const rightRange = authoritativeRosterRange(right);
  return leftRange.startDate === rightRange.startDate && leftRange.endDate === rightRange.endDate;
}

function rosterFileNameDate(name = "") {
  const range = rosterFileNameRange(name);
  if (range) return range.endDate;
  const value = String(name || "");
  const termMatch = value.match(/term\s*([1-4])\D+(\d{4})/i);
  if (termMatch) return `${termMatch[2]}-${String(Number(termMatch[1]) * 3).padStart(2, "0")}-01`;
  return "";
}

function authoritativeRosterRange(file = {}) {
  return rosterFileNameRange(file.name) || {
    startDate: String(file.startDate || ""),
    endDate: String(file.coverageEndDate || file.endDate || ""),
  };
}

function rosterFileNameRange(name = "") {
  const value = String(name || "");
  const australian = value.match(/(\d{2})[-_](\d{2})[-_](\d{4}).*?(?:to|_to_).*?(\d{2})[-_](\d{2})[-_](\d{4})/i);
  if (australian) {
    return {
      startDate: `${australian[3]}-${australian[2]}-${australian[1]}`,
      endDate: `${australian[6]}-${australian[5]}-${australian[4]}`,
    };
  }
  const iso = value.match(/(20\d{2})[-_](\d{2})[-_](\d{2}).*?(?:to|_to_).*?(20\d{2})[-_](\d{2})[-_](\d{2})/i);
  if (iso) {
    return {
      startDate: `${iso[1]}-${iso[2]}-${iso[3]}`,
      endDate: `${iso[4]}-${iso[5]}-${iso[6]}`,
    };
  }
  return null;
}

async function reportSupersessionAmbiguity(db, ambiguousPairs = [], uploaderEmail = "") {
  const creator = await loadAccountMirror(db, CREATOR_EMAIL).catch(() => null);
  if (!creator) return;
  const now = new Date().toISOString();
  const issues = ambiguousPairs.map(({ left, right }) => ({
    id: `supersession:${left.sourceType}:${left.id}:${right.id}`,
    message: `Could not determine the latest ${left.sourceType.toUpperCase()} roster between ${left.name} and ${right.name}.`,
    source: left.sourceType.toUpperCase(),
    seniority: "Unknown",
    rawValue: `Roster supersession review: ${left.name} vs ${right.name}`,
    fingerprint: `${left.sourceType.toUpperCase()}::Unknown::Roster supersession review::${left.id}::${right.id}`,
    firstSeenAt: now,
    lastSeenAt: now,
    count: 1,
  }));
  await upsertAccountMirror(db, {
    ...creator,
    adminIssues: mergeAdminIssues(creator.adminIssues, issues),
    updatedAt: now,
  });
}

function manualRosterClaimIssue(record, claim) {
  const now = new Date().toISOString();
  const displayName = String(claim?.displayName || claim?.key || "").trim();
  const source = String(claim?.sourceType || "").toUpperCase() || "MMC";
  const accountName = String(record?.realName || record?.email || "").trim();
  return {
    id: `identity-claim:${normalizeEmail(record?.email)}:${claim?.sourceType || ""}:${claim?.key || ""}`,
    message: `${accountName || record?.email || "User"} manually linked roster name ${displayName || claim?.key || "Unknown"}.`,
    source,
    seniority: "Unknown",
    rawValue: `Manual roster claim review: ${accountName || record?.email || ""} -> ${displayName || claim?.key || ""}`,
    fingerprint: `${source}::Unknown::Manual roster claim review::${normalizeEmail(record?.email)}::${claim?.sourceType || ""}:${claim?.key || ""}`,
    firstSeenAt: now,
    lastSeenAt: now,
    count: 1,
  };
}

async function userSummaryFromRecord(email, record, options = {}) {
  const claims = sanitizeClaims(record?.claims);
  const rosterLinks = sanitizeClaims(options.rosterLinks ?? (options.identityReviewEnabled === true
    ? await accountIdentityAliases(options.db, email, claims) : claims));
  const defaultDoctorKey = canonicalDefaultDoctorKeyForAccount({
    role: record?.role || roleForEmail(email),
    claims,
    state: sanitizeState(record?.state),
  });
  const adminIssues = filterResolvedAdminIssuesForSummary(record, options.globalParserExtensions);
  const seniorities = publishedClaimSeniorities(rosterLinks, options.publishedDoctors || []);
  return {
    email,
    realName: String(record?.realName || "").trim(),
    role: record?.role || roleForEmail(email),
    sites: [...new Set(rosterLinks.map((claim) => claim.sourceType.toUpperCase()))].sort(),
    seniorities,
    claims,
    rosterLinks,
    insightsEnabled: insightsEnabledForRecord(record),
    facilityOverviewEnabled: facilityOverviewEnabledForRecord(record),
    nonClinical: record.nonClinical === true,
    directorViewEnabled: directorViewEnabledForRecord(record),
    adminIssues,
    issuesCount: adminIssues.length,
    defaultDoctorKey,
    createdAt: record?.createdAt || "",
    updatedAt: record?.updatedAt || "",
  };
}

function filterResolvedAdminIssuesForSummary(record, globalParserExtensions = {}) {
  const existingIssues = sanitizeAdminIssues(record?.adminIssues);
  if (!existingIssues.length) return [];
  const ruleSets = mergeParserExtensionSets(
    sanitizeParserExtensionRules(globalParserExtensions),
    sanitizeParserExtensionRules(record?.localParserExtensions),
  );
  return existingIssues.filter((issue) => !isSystemRosterReviewNotice(issue) && !isIssueResolvedByRuleSets(issue, ruleSets));
}

// Supersession notices are system-level diagnostics. They must never be
// presented as a clinical shift-code error or offered for parser-rule edits.
function isSystemRosterReviewNotice(issue) {
  return /^roster\s+supersession\s+review\s*:/i.test(String(issue?.rawValue || "").trim());
}

function isIssueResolvedByRuleSets(issue, ruleSets = {}) {
  const source = sanitizeIssueSource(issue?.source);
  const seniority = sanitizeRuleSeniority(issue?.seniority);
  const code = parserRuleCodeForIssue(issue);
  if (!source || !code) return false;
  if (isIgnoredRosterIssueValue(source, issue?.rawValue || code, seniority)) return true;
  if (isKnownResolvedShiftCodeValue(source, issue?.rawValue || code)) return true;
  const sourceRules = ruleSets[source.toLowerCase()] || [];
  if (seniority === "Unknown") {
    return sourceRules.some((rule) => rule.source === source && rule.code === code);
  }
  return sourceRules.some((rule) => rule.source === source && rule.seniority === seniority && rule.code === code);
}

function insightsEnabledForRecord(record) {
  const role = record?.role || roleForEmail(normalizeEmail(record?.email));
  if (role === "creator" || role === "owner") return true;
  return record?.insightsEnabled === true;
}

function facilityOverviewEnabledForRecord(record) {
  const role = record?.role || roleForEmail(normalizeEmail(record?.email));
  if (role === "creator" || role === "owner") return true;
  return record?.facilityOverviewEnabled === true || record?.directorViewEnabled === true;
}

function facilityOverviewAccessDeniedResponse(access = null) {
  if (access?.preparing === true) {
    return Response.json({ error: "At a glance access is being prepared.", facilityOverviewAccess: access, unavailable: true, preparing: true }, {
      status: 503,
      headers: { "Retry-After": "60" },
    });
  }
  return Response.json({ error: "At a glance is not available for this site.", facilityOverviewAccess: access }, { status: 403 });
}

function facilityOverviewPreparingResponse(payload = {}) {
  return Response.json({ ok: false, unavailable: true, preparing: true, ...payload }, {
    status: 503,
    headers: { "Retry-After": "60" },
  });
}

function constrainFacilityOverviewSourceTypes(access, requested = []) {
  if (access?.mode !== "all") return facilityAccessKeys(access).map(key => key.toLowerCase());
  return sanitizeSourceTypes(requested);
}

function facilityAccessMaterializedForRecords(env, actorRecord, subjectRecord = actorRecord) {
  return facilityLegacyReadsPaused(env) || facilityRolloutCohortEligible(env, {
    actorRole: actorRecord?.role || roleForEmail(actorRecord?.email),
    actorEmail: actorRecord?.email || "",
    subjectEmail: subjectRecord?.email || "",
  });
}

function facilityOverviewMaintenanceForRecords(env, actorRecord, subjectRecord = actorRecord) {
  return facilityOverviewMaintenanceForViewer(env, {
    actorRole: actorRecord?.role || roleForEmail(actorRecord?.email),
    actorEmail: actorRecord?.email || "",
    subjectEmail: subjectRecord?.email || "",
  });
}

function facilityOverviewEventSource(event) {
  return sanitizeSourceTypes([event?.sourceType || event?.source || event?.facilityKey])[0] || "";
}

function facilityOverviewEventDoctorKey(event) {
  return normalizeRosterName(event?.doctorKey || event?.doctor?.key || event?.doctor || "");
}

function facilityOverviewEventSeniority(event) {
  return String(event?.seniority || "").trim().toUpperCase();
}

export async function resolveFacilityOverviewAccess(db, record, options = {}) {
  const startedAt = Date.now();
  const role = record?.role || roleForEmail(normalizeEmail(record?.email));
  const today = String(options.today || australianDateKey()).slice(0, 10);
  const accessExpiresAt = new Date(Math.floor(Date.now() / (15 * 60 * 1000)) * (15 * 60 * 1000) + (15 * 60 * 1000)).toISOString();
  if (!facilityOverviewEnabledForRecord({ ...record, role })) {
    return { mode: "denied", isSms: false, workingToday: false, facilityKey: "", today, lookupMs: Date.now() - startedAt };
  }
  if (role === "creator" || role === "owner" || record?.nonClinical === true) {
    return { mode: "all", isSms: true, workingToday: false, facilityKey: "", today, expiresAt: accessExpiresAt, lookupMs: Date.now() - startedAt };
  }
  const claims = sanitizeClaims(record?.claims);
  if (!claims.length) return { mode: "denied", isSms: false, workingToday: false, facilityKey: "", today, lookupMs: Date.now() - startedAt };
  const term = facilityOverviewTermRange(today);
  if ((options.materializedOnly === true || db?.prepare) && !Array.isArray(options.events)) {
    return resolveMaterializedFacilityOverviewAccess(db, record, claims, term, {
      ...options,
      today,
      startedAt,
    });
  }
  const claimPairs = new Set(claims.map((claim) => `${claim.sourceType}|${normalizeRosterName(claim.key)}`));
  const accessEvents = Array.isArray(options.events)
    ? options.events
    : await queryFacilityOverviewAccessEvents(db, claims.map((claim) => claim.key), { startDate: term.startDate, endDate: term.endDate });
  const events = accessEvents
    .filter((event) => {
      const sourceType = facilityOverviewEventSource(event);
      return claimPairs.has(`${sourceType}|${facilityOverviewEventDoctorKey(event)}`)
        && String(event.start || "").slice(0,10) <= term.endDate
        && String(event.end || event.start || "").slice(0,10) >= term.startDate
        && isFacilityOverviewWorkingEvent(event, { facilityKey: sourceType, includeClinicalSupport: true });
    });
  const occursOnDate = (event, date) => {
    const startDate = String(event?.start || "").slice(0, 10);
    const endDate = String(event?.end || event?.start || "").slice(0, 10);
    return Boolean(startDate && startDate <= date && (!endDate || endDate >= date));
  };
  const eventDate = (event) => String(event?.start || event?.end || "").slice(0, 10);
  const sitesFor = (items) => [...new Set(items.map(facilityOverviewEventSource).filter(Boolean))];
  const todayEvents = events.filter((event) => occursOnDate(event, today));
  const workingToday = todayEvents.length > 0;
  let preferredSites = sitesFor(todayEvents);
  if (preferredSites.length !== 1) {
    const weekStart = isoDateKey(addUtcDays(today, -((new Date(`${today}T00:00:00Z`).getUTCDay() + 6) % 7)));
    const weekEnd = isoDateKey(addUtcDays(weekStart, 6));
    preferredSites = sitesFor(events.filter((event) => eventDate(event) >= weekStart && eventDate(event) <= weekEnd));
  }
  if (preferredSites.length !== 1) {
    const nextDate = events.map(eventDate).filter((date) => date >= today).sort()[0] || "";
    preferredSites = nextDate ? sitesFor(events.filter((event) => eventDate(event) === nextDate)) : [];
  }
  const preferredFacilityKey = preferredSites.length === 1 ? preferredSites[0].toUpperCase() : "";
  const isSms = events.some((event) => isAllSiteSeniority(facilityOverviewEventSeniority(event)));
  if (isSms) return { mode: "all", isSms: true, workingToday, facilityKey: "", preferredFacilityKey, today, expiresAt: accessExpiresAt, version: FACILITY_ACCESS_VERSION, lookupMs: Date.now() - startedAt };

  const scope = restrictedFacilityScope(sitesFor(events));
  return {
    ...scope,
    version: FACILITY_ACCESS_VERSION,
    canSearchHistory: true,
    expiresAt: accessExpiresAt,
    preferredFacilityKey,
    isSms: false,
    workingToday,
    today,
    termStart: term.startDate,
    termEnd: term.endDate,
    lookupMs: Date.now() - startedAt,
  };
}

async function resolveMaterializedFacilityOverviewAccess(db, record, claims, term, options = {}) {
  const today = options.today;
  const startedAt = options.startedAt || Date.now();
  const email = normalizeEmail(record?.email);
  if (!db?.prepare || !email) return facilityAccessPreparing(today, startedAt);
  const claimPairs = [...new Map(claims.map((claim) => {
    const sourceType = sanitizeSourceTypes([claim.sourceType])[0] || "";
    const doctorKey = normalizeRosterName(claim.key);
    return [`${sourceType}|${doctorKey}`, { sourceType, doctorKey }];
  })).values()].filter((claim) => claim.sourceType && claim.doctorKey);
  if (!claimPairs.length) return facilityAccessPreparing(today, startedAt);
  const subjectRevision = await sha256(JSON.stringify({
    version: FACILITY_ACCESS_VERSION,
    presenceEvidence: 'active-file-events-v1',
    email,
    enabled: facilityOverviewEnabledForRecord(record),
    nonClinical: record?.nonClinical === true,
    role: record?.role || roleForEmail(email),
    claims: claimPairs.map((claim) => `${claim.sourceType}|${claim.doctorKey}`).sort(),
  }));
  const now = options.now instanceof Date ? options.now : new Date(options.now || Date.now());
  const nowIso = now.toISOString();
  const cached = await db.prepare(`
    SELECT access_json, expires_at FROM facility_access_sessions
    WHERE subject_email = ? AND access_date = ? AND subject_revision = ? AND expires_at > ?
  `).bind(email, today, subjectRevision, nowIso).first();
  if (cached?.access_json) {
    try {
      const access = JSON.parse(cached.access_json);
      return { ...access, cache: "hit", expiresAt: String(cached.expires_at || ""), lookupMs: Date.now() - startedAt };
    } catch {}
  }

  const contributions = [];
  const smsMemberships = [];
  const todayPresence = [];
  for (const claim of claimPairs) {
    const [staffRows, smsRow, presenceRow] = await Promise.all([
      db.prepare(`
        SELECT c.source_type, c.doctor_key,
          COALESCE((SELECT CASE WHEN o.use_roster_seniority = 0 THEN o.seniority ELSE c.seniority END
            FROM facility_staff_seniority_overrides o WHERE o.source_type = c.source_type
            AND o.doctor_key = c.doctor_key AND o.active = 1 AND o.term_start <= c.term_start
            ORDER BY o.term_start DESC LIMIT 1), c.seniority) AS seniority
        FROM facility_term_staff_contributions c
        INNER JOIN roster_files f ON f.id = c.file_id
        WHERE f.active = 1 AND c.source_type = ? AND c.term_start = ? AND c.doctor_key = ?
        LIMIT 4
      `).bind(claim.sourceType, term.startDate, claim.doctorKey).all(),
      db.prepare(`
        SELECT identity.source_type, identity.doctor_key,
          COALESCE(CASE WHEN o.use_roster_seniority = 0 THEN o.seniority ELSE c.seniority END,
            c.seniority, CASE WHEN m.doctor_key IS NOT NULL THEN 'SMS' ELSE '' END) AS seniority,
          COALESCE(o.term_start, c.term_start, m.last_seen_date, '') AS evidence_date
        FROM (SELECT ? AS source_type, ? AS doctor_key) identity
        LEFT JOIN facility_sms_memberships m ON m.source_type = identity.source_type AND m.doctor_key = identity.doctor_key
          AND m.first_seen_date <= ?
        LEFT JOIN facility_term_staff_contributions c ON c.rowid = (
          SELECT recent.rowid FROM facility_term_staff_contributions recent
          INNER JOIN roster_files f ON f.id = recent.file_id AND f.active = 1
          WHERE recent.source_type = identity.source_type AND recent.doctor_key = identity.doctor_key
            AND recent.term_start <= ? ORDER BY recent.term_start DESC, recent.updated_at DESC LIMIT 1)
        LEFT JOIN facility_staff_seniority_overrides o ON o.id = (
          SELECT id FROM facility_staff_seniority_overrides
          WHERE source_type = identity.source_type AND doctor_key = identity.doctor_key
            AND active = 1 AND term_start <= ?
          ORDER BY term_start DESC LIMIT 1)
      `).bind(claim.sourceType, claim.doctorKey, today, term.startDate, term.startDate).first(),
      db.prepare(`
        SELECT e.source_type, e.doctor_key
        FROM roster_files f INDEXED BY idx_roster_files_source_active
        CROSS JOIN roster_file_coverage c ON c.file_id = f.id
        CROSS JOIN roster_events e INDEXED BY idx_roster_events_file_doctor ON e.file_id = f.id
        WHERE f.source_type = ? AND f.active = 1
          AND c.coverage_start <= ? AND c.coverage_end >= ?
          AND e.doctor_key = ? AND e.start_date <= ? AND e.end_date >= ? LIMIT 1
      `).bind(claim.sourceType, today, today, claim.doctorKey, today, today).first(),
    ]);
    contributions.push(...(staffRows.results || []));
    if (smsRow?.seniority) smsMemberships.push(smsRow);
    if (presenceRow) todayPresence.push(presenceRow);
  }
  const quarterHourMs = 15 * 60 * 1000;
  const expiresAt = new Date(Math.floor(now.getTime() / quarterHourMs) * quarterHourMs + quarterHourMs).toISOString();
  if (!contributions.length && !smsMemberships.length) {
    const preparing = { ...facilityAccessPreparing(today, startedAt), canSearchHistory: true, version: FACILITY_ACCESS_VERSION, termStart: term.startDate, termEnd: term.endDate };
    await storeFacilityAccessSession(db, {
      email, today, subjectRevision, access: preparing, expiresAt, updatedAt: nowIso,
    });
    return { ...preparing, cache: "refreshed", expiresAt };
  }
  const contributionSites = [...new Set(contributions.map((row) => String(row.source_type || "").toLowerCase()).filter(Boolean))];
  const todaySites = [...new Set(todayPresence.map((row) => String(row.source_type || "").toLowerCase()).filter(Boolean))];
  const latestEvidenceDate = smsMemberships.map(row => row.evidence_date).sort().at(-1);
  const isSms = contributions.length ? contributions.some(row => isAllSiteSeniority(row.seniority))
    : smsMemberships.some(row => row.evidence_date === latestEvidenceDate && isAllSiteSeniority(row.seniority));
  const authorisedTodaySites = isSms ? todaySites : todaySites.filter(source => contributionSites.includes(source));
  const preferredSites = authorisedTodaySites.length === 1 ? authorisedTodaySites : contributionSites.length === 1 ? contributionSites : [];
  const preferredFacilityKey = preferredSites.length === 1 ? preferredSites[0].toUpperCase() : "";
  const access = {
    ...(isSms ? { mode: "all", facilityKey: "", facilityKeys: [] } : restrictedFacilityScope(contributionSites)),
    version: FACILITY_ACCESS_VERSION,
    canSearchHistory: true,
    isSms,
    workingToday: authorisedTodaySites.length > 0,
    preferredFacilityKey,
    today,
    termStart: term.startDate,
    termEnd: term.endDate,
  };
  await storeFacilityAccessSession(db, {
    email, today, subjectRevision, access, expiresAt, updatedAt: nowIso,
  });
  return { ...access, cache: "refreshed", expiresAt, lookupMs: Date.now() - startedAt };
}

// Historical access uses verified hospital membership for each searched term,
// never the hospital a trainee happens to work at today.
export async function resolveFacilityOverviewRangeAccess(db, record, currentAccess, options = {}) {
  const { startDate, endDate } = options;
  if (!validFacilityDateRange(startDate, endDate)) return { mode: "denied", invalid: true, segments: [], sourceTypes: [] };
  if (!facilityOverviewEnabledForRecord(record)) return { mode: "denied", segments: [], sourceTypes: [] };
  if (!Array.isArray(options.sourceTypes || []) || (options.sourceTypes || []).some(source => !sanitizeSourceTypes([source]).length)) return { mode: "denied", invalid: true, segments: [], sourceTypes: [] };
  const sources = sanitizeSourceTypes(options.sourceTypes || []);
  const today = options.today || australianDateKey();
  const terms = [];
  for (let date = startDate; date <= endDate;) {
    const term = facilityOverviewTermRange(date);
    terms.push(term);
    date = nextFacilityDate(term.endDate);
  }
  const memberships = new Set();
  const evidence = [];
  if (currentAccess.mode !== "all") {
    if (!db?.prepare) return { mode: "denied", preparing: true, segments: [], sourceTypes: [] };
    const claims = sanitizeClaims(record.claims);
    if (!claims.length || claims.length > MAX_ACCOUNT_CLAIMS) return { mode: "denied", segments: [], sourceTypes: [] };
    const pairs = claims.map(() => "(c.source_type = ? AND c.doctor_key = ?)").join(" OR ");
    const rows = await db.prepare(`
      SELECT c.term_start, c.source_type, c.doctor_key, c.fact_digest, c.updated_at
      FROM facility_term_staff_contributions c
      INNER JOIN roster_files f ON f.id = c.file_id AND f.active = 1
      WHERE (${pairs}) AND c.term_start >= ? AND c.term_start <= ?
      ORDER BY c.source_type, c.doctor_key, c.term_start LIMIT 1025
    `).bind(...claims.flatMap(claim => [claim.sourceType, normalizeRosterName(claim.key)]), terms[0].startDate,
      terms.at(-1).startDate).all();
    if ((rows.results || []).length > 1024) return { mode: "denied", preparing: true, segments: [], sourceTypes: [] };
    const counts = new Map();
    for (const row of rows.results || []) {
      const identity = `${row.source_type}|${row.doctor_key}`;
      counts.set(identity, (counts.get(identity) || 0) + 1);
      if (counts.get(identity) > 64) return { mode: "denied", preparing: true, segments: [], sourceTypes: [] };
      memberships.add(`${row.source_type}|${row.term_start}`);
      evidence.push([row.source_type, row.doctor_key, row.term_start, row.fact_digest, row.updated_at]);
    }
  }
  const candidates = sources.length ? sources : currentAccess.mode === "all"
    ? (options.availableSources?.length ? options.availableSources : ["mmc", "ddh", "casey", "mch", "vhh"]) : [...new Set([...memberships].map(key => key.split("|")[0]))];
  const segments = terms.flatMap(term => candidates.filter(source => currentAccess.mode === "all" || memberships.has(`${source}|${term.startDate}`)).map(sourceType => ({
    sourceType, termStart: term.startDate,
    startDate: startDate > term.startDate ? startDate : term.startDate,
    endDate: endDate < term.endDate ? endDate : term.endDate,
  })));
  if (!segments.length || sources.some(source => !segments.some(segment => segment.sourceType === source))) {
    return { mode: "denied", segments: [], sourceTypes: [] };
  }
  return { mode: "range", segments, sourceTypes: [...new Set(segments.map(segment => segment.sourceType))].sort(),
    revision: await sha256(JSON.stringify({ version: FACILITY_ACCESS_VERSION, subject: record.email, claims: record.claims, segments, evidence })),
    expiresAt: currentAccess.expiresAt || new Date(Date.now() + 15 * 60 * 1000).toISOString() };
}

function facilityStaffDirectoryForAccess(published, access) {
  if (access.mode === "all") return published;
  return { ...published, directoryOnly: true, events: [],
    members: (published.members || []).map(member => ({ sourceType: member.sourceType, doctorKey: member.doctorKey, displayName: member.displayName, seniority: member.seniority })) };
}

function facilityOverviewOrdinaryRangeAllowed(access, startDate, endDate) {
  if (access.mode === "all") return true;
  const term = facilityOverviewTermRange(australianDateKey());
  return validFacilityDateRange(startDate, endDate) && startDate >= term.startDate && endDate <= term.endDate;
}

async function storeFacilityAccessSession(db, { email, today, subjectRevision, access, expiresAt, updatedAt }) {
  const storedAccess = { ...access };
  delete storedAccess.lookupMs;
  delete storedAccess.cache;
  delete storedAccess.expiresAt;
  const accessJson = JSON.stringify(storedAccess);
  await db.prepare(`
    INSERT INTO facility_access_sessions (subject_email, access_date, subject_revision, access_json, expires_at, updated_at)
    VALUES (?, ?, ?, ?, ?, ?)
    ON CONFLICT(subject_email) DO UPDATE SET
      access_date = excluded.access_date,
      subject_revision = excluded.subject_revision,
      access_json = excluded.access_json,
      expires_at = excluded.expires_at,
      updated_at = excluded.updated_at
    WHERE facility_access_sessions.access_date <> excluded.access_date
       OR facility_access_sessions.subject_revision <> excluded.subject_revision
       OR facility_access_sessions.access_json <> excluded.access_json
       OR facility_access_sessions.expires_at <> excluded.expires_at
  `).bind(email, today, subjectRevision, accessJson, expiresAt, updatedAt).run();
}

function facilityAccessPreparing(today, startedAt) {
  return { mode: "denied", isSms: false, workingToday: false, facilityKey: "", preferredFacilityKey: "", today, preparing: true, lookupMs: Date.now() - startedAt };
}

function directorViewEnabledForRecord(record) {
  const role = record?.role || roleForEmail(normalizeEmail(record?.email));
  if (role === "creator" || role === "owner") return true;
  return record?.directorViewEnabled === true;
}

async function rosterComparisonScopeRevision(record, segments, sources, missing) {
  // Authorization is checked on every request. Data reuse depends on the
  // resulting scope, not a contribution timestamp rewritten for an unrelated
  // colleague. A changed claim, hospital, term or reader policy changes this key.
  const identities = sanitizeClaims(record.claims).map(claim => `${claim.sourceType}|${normalizeRosterName(claim.key)}`).sort();
  return sha256(JSON.stringify(['comparison-scope-v1', FACILITY_ACCESS_VERSION, normalizeEmail(record.email), identities, segments, sources, missing]));
}

function isFacilityOverviewWorkingEvent(event, options = {}) {
  if (options.includeClinicalSupport !== true && isClinicalSupportRosterEvent(event)) return false;
  return comparisonWorkingEvent(event, { ...options, includeClinicalSupport: true });
}

function facilityOverviewEventPeriod(event) {
  const hour = Number((String(event?.start || "").match(/T(\d{2}):/) || [])[1]);
  if (!Number.isFinite(hour)) return "";
  if (hour < 14) return "AM";
  if (hour < 21) return "PM";
  return "Night";
}

function facilityOverviewTermRange(today) {
  const year = Number(String(today || "").slice(0, 4));
  const candidates = [];
  for (const candidateYear of [year - 1, year, year + 1]) {
    for (const monthIndex of [1, 4, 7, 10]) {
      const startDate = firstMondayDateKey(candidateYear, monthIndex);
      candidates.push({ startDate, endDate: australianTermEndForStart(startDate) });
    }
  }
  return candidates.find((term) => term.startDate <= today && term.endDate >= today)
    || { startDate: firstMondayDateKey(year, 1), endDate: australianTermEndForStart(firstMondayDateKey(year, 1)) };
}

async function prepareLightweightAccountResponse(rawRecord, options = {}) {
  const record = rawRecord;
  const role = record.role || roleForEmail(record.email);
  let state = sanitizeState(record.state);
  const mirroredState = options.recordStateCurrent?null:await loadAccountStateMirror(options.db, record.email).catch(() => null);
  if (mirroredState?.session) {
    state = {
      ...state,
      session: {
        ...state.session,
        ...mirroredState.session,
      },
    };
  }
  const calendarInputs=options.calendarOnly?await loadCalendarPresentationInputs(options.db,record.email,state?.session):null;
  const calendarLocations=calendarInputs?.locations||null;
  state = options.calendarOnly
    ? calendarLocations?{...state,session:{...state.session,settings:mergeHospitalLocationsIntoSettings(state.session?.settings||{},calendarLocations)}}:state
    : await applySqlHospitalLocationSettings(options.db, record.email, state);
  const d1CustomEvents = calendarInputs?.customEvents||await queryAccountCustomEvents(options.db, record.email).catch(() => []);
  if (d1CustomEvents.length) {
    state = {
      ...state,
      session: {
        ...state.session,
        customEvents: latestCustomEventsByIdentity([
          ...sanitizeSnapshotCustomEvents(state.session?.customEvents, record.email),
          ...d1CustomEvents,
        ]),
      },
    };
  }
  const claims = sanitizeClaims(record.claims);
  if (options.includeImportRefs === false) {
    state = {
      ...state,
      imports: [],
    };
  } else if ((role === "creator" || role === "owner") && options.db) {
    const files = await queryActiveRosterFileRefs(options.db).catch(() => []);
    state = {
      ...state,
      imports: files.map(repositoryImportRef),
    };
  } else if (options.db) {
    const d1Refs = await d1RepositoryImportRefsForClaims(options.db, claims);
    state = {
      ...state,
      imports: d1Refs,
    };
  }
  const defaultDoctorKey = canonicalDefaultDoctorKeyForAccount({ role, claims, state });
  const facilityOverviewAccess = options.calendarOnly?null:await resolveFacilityOverviewAccess(options.db, { ...record, role }, { materializedOnly: options.facilityAccessMaterialized === true });
  return {
    calendarLocations,
    role,
    realName: record.realName || "",
    state: applyDefaultSelectedDoctorToState(state, role, claims, defaultDoctorKey),
    claims,
    defaultDoctorKey,
    subscription: {
      token: String(record.subscriptionToken || ""),
      enabled: Boolean(record.subscriptionToken),
    },
    insightsEnabled: insightsEnabledForRecord(record),
    facilityOverviewEnabled: facilityOverviewEnabledForRecord(record),
    facilityOverviewAccess,
    nonClinical: record.nonClinical === true,
    directorViewEnabled: directorViewEnabledForRecord(record),
  };
}

async function prepareFastLoginEnvelope(rawRecord, options = {}) {
  const record = rawRecord;
  const role = record.role || roleForEmail(record.email);
  const claims = sanitizeClaims(record.claims);
  const state = sanitizeState({
    session: sanitizeState(record.state).session || {},
    imports: [],
  });
  const defaultDoctorKey = canonicalDefaultDoctorKeyForAccount({ role, claims, state });
  const accessClaims=options.identityReviewEnabled?await accountIdentityAliases(options.db,record.email,claims):claims;
  const facilityOverviewAccess = await resolveFacilityOverviewAccess(options.db, { ...record, role, claims:accessClaims }, { materializedOnly: options.facilityAccessMaterialized === true });
  const lightweight = {
    role,
    realName: record.realName || "",
    state: applyDefaultSelectedDoctorToState(state, role, claims, defaultDoctorKey),
    claims,
    defaultDoctorKey,
  };
  return {
    role: lightweight.role,
    realName: lightweight.realName,
    state: lightweight.state,
    claims: lightweight.claims,
    nameMatches: [],
    // The creator doctor list can be expensive on a large roster repository.
    // The client hydrates it immediately after the fast login response, so it
    // must not be allowed to turn authentication into a 503.
    availableDoctors: [],
    subscription: {
      token: String(record.subscriptionToken || ""),
      enabled: Boolean(record.subscriptionToken),
    },
    insightsEnabled: insightsEnabledForRecord(record),
    facilityOverviewEnabled: facilityOverviewEnabledForRecord(record),
    facilityOverviewAccess,
    nonClinical: record.nonClinical === true,
    directorViewEnabled: directorViewEnabledForRecord(record),
    adminIssues: [],
    issueConfig: null,
    defaultDoctorKey: lightweight.defaultDoctorKey || "",
    snapshot: null,
    snapshotAvailable: false,
    snapshotStale: false,
    snapshotBuiltAt: "",
    snapshotBuildStamp: "",
  };
}

async function applySqlHospitalLocationSettings(db, email, state) {
  const locations = await loadAccountHospitalLocations(db, email, state?.session, { seedMissing: false }).catch(() => null);
  if (!locations) return state;
  return {
    ...state,
    session: {
      ...(state.session || {}),
      settings: mergeHospitalLocationsIntoSettings(state.session?.settings || {}, locations),
    },
  };
}

// loadAccountContext does not return a calendar/session/import payload. Preparing
// those here repeats parsing and profile/repository work only to discard it.
// Keep identity matching and permissions identical to the full account envelope.
export async function prepareAccountContextResponse(rawRecord, options = {}) {
  let record = await ensureAccountSubscriptionToken(null, rawRecord);
  const role = record.role || roleForEmail(record.email);
  let claims = sanitizeClaims(record.claims), nameMatches = [];
  const published = options.identityDiscoveryEnabled === true && record.nonClinical !== true
    && ((role !== 'creator' && role !== 'owner') || options.includeAvailableDoctors !== false)
    ? options.publishedDirectory || await publishedIdentityDirectory(options.r2, australianDateKey()) : { preparing: true, doctors: [] };
  if(role !== 'creator' && role !== 'owner') {
    record = await automaticallyLinkClearRosterName(options.db, record, published, options.identityReviewEnabled === true);
    claims = sanitizeClaims(record.claims);
    const matches = await availableIdentitySuggestions(options.db, matchDoctorClaims(published.doctors, record.realName || '', record.email), record.email);
    nameMatches = matches.filter(claim => !claims.some(existing => sameClaim(existing, claim)));
  }
  const accessClaims = options.identityReviewEnabled ? await accountIdentityAliases(options.db, record.email, claims) : claims;
  return {
    role, realName: record.realName || '', claims, nameMatches,
    subscription: { token: String(record.subscriptionToken || ''), enabled: Boolean(record.subscriptionToken) },
    insightsEnabled: insightsEnabledForRecord(record), facilityOverviewEnabled: facilityOverviewEnabledForRecord(record),
    facilityOverviewAccess: await resolveFacilityOverviewAccess(options.db, { ...record, role, claims: accessClaims }, { materializedOnly: options.facilityAccessMaterialized === true }),
    nonClinical: record.nonClinical === true, directorViewEnabled: directorViewEnabledForRecord(record),
    issueConfig: await buildIssueConfig(null, record.email, options.db, record),
    identityDiscoveryUnavailable: options.identityDiscoveryEnabled !== true || published.preparing,
    availableDoctors: options.includeAvailableDoctors === false || options.identityDiscoveryEnabled !== true || record.nonClinical === true ? [] : published.doctors,
  };
}

export async function prepareAccountResponse(store, rawRecord, options = {}) {
  let record = await ensureAccountSubscriptionToken(store, rawRecord);
  if (options.allowAutomaticRepair === true && record?.subscriptionToken && record.subscriptionToken !== rawRecord?.subscriptionToken) {
    await upsertAccountMirror(options.db, record, { preserveExistingState: true }).catch(() => null);
  }
  const role = record.role || roleForEmail(record.email);
  let claims = sanitizeClaims(record.claims);
  let nameMatches = [];
  let state = sanitizeState(record.state);
  const mirroredState = await loadAccountStateMirror(options.db, record.email).catch(() => null);
  if (mirroredState?.session) {
    state = {
      ...state,
      session: {
        ...state.session,
        ...mirroredState.session,
      },
    };
  }
  state = await applySqlHospitalLocationSettings(options.db, record.email, state);
  const d1CustomEvents = await queryAccountCustomEvents(options.db, record.email).catch(() => []);
  if (d1CustomEvents.length) {
    state = {
      ...state,
      session: {
        ...state.session,
        customEvents: latestCustomEventsByIdentity([
          ...sanitizeSnapshotCustomEvents(state.session?.customEvents, record.email),
          ...d1CustomEvents,
        ]),
      },
    };
  } else if (options.allowAutomaticRepair === true && state.session?.customEvents?.length) {
    await replaceAccountCustomEvents(options.db, record.email, sanitizeSnapshotCustomEvents(state.session.customEvents, record.email)).catch(() => null);
  }
  let linkedProfiles = [];
  const published = options.identityDiscoveryEnabled === true && record.nonClinical !== true
    && ((role !== "creator" && role !== "owner") || options.includeAvailableDoctors !== false)
    ? options.publishedDirectory || await publishedIdentityDirectory(options.r2, australianDateKey()) : { preparing: true, doctors: [] };

  if (role !== "creator" && role !== "owner") {
    record = await automaticallyLinkClearRosterName(options.db, record, published, options.identityReviewEnabled === true);
    claims = sanitizeClaims(record.claims);
    const originalClaims = claims;
    const matchedClaims = await availableIdentitySuggestions(options.db,
      matchDoctorClaims(published.doctors, record.realName || "", record.email), record.email);
    nameMatches = matchedClaims.filter((claim) => !claims.some((existing) => sameClaim(existing, claim)));
    linkedProfiles = await linkedDoctorProfilesForClaims(store, claims, options.db);
    const d1Refs = await d1RepositoryImportRefsForClaims(options.db, claims);
    const accountImportRefs = d1Refs;
    state = {
      ...state,
      imports: accountImportRefs,
    };
    state = mergeProfileSessionIntoState(state, linkedProfiles, record.email);
    const previousState = sanitizeState(record.state);
    const importRefsChanged = importsChanged(previousState.imports, accountImportRefs);
    const claimsChanged = JSON.stringify(claims) !== JSON.stringify(originalClaims);
    if (options.allowAutomaticRepair === true && (claimsChanged || importRefsChanged)) {
      const updatedRecord = {
        ...record,
        claims,
        state: {
          ...previousState,
          imports: accountImportRefs.map(repositoryImportRef),
        },
        updatedAt: new Date().toISOString(),
      };
      await upsertAccountMirror(options.db, updatedRecord).catch(() => null);
    }
  } else {
    const d1Files = await queryRosterFiles(options.db).catch(() => []);
    const imported = {
      index: { version: 1, files: d1Files },
      refs: d1Files.filter((file) => file.active !== false).map(repositoryImportRef),
      changed: false,
    };
    const creatorRepositoryRefs = (imported.index.files || []).filter((file) => file.active !== false).map(repositoryImportRef);
    const stateWithRefs = { ...state, imports: creatorRepositoryRefs };
    state = stateWithRefs;
  }
  const defaultDoctorKey = canonicalDefaultDoctorKeyForAccount({ role, claims, state });
  state = applyDefaultSelectedDoctorToState(state, role, claims, defaultDoctorKey);
  if (role !== "creator" && role !== "owner") {
    const persistedDoctorKey = normalizeRosterName(record?.state?.session?.doctorKey || "");
    if (options.allowAutomaticRepair === true && defaultDoctorKey && persistedDoctorKey !== defaultDoctorKey) {
      await upsertAccountMirror(options.db, {
        ...record,
        claims,
        state: {
          ...sanitizeState(record.state),
          imports: sanitizeState(record.state).imports,
          session: {
            ...(sanitizeState(record.state).session || {}),
            doctorKey: defaultDoctorKey,
          },
        },
        updatedAt: new Date().toISOString(),
      }).catch(() => null);
    }
    logClaimedAccountSnapshotSelection(record, claims, defaultDoctorKey, state.session?.doctorKey || "", options.diagnosticsReason || "prepareAccountResponse");
  }

  const snapshotAvailable = false;
  const snapshotStale = false;
  const issueConfig = await buildIssueConfig(store, record.email, options.db);
  const accessClaims=options.identityReviewEnabled?await accountIdentityAliases(options.db,record.email,claims):claims;
  const facilityOverviewAccess = await resolveFacilityOverviewAccess(options.db, { ...record, role, claims:accessClaims }, { materializedOnly: options.facilityAccessMaterialized === true });

  return {
    role,
    realName: record.realName || "",
    state,
    claims,
    nameMatches,
    identityDiscoveryUnavailable: options.identityDiscoveryEnabled !== true || published.preparing,
    availableDoctors: options.includeAvailableDoctors === false || options.identityDiscoveryEnabled !== true || record.nonClinical === true ? [] : published.doctors,
    subscription: {
      token: String(record.subscriptionToken || ""),
      enabled: Boolean(record.subscriptionToken),
    },
    insightsEnabled: insightsEnabledForRecord(record),
    facilityOverviewEnabled: facilityOverviewEnabledForRecord(record),
    facilityOverviewAccess,
    nonClinical: record.nonClinical === true,
    directorViewEnabled: directorViewEnabledForRecord(record),
    adminIssues: sanitizeAdminIssues(record.adminIssues),
    issueConfig,
    defaultDoctorKey,
    snapshot: null,
    snapshotAvailable,
    snapshotStale,
    snapshotBuiltAt: "",
    snapshotBuildStamp: "",
  };
}

function applyDefaultSelectedDoctorToState(state, role, claims = [], defaultDoctorKey = "") {
  const session = state.session && typeof state.session === "object" ? state.session : {};
  const existingKey = normalizeRosterName(session.doctorKey || "");
  const defaultKey = role === "creator" || role === "owner"
    ? OWNER_DOCTOR_KEY
    : normalizeRosterName(defaultDoctorKey || canonicalDefaultDoctorKeyForAccount({ role, claims, state }) || "");
  return {
    ...state,
    session: {
      ...session,
      doctorKey: existingKey || defaultKey,
    },
  };
}

function canonicalDefaultDoctorKeyForAccount({ role = "", claims = [], state = null } = {}) {
  if (role === "creator" || role === "owner") return OWNER_DOCTOR_KEY;
  const groupedClaims = buildCreatorDoctorOptions(sanitizeClaims(claims).map((claim) => ({
    key: claim.key,
    displayName: claim.displayName,
    sourceType: claim.sourceType,
  })));
  const persistedKey = normalizeRosterName(state?.session?.doctorKey || "");
  if (persistedKey && groupedClaims.some((doctor) => doctor.key === persistedKey)) return persistedKey;
  return normalizeRosterName(groupedClaims[0]?.key || sanitizeClaims(claims)[0]?.key || "");
}

function logClaimedAccountSnapshotSelection(record, claims, selectedDoctorKey = "", previousDoctorKey = "", reason = "") {
  if (!selectedDoctorKey || !record?.email) return;
  const groupedClaims = buildCreatorDoctorOptions(sanitizeClaims(claims).map((claim) => ({
    key: claim.key,
    displayName: claim.displayName,
    sourceType: claim.sourceType,
  })));
  const dedupedClaims = sanitizeClaims(claims);
  if (dedupedClaims.length < 2 && groupedClaims.length < 2) return;
  console.info("Claimed account selection", {
    email: normalizeEmail(record.email),
    reason,
    rawClaimCount: Array.isArray(record.claims) ? record.claims.length : dedupedClaims.length,
    dedupedClaimCount: dedupedClaims.length,
    selectedDoctorKey,
    previousDoctorKey: normalizeRosterName(previousDoctorKey || ""),
    selectedChanged: normalizeRosterName(previousDoctorKey || "") !== selectedDoctorKey,
    groupedDoctorOptions: groupedClaims.map((doctor) => ({
      key: doctor.key,
      displayName: doctor.displayName,
      sourceTypes: doctor.sourceTypes || [doctor.sourceType].filter(Boolean),
    })),
  });
}

function boundedCalendarEventRange(input = {}) {
  const now = new Date();
  const currentYear = now.getUTCFullYear();
  const requestedStart = dateKeyOrEmpty(input.startDate);
  const requestedEnd = dateKeyOrEmpty(input.endDate);
  let startDate = requestedStart || `${currentYear}-01-01`;
  let endDate = requestedEnd || `${currentYear + 1}-01-31`;
  if (endDate < startDate) endDate = startDate;
  const maxEndDate = isoDateKey(addUtcDays(startDate, 400));
  if (endDate > maxEndDate) endDate = maxEndDate;
  return { startDate, endDate };
}

function dateKeyOrEmpty(value) {
  const key = String(value || "").slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(key) ? key : "";
}

function stableJsonStringify(value) {
  try {
    return JSON.stringify(value ?? null);
  } catch {
    return "";
  }
}

function sortObjectKeys(value) {
  if (Array.isArray(value)) return value.map(sortObjectKeys);
  if (!value || typeof value !== "object") return value;
  return Object.fromEntries(
    Object.keys(value).sort().map((key) => [key, sortObjectKeys(value[key])]),
  );
}

function isoDateKey(value) {
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  return String(value || "").slice(0, 10);
}

function addUtcDays(dateKey, days) {
  const [year, month, day] = String(dateKey || "").split("-").map((part) => Number(part));
  const date = new Date(Date.UTC(year || 1970, (month || 1) - 1, day || 1));
  date.setUTCDate(date.getUTCDate() + Number(days || 0));
  return date;
}

function defaultSnapshotRange() {
  const now = new Date();
  return boundedCalendarEventRange({
    startDate: `${now.getUTCFullYear()}-01-01`,
    endDate: isoDateKey(new Date(Date.UTC(now.getUTCFullYear() + 1, 0, 31))),
  });
}

function snapshotOwnerTypeForRecord(record, role = "") {
  return role === "creator" || role === "owner" ? "creator-account" : "user-account";
}

function viewedAccountTypeForRecord(record, role = "") {
  if (role === "creator" || role === "owner") return "creator";
  return sanitizeClaims(record?.claims).length ? "claimed-user" : "unclaimed-user";
}

function buildSnapshotCacheDescriptor({ ownerType = "", ownerId = "", doctorKey = "", range = defaultSnapshotRange() } = {}) {
  const normalizedOwnerId = ownerType === "doctor-profile"
    ? String(ownerId || "").trim()
    : normalizeEmail(ownerId || "");
  const rangeKey = snapshotRegistryRangeKey(range);
  const normalizedDoctorKey = normalizeRosterName(doctorKey || "");
  return {
    ownerType,
    ownerId: normalizedOwnerId,
    doctorKey: normalizedDoctorKey,
    rangeKey,
    artifactKey: snapshotArtifactKey({
      ownerType,
      ownerId: normalizedOwnerId,
      doctorKey: normalizedDoctorKey,
      rangeKey,
    }),
  };
}

function buildAccountSnapshotCacheDescriptor(record, role, doctorKey, range) {
  return buildSnapshotCacheDescriptor({
    ownerType: snapshotOwnerTypeForRecord(record, role),
    ownerId: record?.email || "",
    doctorKey,
    range,
  });
}

function buildDoctorProfileSnapshotCacheDescriptor(profile, range) {
  return buildSnapshotCacheDescriptor({
    ownerType: "doctor-profile",
    ownerId: profile?.profileId || "",
    doctorKey: profile?.doctorKey || "",
    range,
  });
}

function accountSnapshotRevisionSourceTypes(record, prepared = {}) {
  const role = prepared?.role || record?.role || roleForEmail(record?.email || "");
  if (role === "creator" || role === "owner") return null;
  return sanitizeSourceTypes(prepared?.claims || record?.claims || []);
}

async function queryAccountCalendarRevision(db, record, prepared = {}) {
  const sourceTypes = accountSnapshotRevisionSourceTypes(record, prepared);
  const options = sourceTypes === null ? {} : { sourceTypes };
  return await queryCalendarRevision(db, record?.email || "", options);
}

function snapshotRegistryState(status = "missing", cache = {}) {
  return {
    snapshotStatus: status,
    snapshotSource: cache.snapshotSource || (status === "ready" ? "server-cache" : "d1-build"),
    snapshotRevision: String(cache.snapshotRevision || ""),
    stale: cache.stale === true,
  };
}

function snapshotRegistryBuildInProgress(registry, retryMs = SNAPSHOT_BUILDING_RETRY_MS) {
  if (registry?.status !== "building") return false;
  const updatedAt = Date.parse(registry.updatedAt || "");
  return Number.isFinite(updatedAt) && Date.now() - updatedAt < retryMs;
}

function shouldScheduleSnapshotRebuild(registry, retryMs = SNAPSHOT_BUILDING_RETRY_MS) {
  return !snapshotRegistryBuildInProgress(registry, retryMs);
}

function viewedAccountPayload(authRecord, targetRecord, prepared = {}) {
  const authEmail = normalizeEmail(authRecord?.email || "");
  const targetEmail = normalizeEmail(targetRecord?.email || "");
  const role = prepared.role || targetRecord?.role || roleForEmail(targetEmail);
  const isCreatorAuth = authEmail === CREATOR_EMAIL || roleForEmail(authEmail) === "creator";
  const impersonating = Boolean(isCreatorAuth && targetEmail && authEmail && authEmail !== targetEmail);
  return {
    viewedAccountId: targetEmail,
    viewedAccountType: viewedAccountTypeForRecord(targetRecord, role),
    isImpersonating: impersonating,
    impersonatedByCreator: impersonating,
    returnToCreatorAvailable: impersonating,
  };
}

async function loadSnapshotPayloadFromRegistry(context, options = {}) {
  const db = context.env?.ROSTER_DB;
  const cacheBucket = context.env?.ROSTER_CACHE;
  const descriptor = options.descriptor;
  const lookupStartedAt = Date.now();
  const registry = await loadSnapshotRegistryEntry(db, descriptor).catch(() => null);
  const cachedRevision = String(options.cachedRevision || "");
  const calendarRevision = String(options.calendarRevision || "");
  const buildingRetryMs = Math.max(1, Number(options.buildingRetryMs || SNAPSHOT_BUILDING_RETRY_MS));
  const buildInProgress = snapshotRegistryBuildInProgress(registry, buildingRetryMs);
  const canScheduleRebuild = shouldScheduleSnapshotRebuild(registry, buildingRetryMs);
  const registryCurrent = Boolean(
    calendarRevision
    && registry?.status === "ready"
    && registry?.builtRevision === calendarRevision
  );
  if (!options.bypassCache && cachedRevision && cachedRevision === calendarRevision && registryCurrent) {
    return {
      ok: true,
      snapshot: null,
      snapshotCurrent: true,
      snapshotAvailable: false,
      snapshotStale: false,
      snapshotBuiltAt: registry?.builtAt || "",
      calendarRevision,
      diagnostics: {
        cacheNotChecked: true,
        reason: "cachedRevision matched",
      },
      snapshotLookupMs: Date.now() - lookupStartedAt,
      snapshotBuildMs: 0,
      ...snapshotRegistryState(registry?.status || "ready", {
        snapshotSource: "browser",
        snapshotRevision: calendarRevision,
      }),
    };
  }
  const diagnostics = {
    cacheEngine: cacheBucket?.get ? "r2+d1-registry" : "d1-inline",
    rangeKey: descriptor.rangeKey,
    ownerType: descriptor.ownerType,
    ownerId: descriptor.ownerId,
    doctorKey: descriptor.doctorKey,
    cacheHit: false,
    buildInProgress,
  };
  if (!options.bypassCache && cacheBucket?.get && registry?.artifactKey) {
    const cachedSnapshot = await loadCachedSnapshot(cacheBucket, registry.artifactKey).catch(() => null);
    if (cachedSnapshot) {
      const returnedSnapshot = await filterCachedSnapshotForReturn(cachedSnapshot, options);
      const registryCurrent = Boolean(calendarRevision && registry.builtRevision === calendarRevision && registry.status === "ready");
      diagnostics.cacheHit = registryCurrent;
      diagnostics.snapshotSizeBytes = JSON.stringify(returnedSnapshot).length;
      if (registryCurrent) {
        return {
          ok: true,
          snapshot: returnedSnapshot,
          snapshotAvailable: true,
          snapshotStale: false,
          snapshotBuiltAt: registry.builtAt || returnedSnapshot?.builtAt || "",
          calendarRevision,
          diagnostics,
          snapshotLookupMs: Date.now() - lookupStartedAt,
          snapshotBuildMs: 0,
          ...snapshotRegistryState("ready", {
            snapshotSource: "server-cache",
            snapshotRevision: calendarRevision,
          }),
        };
      }
      if (options.allowInlineBuild !== false && !buildInProgress) {
        diagnostics.staleBuiltRevision = registry.builtRevision || "";
        diagnostics.missReason = "stale-registry";
      } else {
        if (canScheduleRebuild && typeof options.scheduleRebuild === "function") options.scheduleRebuild();
        return {
          ok: true,
          snapshot: returnedSnapshot,
          snapshotAvailable: true,
          snapshotStale: true,
          snapshotBuiltAt: registry.builtAt || returnedSnapshot?.builtAt || "",
          calendarRevision,
          diagnostics: {
            ...diagnostics,
            staleBuiltRevision: registry.builtRevision || "",
            missReason: buildInProgress ? "build-in-progress" : "stale-registry",
          },
          snapshotLookupMs: Date.now() - lookupStartedAt,
          snapshotBuildMs: 0,
          ...snapshotRegistryState(registry.status || "stale", {
            snapshotSource: "stale-server-cache",
            snapshotRevision: calendarRevision,
            stale: true,
          }),
        };
      }
    }
  }
  if (options.allowInlineBuild === false || buildInProgress) {
    if (canScheduleRebuild && typeof options.scheduleRebuild === "function") options.scheduleRebuild();
    return {
      ok: true,
      snapshot: null,
      snapshotAvailable: false,
      snapshotStale: false,
      snapshotBuiltAt: registry?.builtAt || "",
      calendarRevision,
      diagnostics: {
        ...diagnostics,
        missReason: buildInProgress
          ? "build-in-progress"
          : cacheBucket?.get ? "cache-miss-no-inline-build" : "cache-disabled-no-inline-build",
      },
      snapshotLookupMs: Date.now() - lookupStartedAt,
      snapshotBuildMs: 0,
      ...snapshotRegistryState(registry?.status || "missing", {
        snapshotSource: buildInProgress ? "server-cache-building" : cacheBucket?.get ? "server-cache-miss" : "d1-inline-disabled",
        snapshotRevision: calendarRevision,
      }),
    };
  }
  const built = await options.buildInline();
  return {
    ok: true,
    snapshot: built.snapshot,
    snapshotAvailable: Boolean(built.snapshot),
    snapshotStale: false,
    snapshotBuiltAt: built.snapshot?.builtAt || "",
    calendarRevision,
    diagnostics: {
      ...diagnostics,
      ...built.diagnostics,
      buildMs: built.buildMs,
      snapshotSizeBytes: built.sizeBytes,
      missReason: cacheBucket?.get ? "cache-miss" : "cache-disabled",
    },
    snapshotLookupMs: Date.now() - lookupStartedAt,
    snapshotBuildMs: Number(built.buildMs || 0),
    ...snapshotRegistryState("ready", {
      snapshotSource: "d1-build",
      snapshotRevision: calendarRevision,
    }),
  };
}

async function filterCachedSnapshotForReturn(snapshot, options = {}) {
  if (!snapshot || typeof options.filterSnapshot !== "function") return snapshot;
  return await options.filterSnapshot(snapshot).catch(() => snapshot);
}

async function loadAccountSnapshotPayload(context, params = {}) {
  if (context.env.BOUNDED_MANUAL_ROSTER_ENABLED === "true") return loadFastAccountSnapshotPayload(context, params);
  const db = context.env?.ROSTER_DB;
  const targetRecord = params.targetRecord;
  const prepared = params.prepared;
  const requestedRange = boundedCalendarEventRange({
    startDate: params.startDate,
    endDate: params.endDate,
  });
  const doctorKey = normalizeRosterName(
    params.doctorKey
    || prepared?.defaultDoctorKey
    || prepared?.state?.session?.doctorKey
    || targetRecord?.state?.session?.doctorKey
    || ""
  );
  const revisionStartedAt = Date.now();
  const calendarRevision = await queryAccountCalendarRevision(db, targetRecord, prepared).catch(() => "");
  const revisionMs = Date.now() - revisionStartedAt;
  const descriptor = buildAccountSnapshotCacheDescriptor(targetRecord, prepared.role, doctorKey, requestedRange);
  const payload = await loadSnapshotPayloadFromRegistry(context, {
    descriptor,
    calendarRevision,
    cachedRevision: params.cachedRevision,
    allowInlineBuild: params.allowInlineBuild !== false,
    bypassCache: params.diagnosticsRequested === true,
    scheduleRebuild: params.skipRebuild === true ? null : () => scheduleAccountSnapshotRebuild(context, {
      targetRecord,
      prepared,
      requestedRange,
      doctorKey,
      descriptor,
      revision: calendarRevision,
      reason: "stale-read",
    }),
    filterSnapshot: (snapshot) => filterCachedCalendarSnapshot(db, snapshot, targetRecord.email, targetRecord),
    buildInline: () => buildAndStoreAccountSnapshot(context, {
      targetRecord,
      prepared,
      requestedRange,
      doctorKey,
      descriptor,
      revision: calendarRevision,
      diagnosticsRequested: params.diagnosticsRequested === true,
      reason: params.reason || "inline-build",
    }),
  });
  return {
    ...payload,
    revisionMs,
    snapshotLookupMs: Number(payload.snapshotLookupMs || 0),
    snapshotBuildMs: Number(payload.snapshotBuildMs || 0),
  };
}

export async function loadFastAccountSnapshotPayload(context, params = {}) {
  if (String(context.env.BOUNDED_MANUAL_ROSTER_ENABLED || "").toLowerCase() !== "true") return loadLegacyFastAccountSnapshotPayload(context, params);
  const session = params.prepared?.state?.session || params.targetRecord?.state?.session || {};
  const claims = sanitizeClaims(params.prepared?.claims || params.targetRecord?.claims);
  // Claims or the indexed canonical selection can supply aliases without
  // reading the full legacy snapshot on every browser revision check.
  const deferSnapshotRead = context.env.SUBSCRIPTION_ARTIFACT_MODE==='ready' && context.env.IDENTITY_REVIEW_ENABLED==='true';
  const cached = await loadLegacyFastAccountSnapshotPayload(context, { ...params, cachedRevision: "", deferSnapshotRead });
  const resolveCached = async () => {
    const {readSnapshot,historicalRevision,selectedDoctor,...payload}=cached;
    if(readSnapshot)payload.snapshot=await readSnapshot();
    if(readSnapshot&&!payload.snapshot)return {...payload,snapshotAvailable:false,snapshotSource:'server-cache-miss'};
    if(context.env.IDENTITY_REVIEW_ENABLED==='true'&&payload.snapshot)payload.snapshot=filterSnapshotByIdentityAliases(payload.snapshot,aliases,aliases.find(alias=>alias.preferredName)?.preferredName || params.targetRecord.realName);
    return payload;
  };
  const doctorKey = normalizeRosterName(params.doctorKey || params.prepared?.defaultDoctorKey || session.doctorKey || "");
  const option = cached.selectedDoctor || (cached.snapshot?.doctorOptions || []).find(item => normalizeRosterName(item.key) === doctorKey);
  let aliases = claims.length ? claims.map(claim => ({ sourceType: claim.sourceType, key: claim.key })) : option?.aliases || [];
  // A cached selection is a display preference, not authority for an ordinary
  // account. In particular, a reassigned account must not recover old access
  // from a ready legacy cache when its current links have been removed.
  if(context.env.IDENTITY_REVIEW_ENABLED==='true'&&!['creator','owner'].includes(params.prepared?.role||params.targetRecord.role))aliases=claims.map(claim=>({sourceType:claim.sourceType,key:claim.key}));
  if(context.env.IDENTITY_REVIEW_ENABLED==='true') aliases=await calendarIdentityAliases(context.env.ROSTER_DB,{role:params.prepared?.role||params.targetRecord.role,email:params.targetRecord.email,doctorKey,aliases});
  const sourceTypes = [...new Set(aliases.map(alias => alias.sourceType))];
  if (!sourceTypes.length && context.env.IDENTITY_REVIEW_ENABLED!=='true') return cached;
  const email = params.targetRecord.email;
  const locations = params.prepared?.calendarLocations||await loadAccountHospitalLocations(context.env.ROSTER_DB, email, session);
  const published = await loadPublishedDoctorCalendar(context.env.ROSTER_FILES, {
    doctorKey, displayName: aliases.find(alias=>alias.preferredName)?.preferredName || option?.displayName || params.targetRecord.realName || doctorKey,
    aliases, sourceTypes, state: { session }, doctorArtifactsEnabled:context.env.SUBSCRIPTION_ARTIFACT_MODE==='ready', identityAliasesEnforced:context.env.IDENTITY_REVIEW_ENABLED==='true',
  }, { range: boundedCalendarEventRange(params), today: australianDateKey(), locations,
    cachedRevision:params.cachedRevision, schemaVersion: SNAPSHOT_SCHEMA_VERSION, previousSnapshot: cached.snapshot, previousSnapshotLoader:cached.readSnapshot, historicalRevision:cached.historicalRevision, ownerType: snapshotOwnerTypeForRecord(params.targetRecord, params.prepared.role), ownerId: email });
  // An incomplete publication retains the last working cache until the shared
  // pointer is committed; it never triggers a D1 history rebuild.
  if (!published.snapshotAvailable) return resolveCached();
  if (published.snapshotCurrent) return {ok:true,...published};
  const refs = sourceTypes.length?await context.env.ROSTER_DB.prepare(`SELECT id,name,source_type,size,last_modified,added_at FROM roster_files INDEXED BY idx_roster_files_source_active WHERE active=1 AND source_type IN (${sourceTypes.map(() => '?').join(',')}) LIMIT 129`).bind(...sourceTypes).all():{results:[]};
  if (refs.results.length > 128) throw new Error("Active roster references exceed the calendar limit.");
  published.snapshot.fileRefs = refs.results.map(file => ({ id:file.id, name:file.name, sourceType:file.source_type, size:file.size, lastModified:file.last_modified, addedAt:file.added_at }));
  return { ok: true, ...published, snapshotCurrent: false, snapshotBuildMs: 0, revisionSkipped: true, validationDeferred: false };
}

async function loadLegacyFastAccountSnapshotPayload(context, params = {}) {
  const db = context.env?.ROSTER_DB;
  const cacheBucket = context.env?.ROSTER_CACHE;
  const targetRecord = params.targetRecord;
  const prepared = params.prepared;
  const requestedRange = boundedCalendarEventRange({
    startDate: params.startDate,
    endDate: params.endDate,
  });
  const doctorKey = normalizeRosterName(
    params.doctorKey
    || prepared?.defaultDoctorKey
    || prepared?.state?.session?.doctorKey
    || targetRecord?.state?.session?.doctorKey
    || ""
  );
  const descriptor = buildAccountSnapshotCacheDescriptor(targetRecord, prepared.role, doctorKey, requestedRange);
  const lookupStartedAt = Date.now();
  const registryStartedAt = Date.now();
  // Preserve the former 370-day cache during the annual-window expansion.
  // Both candidates use the registry primary key; the exact range wins.
  const formerEnd = isoDateKey(addUtcDays(requestedRange.startDate, 370));
  const fallbackRangeKey = requestedRange.endDate > formerEnd
    ? snapshotRegistryRangeKey({startDate:requestedRange.startDate,endDate:formerEnd}) : '';
  const registry = await loadSnapshotRegistryEntry(db, descriptor, {
    includeDoctorSelection:params.deferSnapshotRead&&!sanitizeClaims(prepared?.claims||targetRecord?.claims).length,
    fallbackRangeKey,
  }).catch(() => null);
  const registryLookupMs = Date.now() - registryStartedAt;
  const registryRevision = String(registry?.builtRevision || "");
  const cachedRevision = String(params.cachedRevision || "");
  const readyArtifact = Boolean(
    cacheBucket?.get
    && registry?.status === "ready"
    && registry?.artifactKey
    && registryRevision
  );
  const validationDeferred = scheduleFastAccountSnapshotValidation(context, {
    targetRecord,
    requestedRange,
    doctorKey,
    descriptor,
  });

  if (readyArtifact && registry.rangeKey === descriptor.rangeKey && cachedRevision && cachedRevision === registryRevision) {
    return {
      ok: true,
      snapshot: null,
      snapshotCurrent: true,
      snapshotAvailable: false,
      snapshotStale: false,
      snapshotBuiltAt: registry?.builtAt || "",
      calendarRevision: registryRevision,
      registryLookupMs,
      r2ReadMs: 0,
      snapshotLookupMs: Date.now() - lookupStartedAt,
      snapshotBuildMs: 0,
      snapshotBytes: Number(registry?.sizeBytes || 0),
      revisionMs: 0,
      revisionSkipped: true,
      validationDeferred,
      ...snapshotRegistryState("ready", {
        snapshotSource: "browser",
        snapshotRevision: registryRevision,
      }),
    };
  }

  if (readyArtifact) {
    const selectionAliases=sanitizeDoctorAccountResolutionInput({aliases:registry.selectedDoctorAliases}).aliases;
    const claims=sanitizeClaims(prepared?.claims||targetRecord?.claims);
    if(params.deferSnapshotRead&&(claims.length||selectionAliases.length)) return {
      ok:true,snapshot:null,snapshotAvailable:true,snapshotStale:false,
      snapshotBuiltAt:registry.builtAt || '',calendarRevision:registryRevision,
      historicalRevision:JSON.stringify([registry.artifactKey,registryRevision]),
      selectedDoctor:selectionAliases.length?{key:doctorKey,aliases:selectionAliases,displayName:registry.selectedDoctorDisplayName}:null,
      readSnapshot:async(historyContext)=>{
        if(historyContext){
          const scope=await legacyCoverageKey(registry.artifactKey,registryRevision);
          const summary=await loadCachedSnapshot(cacheBucket,scope);
          if(legacyHistoryIsCovered(summary,registry.artifactKey,registryRevision,historyContext.range,historyContext.visibleTerms,scope))return {preview:{events:[]}};
        }
        const snapshot=await loadCachedSnapshot(cacheBucket,registry.artifactKey,{revision:registryRevision}).catch(()=>null);
        return snapshot?filterSnapshotCalendarEvents(snapshot):null;
      },
      ...snapshotRegistryState('ready',{snapshotSource:'server-cache',snapshotRevision:registryRevision}),
    };
    const r2StartedAt = Date.now();
    const cachedSnapshot = await loadCachedSnapshot(cacheBucket, registry.artifactKey).catch(() => null);
    const r2ReadMs = Date.now() - r2StartedAt;
    if (cachedSnapshot) {
      const returnedSnapshot = filterSnapshotCalendarEvents(cachedSnapshot);
      return {
        ok: true,
        snapshot: returnedSnapshot,
        snapshotAvailable: true,
        snapshotStale: false,
        snapshotBuiltAt: registry.builtAt || returnedSnapshot?.builtAt || "",
        calendarRevision: registryRevision,
        registryLookupMs,
        r2ReadMs,
        snapshotLookupMs: Date.now() - lookupStartedAt,
        snapshotBuildMs: 0,
        snapshotBytes: Number(registry?.sizeBytes || JSON.stringify(returnedSnapshot).length),
        revisionMs: 0,
        revisionSkipped: true,
        validationDeferred,
        ...snapshotRegistryState("ready", {
          snapshotSource: "server-cache",
          snapshotRevision: registryRevision,
        }),
      };
    }
  }

  return {
    ok: true,
    snapshot: null,
    snapshotAvailable: false,
    snapshotStale: false,
    snapshotBuiltAt: registry?.builtAt || "",
    calendarRevision: registryRevision,
    registryLookupMs,
    r2ReadMs: 0,
    snapshotLookupMs: Date.now() - lookupStartedAt,
    snapshotBuildMs: 0,
    snapshotBytes: 0,
    revisionMs: 0,
    revisionSkipped: true,
    validationDeferred,
    ...snapshotRegistryState(registry?.status || "missing", {
      snapshotSource: snapshotRegistryBuildInProgress(registry) ? "server-cache-building" : "server-cache-miss",
      snapshotRevision: registryRevision,
    }),
  };
}

function scheduleFastAccountSnapshotValidation(context, job = {}) {
  // Authentication must stay bounded. A snapshot rebuild can traverse a
  // large roster and Cloudflare accounts `waitUntil` CPU to this login
  // request, turning an otherwise successful authentication into a 503.
  // Calendar loading handles a stale cache separately after the shell is
  // available, so never rebuild it from the fast-login path.
  return false;
}

function scheduleAccountSnapshotRebuild(context, job = {}) {
  if (typeof context.waitUntil !== "function") return;
  context.waitUntil(
    buildAndStoreAccountSnapshot(context, job).catch((error) => {
      console.warn("Background snapshot rebuild failed", {
        owner: job?.targetRecord?.email || job?.descriptor?.ownerId || "",
        doctorKey: job?.doctorKey || "",
        reason: job?.reason || "",
        error: error?.message || String(error),
      });
    })
  );
}

async function buildAndStoreAccountSnapshot(context, job = {}) {
  const db = context.env?.ROSTER_DB;
  const cacheBucket = context.env?.ROSTER_CACHE;
  const descriptor = job.descriptor || buildAccountSnapshotCacheDescriptor(job.targetRecord, job.prepared?.role, job.doctorKey, job.requestedRange || defaultSnapshotRange());
  const revision = String(job.revision || await queryAccountCalendarRevision(db, job.targetRecord, job.prepared).catch(() => ""));
  const startedAt = Date.now();
  await upsertSnapshotRegistryEntry(db, {
    ...descriptor,
    requestedRevision: revision,
    builtRevision: "",
    status: "building",
    artifactKey: descriptor.artifactKey,
    builtAt: "",
    sizeBytes: 0,
    buildMs: 0,
    lastError: "",
  }).catch(() => null);
  try {
    const diagnostics = {};
    const snapshot = await buildDerivedAccountSnapshot(db, {
      role: job.prepared.role,
      record: job.targetRecord,
      state: job.prepared.state,
      claims: job.prepared.claims,
      index: null,
      startDate: job.requestedRange.startDate,
      endDate: job.requestedRange.endDate,
      doctorKey: descriptor.doctorKey,
      diagnostics,
      diagnosticsRequested: job.diagnosticsRequested === true,
    });
    const buildMs = Date.now() - startedAt;
    const sizeBytes = snapshot ? JSON.stringify(snapshot).length : 0;
    if (snapshot && cacheBucket?.put) {
      await storeCachedSnapshot(cacheBucket, descriptor.artifactKey, snapshot, {
        revision,
        ownerType: descriptor.ownerType,
        ownerId: descriptor.ownerId,
        doctorKey: descriptor.doctorKey,
        rangeKey: descriptor.rangeKey,
      }).catch(() => null);
    }
    await upsertSnapshotRegistryEntry(db, {
      ...descriptor,
      requestedRevision: revision,
      builtRevision: revision,
      status: snapshot ? "ready" : "missing",
      artifactKey: descriptor.artifactKey,
      builtAt: snapshot?.builtAt || new Date().toISOString(),
      sizeBytes,
      buildMs,
      lastError: "",
    }).catch(() => null);
    return { snapshot, buildMs, sizeBytes, diagnostics };
  } catch (error) {
    await upsertSnapshotRegistryEntry(db, {
      ...descriptor,
      requestedRevision: revision,
      builtRevision: "",
      status: "error",
      artifactKey: descriptor.artifactKey,
      builtAt: "",
      sizeBytes: 0,
      buildMs: Date.now() - startedAt,
      lastError: error?.message || String(error),
    }).catch(() => null);
    throw error;
  }
}

function scheduleSnapshotWarmupForAccount(context, email, options = {}) {
  if (!accountSnapshotBuildEnabled(context?.env)) return;
  if (typeof context.waitUntil !== "function" || !email) return;
  context.waitUntil((async () => {
    const record = await loadAccountMirror(context.env.ROSTER_DB, email).catch(() => null);
    if (!record) return;
    const prepared = await prepareAccountResponse(null, record, {
      db: context.env.ROSTER_DB,
      facilityAccessMaterialized: facilityLegacyReadsPaused(context.env)
        || (String(context.env.FACILITY_ACCESS_MATERIALIZATION_ENABLED || "").toLowerCase() === "true"
          && facilityAccessMaterializedForRecords(context.env, record, record)),
      includeAvailableDoctors: false,
    });
    const requestedRange = defaultSnapshotRange();
    const doctorKey = normalizeRosterName(
      prepared.state?.session?.doctorKey
      || (prepared.role === "creator" || prepared.role === "owner" ? OWNER_DOCTOR_KEY : prepared.claims?.[0]?.key)
      || ""
    );
    await buildAndStoreAccountSnapshot(context, {
      targetRecord: record,
      prepared,
      requestedRange,
      doctorKey,
      descriptor: buildAccountSnapshotCacheDescriptor(record, prepared.role, doctorKey, requestedRange),
      reason: options.reason || "background-warm",
    });
  })().catch((error) => {
    console.warn("Account snapshot warmup failed", {
      email,
      reason: options.reason || "background-warm",
      error: error?.message || String(error),
    });
  }));
}

function scheduleFacilityStaffMetadataPublish(context, sourceTypes = []) {
  if (String(context?.env?.FACILITY_SHARED_METADATA_BUILD_ENABLED || "").toLowerCase() !== "true") return;
  const sources = facilityBuildSources(context.env, sourceTypes);
  if (!sources.length) return;
  const publish = publishFacilityStaffMetadata(context, sources).catch((error) => {
    console.warn("Facility Staff/metadata publication failed", { sources, error: error?.message || String(error) });
  });
  if (typeof context.waitUntil === "function") context.waitUntil(publish);
}

function scheduleFacilityDayRepublish(context, sourceTypes = []) {
  if (String(context?.env?.FACILITY_SHARED_DAYS_BUILD_ENABLED || "").toLowerCase() !== "true") {
    scheduleFacilityStaffMetadataPublish(context, sourceTypes);
    return;
  }
  const sources = facilityBuildSources(context.env, sourceTypes);
  if (!sources.length) return;
  const publish = (async () => {
    await publishFacilityStaffMetadata(context, sources);
    for (const source of sources) await publishFacilityDays(context, source, [], { rebuildPublishedDates: true });
  })().catch((error) => console.warn("Facility day republication failed", { sources, error: error?.message || String(error) }));
  if (typeof context.waitUntil === "function") context.waitUntil(publish);
}

function scheduleDoctorProfileSnapshotWarmup(context, profile, ownerEmail = "", options = {}) {
  if (typeof context.waitUntil !== "function" || !profile?.profileId) return;
  context.waitUntil((async () => {
    await buildAndStoreDoctorProfileSnapshot(context, {
      profile,
      ownerEmail,
      requestedRange: defaultSnapshotRange(),
      descriptor: buildDoctorProfileSnapshotCacheDescriptor(profile, defaultSnapshotRange()),
      reason: options.reason || "doctor-profile-warm",
    });
  })().catch((error) => {
    console.warn("Doctor profile snapshot warmup failed", {
      profileId: profile?.profileId || "",
      reason: options.reason || "doctor-profile-warm",
      error: error?.message || String(error),
    });
  }));
}

function doctorProfileFromSnapshotRegistryEntry(entry) {
  const profileId = String(entry?.ownerId || "").trim();
  const doctorKey = normalizeRosterName(entry?.doctorKey || profileId.split("::")[0] || "");
  const sourceText = String(profileId.split("::")[1] || "");
  return sanitizeDoctorProfile({
    profileId,
    doctorKey,
    displayName: formatRosterDisplayName(doctorKey),
    sourceTypes: sourceText.split("+").filter(Boolean),
    state: sanitizeState(null),
  });
}

function snapshotWarmupSourceTypeSet(sourceTypes = []) {
  const normalized = sanitizeSourceTypes(sourceTypes);
  return new Set((normalized.length ? normalized : ["mmc", "ddh", "casey", "mch", "vhh"]).map((item) => String(item).toLowerCase()));
}

function accountWarmupAffectedBySourceTypes(prepared, changedSourceTypes = []) {
  const changed = snapshotWarmupSourceTypeSet(changedSourceTypes);
  const role = prepared?.role || "";
  if (role === "creator" || role === "owner") return true;
  return sanitizeClaims(prepared?.claims || []).some((claim) => changed.has(String(claim?.sourceType || "").toLowerCase()));
}

function doctorProfileWarmupAffectedBySourceTypes(profile, changedSourceTypes = []) {
  const changed = snapshotWarmupSourceTypeSet(changedSourceTypes);
  const profileSources = sanitizeSourceTypes(profile?.sourceTypes || doctorProfileFromSnapshotRegistryEntry({ ownerId: profile?.profileId || profile?.id || "" }).sourceTypes);
  return profileSources.some((sourceType) => changed.has(String(sourceType).toLowerCase()));
}

function scheduleSnapshotWarmupForSourceTypes(context, sourceTypes = [], options = {}) {
  if (!accountSnapshotBuildEnabled(context?.env)) return;
  if (typeof context.waitUntil !== "function") return;
  const changedSourceTypes = [...snapshotWarmupSourceTypeSet(sourceTypes)];
  context.waitUntil((async () => {
    const requestedRange = defaultSnapshotRange();
    const rangeKey = snapshotRegistryRangeKey(requestedRange);
    const limit = Math.max(1, Math.min(Number.parseInt(options.limit ?? SNAPSHOT_GLOBAL_WARMUP_LIMIT, 10) || SNAPSHOT_GLOBAL_WARMUP_LIMIT, 100));
    let warmed = 0;
    const records = await listAccountMirrors(context.env.ROSTER_DB).catch(() => []);
    const emails = records
      .filter((record) => {
        const role = record?.role || roleForEmail(record?.email);
        return role === "creator" || role === "owner" || sanitizeClaims(record?.claims).length;
      })
      .map((record) => normalizeEmail(record?.email || ""))
      .filter(Boolean);
    for (const email of [...new Set(emails)]) {
      if (warmed >= limit) break;
      const record = await loadAccountMirror(context.env.ROSTER_DB, email).catch(() => null);
      if (!record) continue;
      const prepared = await prepareAccountResponse(null, record, {
        db: context.env.ROSTER_DB,
        facilityAccessMaterialized: facilityLegacyReadsPaused(context.env)
          || (String(context.env.FACILITY_ACCESS_MATERIALIZATION_ENABLED || "").toLowerCase() === "true"
            && facilityAccessMaterializedForRecords(context.env, record, record)),
        includeAvailableDoctors: false,
      });
      if (!accountWarmupAffectedBySourceTypes(prepared, changedSourceTypes)) continue;
      const doctorKey = normalizeRosterName(
        prepared.state?.session?.doctorKey
        || (prepared.role === "creator" || prepared.role === "owner" ? OWNER_DOCTOR_KEY : prepared.claims?.[0]?.key)
        || ""
      );
      await buildAndStoreAccountSnapshot(context, {
        targetRecord: record,
        prepared,
        requestedRange,
        doctorKey,
        descriptor: buildAccountSnapshotCacheDescriptor(record, prepared.role, doctorKey, requestedRange),
        reason: options.reason || "roster-change",
      }).catch(() => null);
      warmed += 1;
    }
    const remaining = limit - warmed;
    if (remaining <= 0) return;
    const profileCandidates = await listSnapshotRegistryWarmupCandidates(context.env.ROSTER_DB, {
      ownerTypes: ["doctor-profile"],
      statuses: ["ready"],
      rangeKey,
      limit: remaining * 3,
    }).catch(() => []);
    for (const candidate of profileCandidates) {
      if (warmed >= limit) break;
      const profile = await loadDoctorProfileState(null, context.env.ROSTER_DB, candidate.ownerId).catch(() => null)
        || doctorProfileFromSnapshotRegistryEntry(candidate);
      if (!profile || !doctorProfileWarmupAffectedBySourceTypes(profile, changedSourceTypes)) continue;
      await buildAndStoreDoctorProfileSnapshot(context, {
        profile,
        ownerEmail: CREATOR_EMAIL,
        requestedRange,
        descriptor: buildDoctorProfileSnapshotCacheDescriptor(profile, requestedRange),
        reason: options.reason || "roster-change",
      }).catch(() => null);
      warmed += 1;
    }
  })().catch((error) => {
    console.warn("Scoped snapshot warmup failed", {
      reason: options.reason || "roster-change",
      sourceTypes: changedSourceTypes,
      error: error?.message || String(error),
    });
  }));
}

function scheduleSnapshotWarmupForAllAccounts(context, options = {}) {
  scheduleSnapshotWarmupForSourceTypes(context, ["mmc", "ddh", "casey", "mch", "vhh"], options);
}

async function buildDerivedAccountSnapshot(db, context) {
  if (!hasCalendarDb({ ROSTER_DB: db })) return null;
  const role = context.role || "user";
  const state = sanitizeState(context.state);
  const claims = sanitizeClaims(context.claims);
  let doctorKeys = [];
  let doctorPairs = [];
  let doctorDiagnostics = [];
  let doctorOptions = [];
  let selectedKey = "";
  let selectedSourceTypes = [];
  if (role === "creator" || role === "owner") {
    const groupedDoctors = await creatorDoctorOptionsForD1(db, context.index);
    const requestedKey = normalizeRosterName(context.doctorKey || state.session?.doctorKey || "");
    selectedKey = requestedKey || OWNER_DOCTOR_KEY;
    let doctor = findDoctorOptionByKey(groupedDoctors, selectedKey);
    if (requestedKey && selectedKey !== OWNER_DOCTOR_KEY && !doctor) {
      selectedKey = OWNER_DOCTOR_KEY;
      doctor = findDoctorOptionByKey(groupedDoctors, selectedKey);
    }
    if (!doctor) return null;
    doctorKeys = doctorKeysForOption(doctor);
    if (context.diagnosticsRequested === true) {
      doctorDiagnostics = await queryRosterFileDoctorsForKeys(db, doctorKeys);
      doctorPairs = doctorDiagnostics.map((row) => ({ fileId: row.fileId, doctorKey: row.doctorKey }));
    }
    doctorOptions = groupedDoctors;
    selectedSourceTypes = doctor?.sourceTypes || [doctor?.sourceType].filter(Boolean);
  } else {
    if (!claims.length) return null;
    const requestedKey = normalizeRosterName(context.doctorKey || state.session?.doctorKey || "");
    // Claims are account-owned aliases, not mutually exclusive doctor-picker
    // choices.  A spelling variant at another site must therefore contribute
    // to the same calendar even when canonical cache grouping is stale.
    const aliases = claims.map((claim) => ({
      key: claim.key,
      displayName: claim.displayName,
      sourceType: claim.sourceType,
    }));
    const selectedClaim = aliases.find((claim) => normalizeRosterName(claim.key) === requestedKey) || aliases[0];
    selectedKey = selectedClaim?.key || claims[0].key;
    doctorKeys = [...new Set(claims.map((claim) => normalizeRosterName(claim.key)).filter(Boolean))];
    doctorOptions = [{
      key: selectedKey,
      displayName: String(context.record?.realName || selectedClaim?.displayName || selectedKey).trim(),
      sourceType: selectedClaim?.sourceType || "",
      sourceTypes: [...new Set(aliases.map((alias) => alias.sourceType))],
      aliases,
      hasEvents: true,
    }];
    selectedSourceTypes = doctorOptions[0].sourceTypes;
  }
  const session = state.session && typeof state.session === "object" ? state.session : {};
  const normalizedSession = {
    ...session,
    doctorKey: selectedKey,
  };
  const settings = {
    ...defaultSettings(),
    ...(normalizedSession.settings || {}),
    dateFrom: context.startDate || normalizedSession.settings?.dateFrom || "",
    dateTo: context.endDate || normalizedSession.settings?.dateTo || "",
  };
  const rosterEvents = doctorPairs.length
    ? await queryDoctorEventsForFileDoctorPairs(db, doctorPairs, {
        startDate: context.startDate || "",
        endDate: context.endDate || "",
      })
    : await queryDoctorEvents(db, doctorKeys, {
        startDate: context.startDate || "",
        endDate: context.endDate || "",
      });
  const rosterIssues = doctorPairs.length
    ? await queryDoctorIssuesForFileDoctorPairs(db, doctorPairs, {
        startDate: context.startDate || "",
        endDate: context.endDate || "",
      })
    : await queryDoctorIssues(db, doctorKeys, {
        startDate: context.startDate || "",
        endDate: context.endDate || "",
      });
  if (context.diagnosticsRequested === true && context.diagnostics && typeof context.diagnostics === "object") {
    context.diagnostics.selectedDoctorKey = selectedKey;
    context.diagnostics.selectedDoctorFiles = doctorDiagnostics.map(rosterFileDoctorDiagnostic);
    context.diagnostics.queryMode = doctorPairs.length ? "file-doctor-pairs" : "doctor-keys";
  }
  const d1CustomEvents = await queryAccountCustomEvents(db, context.record.email).catch(() => []);
  const hospitalLocations = await loadAccountHospitalLocations(db, context.record.email, normalizedSession).catch(() => null);
  const resolvedRosterEvents = applyEventOverrides(
    applyAccountHospitalLocations(rosterEvents, hospitalLocations || {}, { includeLocations: settings.includeLocations !== false }),
    normalizedSession.overrides || {},
  );
  const events = [
    ...dedupeEventsByIdentity(resolvedRosterEvents),
    ...customEventsToEvents(latestCustomEventsByIdentity([
      ...sanitizeSnapshotCustomEvents(normalizedSession.customEvents, context.record.email),
      ...d1CustomEvents,
    ]), settings, resolvedRosterEvents),
  ];
  // An empty claimed account is still a D1 account calendar. Returning an
  // empty snapshot avoids the browser incorrectly asking it to re-upload
  // server-retained roster files.
  if (!events.length && (role === "creator" || role === "owner")) return null;
  const stateFileRefs = sanitizeSnapshotFileRefs(state.imports);
  const snapshotFileRefs = role === "creator" || role === "owner"
    ? stateFileRefs
    : stateFileRefs.length
      ? stateFileRefs
      : await d1RepositoryImportRefsForClaims(db, claims);
  const ruleSets = await snapshotPreviewIssueRuleSets(db, context.record.email, context.record);
  return sanitizeSnapshotRecord({
    ownerType: role === "creator" || role === "owner" ? "creator-account" : "user-account",
    ownerId: normalizeEmail(context.record.email),
    schemaVersion: SNAPSHOT_SCHEMA_VERSION,
    builtAt: new Date().toISOString(),
    buildStamp: "d1-derived",
    preview: buildPreviewFromDerivedEvents(events, {
      customEventsMaterialized: true,
      issues: filterStoredRosterIssuesForPreview(rosterIssues, ruleSets),
    }),
    session: normalizedSession,
    doctorOptions,
    detectedSources: detectedSourcesForSnapshot(
      snapshotFileRefs.length
        ? snapshotFileRefs
        : selectedSourceTypes,
    ),
    fileRefs: snapshotFileRefs,
    subscriptionFeeds: {},
    insightCache: null,
  });
}

function rawRosterObjectKey(fileId) {
  return `rosters/${String(fileId || "").trim()}`;
}

async function readRetainedRawRosterFile(env, fileId) {
  const raw = await loadRawRosterFile(env.ROSTER_DB, fileId);
  if (!raw) return null;
  if (raw.objectKey && env.ROSTER_FILES?.get) {
    const object = await env.ROSTER_FILES.get(raw.objectKey);
    if (object) {
      const bytes = new Uint8Array(await object.arrayBuffer());
      return {
        ...raw,
        type: raw.type || object.httpMetadata?.contentType || "application/octet-stream",
        dataUrl: bytesToDataUrl(bytes, raw.type || object.httpMetadata?.contentType || "application/octet-stream"),
      };
    }
  }
  if (raw.dataUrl && env.ROSTER_FILES?.put) {
    const objectKey = raw.objectKey || rawRosterObjectKey(fileId);
    await env.ROSTER_FILES.put(objectKey, dataUrlToBytes(raw.dataUrl), {
      httpMetadata: { contentType: raw.type || "application/octet-stream" },
    });
    await upsertRawRosterFile(env.ROSTER_DB, { id: fileId }, {
      objectKey,
      dataUrl: "",
      type: raw.type,
      uploadedAt: raw.uploadedAt,
    });
    return { ...raw, objectKey };
  }
  return raw.dataUrl ? raw : null;
}

function dataUrlToBytes(dataUrl) {
  const base64 = String(dataUrl || "").split(",")[1] || "";
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
  return bytes;
}

function bytesToDataUrl(bytes, type) {
  let binary = "";
  for (const byte of bytes) binary += String.fromCharCode(byte);
  return `data:${type || "application/octet-stream"};base64,${btoa(binary)}`;
}

function findDoctorOptionByKey(options, key) {
  const normalizedKey = normalizeRosterName(key || "");
  if (!normalizedKey) return null;
  return (options || []).find((doctor) => {
    if (normalizeRosterName(doctor?.key || "") === normalizedKey) return true;
    return (doctor?.aliases || []).some((alias) => normalizeRosterName(alias?.key || "") === normalizedKey);
  }) || null;
}

function doctorKeysForOption(doctor) {
  const keys = [
    doctor?.key,
    ...(Array.isArray(doctor?.aliases) ? doctor.aliases.map((alias) => alias.key) : []),
  ];
  return [...new Set(keys.map((key) => normalizeRosterName(key || "")).filter(Boolean))];
}

async function creatorDoctorOptionsForD1(db, index) {
  const canonicalDoctors = await queryCanonicalDoctors(db).catch(() => []);
  return canonicalDoctors;
}

async function resolveRosterFileDoctorRows(db, options = {}) {
  const doctorRows = options.doctorRows || await queryRosterFileDoctors(db).catch(() => []);
  if (!doctorRows.length) return [];
  const requestedKey = normalizeRosterName(options.doctorKey || "");
  const selectedOption = findDoctorOptionByKey(options.doctorOptions || [], requestedKey);
  const candidateKeys = new Set([requestedKey, ...doctorKeysForOption(selectedOption)]);
  const candidateIdentities = new Set([
    rosterIdentityKey(options.doctorKey || ""),
    rosterIdentityKey(selectedOption?.displayName || ""),
    ...(selectedOption?.aliases || []).flatMap((alias) => [
      rosterIdentityKey(alias.displayName || ""),
      rosterIdentityKey(alias.key || ""),
    ]),
  ].filter(Boolean));
  const matched = [];
  for (const row of doctorRows) {
    const rowKey = normalizeRosterName(row.doctorKey || "");
    const rowIdentity = rosterIdentityKey(row.displayName || row.doctorKey || "");
    const directMatch = candidateKeys.has(rowKey) || candidateIdentities.has(rowIdentity);
    const fuzzyMatch = [...candidateIdentities].some((identity) => identity && (nameTokenMatch(identity, rowIdentity) || likelySameRosterName(identity, rowIdentity)));
    if (!directMatch && !fuzzyMatch) continue;
    const existing = matched.find((item) => item.fileId === row.fileId);
    if (existing && existing.eventCount >= row.eventCount) continue;
    if (existing) {
      const index = matched.indexOf(existing);
      matched.splice(index, 1);
    }
    matched.push(row);
  }
  return matched.sort((left, right) => left.fileId.localeCompare(right.fileId) || left.sourceType.localeCompare(right.sourceType));
}

function rosterFileDoctorDiagnostic(row) {
  return {
    fileId: row.fileId,
    fileName: row.fileName || "",
    sourceType: row.sourceType || row.fileSourceType || "",
    doctorKey: row.doctorKey,
    displayName: row.displayName,
    eventCount: Number(row.eventCount || 0),
  };
}

function sanitizeSnapshotCustomEvents(items, defaultOwnerEmail = "") {
  const ownerEmail = normalizeEmail(defaultOwnerEmail);
  const events = (Array.isArray(items) ? items : [])
    .filter((item) => item && item.id && item.title && item.startDate && item.endDate)
    .map((item) => ({
      id: String(item.id),
      ownerEmail: normalizeEmail(item.ownerEmail || ownerEmail),
      title: String(item.title),
      startDate: String(item.startDate).slice(0, 10),
      endDate: String(item.endDate).slice(0, 10),
      allDay: item.allDay === true,
      startTime: item.allDay ? "" : String(item.startTime || ""),
      endTime: item.allDay ? "" : String(item.endTime || ""),
      location: String(item.location || ""),
      include: item.include !== false,
    }))
    .filter((item) => !ownerEmail || !item.ownerEmail || item.ownerEmail === ownerEmail);
  return latestCustomEventsByIdentity(events);
}

function stripRelationalCustomEventsFromSession(session) {
  if (!session || typeof session !== "object") return {};
  const { customEvents, ...rest } = session;
  return rest;
}

function latestCustomEventsById(events) {
  const byId = new Map();
  for (const event of events || []) {
    byId.delete(event.id);
    byId.set(event.id, event);
  }
  return [...byId.values()];
}

function latestCustomEventsByIdentity(events) {
  const byIdentity = new Map();
  for (const event of latestCustomEventsById(events)) {
    const key = [
      normalizeEmail(event.ownerEmail),
      event.title,
      event.startDate,
      event.endDate,
      event.allDay ? "all-day" : `${event.startTime}|${event.endTime}`,
      event.location,
    ].join("|");
    byIdentity.delete(key);
    byIdentity.set(key, event);
  }
  return [...byIdentity.values()];
}

async function buildIssueConfig(store, email = "", db = null, knownRecord = null) {
  const globalParserExtensions = await loadD1ParserExtensionRules(db);
  const record = knownRecord && normalizeEmail(knownRecord.email) === normalizeEmail(email) ? knownRecord : email
    ? await loadAccountMirror(db, email).catch(() => null)
    : null;
  const role = record?.role || roleForEmail(email);
  const localParserExtensions = sanitizeParserExtensionRules(record?.localParserExtensions);
  return {
    parserExtensions: mergeParserExtensionSets(globalParserExtensions, localParserExtensions),
    globalParserExtensions,
    localParserExtensions,
    parserRuleSuggestions: (role === "creator" || role === "owner") ? await loadParserRuleSuggestions(null, db) : [],
    dismissedFingerprints: [],
    ignoredFingerprints: [],
  };
}

async function clearIssueFromAllUsers(storeOrDb, fingerprint) {
  const normalizedFingerprint = sanitizeIssueFingerprint(fingerprint);
  if (!normalizedFingerprint) return;
  const sourceRecords = await listAccountMirrors(storeOrDb).catch(() => []);
  for (const record of sourceRecords) {
    if (!record?.adminIssues?.length) continue;
    const nextIssues = sanitizeAdminIssues(record.adminIssues).filter((issue) => issue.fingerprint !== normalizedFingerprint);
    if (nextIssues.length === sanitizeAdminIssues(record.adminIssues).length) continue;
    await persistAccountRecord(storeOrDb, {
      ...record,
      adminIssues: nextIssues,
      updatedAt: new Date().toISOString(),
    });
  }
}

async function cleanupResolvedAdminIssues(storeOrDb) {
  const records = await listAccountMirrors(storeOrDb).catch(() => []);
  for (const record of records) {
    if (!record?.adminIssues?.length) continue;
    const existingIssues = sanitizeAdminIssues(record.adminIssues);
    const nextIssues = [];
    for (const issue of existingIssues) {
      if (await isIssueResolvedByParserRules(null, record.email, issue, storeOrDb)) continue;
      nextIssues.push(issue);
    }
    if (nextIssues.length === existingIssues.length) continue;
    await persistAccountRecord(storeOrDb, {
      ...record,
      adminIssues: nextIssues,
      updatedAt: new Date().toISOString(),
    });
  }
}

async function clearIssuesResolvedByParserRule(storeOrDb, rule) {
  const normalizedRule = sanitizeParserExtensionRule(rule);
  if (!normalizedRule) return;
  const sourceRecords = await listAccountMirrors(storeOrDb).catch(() => []);
  for (const record of sourceRecords) {
    if (!record?.adminIssues?.length) continue;
    const existingIssues = sanitizeAdminIssues(record.adminIssues);
    const nextIssues = existingIssues.filter((issue) => !issueMatchesParserRule(issue, normalizedRule));
    if (nextIssues.length === existingIssues.length) continue;
    await persistAccountRecord(storeOrDb, {
      ...record,
      adminIssues: nextIssues,
      updatedAt: new Date().toISOString(),
    });
  }
}

async function clearIssuesResolvedByParserRuleForUser(storeOrDb, email, rule) {
  const normalizedRule = sanitizeParserExtensionRule(rule);
  const normalizedEmail = normalizeEmail(email);
  if (!normalizedRule || !normalizedEmail) return;
  const record = await loadAccountMirror(storeOrDb, normalizedEmail).catch(() => null);
  if (!record?.adminIssues?.length) return;
  const existingIssues = sanitizeAdminIssues(record.adminIssues);
  const nextIssues = existingIssues.filter((issue) => !issueMatchesParserRule(issue, normalizedRule));
  if (nextIssues.length === existingIssues.length) return;
  await persistAccountRecord(storeOrDb, {
    ...record,
    adminIssues: nextIssues,
    updatedAt: new Date().toISOString(),
  });
}

function issueMatchesParserRule(issue, rule) {
  const source = sanitizeIssueSource(issue?.source);
  const seniority = sanitizeRuleSeniority(issue?.seniority);
  const issueCode = parserRuleCodeForIssue(issue);
  const fingerprint = sanitizeIssueFingerprint(issue?.fingerprint);
  const ruleFingerprint = issueFingerprint(rule.source, rule.code, rule.seniority);
  return source === rule.source
    && seniority === rule.seniority
    && (issueCode === rule.code || fingerprint === ruleFingerprint);
}

async function propagateDerivedShiftCodeIssues(db, doctors = [], issuesByDoctor = {}) {
  const affectedDoctors = (Array.isArray(doctors) ? doctors : []).filter((doctor) => {
    const rawKey = String(doctor?.key || "").trim();
    const key = normalizeRosterName(rawKey);
    return (Array.isArray(issuesByDoctor?.[rawKey]) && issuesByDoctor[rawKey].length)
      || (Array.isArray(issuesByDoctor?.[key]) && issuesByDoctor[key].length);
  }).slice(0, 40);
  if (!affectedDoctors.length) return;
  const claimedAccounts = await queryClaimedAccountsForRosterDoctors(db, affectedDoctors, { maximumDoctors: 40 }).catch(() => []);
  if (!claimedAccounts.length) return;
  const globalParserExtensions = await loadD1ParserExtensionRules(db);
  const updatesByEmail = new Map();
  const now = new Date().toISOString();
  for (const doctor of Array.isArray(doctors) ? doctors : []) {
    const key = normalizeRosterName(doctor?.key || "");
    if (!key) continue;
    const rawKey = String(doctor?.key || "").trim();
    const issues = Array.isArray(issuesByDoctor?.[rawKey])
      ? issuesByDoctor[rawKey]
      : Array.isArray(issuesByDoctor?.[key])
        ? issuesByDoctor[key]
        : [];
    if (!issues.length) continue;
    const resolvedAccount = resolveDoctorAccountFromIndex(claimedAccounts, doctor);
    const targetEmail = normalizeEmail(resolvedAccount?.email);
    if (!targetEmail) continue;
    const targetRecord = updatesByEmail.get(targetEmail) || await loadAccountMirror(db, targetEmail).catch(() => null);
    if (!targetRecord) continue;
    const ruleSets = mergeParserExtensionSets(
      sanitizeParserExtensionRules(globalParserExtensions),
      sanitizeParserExtensionRules(targetRecord.localParserExtensions),
    );
    const incoming = [];
    for (const rawIssue of issues) {
      const issue = adminIssueFromRosterDiagnostic(rawIssue, now);
      if (!issue || !isShiftCodeAdminIssue(issue)) continue;
      if (isIssueResolvedByRuleSets(issue, ruleSets)) continue;
      incoming.push(issue);
    }
    if (!incoming.length) continue;
    updatesByEmail.set(targetEmail, {
      ...targetRecord,
      adminIssues: mergeAdminIssues(targetRecord.adminIssues, incoming),
      updatedAt: now,
    });
  }
  for (const record of updatesByEmail.values()) {
    await upsertAccountMirror(db, record);
  }
}

async function listUnresolvedRosterShiftCodes(db) {
  const rows = await queryUnresolvedRosterShiftIssueRows(db, { limit: 5000 });
  if (!rows.length) return [];
  const globalRuleSets = sanitizeParserExtensionRules(await loadD1ParserExtensionRules(db));
  const byKey = new Map();
  for (const rawIssue of rows) {
    const source = sanitizeIssueSource(rawIssue?.source);
    const seniority = sanitizeRuleSeniority(rawIssue?.seniority);
    const rawValue = String(rawIssue?.rawValue || "").trim();
    const code = parserRuleCodeForIssue({ ...rawIssue, source, seniority, rawValue });
    const message = String(rawIssue?.message || "").trim();
    if (!source || !code || !rawValue || !message) continue;
    const issue = sanitizeAdminIssues([{
      id: rawIssue?.id || issueFingerprint(source, rawValue || code, seniority),
      message,
      source,
      seniority,
      date: rawIssue?.startDay || rawIssue?.date,
      rawValue,
      code,
      timeLabel: rawIssue?.timeLabel,
      suggestedTitle: rawIssue?.suggestedTitle,
      fingerprint: issueFingerprint(source, rawValue || code, seniority),
      firstSeenAt: rawIssue?.startDay || "",
      lastSeenAt: rawIssue?.startDay || "",
      count: 1,
    }])[0];
    if (!issue || !isShiftCodeAdminIssue({ ...issue, resolutionType: rawIssue?.resolutionType })) continue;
    if (isIgnoredRosterIssueValue(source, rawValue || code, seniority)) continue;
    if (isKnownResolvedShiftCodeValue(source, rawValue || code)) continue;
    if (isIssueResolvedByRuleSets(issue, globalRuleSets)) continue;
    const key = `${source}|${seniority}|${code}|${rawValue}|${message}`;
    const seenDate = String(rawIssue?.startDay || rawIssue?.date || "").slice(0, 10);
    const example = {
      id: String(rawIssue?.id || ""),
      doctorKey: String(rawIssue?.doctorKey || "").trim(),
      displayName: String(rawIssue?.displayName || rawIssue?.doctorKey || "Roster").trim(),
      date: seenDate,
      rawValue,
      timeLabel: String(rawIssue?.timeLabel || "").trim(),
      fileName: String(rawIssue?.fileName || "").trim(),
    };
    const existing = byKey.get(key);
    if (existing) {
      existing.count += 1;
      if (seenDate && (!existing.firstSeenAt || seenDate < existing.firstSeenAt)) existing.firstSeenAt = seenDate;
      if (seenDate && (!existing.lastSeenAt || seenDate > existing.lastSeenAt)) existing.lastSeenAt = seenDate;
      existing.examples.push(example);
      continue;
    }
    byKey.set(key, {
      id: `roster::${issue.fingerprint}`,
      origin: "roster",
      source,
      seniority,
      code,
      rawValue,
      message,
      doctorKey: String(rawIssue?.doctorKey || "").trim(),
      displayName: String(rawIssue?.displayName || rawIssue?.doctorKey || "").trim(),
      sampleName: String(rawIssue?.displayName || rawIssue?.doctorKey || "Roster").trim(),
      sampleDate: seenDate,
      count: 1,
      firstSeenAt: seenDate,
      lastSeenAt: seenDate,
      examples: [example],
    });
  }
  return [...byKey.values()].sort((left, right) => {
    if (left.source !== right.source) return left.source.localeCompare(right.source);
    if (left.code !== right.code) return left.code.localeCompare(right.code);
    return left.seniority.localeCompare(right.seniority);
  });
}

function adminIssueFromRosterDiagnostic(rawIssue, now = new Date().toISOString()) {
  const source = sanitizeIssueSource(rawIssue?.source);
  const seniority = sanitizeRuleSeniority(rawIssue?.seniority);
  const rawValue = String(rawIssue?.rawValue || "").trim();
  const code = String(rawIssue?.code || parserRuleCodeForIssue(rawIssue)).trim().toUpperCase();
  const message = String(rawIssue?.message || "").trim();
  const fingerprint = sanitizeIssueFingerprint(rawIssue?.fingerprint || issueFingerprint(source, rawValue || code, seniority));
  return sanitizeAdminIssues([{
    id: String(rawIssue?.id || fingerprint).trim(),
    message,
    source,
    seniority,
    date: rawIssue?.date || rawIssue?.startDay,
    rawValue,
    code,
    timeLabel: rawIssue?.timeLabel,
    suggestedTitle: rawIssue?.suggestedTitle,
    fingerprint,
    firstSeenAt: now,
    lastSeenAt: now,
    count: 1,
  }])[0] || null;
}

function isShiftCodeAdminIssue(issue) {
  const message = String(issue?.message || "").toLowerCase();
  return Boolean(parserRuleCodeForIssue(issue))
    && (message.includes("shift code not recognised") || message.includes("shift label not recognised") || issue?.resolutionType === "shift_code");
}

async function isIssueResolvedByParserRules(store, email, issue, db = null) {
  const source = sanitizeIssueSource(issue?.source);
  const seniority = sanitizeRuleSeniority(issue?.seniority);
  const code = parserRuleCodeForIssue(issue);
  if (!source || !code) return false;
  if (isIgnoredRosterIssueValue(source, issue?.rawValue || code, seniority)) return true;
  if (isKnownResolvedShiftCodeValue(source, issue?.rawValue || code)) return true;
  const config = await buildIssueConfig(store, email, db);
  const rules = sanitizeParserExtensionRules(config.parserExtensions);
  const sourceRules = rules[source.toLowerCase()] || [];
  if (seniority === "Unknown") {
    return sourceRules.some((rule) => rule.source === source && rule.code === code);
  }
  return sourceRules.some((rule) => rule.source === source && rule.seniority === seniority && rule.code === code);
}

async function clearIssuesResolvedByIssue(storeOrDb, email, issue) {
  const normalizedEmail = normalizeEmail(email);
  if (!normalizedEmail) return;
  const record = await loadAccountMirror(storeOrDb, normalizedEmail).catch(() => null);
  if (!record?.adminIssues?.length) return;
  const existingIssues = sanitizeAdminIssues(record.adminIssues);
  const nextIssues = existingIssues.filter((item) => !sameParserIssue(item, issue));
  if (nextIssues.length === existingIssues.length) return;
  await persistAccountRecord(storeOrDb, {
    ...record,
    adminIssues: nextIssues,
    updatedAt: new Date().toISOString(),
  });
}

async function persistAccountRecord(storeOrDb, record) {
  if (!record?.email) return;
  await upsertAccountMirror(storeOrDb, record);
}

function sameParserIssue(left, right) {
  return sanitizeIssueSource(left?.source) === sanitizeIssueSource(right?.source)
    && sanitizeRuleSeniority(left?.seniority) === sanitizeRuleSeniority(right?.seniority)
    && parserRuleCodeForIssue(left) === parserRuleCodeForIssue(right);
}

function parserRuleCodeForIssue(issue) {
  const code = String(issue?.code || "").trim().toUpperCase();
  if (code) return code;
  return parserRuleCodeFromRawValue(issue?.source, issue?.rawValue);
}

function parserRuleCodeFromRawValue(sourceValue, rawValue) {
  const source = sanitizeIssueSource(sourceValue);
  const text = String(rawValue || "").trim();
  const upper = text.toUpperCase();
  if (source === "DDH") return normalizeDdhParserRuleCodeText(text);
  const timedCode = parserRuleCodeFromTimedRawValue(source, upper);
  if (timedCode) return timedCode;
  return upper;
}

function parserRuleCodeFromTimedRawValue(source, value) {
  const prefixMatch = String(value || "").match(/^\s*(\d{2}):?(\d{2})\s*[-–]\s*(\d{2}):?(\d{2})(?:\s*(.+?))?\s*$/);
  if (prefixMatch) {
    const label = String(prefixMatch[5] || "").trim().toUpperCase();
    if (label) return label;
    return inferParserRulePeriodCode([Number(prefixMatch[1]), Number(prefixMatch[2])], source);
  }
  const suffixMatch = String(value || "").match(/^\s*(.+?)\s+(\d{2}):?(\d{2})\s*[-–]\s*(\d{2}):?(\d{2})\s*$/);
  return suffixMatch ? suffixMatch[1].trim().toUpperCase() : "";
}

function inferParserRulePeriodCode(startHm, source = "") {
  const [hour] = startHm;
  if (hour >= 22 || hour < 6) return "NIGHT";
  if (source === "MCH" ? hour >= 12 : hour >= 14) return "PM";
  return "AM";
}

function normalizeDdhParserRuleCodeText(value) {
  const text = String(value || "").trim();
  const upper = text.toUpperCase();
  const aliases = new Map([
    ["CLINICAL SUPPORT", "CS"],
    ["SSU SMS", "SSU"],
    ["ORANGE PM (ON-CALL)", "ORANGE PM"],
    ["PM FAST IC", "FAST PM"],
    ["ORANGE AM IC", "ORANGE AM"],
    ["ONSITE CS", "CS ONSITE"],
  ]);
  return aliases.get(upper) || upper;
}

function isKnownResolvedShiftCodeValue(sourceValue, rawValue) {
  const source = sanitizeIssueSource(sourceValue);
  const code = parserRuleCodeFromRawValue(source, rawValue);
  if (!source || !code) return false;
  if (["AM", "PM", "NIGHT"].includes(code)) return true;
  if (code === "PHNW") return true;
  if (source === "MCH" && ["CS", "OCS", "0CS", "CSOS"].includes(code)) return true;
  if (source === "DDH") {
    if (["CS", "CS ONSITE", "SSU", "DAY OFF IN LIEU"].includes(code)) return true;
    if (/^(ORANGE|SILVER|FAST|AVAO|ROVER)\s+(AM|PM)$/.test(code)) return true;
  }
  return false;
}

function sanitizeRepositoryFileIds(ids = []) {
  return [...new Set((Array.isArray(ids) ? ids : [])
    .map((id) => String(id || "").trim())
    .filter(Boolean))];
}

function sanitizeRepositoryFile(file) {
  if (!file?.id) return null;
  return {
    id: String(file.id),
    name: String(file.name || "roster.xlsx"),
    size: Number(file.size || 0),
    lastModified: Number(file.lastModified || 0),
    addedAt: String(file.addedAt || ""),
    uploadedAt: String(file.uploadedAt || ""),
    uploadedBy: normalizeEmail(file.uploadedBy || ""),
    sourceType: String(file.sourceType || "unknown").toLowerCase(),
    doctors: sanitizeRepositoryDoctors(file.doctors),
    active: file.active !== false,
  };
}

function sanitizeRepositoryDoctors(doctors) {
  if (!Array.isArray(doctors)) return [];
  return doctors
    .map((doctor) => ({
      key: normalizeRosterName(doctor?.key || ""),
      displayName: formatRosterDisplayName(doctor?.displayName || doctor?.key || ""),
      sourceType: String(doctor?.sourceType || "").toLowerCase(),
    }))
    .filter((doctor) => doctor.key && doctor.displayName);
}

function repositoryImportRef(item) {
  return {
    repoId: item.repoId || item.repositoryId || item.id,
    id: item.repoId || item.repositoryId || item.id,
    name: item.name || "roster.xlsx",
    size: Number(item.size || 0),
    lastModified: Number(item.lastModified || 0),
    addedAt: item.addedAt || "",
    sourceType: item.sourceType || "pending",
  };
}

function importsChanged(current = [], next = []) {
  return JSON.stringify((current || []).map(repositoryImportRef)) !== JSON.stringify((next || []).map(repositoryImportRef));
}

function sanitizeAvailableDoctors(value) {
  if (!Array.isArray(value)) return [];
  return value
    .map((doctor) => ({
      key: normalizeRosterName(doctor?.key || ""),
      displayName: formatRosterDisplayName(doctor?.displayName || doctor?.key || ""),
      sourceType: String(doctor?.sourceType || "").toLowerCase(),
      sourceTypes: sanitizeSourceTypes(doctor?.sourceTypes || (doctor?.sourceType ? [doctor.sourceType] : [])),
      claimedBy: normalizeEmail(doctor?.claimedBy || ""),
      claimedByName: String(doctor?.claimedByName || "").trim(),
      accountEmail: normalizeEmail(doctor?.accountEmail || doctor?.claimedBy || ""),
      aliases: Array.isArray(doctor?.aliases)
        ? doctor.aliases.map((alias) => ({
            key: normalizeRosterName(alias?.key || ""),
            displayName: formatRosterDisplayName(alias?.displayName || alias?.key || ""),
            sourceType: String(alias?.sourceType || "").toLowerCase(),
          })).filter((alias) => alias.key && alias.displayName)
        : [],
    }))
    .filter((doctor) => doctor.key && doctor.displayName);
}

function sanitizeSnapshotPreview(value) {
  if (!value || typeof value !== "object") return null;
  return JSON.parse(JSON.stringify(value));
}

function sanitizeDetectedSources(value) {
  const input = value && typeof value === "object" ? value : {};
  return {
    mmc: Array.isArray(input.mmc) ? input.mmc.map((item) => String(item || "")).filter(Boolean) : [],
    ddh: Array.isArray(input.ddh) ? input.ddh.map((item) => String(item || "")).filter(Boolean) : [],
    casey: Array.isArray(input.casey) ? input.casey.map((item) => String(item || "")).filter(Boolean) : [],
    mch: Array.isArray(input.mch) ? input.mch.map((item) => String(item || "")).filter(Boolean) : [],
    vhh: Array.isArray(input.vhh) ? input.vhh.map((item) => String(item || "")).filter(Boolean) : [],
  };
}

function detectedSourcesForSnapshot(value) {
  const imports = Array.isArray(value) && value.some((item) => item && typeof item === "object")
    ? value
    : sanitizeSourceTypes(Array.isArray(value) ? value : []).map((sourceType) => ({ sourceType, name: sourceType }));
  return {
    mmc: imports.filter((item) => item.sourceType === "mmc").map((item) => String(item.name || item.sourceType || "mmc")),
    ddh: imports.filter((item) => item.sourceType === "ddh").map((item) => String(item.name || item.sourceType || "ddh")),
    casey: imports.filter((item) => item.sourceType === "casey").map((item) => String(item.name || item.sourceType || "casey")),
    mch: imports.filter((item) => item.sourceType === "mch").map((item) => String(item.name || item.sourceType || "mch")),
    vhh: imports.filter((item) => item.sourceType === "vhh").map((item) => String(item.name || item.sourceType || "vhh")),
  };
}

function sanitizeSnapshotFileRefs(value) {
  if (!Array.isArray(value)) return [];
  return value
    .map((item) => repositoryImportRef(item))
    .filter((item) => item.id);
}

function sanitizeSnapshotRecord(value) {
  if (!value || typeof value !== "object") return null;
  const ownerType = String(value.ownerType || "").trim();
  const ownerId = String(value.ownerId || "").trim();
  const preview = sanitizeSnapshotPreview(value.preview);
  if (!ownerType || !ownerId || !preview) return null;
  return {
    ownerType,
    ownerId,
    schemaVersion: Number(value.schemaVersion || SNAPSHOT_SCHEMA_VERSION) || SNAPSHOT_SCHEMA_VERSION,
    buildStamp: String(value.buildStamp || "").trim(),
    builtAt: String(value.builtAt || ""),
    preview,
    session: value.session && typeof value.session === "object" ? JSON.parse(JSON.stringify(value.session)) : {},
    doctorOptions: sanitizeAvailableDoctors(value.doctorOptions),
    detectedSources: sanitizeDetectedSources(value.detectedSources),
    fileRefs: sanitizeSnapshotFileRefs(value.fileRefs),
    subscriptionFeeds: sanitizeSubscriptionFeeds(value.subscriptionFeeds),
    profileCoverage: sanitizeProfileCoverage(value.profileCoverage),
  };
}

function sanitizeProfileCoverage(value) {
  if (!value || typeof value !== "object") return null;
  return {
    matchedAliases: Array.isArray(value.matchedAliases) ? value.matchedAliases.map(rosterFileDoctorDiagnostic) : [],
    matchedFiles: Array.isArray(value.matchedFiles) ? value.matchedFiles.map((item) => String(item || "")).filter(Boolean) : [],
    zeroEventAliases: Array.isArray(value.zeroEventAliases) ? value.zeroEventAliases.map(rosterFileDoctorDiagnostic) : [],
    absentSources: sanitizeSourceTypes(value.absentSources),
  };
}

function repositoryImportRefsForClaims(index, claims) {
  const claimSet = new Set(sanitizeClaims(claims).map((claim) => `${claim.sourceType}:${claim.key}`));
  const refs = [];
  for (const file of index.files || []) {
    if (file.active === false) continue;
    const hasClaim = sanitizeRepositoryDoctors(file.doctors).some((doctor) => claimSet.has(`${doctor.sourceType}:${doctor.key}`));
    if (hasClaim) refs.push(repositoryImportRef(file));
  }
  return refs;
}

function repositoryImportRefsForAccount(index, record) {
  const claims = sanitizeClaims(record?.claims);
  return repositoryImportRefsForClaims(index, claims);
}

async function d1RepositoryImportRefsForClaims(db, claims) {
  return await queryBoundedClaimFileRefs(db, sanitizeClaims(claims));
}

async function linkedDoctorProfilesForClaims(store, claims, db = null) {
  const d1Profiles = await queryDoctorProfileMirrors(db, sanitizeClaims(claims).map(claim => claim.key));
  return filterLinkedDoctorProfiles(d1Profiles, claims);
}

function filterLinkedDoctorProfiles(profiles, claims) {
  const claimSourcesByKey = new Map();
  for (const claim of sanitizeClaims(claims)) {
    if (!claimSourcesByKey.has(claim.key)) claimSourcesByKey.set(claim.key, new Set());
    claimSourcesByKey.get(claim.key).add(claim.sourceType);
  }
  const matches = [];
  for (const profile of profiles || []) {
    if (!profile) continue;
    const allowedSources = claimSourcesByKey.get(profile.doctorKey);
    if (!allowedSources) continue;
    if (!profile.sourceTypes.every((sourceType) => allowedSources.has(sourceType))) continue;
    matches.push(profile);
  }
  return matches;
}

function mergeProfileSessionIntoState(state, profiles, ownerEmail = "") {
  const session = state?.session && typeof state.session === "object" ? { ...state.session } : {};
  const mergedOverrides = { ...(session.overrides && typeof session.overrides === "object" ? session.overrides : {}) };
  const mergedConflictSelections = { ...(session.conflictSelections && typeof session.conflictSelections === "object" ? session.conflictSelections : {}) };
  const mergedCustomEvents = Array.isArray(session.customEvents) ? [...session.customEvents] : [];
  for (const profile of profiles || []) {
    const profileSession = profile.state?.session && typeof profile.state.session === "object" ? profile.state.session : {};
    Object.assign(mergedOverrides, profileSession.overrides && typeof profileSession.overrides === "object" ? profileSession.overrides : {});
    Object.assign(mergedConflictSelections, profileSession.conflictSelections && typeof profileSession.conflictSelections === "object" ? profileSession.conflictSelections : {});
    for (const event of Array.isArray(profileSession.customEvents) ? profileSession.customEvents : []) {
      const reassigned = {
        ...event,
        ownerEmail: normalizeEmail(ownerEmail || event.ownerEmail || ""),
      };
      mergedCustomEvents.push(reassigned);
    }
  }
  return {
    ...state,
    session: {
      ...session,
      overrides: mergedOverrides,
      conflictSelections: mergedConflictSelections,
      customEvents: latestCustomEventsByIdentity(sanitizeSnapshotCustomEvents(mergedCustomEvents, ownerEmail)),
    },
  };
}

async function canonicalDoctorOptionForProfile(db, profile) {
  const canonicalDoctors = await queryCanonicalDoctors(db).catch(() => []);
  const requestedKeys = doctorKeysForOption(profile);
  return requestedKeys.map((key) => findDoctorOptionByKey(canonicalDoctors, key)).find(Boolean)
    || canonicalDoctors.find((doctor) => rosterIdentityKey(doctor?.displayName || doctor?.key) === rosterIdentityKey(profile?.displayName || profile?.doctorKey))
    || null;
}

async function doctorProfileDiagnostics(db, profile) {
  const canonicalDoctor = await canonicalDoctorOptionForProfile(db, profile);
  const requestedKeys = [...new Set([
    ...doctorKeysForOption(profile),
    ...doctorKeysForOption(canonicalDoctor),
  ])];
  let diagnostics = await queryRosterFileDoctorsForKeys(db, requestedKeys).catch(() => []);
  if (!diagnostics.length) {
    const doctorRows = await queryRosterFileDoctors(db).catch(() => []);
    const fallbackDoctor = doctorRows.length ? await resolveCanonicalDoctorOptionForKey(db, doctorRows, profile?.doctorKey) : null;
    diagnostics = fallbackDoctor
      ? doctorRows.filter((row) => doctorKeysForOption(fallbackDoctor).includes(normalizeRosterName(row.doctorKey)))
      : [];
  }
  return diagnostics;
}

async function doctorProfileImportRefs(db, profile) {
  const doctorDiagnostics = await doctorProfileDiagnostics(db, profile);
  return repositoryImportRefsForDoctorProfile(null, profile, db, doctorDiagnostics);
}

async function repositoryImportRefsForDoctorProfile(store, profile, db = null, doctorDiagnostics = []) {
  const keysFromDiagnostics = [...new Set((doctorDiagnostics || [])
    .map((row) => normalizeRosterName(row?.doctorKey || ""))
    .filter(Boolean))];
  const keys = keysFromDiagnostics.length
    ? keysFromDiagnostics
    : doctorKeysForOption({
      key: profile?.doctorKey,
      aliases: profile?.aliases || [],
    });
  return await queryRosterFileRefsForDoctors(db, keys).catch(() => []);
}

async function loadDoctorProfileSnapshotInfo(store, profile, db = null, ownerEmail = "") {
  const derivedSnapshot = await buildDerivedDoctorProfileSnapshot(store, db, profile, ownerEmail, {
    requestedRange: defaultSnapshotRange(),
  });
  return {
    snapshot: derivedSnapshot,
    snapshotAvailable: Boolean(derivedSnapshot),
    snapshotStale: false,
    snapshotBuiltAt: derivedSnapshot?.builtAt || "",
    snapshotBuildStamp: "",
  };
}

async function queryDoctorProfileCalendarRevision(db, profile, ownerEmail = "") {
  if (!hasCalendarDb({ ROSTER_DB: db })) return "";
  const rosterRevision = await queryCalendarRevision(db, ownerEmail, {
    sourceTypes: sanitizeSourceTypes(profile?.sourceTypes),
  }).catch(() => "");
  const canonicalDoctor = await canonicalDoctorOptionForProfile(db, profile);
  const aliasKeys = [...new Set([
    ...doctorKeysForOption(profile),
    ...doctorKeysForOption(canonicalDoctor),
  ])].sort();
  return [
    `doctor-profile-v${DOCTOR_PROFILE_SNAPSHOT_VERSION}`,
    rosterRevision,
    String(profile?.profileId || ""),
    String(profile?.doctorKey || ""),
    sanitizeSourceTypes(profile?.sourceTypes).join(","),
    aliasKeys.join(","),
    stableJsonStringify(sortObjectKeys(profile?.state?.session || {})),
    String(profile?.updatedAt || ""),
  ].join("|");
}

async function loadDoctorProfileSnapshotPayload(context, profile, ownerEmail = "", options = {}) {
  const db = context.env?.ROSTER_DB;
  const requestedRange = boundedCalendarEventRange({
    startDate: options.startDate,
    endDate: options.endDate,
  });
  if (creatorDirectoryEnabled(context.env)) {
    setRequestOperationPhase(context, "published-profile");
    const locations = await loadAccountHospitalLocations(db, ownerEmail, profile.state?.session);
    if(context.env.IDENTITY_REVIEW_ENABLED==='true') {
      const aliases=await expandApprovedIdentityAliases(db,profile.aliases?.length?profile.aliases:(profile.sourceTypes||[]).map(sourceType=>({sourceType,key:profile.doctorKey})));
      profile={...profile,aliases,sourceTypes:[...new Set(aliases.map(a=>a.sourceType))],displayName:aliases.find(a=>a.preferredName)?.preferredName || profile.displayName};
    }
    return loadPublishedDoctorCalendar(context.env.ROSTER_FILES, {...profile,doctorArtifactsEnabled:context.env.SUBSCRIPTION_ARTIFACT_MODE==='ready'}, { cachedRevision:options.cachedRevision, range: requestedRange, today: australianDateKey(), locations, schemaVersion: SNAPSHOT_SCHEMA_VERSION });
  }
  const descriptor = buildDoctorProfileSnapshotCacheDescriptor(profile, requestedRange);
  setRequestOperationPhase(context, "revision");
  const calendarRevision = await queryDoctorProfileCalendarRevision(db, profile, ownerEmail);
  setRequestOperationPhase(context, "snapshot-registry");
  const payload = await loadSnapshotPayloadFromRegistry(context, {
    descriptor,
    calendarRevision,
    buildingRetryMs: DOCTOR_PROFILE_SNAPSHOT_BUILDING_RETRY_MS,
    cachedRevision: options.cachedRevision,
    allowInlineBuild: options.allowInlineBuild !== false,
    scheduleRebuild: options.skipRebuild === true ? null : () => scheduleDoctorProfileSnapshotWarmup(context, profile, ownerEmail, { reason: "stale-read" }),
    filterSnapshot: (snapshot) => filterCachedCalendarSnapshot(db, snapshot, ownerEmail),
    buildInline: () => buildAndStoreDoctorProfileSnapshot(context, {
      profile,
      ownerEmail,
      requestedRange,
      descriptor,
      revision: calendarRevision,
      reason: options.reason || "inline-build",
      onPhase: (phase) => setRequestOperationPhase(context, phase),
    }),
  });
  return { ...payload, calendarRevision };
}

async function buildAndStoreDoctorProfileSnapshot(context, job = {}) {
  const db = context.env?.ROSTER_DB;
  const cacheBucket = context.env?.ROSTER_CACHE;
  const requestedRange = job.requestedRange || defaultSnapshotRange();
  const descriptor = job.descriptor || buildDoctorProfileSnapshotCacheDescriptor(job.profile, requestedRange);
  const onPhase = typeof job.onPhase === "function" ? job.onPhase : () => {};
  onPhase("revision");
  const revision = String(job.revision || await queryDoctorProfileCalendarRevision(db, job.profile, job.ownerEmail || ""));
  const startedAt = Date.now();
  onPhase("snapshot-write-start");
  await upsertSnapshotRegistryEntry(db, {
    ...descriptor,
    requestedRevision: revision,
    builtRevision: "",
    status: "building",
    artifactKey: descriptor.artifactKey,
    builtAt: "",
    sizeBytes: 0,
    buildMs: 0,
    lastError: "",
  });
  try {
    const snapshot = await buildDerivedDoctorProfileSnapshot(null, db, job.profile, job.ownerEmail || "", {
      requestedRange,
      onPhase,
    });
    const buildMs = Date.now() - startedAt;
    const sizeBytes = snapshot ? JSON.stringify(snapshot).length : 0;
    if (snapshot && cacheBucket?.put) {
      onPhase("snapshot-artifact-write");
      await storeCachedSnapshot(cacheBucket, descriptor.artifactKey, snapshot, {
        revision,
        ownerType: descriptor.ownerType,
        ownerId: descriptor.ownerId,
        doctorKey: descriptor.doctorKey,
        rangeKey: descriptor.rangeKey,
      }).catch(() => null);
    }
    onPhase("snapshot-write-finalize");
    await upsertSnapshotRegistryEntry(db, {
      ...descriptor,
      requestedRevision: revision,
      builtRevision: revision,
      status: snapshot ? "ready" : "missing",
      artifactKey: descriptor.artifactKey,
      builtAt: snapshot?.builtAt || new Date().toISOString(),
      sizeBytes,
      buildMs,
      lastError: "",
    });
    return { snapshot, buildMs, sizeBytes, diagnostics: {} };
  } catch (error) {
    if (error?.code === "d1-statement-budget-exceeded") throw error;
    onPhase("snapshot-write-error");
    await upsertSnapshotRegistryEntry(db, {
      ...descriptor,
      requestedRevision: revision,
      builtRevision: "",
      status: "error",
      artifactKey: descriptor.artifactKey,
      builtAt: "",
      sizeBytes: 0,
      buildMs: Date.now() - startedAt,
      lastError: error?.message || String(error),
    }).catch(() => null);
    throw error;
  }
}

async function buildDerivedDoctorProfileSnapshot(store, db, profile, ownerEmail = "", options = {}) {
  if (!hasCalendarDb({ ROSTER_DB: db }) || !profile?.profileId || !profile?.doctorKey) return null;
  const requestedRange = boundedCalendarEventRange(options.requestedRange || {});
  const session = profile.state?.session && typeof profile.state.session === "object" ? profile.state.session : {};
  const settings = {
    ...defaultSettings(),
    ...(session.settings || {}),
  };
  const onPhase = typeof options.onPhase === "function" ? options.onPhase : () => {};
  onPhase("identity-lookup");
  const doctorDiagnostics = await doctorProfileDiagnostics(db, profile);
  const doctorKeys = doctorDiagnostics.length
    ? [...new Set(doctorDiagnostics.map((row) => normalizeRosterName(row.doctorKey)).filter(Boolean))]
    : doctorKeysForOption(profile);
  const hospitalLocations = await loadAccountHospitalLocations(db, ownerEmail, session).catch(() => null);
  // This is an identity view, not a file-diagnostics report. Expanding a
  // doctor's roster history into a large file/doctor OR predicate can exceed
  // D1's native SQL statement budget. These indexed queries join only active
  // roster files, so their shape stays constant as historical files grow.
  onPhase("issues");
  const rosterIssues = await queryDoctorIssues(db, doctorKeys, { ...requestedRange, sourceTypes: sanitizeSourceTypes(profile.sourceTypes) });
  onPhase("active-events");
  const resolvedRosterEvents = applyEventOverrides(
    applyAccountHospitalLocations(
      await queryDoctorEvents(db, doctorKeys, { ...requestedRange, sourceTypes: sanitizeSourceTypes(profile.sourceTypes) }),
      hospitalLocations || {},
      { includeLocations: settings.includeLocations !== false },
    ),
    session.overrides || {},
  );
  const customEvents = customEventsToEvents(sanitizeSnapshotCustomEvents(session.customEvents, ""), settings, resolvedRosterEvents)
    .filter((event) => String(event?.start || "").slice(0, 10) <= requestedRange.endDate
      && String(event?.end || event?.start || "").slice(0, 10) >= requestedRange.startDate);
  const events = [
    ...resolvedRosterEvents,
    ...customEvents,
  ];
  if (!events.length) return null;
  const refs = await repositoryImportRefsForDoctorProfile(store, profile, db, doctorDiagnostics);
  const profileSources = sanitizeSourceTypes(profile.sourceTypes);
  const doctorOption = doctorDiagnostics.length ? buildDoctorOptionFromRows([...doctorDiagnostics]) : null;
  const doctorOptions = doctorOption
    ? [doctorOption]
    : [];
  const ruleSets = await snapshotPreviewIssueRuleSets(db, ownerEmail);
  return sanitizeSnapshotRecord({
    ownerType: "doctor-profile",
    ownerId: profile.profileId,
    schemaVersion: SNAPSHOT_SCHEMA_VERSION,
    builtAt: new Date().toISOString(),
    buildStamp: "d1-derived",
    preview: buildPreviewFromDerivedEvents(events, {
      customEventsMaterialized: true,
      issues: filterStoredRosterIssuesForPreview(rosterIssues, ruleSets),
    }),
    session: session && Object.keys(session).length ? session : { doctorKey: profile.doctorKey },
    doctorOptions: doctorOptions.length ? doctorOptions : [{
      key: profile.doctorKey,
      displayName: profile.displayName,
      sourceTypes: profileSources,
      aliases: profileSources.map((sourceType) => ({
        sourceType,
        key: profile.doctorKey,
        displayName: profile.displayName,
      })),
    }],
    detectedSources: detectedSourcesForSnapshot(profileSources),
    fileRefs: refs,
    subscriptionFeeds: {},
    insightCache: null,
    profileCoverage: doctorProfileCoverage(doctorDiagnostics, doctorOption || profile, profileSources),
  });
}

async function filterSnapshotPreviewIssuesForOwner(db, snapshot, ownerEmail = "", record = null) {
  if (!snapshot?.preview || !Array.isArray(snapshot.preview.issues) || !snapshot.preview.issues.length) return snapshot;
  const ruleSets = await snapshotPreviewIssueRuleSets(db, ownerEmail, record);
  const issues = filterStoredRosterIssuesForPreview(snapshot.preview.issues, ruleSets);
  if (issues.length === snapshot.preview.issues.length) return snapshot;
  return {
    ...snapshot,
    preview: {
      ...snapshot.preview,
      issues,
    },
  };
}

async function filterCachedCalendarSnapshot(db, snapshot, ownerEmail = "", record = null) {
  return filterSnapshotCalendarEvents(
    await filterSnapshotPreviewIssuesForOwner(db, snapshot, ownerEmail, record),
  );
}

function filterSnapshotCalendarEvents(snapshot) {
  const existingEvents = Array.isArray(snapshot?.preview?.events) ? snapshot.preview.events : [];
  const events = filterCalendarRosterEvents(existingEvents);
  const eventsChanged = events.length !== existingEvents.length
    || events.some((event, index) => event !== existingEvents[index]);
  if (!eventsChanged) return snapshot;
  const eventIds = new Set(events.map((event) => String(event?.id || "")).filter(Boolean));
  const eventsById = new Map(events.map((event) => [String(event?.id || ""), event]).filter(([id]) => id));
  return {
    ...snapshot,
    preview: {
      ...snapshot.preview,
      ...previewSummary(events),
      events,
      review: (Array.isArray(snapshot.preview.review) ? snapshot.preview.review : [])
        .filter((item) => !item?.id || eventIds.has(String(item.id)))
        .map((item) => {
          const event = eventsById.get(String(item?.id || ""));
          return event ? {
            ...item,
            normalizedTitle: event.title,
            suggestedTitle: event.title,
            location: event.location || "",
            allDay: event.allDay === true,
            timeLabel: event.timeLabel || "",
          } : item;
        }),
    },
  };
}

async function snapshotPreviewIssueRuleSets(db, ownerEmail = "", record = null) {
  const globalParserExtensions = await loadD1ParserExtensionRules(db);
  const accountRecord = record || (ownerEmail ? await loadAccountMirror(db, ownerEmail).catch(() => null) : null);
  return mergeParserExtensionSets(
    sanitizeParserExtensionRules(globalParserExtensions),
    sanitizeParserExtensionRules(accountRecord?.localParserExtensions),
  );
}

function filterStoredRosterIssuesForPreview(issues, ruleSets = {}) {
  return (Array.isArray(issues) ? issues : [])
    .filter((issue) => !isIssueResolvedByRuleSets(issue, ruleSets));
}

// Automatic linking only accepts one complete normalized spelling. Prefix,
// initial and middle-name alternatives remain suggestions for the user.
async function automaticallyLinkClearRosterName(db, record, directory, identityReviewEnabled) {
  if (record.nonClinical === true || sanitizeClaims(record.claims).length || directory.preparing
      || directory.missingSources?.length || !rosterIdentityKey(record.realName)) return record;
  if (identityReviewEnabled && await db.prepare('SELECT person_id FROM account_people WHERE email=?').bind(record.email).first()) return record;
  const candidates = matchDoctorClaims(directory.doctors, record.realName, record.email);
  const identity = rosterIdentityKey(record.realName);
  if (!candidates.length || candidates.length > MAX_ACCOUNT_CLAIMS
      || candidates.some(claim => rosterIdentityKey(claim.displayName) !== identity)
      || new Set(candidates.map(claim => claim.sourceType)).size !== candidates.length) return record;
  const available = await availableIdentitySuggestions(db, candidates, record.email);
  if (available.length !== candidates.length) return record;
  try {
    return await saveBoundedAccountClaims(db, record, candidates, { guardAutomaticIdentity: identityReviewEnabled });
  } catch (error) {
    // A concurrent claim/review leaves the person unlinked for confirmation.
    if (error.code === 'IDENTITY_CLAIM_CONFLICT') return record;
    throw error;
  }
}

function matchDoctorClaims(doctors, realName, email = "") {
  const claims = [];
  const identityCandidates = [realName, rosterNameFromEmail(email)]
    .map((value) => String(value || "").trim())
    .filter((value, index, values) => rosterIdentityKey(value) && values.indexOf(value) === index);
  if (!identityCandidates.length) return claims;
  for (const doctor of doctors || []) {
    if (!identityCandidates.some((identity) => doctorMatchesRealName(doctor, identity))) continue;
    const aliases = Array.isArray(doctor.aliases) && doctor.aliases.length ? doctor.aliases : [doctor];
    for (const alias of aliases) {
      claims.push({
        key: alias.key || doctor.key,
        displayName: alias.displayName || doctor.displayName,
        sourceType: alias.sourceType || doctor.sourceType,
        matchedAt: new Date().toISOString(),
      });
    }
  }
  return mergeClaims([], claims);
}

function rosterNameFromEmail(email) {
  const localPart = normalizeEmail(email).split("@")[0]?.split("+")[0] || "";
  const tokens = localPart
    .replace(/[._-]+/g, " ")
    .replace(/[^a-z\s']/gi, " ")
    .replace(/\s+/g, " ")
    .trim()
    .split(" ")
    .filter(Boolean);
  return tokens.length >= 2 ? tokens.join(" ") : "";
}

async function filterAvailableAutoClaims(claims, email, db = null) {
  const normalizedEmail = normalizeEmail(email);
  const accountIndex = await loadClaimedAccountIndex(null, db).catch(() => []);
  return sanitizeClaims(claims).filter((claim) => {
    const resolved = resolveDoctorAccountFromIndex(accountIndex, claim);
    return resolved.mode !== "claimed-account" || normalizeEmail(resolved.email) === normalizedEmail;
  });
}

async function repositoryDoctorCandidates(store, index, db = null, options = {}) {
  const accountIndex = await loadClaimedAccountIndex(store, db);
  const canonicalOptions = {
    includeZeroEventStandalone: options.hideZeroEventStandalone !== true,
  };
  const canonicalDoctors = await queryCanonicalDoctors(db, canonicalOptions).catch(() => []);
  if (canonicalDoctors.length) return attachClaimedAccountMetadata(canonicalDoctors, accountIndex);
  return [];
}

async function refreshCanonicalDoctors(db) {
  const doctorRows = await queryRosterFileDoctors(db).catch(() => []);
  if (!doctorRows.length) {
    await replaceCanonicalDoctors(db, []);
    return [];
  }
  const doctors = await buildCanonicalDoctorOptionsFromRows(db, doctorRows, {
    includeZeroEventStandalone: true,
  });
  await replaceCanonicalDoctors(db, doctors);
  return doctors;
}

async function syncRosterRepositoryToKeepFileIds(context, keepFileIds = [], options = {}) {
  const db = context.env.ROSTER_DB;
  const keepIds = sanitizeRepositoryFileIds(keepFileIds);
  const keepSet = new Set(keepIds);
  const activeFiles = await queryRosterFiles(db, { includeInactive: true }).catch(() => []);
  const rawFiles = await queryRawRosterFiles(db).catch(() => []);
  const allFileIds = [...new Set([
    ...activeFiles.map((file) => file.id),
    ...rawFiles.map((file) => file.id),
  ].filter(Boolean))];
  const removedFileIds = allFileIds.filter((id) => !keepSet.has(id));
  let sourceTypes = [];
  if (removedFileIds.length) {
    sourceTypes = await querySourceTypesForFileIds(db, removedFileIds).catch(() => []);
    for (const id of removedFileIds) {
      await deleteDerivedRosterFile(db, id);
      await deleteRetainedRosterSource(db, context.env.ROSTER_FILES, id);
    }
    await refreshCanonicalDoctors(db);
    scheduleSnapshotWarmupForSourceTypes(context, sourceTypes, { reason: options.reason || "syncRosterRepository" });
    scheduleFacilityDayRepublish(context, sourceTypes);
  }
  const verification = await verifyRosterFilesPurged(db, removedFileIds);
  const allPurged = !removedFileIds.length || verification.every((entry) => entry.purged === true);
  const status = await calendarStoreStatus(null, db, {
    doctorKey: normalizeRosterName(options.doctorKey || OWNER_DOCTOR_KEY),
    expectedFileIds: keepIds,
    lightweight: options.lightweight !== false,
  }).catch((error) => {
    if (removedFileIds.length && allPurged) {
      return {
        statusUnavailable: true,
        statusError: error?.message || "Could not refresh roster storage status after removal.",
      };
    }
    throw error;
  });
  const availableDoctors = await repositoryDoctorCandidates(null, null, db, {
    hideZeroEventStandalone: true,
    preferCanonical: true,
  }).catch((error) => {
    if (removedFileIds.length && allPurged) {
      status.availableDoctorsUnavailable = true;
      status.availableDoctorsError = error?.message || "Could not refresh doctor list after removal.";
      return [];
    }
    throw error;
  });
  return {
    keptFileIds: keepIds,
    removedFileIds,
    verification,
    allPurged,
    sourceTypes,
    availableDoctors,
    ...status,
  };
}

async function purgeRosterImports(context, fileIds, reason = "removeRosterImports") {
  const removedIds = sanitizeRepositoryFileIds(fileIds);
  if (!removedIds.length) return { removedIds: [], sourceTypes: [] };
  const db = context.env.ROSTER_DB;
  const activeFiles = await queryRosterFiles(db, { includeInactive: true }).catch(() => []);
  const rawFiles = await queryRawRosterFiles(db).catch(() => []);
  const allIds = [...new Set([
    ...activeFiles.map((file) => file.id),
    ...rawFiles.map((file) => file.id),
  ].filter(Boolean))];
  const removedSet = new Set(removedIds);
  const keepFileIds = allIds.filter((id) => !removedSet.has(id));
  const syncResult = await syncRosterRepositoryToKeepFileIds(context, keepFileIds, { reason });
  return { removedIds: syncResult.removedFileIds, sourceTypes: syncResult.sourceTypes || [] };
}

function deferCanonicalDoctorRefresh(context, reason = "roster-change") {
  // Roster publication already updates bounded identity membership.
  return Promise.resolve([]);
}

function scheduleDeferredDailyPresenceIndexing(context, job = {}) {
  const run = () => populateDailyPresenceForFile(context.env.ROSTER_DB, job.fileId, job.eventsByDoctor || {}, {
    sourceType: job.sourceType || "",
    doctors: job.doctors || [],
  }).catch((error) => {
    console.warn("Deferred daily presence indexing failed", {
      reason: job.reason || "roster-change",
      fileId: job.fileId || "",
      error: error?.message || String(error),
    });
  });
  if (typeof context.waitUntil === "function") {
    context.waitUntil(run());
    return Promise.resolve();
  }
  return run();
}

async function runCoreDerivedRosterSave(context, job = {}) {
  const fileId = String(job.file?.id || "");
  const phase = String(job.phase || "complete").toLowerCase();
  const db = context.env.ROSTER_DB;
  const filePayload = job.file || {};
  try {
    let result = null;
    if (phase === "start") {
      result = await startDerivedRosterFileSave(db, filePayload, job.doctors || []);
    } else if (phase === "events") {
      result = await appendDerivedRosterFileEvents(
        db,
        filePayload,
        job.doctors || [],
        job.eventsByDoctor || {},
        job.issuesByDoctor || {},
        { indexedEventCount: job.indexedEventCount },
      );
    } else if (phase === "finish") {
      const summary = await loadRosterFileStatusSummary(db, fileId);
      result = {
        ok: true,
        doctors: Number(summary?.indexedDoctors || 0),
        events: Number(summary?.eventCount || 0),
      };
      if (!result.events) {
        throw new Error("Roster save finished with 0 events in D1.");
      }
      if (Number(job.expectedEventCount || 0) > 0 && result.events !== Number(job.expectedEventCount)) {
        throw new Error(`Roster save finished with ${result.events}/${Number(job.expectedEventCount)} events in D1.`);
      }
      await propagateDerivedShiftCodeIssues(db, job.doctors || [], job.issuesByDoctor || {});
    } else {
      result = await replaceDerivedRosterFile(
        db,
        filePayload,
        job.doctors || [],
        job.eventsByDoctor || {},
        job.issuesByDoctor || {},
        {
          deferDailyPresence: false,
          maximumIncrementalFacts: job.maximumIncrementalFacts,
          deliveryGuard: job.deliveryGuard,
          reserveMaintenanceBudget: job.reserveMaintenanceBudget,
          deferredBudgetError: maintenanceBudgetDeferredError,
          facilityRefreshStatements: automaticFacilityPublicationEnabled(context.env, filePayload.sourceType)
            ? (dates, revision) => facilityRefreshStatements(db, filePayload.sourceType, dates, `${fileId}:${revision}`) : undefined,
        },
      );
      if (result?.unchanged !== true) {
        await propagateDerivedShiftCodeIssues(db, job.doctors || [], job.issuesByDoctor || {});
      }
    }
    // A semantic no-op must not cascade into supersession, presence,
    // membership or snapshot work. The automation endpoint may still update
    // its small sync-run/source bookkeeping records.
    if (phase === "complete" && result?.unchanged === true) {
      return { ok: true, result, supersession: null };
    }
    let effectiveFilePayload = filePayload;
    if (phase === "finish") {
      const replacesFileId = String(filePayload.replacesFileId || "").trim();
      if (filePayload.staged === true && replacesFileId) {
        const promotion = await promoteVerifiedStagedRosterFile(db, fileId, replacesFileId, {
          approvedRemovedEventIdentities: approvedHistoricalReparseRemovals(replacesFileId),
        });
        if (!promotion.ok) {
          const detail = stagedPromotionBlockerDetail(promotion.comparison);
          throw new Error(`Staged roster was not activated: ${promotion.reason || "promotion failed"}${detail}.`);
        }
        effectiveFilePayload = { ...filePayload, id: replacesFileId, active: true };
        result = { ...result, events: Number(promotion.comparison?.candidateEvents || result?.events || 0) };
      } else {
        await activateDerivedRosterFile(db, fileId);
        effectiveFilePayload = { ...filePayload, active: true };
      }
    }
    let supersession = null;
    if (phase === "complete" || phase === "finish") {
      // A retained-file reparse has already atomically replaced its original
      // rows. It must not run generic supersession against its temporary id.
      supersession = String(filePayload.replacesFileId || "").trim()
        ? { deactivated: [], ambiguous: [] }
        : await reconcileRosterFileSupersession(db, effectiveFilePayload, { uploaderEmail: job.email || "" });
      // This only applies to an independently uploaded replacement roster.
      // Reprocessing a retained file takes the guarded staging path above and
      // never reaches this deletion loop.
      for (const superseded of supersession.deactivated || []) {
        await deleteDerivedRosterFile(db, superseded.id);
      }
      const effectiveFileId = String(effectiveFilePayload.id || fileId);
      const postSave = () => {
        const presence = phase === "complete" || phase === "finish"
          ? Promise.resolve()
          : supersession?.savedTrimmed
          ? Promise.resolve()
          : Number(result?.events || 0) > 1200
            ? rebuildDailyPresenceForFile(db, effectiveFileId)
            : populateDailyPresenceForFile(db, effectiveFileId, job.eventsByDoctor || {}, {
              sourceType: String(filePayload.sourceType || "").toLowerCase(),
              doctors: job.doctors || [],
            });
        return Promise.resolve(presence)
          .then(() => null)
          .then(() => reconcileFacilityStaffDesignationsForRosterFile(db, effectiveFileId))
          .then(() => String(context.env.FACILITY_SHARED_METADATA_BUILD_ENABLED || "").toLowerCase() === "true"
            ? publishFacilityStaffMetadata(context, facilityBuildSources(context.env, [filePayload.sourceType]))
            : null)
          .then(() => String(context.env.FACILITY_SHARED_DAYS_BUILD_ENABLED || "").toLowerCase() === "true" && result?.affectedDates?.length && facilityBuildSources(context.env, [filePayload.sourceType]).length
            ? publishFacilityDays(context, String(filePayload.sourceType || "").toLowerCase(), result.affectedDates)
            : null)
          .then(() => deferCanonicalDoctorRefresh(context, job.reason || "saveDerivedCalendarFile"))
          .then(() => {
            scheduleSnapshotWarmupForSourceTypes(context, [String(filePayload.sourceType || "").toLowerCase()].filter(Boolean), {
              reason: job.reason || "saveDerivedCalendarFile",
            });
          });
      };
      if (typeof context.waitUntil === "function") {
        context.waitUntil(postSave().catch((error) => {
          console.warn("Deferred post-save indexing failed", {
            fileId,
            error: error?.message || String(error),
          });
        }));
      } else {
        await postSave();
      }
    }
    return { ok: true, result, supersession };
  } catch (error) {
    throw error;
  }
}

// A rejected staging run must be actionable without giving the background
// processor permission to replace live events.  This compact diagnostic is
// surfaced in its GitHub Actions log; the active roster remains untouched.
function stagedPromotionBlockerDetail(comparison) {
  const removed = Array.isArray(comparison?.removed) ? comparison.removed : [];
  const nearestByEventId = new Map((Array.isArray(comparison?.nearestCandidates) ? comparison.nearestCandidates : [])
    .map((entry) => [String(entry?.event?.id || ""), entry?.candidate || null]));
  const count = Number(comparison?.removedCount || 0);
  if (!count) return "";
  const grouped = new Map();
  for (const event of removed) {
    const raw = String(event?.rawValue || "(blank)").trim() || "(blank)";
    const entry = grouped.get(raw) || {
      count: 0,
      example: `${String(event?.doctorKey || "Unknown clinician")} ${String(event?.start || "").slice(0, 10)}`.trim(),
      nearest: nearestByEventId.get(String(event?.id || "")),
    };
    entry.count += 1;
    grouped.set(raw, entry);
  }
  const summary = [...grouped.entries()]
    .sort((left, right) => right[1].count - left[1].count || left[0].localeCompare(right[0]))
    .map(([raw, entry]) => {
      const candidate = entry.nearest;
      const candidateText = candidate
        ? `${String(candidate.title || candidate.rawValue || "event")} ${String(candidate.rawValue || "").trim()}`.trim()
        : "none";
      return `${raw} ×${entry.count} (${entry.example}; candidate: ${candidateText})`;
    })
    .join("; ");
  return ` (${count} event removal${count === 1 ? "" : "s"} require review: ${summary})`;
}

// Used by the token-protected automation ingress. Keeping this alongside the
// interactive save path ensures automated imports receive the same validation,
// supersession, presence-index and snapshot-warmup behaviour as creator uploads.
export async function runAutomatedDerivedRosterSave(context, job = {}) {
  const sourceId = String(job?.file?.sourceId || "").trim();
  if (!sourceId) throw new Error("An automation source id is required.");
  const contentHash = String(job?.file?.contentHash || "").trim().toLowerCase();
  const configuredReviewedLimit = Number(context?.env?.ROSTER_AUTOMATION_REVIEWED_FACT_LIMIT || 0);
  const reviewedLimit = reviewedRosterFactLimit(context?.env, sourceId, contentHash);
  if (configuredReviewedLimit > 0 && !reviewedLimit) {
    throw new Error("Reviewed roster fact budget does not match this workbook content.");
  }
  const requestedPhase = String(job.phase || "complete").toLowerCase();
  const phase = ["start", "events", "finish", "complete"].includes(requestedPhase) ? requestedPhase : "complete";
  return runCoreDerivedRosterSave(context, {
    ...job,
    phase,
    email: `automation:${sourceId}`,
    reason: `automation:${sourceId}`,
    maximumIncrementalFacts: reviewedLimit || undefined,
    reserveMaintenanceBudget: String(context.env.ROSTER_AUTOMATION_BOUNDED_IMPORT_ENABLED || "") === "true"
      ? (writes, reads) => reserveRosterMaintenanceBudget(context.env.ROSTER_DB, writes, reads) : undefined,
  });
}

async function runDeferredDerivedRosterSave(context, job = {}) {
  return runCoreDerivedRosterSave(context, job);
}

function attachClaimedAccountMetadata(doctors, accountIndex) {
  const seen = new Set();
  const candidates = [];
  for (const doctor of doctors || []) {
    const marker = `${doctor.sourceType}:${doctor.key}`;
    if (seen.has(marker)) continue;
    seen.add(marker);
    const resolved = resolveDoctorAccountFromIndex(accountIndex, doctor);
    candidates.push({
      key: doctor.key,
      displayName: doctor.displayName,
      sourceType: doctor.sourceType || doctor.sourceTypes?.[0] || "",
      sourceTypes: doctor.sourceTypes || [doctor.sourceType].filter(Boolean),
      aliases: doctor.aliases || [],
      hasEvents: doctor.hasEvents !== false,
      claimedBy: resolved.mode === "claimed-account" ? resolved.email : "",
      claimedByName: resolved.mode === "claimed-account" ? resolved.realName : "",
      accountEmail: resolved.mode === "claimed-account" ? resolved.email : "",
    });
  }
  return candidates.sort((left, right) => {
    const leftClaimed = left.claimedBy ? 1 : 0;
    const rightClaimed = right.claimedBy ? 1 : 0;
    if (leftClaimed !== rightClaimed) return leftClaimed - rightClaimed;
    return left.displayName.localeCompare(right.displayName) || left.sourceType.localeCompare(right.sourceType);
  });
}

function buildCreatorDoctorOptions(doctors) {
  const groups = new Map();
  for (const doctor of doctors || []) {
    const identity = rosterIdentityKey(doctor.displayName || doctor.key);
    if (!identity) continue;
    if (!groups.has(identity)) groups.set(identity, []);
    groups.get(identity).push({
      sourceType: doctor.sourceType,
      key: doctor.key,
      displayName: doctor.displayName,
      eventCount: Number(doctor.eventCount || 0),
    });
  }
  return [...groups.values()].map((aliases) => {
    aliases.sort((left, right) => sourcePriority(left.sourceType) - sourcePriority(right.sourceType) || left.displayName.localeCompare(right.displayName));
    const primary = aliases[0];
    return {
      key: primary.key,
      displayName: primary.displayName,
      sourceType: primary.sourceType,
      sourceTypes: [...new Set(aliases.map((alias) => alias.sourceType))],
      aliases,
      hasEvents: aliases.some((alias) => Number(alias.eventCount || 0) > 0),
    };
  }).sort((left, right) => left.displayName.localeCompare(right.displayName));
}

async function buildCanonicalDoctorOptionsFromRows(db, rows, options = {}) {
  const exactGroups = new Map();
  for (const row of rows || []) {
    const identity = rosterIdentityKey(row.displayName || row.doctorKey);
    if (!identity) continue;
    if (!exactGroups.has(identity)) exactGroups.set(identity, []);
    exactGroups.get(identity).push(row);
  }
  const groups = [...exactGroups.values()];
  const eventCache = new Map();
  const groupEvents = async (group) => {
    const key = group.map((row) => row.doctorKey).sort().join("|");
    if (!eventCache.has(key)) eventCache.set(key, queryDoctorEvents(db, [...new Set(group.map((row) => row.doctorKey))]));
    return await eventCache.get(key);
  };
  for (let leftIndex = 0; leftIndex < groups.length; leftIndex += 1) {
    for (let rightIndex = leftIndex + 1; rightIndex < groups.length; rightIndex += 1) {
      const left = groups[leftIndex];
      const right = groups[rightIndex];
      if (!isConservativeDoctorVariant(left, right)) continue;
      if (groupsShareFile(left, right)) continue;
      if (await groupsHaveConflictingWorkingEvents(await groupEvents(left), await groupEvents(right))) continue;
      left.push(...right);
      groups.splice(rightIndex, 1);
      rightIndex -= 1;
    }
  }
  return groups
    .filter((aliases) => options.includeZeroEventStandalone === true || aliases.some((alias) => Number(alias.eventCount || 0) > 0))
    .map(buildDoctorOptionFromRows)
    .sort((left, right) => left.displayName.localeCompare(right.displayName));
}

async function resolveCanonicalDoctorOptionForKey(db, rows, doctorKey) {
  const normalizedKey = normalizeRosterName(doctorKey || "");
  if (!normalizedKey) return null;
  const group = (rows || []).filter((row) => normalizeRosterName(row.doctorKey) === normalizedKey);
  if (!group.length) return null;
  const seen = new Set(group.map((row) => `${row.fileId}:${row.doctorKey}`));
  let existingEvents = await queryDoctorEvents(db, [...new Set(group.map((row) => row.doctorKey))]);
  for (const row of rows || []) {
    const marker = `${row.fileId}:${row.doctorKey}`;
    if (seen.has(marker) || !isConservativeDoctorVariant(group, [row]) || groupsShareFile(group, [row])) continue;
    const candidateEvents = await queryDoctorEvents(db, [row.doctorKey]);
    if (await groupsHaveConflictingWorkingEvents(existingEvents, candidateEvents)) continue;
    group.push(row);
    existingEvents = [...existingEvents, ...candidateEvents];
    seen.add(marker);
  }
  return buildDoctorOptionFromRows(group);
}

function buildDoctorOptionFromRows(aliases) {
  aliases.sort((left, right) => Number(right.eventCount || 0) - Number(left.eventCount || 0) || sourcePriority(left.sourceType) - sourcePriority(right.sourceType) || left.displayName.localeCompare(right.displayName));
  const primary = aliases[0];
  return {
    key: primary.doctorKey,
    displayName: primary.displayName,
    sourceType: primary.sourceType,
    sourceTypes: [...new Set(aliases.map((alias) => alias.sourceType))],
    aliases: aliases.map((alias) => ({
      sourceType: alias.sourceType,
      key: alias.doctorKey,
      displayName: alias.displayName,
      fileId: alias.fileId,
      fileName: alias.fileName,
      eventCount: Number(alias.eventCount || 0),
    })),
    hasEvents: aliases.some((alias) => Number(alias.eventCount || 0) > 0),
  };
}

function isConservativeDoctorVariant(leftRows, rightRows) {
  const left = rosterNameTokens(leftRows[0]?.displayName || leftRows[0]?.doctorKey || "");
  const right = rosterNameTokens(rightRows[0]?.displayName || rightRows[0]?.doctorKey || "");
  if (left.length < 2 || right.length < 2 || left.length !== right.length) return false;
  const leftGiven = left.slice(0, -1).join(" ");
  const rightGiven = right.slice(0, -1).join(" ");
  if (leftGiven !== rightGiven) return false;
  return levenshteinDistance(left.at(-1), right.at(-1)) === 1;
}

function groupsShareFile(left, right) {
  const files = new Set(left.map((row) => row.fileId));
  return right.some((row) => files.has(row.fileId));
}

async function groupsHaveConflictingWorkingEvents(leftEvents, rightEvents) {
  return leftEvents.some((left) => isWorkingRosterEvent(left) && rightEvents.some((right) => (
    isWorkingRosterEvent(right)
    && String(left.start || "") < String(right.end || right.start || "")
    && String(right.start || "") < String(left.end || left.start || "")
  )));
}

function isWorkingRosterEvent(event) {
  const title = String(event?.title || "").toLowerCase();
  return !["annual leave", "conference leave", "sick leave", "phnw", "public holiday"].some((label) => title.includes(label));
}

function levenshteinDistance(left, right) {
  const a = String(left || "");
  const b = String(right || "");
  const table = Array.from({ length: a.length + 1 }, (_, row) => Array.from({ length: b.length + 1 }, (_, col) => row ? (col ? 0 : row) : col));
  for (let row = 1; row <= a.length; row += 1) {
    for (let col = 1; col <= b.length; col += 1) {
      table[row][col] = Math.min(
        table[row - 1][col] + 1,
        table[row][col - 1] + 1,
        table[row - 1][col - 1] + (a[row - 1] === b[col - 1] ? 0 : 1),
      );
    }
  }
  return table[a.length][b.length];
}

function doctorProfileCoverage(rows, doctor, sourceTypes) {
  const keys = new Set(doctorKeysForOption(doctor));
  const matched = (rows || []).filter((row) => keys.has(normalizeRosterName(row.doctorKey)));
  const matchedSources = new Set(matched.map((row) => row.sourceType));
  return {
    matchedAliases: matched.map(rosterFileDoctorDiagnostic),
    matchedFiles: [...new Set(matched.map((row) => row.fileId))],
    zeroEventAliases: matched.filter((row) => Number(row.eventCount || 0) === 0).map(rosterFileDoctorDiagnostic),
    absentSources: (sourceTypes || []).filter((source) => !matchedSources.has(source)),
  };
}

function sourcePriority(sourceType) {
  return { mmc: 0, ddh: 1, casey: 2, mch: 3, vhh: 4 }[sourceType] ?? 99;
}

function sanitizeDoctorAccountResolutionInput(value) {
  const sourceTypes = sanitizeSourceTypes(value?.sourceTypes || (value?.sourceType ? [value.sourceType] : []));
  const aliases = Array.isArray(value?.aliases)
    ? value.aliases.map((alias) => ({
        key: normalizeRosterName(alias?.key || ""),
        displayName: formatRosterDisplayName(alias?.displayName || alias?.key || ""),
        sourceType: String(alias?.sourceType || "").toLowerCase(),
      })).filter((alias) => alias.key && alias.displayName && isRosterSourceType(alias.sourceType))
    : [];
  const key = normalizeRosterName(value?.key || value?.doctorKey || "");
  const displayName = formatRosterDisplayName(value?.displayName || value?.key || value?.doctorKey || "");
  const sourceType = String(value?.sourceType || "").toLowerCase();
  if (sourceType && isRosterSourceType(sourceType) && !sourceTypes.includes(sourceType)) {
    sourceTypes.push(sourceType);
  }
  return {
    key,
    displayName,
    sourceTypes,
    aliases,
  };
}

function doctorResolutionMarkers(input) {
  const doctor = sanitizeDoctorAccountResolutionInput(input);
  const markers = new Set();
  const keys = new Set([doctor.key, ...doctor.aliases.map((alias) => alias.key)].filter(Boolean));
  const aliasesByKey = new Map();
  for (const alias of doctor.aliases) {
    if (!aliasesByKey.has(alias.key)) aliasesByKey.set(alias.key, new Set());
    aliasesByKey.get(alias.key).add(alias.sourceType);
  }
  for (const key of keys) {
    const sources = new Set([...(doctor.sourceTypes || []), ...(aliasesByKey.get(key) || [])]);
    if (!sources.size) {
      markers.add(`*:${key}`);
      continue;
    }
    for (const sourceType of sources) markers.add(`${sourceType}:${key}`);
  }
  return {
    ...doctor,
    markers,
    keys,
    identityKeys: new Set([
      rosterIdentityKey(doctor.displayName),
      rosterIdentityKey(doctor.key),
      ...doctor.aliases.flatMap((alias) => [rosterIdentityKey(alias.displayName), rosterIdentityKey(alias.key)]),
    ].filter(Boolean)),
  };
}

async function resolveDoctorAccount(store, rawDoctor, db = null) {
  const requested = sanitizeDoctorAccountResolutionInput(rawDoctor);
  if (requested.aliases.length > 16 || requested.key.length > 200) throw new Error("Doctor account resolution exceeds the identity limit.");
  const pairs = requested.aliases.length ? requested.aliases : requested.sourceTypes.map(sourceType => ({ sourceType, key: requested.key }));
  if (pairs.length > 40) throw new Error("Doctor account resolution exceeds the identity limit.");
  const accounts = await queryClaimedAccountsForRosterDoctors(db, pairs, { maximumDoctors: 40, strict: true });
  if (accounts.length > 1) throw new Error("This roster identity is linked to multiple accounts. Review the linked names before switching.");
  return resolveDoctorAccountFromIndex(accounts, rawDoctor);
}

async function loadClaimedAccountIndex(store, db = null) {
  return await queryClaimedAccounts(db).catch(() => []);
}

function resolveDoctorAccountFromIndex(accounts, rawDoctor) {
  const requested = doctorResolutionMarkers(rawDoctor);
  if (!requested.key && !requested.displayName && !requested.aliases.length) {
    return { mode: "doctor-profile", email: "", realName: "" };
  }
  for (const account of accounts || []) {
    for (const claim of account.claims || []) {
      if (
        requested.markers.has(`${claim.sourceType}:${claim.key}`)
        || requested.markers.has(`*:${claim.key}`)
        || requested.keys.has(claim.key)
        || requested.identityKeys.has(rosterIdentityKey(claim.displayName || claim.key))
      ) {
        return {
          mode: "claimed-account",
          email: account.email,
          realName: account.realName,
        };
      }
    }
  }
  return { mode: "doctor-profile", email: "", realName: "" };
}

async function clearDeletedAccountClaimMetadata(store, email, record) {
  const deletedEmail = normalizeEmail(email);
  if (!deletedEmail) return;
  const deletedClaims = sanitizeClaims(record?.claims);
  if (!deletedClaims.length) return;
  await removeDeletedClaimsFromRemainingD1Accounts(store, deletedEmail, deletedClaims);
}

async function removeDeletedClaimsFromRemainingD1Accounts(db, deletedEmail, deletedClaims) {
  const records = await listAccountMirrors(db);
  for (const record of records || []) {
    const email = normalizeEmail(record?.email);
    if (!record || email === deletedEmail) continue;
    const claims = sanitizeClaims(record.claims);
    const filtered = claims.filter((claim) => !deletedClaims.some((deletedClaim) => sameClaim(claim, deletedClaim)));
    if (filtered.length === claims.length) continue;
    await upsertAccountMirror(db, {
      ...record,
      claims: filtered,
      updatedAt: new Date().toISOString(),
    }, { preserveExistingState: true });
  }
}

function findDoctorClaimCandidate(canonicalDoctors, rawClaim) {
  const claim = {
    key: normalizeRosterName(rawClaim?.key || ""),
    sourceType: String(rawClaim?.sourceType || "").toLowerCase(),
  };
  if (!claim.key || !claim.sourceType) return null;
  for (const doctor of canonicalDoctors || []) {
    const aliases = Array.isArray(doctor?.aliases) && doctor.aliases.length ? doctor.aliases : [doctor];
    const alias = aliases.find((item) => (
      normalizeRosterName(item?.key || "") === claim.key
      && String(item?.sourceType || doctor?.sourceType || "").toLowerCase() === claim.sourceType
    ));
    if (!alias) continue;
    return {
      key: normalizeRosterName(alias.key || doctor.key),
      displayName: String(alias.displayName || doctor.displayName || alias.key || doctor.key).trim(),
      sourceType: String(alias.sourceType || doctor.sourceType || "").toLowerCase(),
    };
  }
  return null;
}

function sanitizeClaims(claims) {
  if (!Array.isArray(claims)) return [];
  return claims
    .map((claim) => ({
      key: normalizeRosterName(claim?.key || ""),
      displayName: String(claim?.displayName || "").trim(),
      sourceType: String(claim?.sourceType || "").toLowerCase(),
      matchedAt: String(claim?.matchedAt || ""),
    }))
    .filter((claim) => claim.key && claim.displayName && isRosterSourceType(claim.sourceType));
}

function sanitizeSourceTypes(items) {
  if (!Array.isArray(items)) return [];
  return [...new Set(items.map((item) => String(item || "").toLowerCase()).filter(isRosterSourceType))];
}

function isRosterSourceType(value) {
  const source = String(value || "").toLowerCase();
  return source === "mmc" || source === "ddh" || source === "casey" || source === "mch" || source === "vhh";
}

function sanitizeDoctorProfile(value) {
  if (!value || typeof value !== "object") return null;
  const profileId = String(value.profileId || "").trim();
  const doctorKey = normalizeRosterName(value.doctorKey || "");
  const displayName = String(value.displayName || "").trim();
  const sourceTypes = sanitizeSourceTypes(value.sourceTypes);
  if (!profileId || !doctorKey || !displayName || !sourceTypes.length) return null;
  return {
    profileId,
    doctorKey,
    displayName,
    sourceTypes,
    state: sanitizeState(value.state),
    createdAt: String(value.createdAt || ""),
    updatedAt: String(value.updatedAt || ""),
  };
}

function hasDoctorProfileState(state) {
  const session = state?.session && typeof state.session === "object" ? state.session : {};
  const overrides = session.overrides && typeof session.overrides === "object" ? session.overrides : {};
  const conflictSelections = session.conflictSelections && typeof session.conflictSelections === "object" ? session.conflictSelections : {};
  const customEvents = Array.isArray(session.customEvents) ? session.customEvents : [];
  return Boolean(session.hadPreview || Object.keys(overrides).length || Object.keys(conflictSelections).length || customEvents.length);
}

function mergeClaims(existing, incoming) {
  const claims = [];
  for (const claim of [...sanitizeClaims(existing), ...sanitizeClaims(incoming)]) {
    if (claims.some((item) => sameClaim(item, claim))) continue;
    claims.push(claim);
  }
  return claims.sort((left, right) => left.sourceType.localeCompare(right.sourceType) || left.displayName.localeCompare(right.displayName));
}

function sameClaim(left, right) {
  return left?.sourceType === right?.sourceType && left?.key === right?.key;
}

function claimMatchesAccountIdentity(claim, realName, email = "") {
  const doctor = {
    key: normalizeRosterName(claim?.key || ""),
    displayName: String(claim?.displayName || claim?.key || "").trim(),
  };
  const identities = [realName, rosterNameFromEmail(email)].filter((value) => rosterIdentityKey(value));
  if (!identities.length) return true;
  return identities.some((identity) => doctorMatchesRealName(doctor, identity));
}

function doctorMatchesRealName(doctor, realName) {
  const realKey = normalizeRosterName(realName);
  const realIdentityKey = rosterIdentityKey(realName);
  const doctorIdentityKey = rosterIdentityKey(doctor.displayName || doctor.key);
  if (!realKey) return false;
  if (doctor.key === realKey) return true;
  if (realIdentityKey && doctorIdentityKey && realIdentityKey === doctorIdentityKey) return true;
  if (nameTokenMatch(realName, doctor.displayName)) return true;
  return likelySameRosterName(realName, doctor.displayName);
}

function nameTokenMatch(left, right) {
  const leftTokens = rosterNameTokens(left);
  const rightTokens = rosterNameTokens(right);
  if (leftTokens.length < 2 || rightTokens.length < 2) return false;
  const rightSet = new Set(rightTokens);
  return leftTokens.every((token) => rightSet.has(token));
}

function likelySameRosterName(left, right) {
  const leftTokens = rosterNameTokens(left);
  const rightTokens = rosterNameTokens(right);
  if (leftTokens.length < 2 || rightTokens.length < 2) return false;
  if (leftTokens[leftTokens.length - 1] !== rightTokens[rightTokens.length - 1]) return false;
  const leftFirst = leftTokens[0] || "";
  const rightFirst = rightTokens[0] || "";
  return leftFirst.length >= 3 && rightFirst.length >= 3 && (leftFirst.startsWith(rightFirst) || rightFirst.startsWith(leftFirst));
}

function rosterNameTokens(value) {
  return rosterIdentityKey(value).split(" ").filter(Boolean);
}

function rosterIdentityKey(value) {
  const stripped = String(value || "")
    .replace(/[^A-Za-z0-9,]+/g, " ")
    .trim()
    .replace(/\s+/g, " ")
    .toUpperCase()
    .replace(/^(DR|DOCTOR|MR|MRS|MS|MISS|PROF|PROFESSOR|A PROF|ASSOC PROF)\s+/, "");
  const parts = stripped.split(/\s*,\s*/).filter(Boolean);
  return parts.length === 2 ? `${parts[1]} ${parts[0]}`.trim() : stripped.replace(/,/g, "");
}

function formatRosterDisplayName(value) {
  const identity = rosterIdentityKey(value);
  const tokens = identity.split(" ").filter(Boolean);
  if (!tokens.length) return String(value || "").trim();
  return tokens.map((token, index) => index === tokens.length - 1 ? token : toDisplayNameToken(token)).join(" ");
}

function toDisplayNameToken(value) {
  return value.charAt(0).toUpperCase() + value.slice(1).toLowerCase();
}

async function hashPassword(password, salt = randomSalt()) {
  const passwordSalt = salt;
  const passwordHash = await sha256(`${passwordSalt}:${password}`);
  return { passwordSalt, passwordHash };
}

async function verifyPassword(password, salt, expectedHash) {
  const { passwordHash } = await hashPassword(password, salt);
  return passwordHash === expectedHash;
}

function randomSalt() {
  const values = new Uint8Array(16);
  crypto.getRandomValues(values);
  return [...values].map((value) => value.toString(16).padStart(2, "0")).join("");
}

function randomSubscriptionToken() {
  const values = new Uint8Array(24);
  crypto.getRandomValues(values);
  return [...values].map((value) => value.toString(16).padStart(2, "0")).join("");
}

function randomInviteToken() {
  const values = new Uint8Array(32);
  crypto.getRandomValues(values);
  return [...values].map((value) => value.toString(16).padStart(2, "0")).join("");
}

function escapeHtml(value) {
  return String(value || "").replace(/[&<>'"]/g, (character) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", "'": "&#39;", '"': "&quot;",
  }[character]));
}

async function ensureInviteSchema(db) {
  await ensureCalendarSchema(db);
}

async function cleanupExpiredInvitedAccounts(db) {
  await ensureInviteSchema(db);
  const now = new Date().toISOString();
  const expired = await db.prepare(`
    SELECT token_hash, email FROM account_invites
    WHERE created_account = 1 AND accepted_at = '' AND revoked_at = '' AND expires_at <= ?
  `).bind(now).all();
  for (const invite of expired.results || []) {
    const email = normalizeEmail(invite.email);
    await deleteAccountMirror(db, email);
    await db.prepare("DELETE FROM account_invites WHERE token_hash = ?").bind(invite.token_hash).run();
  }
}

async function ensureAccountSubscriptionToken(store, record) {
  if (!record?.email) return record;
  if (record.subscriptionToken) return record;
  return {
    ...record,
    subscriptionToken: randomSubscriptionToken(),
    updatedAt: new Date().toISOString(),
  };
}

async function sha256(value) {
  const bytes = new TextEncoder().encode(value);
  const hash = await crypto.subtle.digest("SHA-256", bytes);
  return [...new Uint8Array(hash)].map((item) => item.toString(16).padStart(2, "0")).join("");
}

function sanitizeState(value) {
  const input = value && typeof value === "object" ? value : {};
  const session = input.session && typeof input.session === "object" ? {
    ...input.session,
    customEvents: sanitizeSnapshotCustomEvents(input.session.customEvents),
  } : {};
  return {
    version: 1,
    imports: Array.isArray(input.imports) ? input.imports : [],
    session,
    subscriptionFeeds: sanitizeSubscriptionFeeds(input.subscriptionFeeds),
  };
}

function sanitizeSubscriptionFeeds(value) {
  if (!value || typeof value !== "object") return {};
  const next = {};
  for (const key of ["full", "range"]) {
    const item = value[key];
    if (!item || typeof item !== "object" || typeof item.ics !== "string" || !item.ics.trim()) continue;
    next[key] = {
      doctorKey: normalizeRosterName(item.doctorKey || ""),
      doctorDisplay: String(item.doctorDisplay || "").trim(),
      startDate: String(item.startDate || "").trim(),
      endDate: String(item.endDate || "").trim(),
      allFuture: item.allFuture !== false,
      generatedAt: String(item.generatedAt || ""),
      ics: String(item.ics || ""),
    };
  }
  return next;
}

function sanitizeAdminIssues(value) {
  if (!Array.isArray(value)) return [];
  return value
    .map((item) => ({
      id: String(item?.id || "").trim(),
      message: String(item?.message || "").trim(),
      source: sanitizeIssueSource(item?.source),
      seniority: sanitizeRuleSeniority(item?.seniority),
      date: String(item?.date || item?.startDay || "").trim(),
      rawValue: String(item?.rawValue || "").trim(),
      code: String(item?.code || "").trim().toUpperCase(),
      timeLabel: String(item?.timeLabel || "").trim(),
      suggestedTitle: String(item?.suggestedTitle || "").trim(),
      fingerprint: sanitizeIssueFingerprint(item?.fingerprint || issueFingerprint(item?.source, item?.rawValue, item?.seniority)),
      firstSeenAt: String(item?.firstSeenAt || ""),
      lastSeenAt: String(item?.lastSeenAt || ""),
      count: Number(item?.count || 1),
    }))
    .filter((item) => item.message && item.fingerprint)
    .map((item) => ({
      ...item,
      id: item.id || item.fingerprint,
      count: Number.isFinite(item.count) && item.count > 0 ? Math.floor(item.count) : 1,
    }));
}

function mergeAdminIssues(existing, incoming) {
  const issues = sanitizeAdminIssues(existing);
  for (const item of sanitizeAdminIssues(incoming)) {
    const match = issues.find((issue) => issue.fingerprint === item.fingerprint);
    if (match) {
      match.lastSeenAt = item.lastSeenAt || new Date().toISOString();
      match.count = Math.max(match.count, item.count || 1);
      match.message = item.message || match.message;
      match.source = item.source || match.source;
      match.seniority = item.seniority || match.seniority;
      match.date = item.date || match.date;
      match.rawValue = item.rawValue || match.rawValue;
      match.code = item.code || match.code;
      match.timeLabel = item.timeLabel || match.timeLabel;
      match.suggestedTitle = item.suggestedTitle || match.suggestedTitle;
      continue;
    }
    issues.unshift(item);
  }
  return issues
    .sort((left, right) => (right.lastSeenAt || "").localeCompare(left.lastSeenAt || ""))
    .slice(0, 50);
}

function sanitizeIssueSource(value) {
  const source = String(value || "").trim().toUpperCase();
  if (source === "MMC" || source === "DDH") return source;
  if (source === "CASEY") return "Casey";
  if (source === "MCH") return "MCH";
  return "";
}

function issueFingerprint(source, rawValue, seniority = "") {
  const normalizedSource = sanitizeIssueSource(source);
  const normalizedSeniority = seniority ? sanitizeRuleSeniority(seniority) : "";
  const normalizedRawValue = String(rawValue || "").trim();
  return normalizedSource && normalizedRawValue ? `${normalizedSource}::${normalizedSeniority ? `${normalizedSeniority}::` : ""}${normalizedRawValue}` : "";
}

function sanitizeIssueFingerprint(value) {
  const raw = String(value || "").trim();
  if (!raw) return "";
  const [source, ...rest] = raw.split("::");
  if (rest.length >= 2) {
    const seniority = sanitizeRuleSeniority(rest[0]);
    const rawValue = rest.slice(1).join("::");
    return issueFingerprint(source, rawValue, seniority);
  }
  return issueFingerprint(source, rest.join("::"));
}

function sanitizeIssueFingerprintList(values) {
  if (!Array.isArray(values)) return [];
  return [...new Set(values.map((value) => sanitizeIssueFingerprint(value)).filter(Boolean))].sort();
}

function sanitizeParserExtensionRules(value) {
  const source = value && typeof value === "object" ? value : {};
  const removed = sanitizeParserRuleRemovals(source._removed);
  return {
    mmc: applyParserRuleRemovals(sanitizeParserExtensionRuleList(source.mmc, "MMC"), removed),
    ddh: applyParserRuleRemovals(sanitizeParserExtensionRuleList(source.ddh, "DDH"), removed),
    casey: applyParserRuleRemovals(sanitizeParserExtensionRuleList(source.casey, "Casey"), removed),
    mch: applyParserRuleRemovals(sanitizeParserExtensionRuleList(source.mch, "MCH"), removed),
    _removed: removed,
  };
}

function sanitizeParserRuleRemovals(items) {
  if (!Array.isArray(items)) return [];
  const byKey = new Map();
  for (const item of items) {
    const target = sanitizeParserRuleRemoval(item);
    if (target) byKey.set(`${target.source}|${target.seniority}|${target.code}`, target);
  }
  return [...byKey.values()].sort((left, right) => left.code.localeCompare(right.code));
}

function sanitizeParserRuleRemoval(item) {
  if (!item || typeof item !== "object") return null;
  const source = sanitizeIssueSource(item.source);
  const seniority = sanitizeRuleSeniority(item.seniority);
  const code = normalizeParserExtensionRuleCode(source, item.code || item.rawCode || "");
  if (!source || !code) return null;
  return { source, seniority, code };
}

function applyParserRuleRemovals(rules, removals) {
  const removedKeys = new Set((removals || []).map((item) => `${item.source}|${item.seniority}|${item.code}`));
  return (rules || []).filter((rule) => !removedKeys.has(`${rule.source}|${rule.seniority}|${rule.code}`));
}

function sanitizeParserExtensionRuleList(items, source) {
  if (!Array.isArray(items)) return [];
  return items
    .map((item) => sanitizeParserExtensionRule(item, source))
    .filter((item) => !isObsoleteSeededParserRule(item))
    .filter(Boolean)
    .sort((left, right) => left.code.localeCompare(right.code));
}

function sanitizeParserExtensionRule(item, forcedSource = "") {
  if (!item || typeof item !== "object") return null;
  const source = sanitizeIssueSource(forcedSource || item.source);
  const seniority = sanitizeRuleSeniority(item.seniority);
  const code = normalizeParserExtensionRuleCode(source, item.code || item.rawCode || "");
  const ignore = item.ignore === true || String(item.kind || "").trim().toLowerCase() === "ignore";
  const kind = ignore ? "ignore" : String(item.kind || "shift").trim().toLowerCase();
  const base = String(item.base || item.titleParts?.base || "").trim();
  const period = String(item.period || item.titleParts?.period || "").trim().toUpperCase();
  const suffix = String(item.suffix || item.titleParts?.suffix || "").trim();
  const location = String(item.location || "").trim();
  const allDay = item.allDay === true;
  const startTime = String(item.startTime || "").trim();
  const endTime = String(item.endTime || "").trim();
  if (!source || !code || (!ignore && !base)) return null;
  if (isRestrictedClinicalSupportRule({ seniority, code, base })) return null;
  if (!ignore && !allDay && (!isClockString(startTime) || !isClockString(endTime))) return null;
  return {
    source,
    seniority,
    code,
    kind,
    base,
    period,
    suffix,
    allDay: ignore ? true : allDay,
    startTime: ignore || allDay ? "" : startTime,
    endTime: ignore || allDay ? "" : endTime,
    location,
    includeAsShift: ignore ? false : item.includeAsShift !== false,
    ignore,
  };
}

function isRestrictedClinicalSupportRule(rule) {
  const seniority = sanitizeRuleSeniority(rule?.seniority);
  if (seniority === "SMS" || seniority === "CMO") return false;
  const code = String(rule?.code || "").trim().toUpperCase();
  const base = String(rule?.base || "").trim().toUpperCase();
  return code === "CS"
    || code === "CSO"
    || code === "CS ONSITE"
    || code === "CLIN SUPP"
    || code === "CLINICAL SUPP"
    || base === "CS"
    || base === "CSO"
    || base === "CS ONSITE";
}

function normalizeParserExtensionRuleCode(source, value) {
  const text = String(value || "").trim().toUpperCase();
  if (!text) return "";
  if (source === "MMC" || source === "Casey" || source === "MCH") {
    return parserRuleCodeFromRawValue(source, text);
  }
  return text;
}

function sanitizeRuleSeniority(value) {
  const text = String(value || "").trim();
  const upper = text.toUpperCase();
  const aliases = new Map([
    ["SR", "Senior Registrar"],
    ["SENIOR REG", "Senior Registrar"],
    ["SENIOR REGISTRAR", "Senior Registrar"],
    ["IR", "Transitional/Intermediate Registrar"],
    ["INTERMEDIATE REG", "Transitional/Intermediate Registrar"],
    ["INTERMEDIATE REGISTRAR", "Transitional/Intermediate Registrar"],
    ["TRANSITIONAL REGISTRAR", "Transitional/Intermediate Registrar"],
    ["JR", "Junior Registrar"],
    ["JUNIOR REG", "Junior Registrar"],
    ["JUNIOR REGISTRAR", "Junior Registrar"],
    ["I", "Intern"],
    ["INTERN", "Intern"],
  ]);
  if (aliases.has(upper)) return aliases.get(upper);
  const labels = ["SMS", "CMO", "Senior Registrar", "Transitional/Intermediate Registrar", "Junior Registrar", "HMO", "ENP", "AMP", "Intern", "Unknown"];
  return labels.find((item) => item.toUpperCase() === upper) || "Unknown";
}

function isObsoleteSeededParserRule(rule) {
  if (!rule || rule.source !== "MMC") return false;
  if (rule.code === "CS" || rule.code === "CSO") return false;
  const impossibleFloat = new Set(["ACR", "PCR", "ARR", "PRR", "ASSR", "PSSR"]);
  if (impossibleFloat.has(rule.code) && isOldDefaultMmcRule(rule)) return true;
  return false;
}

function isConsultantStyleMmcCode(code) {
  const text = String(code || "").trim().toUpperCase();
  return /^[AP][GARC][CR]$/.test(text) || /^[AP]SS[CR]$/.test(text);
}

function isOldDefaultMmcRule(rule) {
  const expected = oldDefaultMmcRuleShape(rule.code);
  if (!expected) return false;
  return rule.base === expected.base
    && rule.period === expected.period
    && rule.suffix === expected.suffix
    && rule.allDay === false
    && rule.startTime === expected.startTime
    && rule.endTime === expected.endTime
    && rule.includeAsShift !== false;
}

function oldDefaultMmcRuleShape(code) {
  const text = String(code || "").trim().toUpperCase();
  const teamMap = { G: "Green", A: "Amber", R: "Resus", C: "Clinic" };
  const teamMatch = text.match(/^([AP])([GARC])([CR])$/);
  if (teamMatch) {
    return {
      base: teamMap[teamMatch[2]],
      period: teamMatch[1] === "A" ? "AM" : "PM",
      suffix: teamMatch[3] === "R" ? "Float" : "",
      startTime: teamMatch[1] === "A" ? "08:00" : "14:30",
      endTime: teamMatch[1] === "A" ? "17:30" : "00:00",
    };
  }
  const ssuMatch = text.match(/^([AP])SS([CR])$/);
  if (!ssuMatch) return null;
  return {
    base: "SSU",
    period: ssuMatch[1] === "A" ? "AM" : "PM",
    suffix: ssuMatch[2] === "R" ? "Float" : "",
    startTime: ssuMatch[1] === "A" ? "07:30" : "14:30",
    endTime: ssuMatch[1] === "A" ? "17:30" : "00:00",
  };
}

// 2026-08-13 creator-approved historical MMC migration. This is deliberately
// an exact old-event identity allow-list tied to one retained source file. It
// is not a general permission to remove events: any additional removal still
// leaves the staged roster inactive for review.
function approvedHistoricalReparseRemovals(fileId) {
  if (String(fileId || "") !== "AdultTerm1.2026.xlsx:641068:1776812908257") return [];
  return [
    "AARON BADWAL|e2499e11",
    "ADITYA MEHTA|920207b5",
    "AMY LEUTHAUSER|89ea1269",
    "AMY LEUTHAUSER|eb7de62d",
    "AMY LEUTHAUSER|abb449cf",
    "AMY ROSE|120d5157",
    "BRENDAN CHONG|cc3663ca",
    "GIOVANA MENDES TELES|4c1ec078",
    "JESSICA MCQUILLAN|920207b5",
    "LISA MCCARTHY|e25993d0",
    "PAT FINN|b4a38e37",
    "PATRICK TAN|baccc250",
    "SCOTT JOSEY|f0bcdf0",
    "SCOTT JOSEY|380e43b0",
  ];
}

async function queueActiveParserRuleReparse(env, sourceTypes = []) {
  const wantedTypes = new Set((sourceTypes || []).map((value) => String(value || "").trim().toLowerCase()).filter(Boolean));
  const files = (await listActiveRetainedRosterFiles(env.ROSTER_DB).catch(() => []))
    .filter((file) => !wantedTypes.size || wantedTypes.has(file.sourceType));
  const now = new Date().toISOString();
  const queued = [];
  for (const file of files) {
    const sourceId = sourceIdForReparseFile(file);
    if (!sourceId) continue;
    // A parser-rule change is a new derived-data revision, never a source-file update.
    // It reuses the retained R2/D1 raw file and is safe to retry or deduplicate.
    const contentHash = `parser-reparse:${file.id}:${await parserRuleRevision(env.ROSTER_DB)}`;
    const existing = await findQueuedRosterSyncByHash(env.ROSTER_DB, sourceId, contentHash);
    if (existing) {
      queued.push(existing.id);
      continue;
    }
    const runId = `reparse:${file.id}:${crypto.randomUUID()}`;
    const stagingFileId = `staged:${file.id}:${crypto.randomUUID()}`;
    await createRosterSyncRun(env.ROSTER_DB, {
      id: runId,
      sourceId,
      triggerType: "parser-rule",
      providerVersion: contentHash,
      contentHash,
      fileId: stagingFileId,
      sourceFileId: file.id,
      status: "queued",
      message: "Queued to apply updated shift-code rules to the retained roster file.",
      startedAt: now,
    });
    queued.push(runId);
  }
  const dispatch = queued.length
    ? await requestQueuedRosterProcessing(env, { sourceId: sourceIdForReparseFile(files[0]), reason: "parser-rule-change" })
    : null;
  return { queued: queued.length, runIds: queued, processorDispatch: publicDispatchStatus(dispatch) };
}

async function queueAutomatedSourceReprocess(env, sourceId) {
  const [storedSource, retainedFiles] = await Promise.all([
    loadRosterSource(env.ROSTER_DB, sourceId).catch(() => null),
    listActiveRetainedRosterFiles(env.ROSTER_DB).catch(() => []),
  ]);
  const sourceFiles = retainedFiles
    .filter((file) => String(file.sourceId || "").trim() === sourceId);
  const activeFileId = String(storedSource?.activeFileId || "").trim();
  // A source may have older retained roster files that are still active for
  // term visibility.  Refreshing the source means reprocessing its canonical
  // current file, not queueing every retained historical contribution.
  const files = activeFileId
    ? sourceFiles.filter((file) => file.id === activeFileId)
    : sourceFiles.slice(-1);
  if (!files.length) return { queued: 0, runIds: [], processorDispatch: null };

  const revision = await parserRuleRevision(env.ROSTER_DB);
  const now = new Date().toISOString();
  const runIds = [];
  for (const file of files) {
    // Keep duplicate clicks from creating concurrent parser jobs, but allow a
    // later explicit refresh to run again after this job has completed.
    const contentHash = `creator-reprocess:${file.id}:${revision}`;
    const existing = await findQueuedRosterSyncByHash(env.ROSTER_DB, sourceId, contentHash);
    if (existing) {
      runIds.push(existing.id);
      continue;
    }
    const runId = `reprocess:${file.id}:${crypto.randomUUID()}`;
    const stagingFileId = `staged:${file.id}:${crypto.randomUUID()}`;
    await createRosterSyncRun(env.ROSTER_DB, {
      id: runId,
      sourceId,
      triggerType: "creator-reprocess",
      providerVersion: contentHash,
      contentHash,
      fileId: stagingFileId,
      sourceFileId: file.id,
      status: "queued",
      message: "Queued to reprocess the retained auto-sync roster file.",
      startedAt: now,
    });
    runIds.push(runId);
  }
  const dispatch = runIds.length
    ? await requestQueuedRosterProcessing(env, { sourceId, reason: "creator-auto-sync-reprocess" })
    : null;
  return { queued: runIds.length, runIds, processorDispatch: publicDispatchStatus(dispatch) };
}

function sourceIdForReparseFile(file) {
  const existing = String(file?.sourceId || "").trim();
  if (AUTOMATION_SOURCES[existing]) return existing;
  return {
    mmc: "monash-adults",
    mch: "monash-paeds",
    ddh: "dandenong-findmyshift",
    casey: "casey-manual",
  }[String(file?.sourceType || "").toLowerCase()] || "";
}

function findmyshiftExceptionCsv(exceptions = []) {
  const escape = (value) => `"${String(value ?? "").replace(/"/g, '""')}"`;
  return [
    ["Staff member", "Date", "Start", "End", "Reason"],
    ...exceptions.map((entry) => [entry.staffName, entry.date, entry.start, entry.end, entry.reason]),
  ].map((row) => row.map(escape).join(",")).join("\r\n");
}

function findmyshiftDiagnosticTermRange(env) {
  const today = australianDateKey();
  const year = Number(today.slice(0, 4));
  const terms = [];
  for (const candidateYear of [year - 1, year, year + 1]) {
    for (let termNumber = 1; termNumber <= 4; termNumber += 1) {
      const from = firstMondayDateKey(candidateYear, [1, 4, 7, 10][termNumber - 1]);
      terms.push({
        from,
        to: isoDateKey(addUtcDays(from, 90)),
        label: `Term ${termNumber} ${candidateYear}`,
      });
    }
  }
  const current = terms.filter((term) => term.from <= today).sort((left, right) => right.from.localeCompare(left.from))[0];
  return {
    from: String(env?.FINDMYSHIFT_DIAGNOSTIC_FROM || current.from),
    to: String(env?.FINDMYSHIFT_DIAGNOSTIC_TO || current.to),
    label: String(env?.FINDMYSHIFT_DIAGNOSTIC_LABEL || current.label),
  };
}


function firstMondayDateKey(year, monthIndex) {
  const date = new Date(Date.UTC(year, monthIndex, 1));
  const day = date.getUTCDay();
  date.setUTCDate(date.getUTCDate() + (day === 0 ? 1 : day === 1 ? 0 : 8 - day));
  return date.toISOString().slice(0, 10);
}

function safeFindmyshiftFailureDiagnostic(error) {
  const source = error?.findmyshiftDiagnostic && typeof error.findmyshiftDiagnostic === "object"
    ? error.findmyshiftDiagnostic
    : {};
  return {
    code: String(source.code || (/supported|indexed reliably/i.test(String(error?.message || "")) ? "workbook-parser-rejected" : "request-failed")).slice(0, 40),
    status: Number(source.status || 0),
    contentType: String(source.contentType || "").slice(0, 80),
    responseBytes: Number(source.responseBytes || 0),
  };
}

function publicFindmyshiftDiagnostic(value) {
  const source = value && typeof value === "object" ? value : {};
  return {
    code: String(source.code || "request-failed").slice(0, 40),
    status: Math.max(0, Math.min(Number(source.status || 0), 599)),
    contentType: String(source.contentType || "").slice(0, 80),
    responseBytes: Math.max(0, Number(source.responseBytes || 0)),
  };
}

function findmyshiftFailureMessage(message, diagnostic) {
  const base = String(message || "FindMyShift roster check failed.").replace(/[.\s]+$/, "");
  const detail = [diagnostic?.code, diagnostic?.status ? `HTTP ${diagnostic.status}` : ""].filter(Boolean).join(", ");
  return detail ? `${base} (${detail}).` : `${base}.`;
}

async function parserRuleRevision(db) {
  const rows = await db.prepare("SELECT id, updated_at, rule_json FROM parser_rules WHERE scope = 'global' ORDER BY id").all().catch(() => ({ results: [] }));
  const material = (rows.results || []).map((row) => `${row.id}|${row.updated_at}|${row.rule_json}`).join("\n");
  const bytes = new TextEncoder().encode(material || "default-parser-rules");
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  return [...new Uint8Array(digest)].map((value) => value.toString(16).padStart(2, "0")).join("").slice(0, 20);
}

function publicDispatchStatus(result) {
  if (!result) return null;
  return {
    dispatched: result.dispatched === true,
    reason: String(result.reason || ""),
    status: String(result.dispatch?.status || ""),
    lastError: String(result.dispatch?.lastError || ""),
  };
}

async function loadD1ParserExtensionRules(db) {
  if (!db?.prepare) return {};
  const rows = await db.prepare("SELECT rule_json FROM parser_rules WHERE scope = 'global'").all().catch(() => ({ results: [] }));
  const rules = {};
  for (const row of rows.results || []) {
    let parsed = null;
    try {
      parsed = JSON.parse(row.rule_json || "{}");
    } catch {
      parsed = null;
    }
    const rule = sanitizeParserExtensionRule(parsed);
    if (!rule) continue;
    const sourceKey = rule.source.toLowerCase();
    rules[sourceKey] = [...(rules[sourceKey] || []), rule];
  }
  return sanitizeParserExtensionRules(rules);
}

async function saveD1ParserExtensionRule(db, rule) {
  const normalized = sanitizeParserExtensionRule(rule);
  if (!db?.prepare || !normalized) return;
  const id = `global:${normalized.source}:${normalized.seniority}:${normalized.code}`;
  const now = new Date().toISOString();
  await db.prepare(`
    INSERT INTO parser_rules (id, scope, email, source_type, seniority, code, title, rule_json, updated_at)
    VALUES (?, 'global', '', ?, ?, ?, ?, ?, ?)
    ON CONFLICT(id) DO UPDATE SET
      source_type = excluded.source_type,
      seniority = excluded.seniority,
      code = excluded.code,
      title = excluded.title,
      rule_json = excluded.rule_json,
      updated_at = excluded.updated_at
  `).bind(id, normalized.source, normalized.seniority, normalized.code, normalized.base || normalized.title || "", JSON.stringify(normalized), now).run();
}

async function deleteD1ParserExtensionRule(db, rule) {
  const target = sanitizeParserRuleRemoval(rule);
  if (!db?.prepare || !target) return;
  await db.prepare("DELETE FROM parser_rules WHERE scope = 'global' AND source_type = ? AND seniority = ? AND code = ?")
    .bind(target.source, target.seniority, target.code)
    .run();
}

function upsertParserExtensionRule(existing, rule) {
  const sanitized = sanitizeParserExtensionRules(existing);
  const nextRule = sanitizeParserExtensionRule(rule);
  if (!nextRule) return sanitized;
  const key = nextRule.source.toLowerCase();
  const items = sanitized[key] || [];
  const nextItems = items.filter((item) => item.code !== nextRule.code || item.seniority !== nextRule.seniority);
  nextItems.push(nextRule);
  return {
    ...sanitized,
    _removed: (sanitized._removed || []).filter((item) => item.source !== nextRule.source || item.code !== nextRule.code || item.seniority !== nextRule.seniority),
    [key]: nextItems.sort((left, right) => left.code.localeCompare(right.code)),
  };
}

function removeParserExtensionRuleByKey(existing, targetRule) {
  const sanitized = sanitizeParserExtensionRules(existing);
  const target = sanitizeParserRuleRemoval(targetRule);
  if (!target) return sanitized;
  const key = target.source.toLowerCase();
  const removals = sanitizeParserRuleRemovals([...(sanitized._removed || []), target]);
  return {
    ...sanitized,
    _removed: removals,
    [key]: (sanitized[key] || []).filter((item) => item.code !== target.code || item.seniority !== target.seniority),
  };
}

function removeParserExtensionRule(existing, rule) {
  const sanitized = sanitizeParserExtensionRules(existing);
  const target = sanitizeParserExtensionRule(rule);
  if (!target) return sanitized;
  const key = target.source.toLowerCase();
  return {
    ...sanitized,
    [key]: (sanitized[key] || []).filter((item) => item.code !== target.code || item.seniority !== target.seniority),
  };
}

function mergeParserExtensionSets(globalRules, localRules) {
  const base = sanitizeParserExtensionRules(globalRules);
  const local = sanitizeParserExtensionRules(localRules);
  return {
    mmc: mergeParserExtensionRuleLists(base.mmc, local.mmc),
    ddh: mergeParserExtensionRuleLists(base.ddh, local.ddh),
    casey: mergeParserExtensionRuleLists(base.casey, local.casey),
    mch: mergeParserExtensionRuleLists(base.mch, local.mch),
  };
}

function mergeParserExtensionRuleLists(globalRules, localRules) {
  const byKey = new Map();
  for (const rule of globalRules || []) byKey.set(parserExtensionRuleKey(rule), rule);
  for (const rule of localRules || []) byKey.set(parserExtensionRuleKey(rule), rule);
  return [...byKey.values()].sort((left, right) => left.code.localeCompare(right.code));
}

function parserExtensionRuleKey(rule) {
  const normalized = sanitizeParserExtensionRule(rule);
  return normalized ? `${normalized.source}|${normalized.seniority}|${normalized.code}` : "";
}

async function loadParserRuleSuggestions(_store, db = null) {
  if (!db?.prepare) return [];
  const result = await db.prepare("SELECT suggestion_json FROM parser_rule_suggestions WHERE status = 'pending' ORDER BY updated_at DESC").all();
  return sanitizeParserRuleSuggestions((result?.results || []).map((row) => {
    try { return JSON.parse(row.suggestion_json || "{}"); } catch { return null; }
  }));
}

async function saveParserRuleSuggestions(_store, value, db = null) {
  const sanitized = sanitizeParserRuleSuggestions(value);
  if (!db?.prepare) return sanitized;
  await db.prepare("DELETE FROM parser_rule_suggestions").run();
  for (const suggestion of sanitized) {
    await db.prepare(`
      INSERT INTO parser_rule_suggestions (id, email, status, suggestion_json, created_at, updated_at)
      VALUES (?, ?, 'pending', ?, ?, ?)
    `).bind(
      suggestion.id,
      suggestion.email,
      JSON.stringify(suggestion),
      suggestion.createdAt,
      suggestion.updatedAt,
    ).run();
  }
  return sanitized;
}

function sanitizeParserRuleSuggestions(value) {
  if (!Array.isArray(value)) return [];
  return value
    .map((item) => sanitizeParserRuleSuggestion(item))
    .filter(Boolean)
    .sort((left, right) => (right.updatedAt || "").localeCompare(left.updatedAt || ""));
}

function sanitizeParserRuleSuggestion(item) {
  if (!item || typeof item !== "object") return null;
  const email = normalizeEmail(item.email);
  const rule = sanitizeParserExtensionRule(item.rule);
  if (!email || !rule) return null;
  const fingerprint = sanitizeIssueFingerprint(item.fingerprint || issueFingerprint(rule.source, rule.code, rule.seniority));
  const id = `${email}::${parserExtensionRuleKey(rule)}`;
  return {
    id,
    email,
    realName: String(item.realName || "").trim(),
    fingerprint,
    rawValue: String(item.rawValue || rule.code || "").trim(),
    rule,
    status: "pending",
    createdAt: String(item.createdAt || item.updatedAt || new Date().toISOString()),
    updatedAt: String(item.updatedAt || item.createdAt || new Date().toISOString()),
  };
}

function upsertParserRuleSuggestion(existing, suggestion) {
  const nextSuggestion = sanitizeParserRuleSuggestion(suggestion);
  const suggestions = sanitizeParserRuleSuggestions(existing);
  if (!nextSuggestion) return suggestions;
  return [
    nextSuggestion,
    ...suggestions.filter((item) => item.id !== nextSuggestion.id),
  ].sort((left, right) => (right.updatedAt || "").localeCompare(left.updatedAt || ""));
}

function isClockString(value) {
  return /^\d{2}:\d{2}$/.test(String(value || "").trim());
}
