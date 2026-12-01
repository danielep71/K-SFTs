#!/usr/bin/env node

import assert from "node:assert/strict";
import { appendFile, readFile } from "node:fs/promises";
import process from "node:process";

const EXPECTED_SCHEMA_VERSION = 2;
const DEFAULT_MANIFEST = ".github/labels.json";
const API_VERSION = "2022-11-28";
const LABELS_PER_PAGE = 100;
const MAX_LABEL_PAGES = 100;
const MAX_RATE_LIMIT_RETRIES = 2;
const MAX_RETRY_DELAY_MS = 5000;
// The issues list filter takes a comma-separated list of label names.
const LABEL_FILTER_SEPARATOR = ",";
// Issues and pull requests named per label in use; one more is requested from
// the filter to learn whether others exist.
const USAGE_SAMPLE_SIZE = 10;
const ISSUES_PER_PAGE = 100;
// A literal scan of every issue and pull request stops after this many pages
// (10,000 items); a scan cut short proves nothing, so the label is refused.
const MAX_ISSUE_SCAN_PAGES = 100;

function compareNames(left, right) {
  const leftKey = left.toLowerCase();
  const rightKey = right.toLowerCase();
  if (leftKey < rightKey) return -1;
  if (leftKey > rightKey) return 1;
  return left < right ? -1 : left > right ? 1 : 0;
}

function sameKeys(value, expected) {
  const actual = Object.keys(value).sort();
  return JSON.stringify(actual) === JSON.stringify([...expected].sort());
}

function normalizedLiveLabel(label) {
  return {
    name: String(label.name ?? ""),
    color: String(label.color ?? "").toUpperCase(),
    description: label.description == null ? "" : String(label.description)
  };
}

function validateLabelArray(labels, location, seen) {
  const errors = [];
  if (!Array.isArray(labels)) return [`${location} must be an array`];

  labels.forEach((label, index) => {
    const item = `${location}[${index}]`;
    if (!label || typeof label !== "object" || Array.isArray(label)) {
      errors.push(`${item} must be an object`);
      return;
    }
    if (!sameKeys(label, ["name", "color", "description"])) {
      errors.push(`${item} must contain exactly name, color, and description`);
    }

    if (typeof label.name !== "string") {
      errors.push(`${item}.name must be a string`);
    } else {
      if (label.name.length === 0 || label.name !== label.name.trim()) {
        errors.push(`${item}.name must be non-empty with no surrounding whitespace`);
      }
      if (label.name.length > 50) errors.push(`${item}.name exceeds GitHub's 50-character limit`);
      if (/\r|\n/.test(label.name)) errors.push(`${item}.name must be single-line`);
      const key = label.name.toLowerCase();
      if (seen.has(key)) {
        errors.push(`${item}.name duplicates ${seen.get(key)} case-insensitively`);
      } else {
        seen.set(key, `${item}.name`);
      }
    }

    if (typeof label.color !== "string" || !/^[0-9A-F]{6}$/.test(label.color)) {
      errors.push(`${item}.color must be six uppercase hexadecimal characters without #`);
    }
    if (typeof label.description !== "string") {
      errors.push(`${item}.description must be a string`);
    } else {
      if (label.description.length === 0) errors.push(`${item}.description must not be empty`);
      if (label.description.length > 100) errors.push(`${item}.description exceeds GitHub's 100-character limit`);
      if (/\r|\n/.test(label.description)) errors.push(`${item}.description must be single-line`);
    }
  });

  for (let index = 1; index < labels.length; index += 1) {
    const previous = labels[index - 1]?.name;
    const current = labels[index]?.name;
    if (typeof previous === "string" && typeof current === "string" && compareNames(previous, current) >= 0) {
      errors.push(`${location} must be sorted case-insensitively by name: ${previous} precedes ${current}`);
      break;
    }
  }
  return errors;
}

export function validateManifest(document) {
  const errors = [];
  if (!document || typeof document !== "object" || Array.isArray(document)) {
    throw new Error("Manifest must be a JSON object.");
  }
  if (!sameKeys(document, ["schema_version", "prune", "labels"])) {
    errors.push("root must contain exactly schema_version, prune, and labels");
  }
  if (document.schema_version !== EXPECTED_SCHEMA_VERSION) {
    errors.push(`schema_version must be ${EXPECTED_SCHEMA_VERSION}`);
  }
  if (typeof document.prune !== "boolean") errors.push("prune must be a boolean");

  errors.push(...validateLabelArray(document.labels, "labels", new Map()));
  if (Array.isArray(document.labels) && document.labels.length === 0) errors.push("labels must not be empty");

  if (errors.length > 0) throw new Error(`Invalid label manifest:\n- ${errors.join("\n- ")}`);
  return structuredClone(document);
}

export function resolveDesired(document) {
  const labels = [...validateManifest(document).labels];
  labels.sort((left, right) => compareNames(left.name, right.name));
  return labels;
}

export function planChanges(desiredLabels, liveLabels, { prune = true } = {}) {
  const desired = new Map(desiredLabels.map(label => [label.name.toLowerCase(), label]));
  const live = new Map(liveLabels.map(label => {
    const normalized = normalizedLiveLabel(label);
    return [normalized.name.toLowerCase(), normalized];
  }));
  const changes = [];

  for (const [key, target] of desired) {
    const current = live.get(key);
    if (!current) {
      changes.push({ action: "create", name: target.name, target });
      continue;
    }
    const fields = [];
    if (current.name !== target.name) fields.push("name");
    if (current.color !== target.color) fields.push("color");
    if (current.description !== target.description) fields.push("description");
    if (fields.length > 0) {
      changes.push({ action: "update", name: target.name, currentName: current.name, fields, target });
    }
  }

  if (prune) {
    for (const [key, current] of live) {
      if (!desired.has(key)) changes.push({ action: "delete", name: current.name, currentName: current.name });
    }
  }

  const order = { update: 0, create: 1, delete: 2 };
  changes.sort((left, right) => order[left.action] - order[right.action] || compareNames(left.name, right.name));
  return changes;
}

function parseArguments(argv) {
  const parsed = {
    manifest: DEFAULT_MANIFEST,
    mode: null,
    live: null,
    repository: process.env.GITHUB_REPOSITORY || null,
    dryRun: false,
    selfTest: false
  };
  for (let index = 0; index < argv.length; index += 1) {
    const argument = argv[index];
    if (argument === "--dry-run") {
      parsed.dryRun = true;
    } else if (argument === "--self-test") {
      parsed.selfTest = true;
    } else if (["--manifest", "--mode", "--live", "--repository"].includes(argument)) {
      const value = argv[index + 1];
      if (!value || value.startsWith("--")) throw new Error(`${argument} requires a value`);
      parsed[argument.slice(2)] = value;
      index += 1;
    } else {
      throw new Error(`Unknown argument: ${argument}`);
    }
  }
  return parsed;
}

async function loadJson(path) {
  let text;
  try {
    text = await readFile(path, "utf8");
  } catch (error) {
    throw new Error(`Cannot read ${path}: ${error.message}`);
  }
  try {
    return JSON.parse(text);
  } catch (error) {
    throw new Error(`Invalid JSON in ${path}: ${error.message}`);
  }
}

function splitRepository(repository) {
  const parts = String(repository ?? "").split("/");
  if (parts.length !== 2 || parts.some(part => part.length === 0)) {
    throw new Error("repository must be in owner/name form");
  }
  return parts.map(encodeURIComponent);
}

function apiUrl(repository, suffix) {
  const [owner, repo] = splitRepository(repository);
  return `https://api.github.com/repos/${owner}/${repo}${suffix}`;
}

function sleep(milliseconds) {
  return new Promise(resolve => setTimeout(resolve, milliseconds));
}

function isRateLimited(response) {
  return response.status === 429
    || (
      response.status === 403
      && (
        response.headers.get("x-ratelimit-remaining") === "0"
        || response.headers.has("retry-after")
      )
    );
}

function retryDelayMs(response, attempt) {
  const header = response.headers.get("retry-after");
  const retryAfter = header !== null && header.trim() !== "" ? Number(header) : NaN;
  if (Number.isFinite(retryAfter) && retryAfter >= 0) {
    return Math.min(retryAfter * 1000, MAX_RETRY_DELAY_MS);
  }
  return Math.min(1000 * (2 ** attempt), MAX_RETRY_DELAY_MS);
}

async function githubRequest(repository, token, method, suffix, body) {
  for (let attempt = 0; ; attempt += 1) {
    const response = await fetch(apiUrl(repository, suffix), {
      method,
      headers: {
        Accept: "application/vnd.github+json",
        Authorization: `Bearer ${token}`,
        "X-GitHub-Api-Version": API_VERSION,
        "User-Agent": "repository-labels-sync"
      },
      body: body === undefined ? undefined : JSON.stringify(body)
    });
    if (response.ok) {
      if (response.status === 204) return null;
      return response.json();
    }

    const detail = await response.text();
    const retryable = method === "GET" && isRateLimited(response);
    if (!retryable || attempt >= MAX_RATE_LIMIT_RETRIES) {
      throw new Error(`${method} ${suffix} failed with HTTP ${response.status}: ${detail.slice(0, 500)}`);
    }
    await sleep(retryDelayMs(response, attempt));
  }
}

async function listLiveLabels(repository, token) {
  const labels = [];
  for (let page = 1; page <= MAX_LABEL_PAGES; page += 1) {
    const batch = await githubRequest(
      repository,
      token,
      "GET",
      `/labels?per_page=${LABELS_PER_PAGE}&page=${page}`
    );
    if (!Array.isArray(batch)) throw new Error("GitHub labels response is not an array");
    labels.push(...batch.map(normalizedLiveLabel));
    if (batch.length < LABELS_PER_PAGE) return labels;
  }
  throw new Error(`GitHub label pagination exceeded ${MAX_LABEL_PAGES} pages`);
}

// Whether the issues list filter cannot match the name as exactly one label.
function filterCannotExpress(name) {
  return name.length === 0 || name.includes(LABEL_FILTER_SEPARATOR) || name !== name.trim();
}

// An issues list item as { number, pull }, or null when it is malformed.
function issueRef(item) {
  if (!item || typeof item !== "object" || !Number.isInteger(item.number) || item.number < 1) return null;
  return { number: item.number, pull: Boolean(item.pull_request) };
}

// The label names of an issues list item, or null when they are malformed.
// GitHub sends label objects; plain strings are accepted as well.
function issueLabelNames(item) {
  if (!Array.isArray(item?.labels)) return null;
  const names = item.labels.map(label => (typeof label === "string" ? label : label?.name));
  return names.every(name => typeof name === "string") ? names : null;
}

// The lowest numbers first, at most USAGE_SAMPLE_SIZE, and whether more exist.
function usageSample(refs) {
  const sorted = [...refs].sort((left, right) => left.number - right.number);
  return {
    users: sorted.slice(0, USAGE_SAMPLE_SIZE).map(ref => `${ref.pull ? "pull request" : "issue"} #${ref.number}`),
    more: sorted.length > USAGE_SAMPLE_SIZE
  };
}

function renderUsers({ users, more }) {
  return `${users.join(", ")}${more ? ", and others" : ""}`;
}

// Read-only: every issue and pull request, open or closed, page by page, with
// each item's label names compared whole with every name (case-insensitively,
// as the filter does), so a comma is just a character. Returns a Map from
// lower-cased name to the refs that carry it, or { reason } when the scan
// cannot prove the answer.
async function scanLabelUse(repository, token, names) {
  const found = new Map(names.map(name => [name.toLowerCase(), []]));
  for (let page = 1; page <= MAX_ISSUE_SCAN_PAGES; page += 1) {
    const batch = await githubRequest(
      repository,
      token,
      "GET",
      `/issues?state=all&per_page=${ISSUES_PER_PAGE}&page=${page}`
    );
    if (!Array.isArray(batch)) return { reason: "the issues scan response is not an array" };
    for (const item of batch) {
      const ref = issueRef(item);
      const labels = issueLabelNames(item);
      if (!ref || !labels) return { reason: `the issues scan returned a malformed item on page ${page}` };
      for (const label of labels) found.get(label.toLowerCase())?.push(ref);
    }
    if (batch.length < ISSUES_PER_PAGE) return found;
  }
  return { reason: `the issues scan reached its ${MAX_ISSUE_SCAN_PAGES}-page limit before the last page` };
}

// Read-only: for every planned deletion, find the issues and pull requests,
// open or closed, that carry the label (the issues list includes pull
// requests). The filter answers one name with one request, oldest first so
// that its sample is the lowest numbers, as a scan's is; a name it cannot
// express is decided by a literal scan instead. Only collects: whether a
// blocked deletion refuses the run or only marks the preview is the caller's.
async function findBlockedDeletions(repository, token, changes) {
  const inUse = [];
  const refused = [];
  const names = changes.filter(item => item.action === "delete").map(item => item.currentName);
  const scanned = names.filter(filterCannotExpress);
  const scan = scanned.length > 0 ? await scanLabelUse(repository, token, scanned) : null;
  for (const name of names) {
    if (filterCannotExpress(name)) {
      if (!(scan instanceof Map)) {
        refused.push({ name, reason: scan.reason });
      } else if (scan.get(name.toLowerCase()).length > 0) {
        inUse.push({ name, ...usageSample(scan.get(name.toLowerCase())) });
      }
      continue;
    }
    const batch = await githubRequest(
      repository,
      token,
      "GET",
      `/issues?labels=${encodeURIComponent(name)}&state=all&sort=created&direction=asc&per_page=${USAGE_SAMPLE_SIZE + 1}`
    );
    const refs = Array.isArray(batch) ? batch.map(issueRef) : null;
    if (!refs || refs.includes(null)) {
      refused.push({ name, reason: "the issues filter response is malformed" });
    } else if (refs.length > 0) {
      inUse.push({ name, ...usageSample(refs) });
    }
  }
  return { inUse, refused };
}

// The refusal for blocked deletions, or null when every deletion is allowed.
function blockedDeletionsError({ inUse, refused }) {
  if (inUse.length === 0 && refused.length === 0) return null;
  const parts = [];
  if (inUse.length > 0) {
    parts.push(`still in use by an issue or pull request: ${inUse.map(item => `${JSON.stringify(item.name)} (${renderUsers(item)})`).join(", ")}`);
  }
  if (refused.length > 0) {
    parts.push(`use cannot be queried reliably: ${refused.map(item => `${JSON.stringify(item.name)} (${item.reason})`).join(", ")}`);
  }
  return new Error(
    `Refusing to delete labels outside the manifest; ${parts.join("; ")}. `
    + "No label was created, updated or deleted. Add each label to the manifest, "
    + "or remove it from every issue and pull request (or rename it) first."
  );
}

// Runs before the first create, update or delete: a label still in use, or
// one whose use cannot be checked, is never deleted, and nothing is changed.
async function assertDeletionsAllowed(repository, token, changes) {
  const error = blockedDeletionsError(await findBlockedDeletions(repository, token, changes));
  if (error) throw error;
}

// A reconcile dry run: the full plan, each blocked deletion marked with its
// users or the reason its use cannot be determined. Reads only; blocked
// deletions do not fail the preview.
async function dryRunSummary(repository, token, summaryBase, changes) {
  const blocked = await findBlockedDeletions(repository, token, changes);
  return renderSummary({ mode: "reconcile", ...summaryBase, changes, dryRun: true, blocked });
}

// The guard runs to completion before the state records that applying began.
async function guardAndApplyChanges(repository, token, changes, state) {
  await assertDeletionsAllowed(repository, token, changes);
  state.applying = true;
  await applyChanges(repository, token, changes);
}

async function applyChanges(repository, token, changes) {
  for (const change of changes) {
    if (change.action === "update") {
      await githubRequest(repository, token, "PATCH", `/labels/${encodeURIComponent(change.currentName)}`, {
        new_name: change.target.name,
        color: change.target.color,
        description: change.target.description
      });
    } else if (change.action === "create") {
      await githubRequest(repository, token, "POST", "/labels", change.target);
    } else if (change.action === "delete") {
      await githubRequest(repository, token, "DELETE", `/labels/${encodeURIComponent(change.currentName)}`);
    }
  }
}

// A Markdown code span for one dynamic value: the fence is longer than any
// backtick run inside it, a value at a backtick or both-ends space is padded,
// "|" is escaped for table cells and every line break becomes a space.
function markdownCode(value) {
  const text = String(value).replace(/\r\n|\r|\n/g, " ").replaceAll("|", "\\|");
  if (text.length === 0) return "` `";
  const longest = Math.max(0, ...Array.from(text.matchAll(/`+/g), match => match[0].length));
  const fence = "`".repeat(longest + 1);
  const pad = /^`|`$/.test(text) || (/^ .* $/s.test(text) && text.trim().length > 0) ? " " : "";
  return `${fence}${pad}${text}${pad}${fence}`;
}

function renderLabelNames(labels) {
  if (labels.length === 0) return "none";
  return labels.map(label => markdownCode(label.name)).join(", ");
}

function renderSummary({
  mode,
  manifest,
  manifestPath,
  desiredLabels,
  changes = [],
  verified = null,
  dryRun = false,
  error = null,
  partial = false,
  blocked = null
}) {
  const resolvedLabels = desiredLabels ?? [];
  // Fixed text without pipes per blocked deletion, keyed by lower-cased name.
  const blockedDetail = new Map([
    ...(blocked?.inUse ?? []).map(item => [item.name.toLowerCase(), `blocked: in use by ${renderUsers(item)}`]),
    ...(blocked?.refused ?? []).map(item => [item.name.toLowerCase(), `blocked: use cannot be queried reliably (${item.reason})`])
  ]);
  const planned = changes !== null;
  const counts = Object.fromEntries(["create", "update", "delete"].map(action => [
    action,
    planned ? changes.filter(change => change.action === action).length : "n/a"
  ]));
  const lines = [
    "# Repository label synchronization",
    "",
    `- Mode: ${markdownCode(mode)}${dryRun ? " (dry run)" : ""}`,
    `- Label manifest: ${markdownCode(manifestPath ?? "unavailable")}`,
    `- Schema: **${manifest?.schema_version ?? "unavailable"}**`,
    `- Labels: **${resolvedLabels.length}**`,
    `- Prune: **${manifest ? (manifest.prune ? "enabled" : "disabled") : "unavailable"}**`,
    `- Planned changes: **${planned ? changes.length : "not computed (live labels not read)"}**`,
    `- Create / update / delete: **${counts.create} / ${counts.update} / ${counts.delete}**`
  ];
  if (blocked !== null) lines.push(`- Blocked deletions: **${blockedDetail.size}**`);
  if (verified !== null) lines.push(`- Post-run exact match: **${verified ? "yes" : "no"}**`);
  lines.push(
    "",
    "## Label catalogue",
    "",
    `- Labels (${resolvedLabels.length}): ${renderLabelNames(resolvedLabels)}`
  );
  if (error) {
    lines.push("", "## Failure", "", markdownCode(error));
    if (partial) {
      lines.push("", "The failure happened during or after reconciliation: some changes may already be applied. Compare the live labels with the manifest.");
    }
  } else if (!planned) {
    lines.push("", "Live labels were not read; no changes were planned.");
  } else if (changes.length === 0) {
    lines.push("", "No label changes are required.");
  } else {
    lines.push("", "| Action | Label | Detail |", "|---|---|---|");
    for (const change of changes) {
      let detail = change.action === "update" ? change.fields.join(", ") : change.action === "delete" ? "outside the manifest" : "missing live label";
      const marker = change.action === "delete" ? blockedDetail.get(change.currentName.toLowerCase()) : undefined;
      if (marker) detail = `${detail}; ${marker}`;
      lines.push(`| ${change.action} | ${markdownCode(change.name)} | ${detail} |`);
    }
    if (blockedDetail.size > 0) {
      lines.push("", "A reconcile would refuse the blocked deletions and change nothing: add each label to the manifest, or remove it from every issue and pull request (or rename it) first.");
    }
  }
  return `${lines.join("\n")}\n`;
}

async function publishSummary(summary) {
  process.stdout.write(summary);
  if (process.env.GITHUB_STEP_SUMMARY) await appendFile(process.env.GITHUB_STEP_SUMMARY, summary, "utf8");
}

function expectFailure(operation, pattern) {
  assert.throws(operation, pattern);
}

// Cells of one Markdown table row, split at unescaped pipes.
function tableCells(row) {
  return row.replace(/^\|/, "").replace(/\|$/, "").split(/(?<!\\)\|/).map(cell => cell.trim());
}

// Replaces fetch with a fake GitHub that answers the issues list, with or
// without its label filter (as GitHub does: exact label names split at commas,
// case-insensitive, open only unless state is given, newest first unless
// direction is asc, paginated),
// and accepts every mutation; records every request it receives. scanPage, if
// given, replaces the answer to an unfiltered page with its return value.
async function withFakeGitHub(issues, operation, { scanPage = null } = {}) {
  const original = globalThis.fetch;
  const requests = [];
  globalThis.fetch = async (url, init = {}) => {
    const parsed = new URL(url);
    const method = init.method ?? "GET";
    requests.push({ method, path: parsed.pathname, query: parsed.searchParams });
    if (method === "GET" && parsed.pathname.endsWith("/issues")) {
      const filter = parsed.searchParams.get("labels");
      const wanted = filter === null ? [] : filter.split(",").map(name => name.toLowerCase());
      const state = parsed.searchParams.get("state") ?? "open";
      const perPage = Number(parsed.searchParams.get("per_page") ?? 30);
      const page = Number(parsed.searchParams.get("page") ?? 1);
      if (filter === null && scanPage) return new Response(JSON.stringify(scanPage(page, perPage)), { status: 200 });
      const matching = issues.filter(issue => (
        (state === "all" || issue.state === state)
        && wanted.every(name => issue.labels.some(label => label.toLowerCase() === name))
      )).sort((left, right) => (parsed.searchParams.get("direction") === "asc" ? 1 : -1) * (left.number - right.number));
      const body = matching.slice((page - 1) * perPage, page * perPage).map(issue => (
        { ...issue, labels: issue.labels.map(name => ({ name })) }
      ));
      return new Response(JSON.stringify(body), { status: 200 });
    }
    if (method === "DELETE") return new Response(null, { status: 204 });
    if (method === "GET") return new Response("unexpected request", { status: 404 });
    return new Response(init.body ?? "{}", { status: method === "POST" ? 201 : 200 });
  };
  try {
    let error = null;
    try {
      await operation();
    } catch (caught) {
      error = caught;
    }
    return { error, requests, mutations: requests.filter(request => request.method !== "GET") };
  } finally {
    globalThis.fetch = original;
  }
}

async function runSelfTest(manifestPath) {
  for (const [header, attempt, expected] of [
    [null, 0, 1000], [null, 2, 4000], ["", 1, 2000],
    ["invalid", 1, 2000], ["-1", 1, 2000], ["0", 2, 0],
    ["2", 0, 2000], ["999999", 0, MAX_RETRY_DELAY_MS],
    [null, 20, MAX_RETRY_DELAY_MS]
  ]) {
    const headers = new Headers(header === null ? {} : { "retry-after": header });
    assert.equal(retryDelayMs({ headers }, attempt), expected, `Retry-After: ${header}`);
  }

  const baseline = await loadJson(manifestPath);
  const manifest = validateManifest(baseline);
  const desired = resolveDesired(manifest);

  const missingRoot = structuredClone(baseline);
  delete missingRoot.prune;
  expectFailure(() => validateManifest(missingRoot), /root must contain exactly/);

  const extraRoot = structuredClone(baseline);
  extraRoot.overlays = {};
  expectFailure(() => validateManifest(extraRoot), /root must contain exactly/);

  const wrongSchema = structuredClone(baseline);
  wrongSchema.schema_version = 1;
  expectFailure(() => validateManifest(wrongSchema), /schema_version/);

  const invalidPrune = structuredClone(baseline);
  invalidPrune.prune = "true";
  expectFailure(() => validateManifest(invalidPrune), /prune must be a boolean/);

  const emptyLabels = structuredClone(baseline);
  emptyLabels.labels = [];
  expectFailure(() => validateManifest(emptyLabels), /must not be empty/);

  const missingField = structuredClone(baseline);
  delete missingField.labels[0].description;
  expectFailure(() => validateManifest(missingField), /name, color, and description/);

  const invalidColor = structuredClone(baseline);
  invalidColor.labels[0].color = "#c24e00";
  expectFailure(() => validateManifest(invalidColor), /uppercase hexadecimal/);

  const duplicateName = structuredClone(baseline);
  duplicateName.labels[1].name = baseline.labels[0].name.toUpperCase();
  expectFailure(() => validateManifest(duplicateName), /duplicates/);

  const longDescription = structuredClone(baseline);
  longDescription.labels[0].description = "x".repeat(101);
  expectFailure(() => validateManifest(longDescription), /100-character/);

  const unsorted = structuredClone(baseline);
  [unsorted.labels[0], unsorted.labels[1]] = [unsorted.labels[1], unsorted.labels[0]];
  expectFailure(() => validateManifest(unsorted), /sorted/);

  assert.equal(planChanges(desired, desired, { prune: manifest.prune }).length, 0, "idempotent plan must be empty");

  assert.deepEqual(planChanges(desired, desired.slice(1)).map(change => change.action), ["create"]);

  const changed = structuredClone(desired);
  changed[0].color = "000000";
  changed[0].description = "changed";
  const changedPlan = planChanges(desired, changed);
  assert.deepEqual(changedPlan.map(change => change.action), ["update"]);
  assert.deepEqual(changedPlan[0].fields, ["color", "description"]);

  const extra = [...structuredClone(desired), { name: "extra", color: "ABCDEF", description: "extra" }];
  assert.deepEqual(planChanges(desired, extra, { prune: true }).map(change => change.action), ["delete"]);
  assert.equal(planChanges(desired, extra, { prune: false }).length, 0);

  const caseDrift = structuredClone(desired);
  caseDrift[0].name = desired[0].name.toUpperCase();
  assert.deepEqual(planChanges(desired, caseDrift)[0].fields, ["name"]);

  const summary = renderSummary({
    mode: "plan",
    manifest,
    manifestPath: "fixture-labels.json",
    desiredLabels: desired,
    dryRun: true
  });
  assert.match(summary, /Label manifest: `fixture-labels\.json`/);
  assert.match(summary, new RegExp(`Labels: \\*\\*${desired.length}\\*\\*`));
  const validateSummary = renderSummary({
    mode: "validate",
    manifest,
    manifestPath: "fixture-labels.json",
    desiredLabels: desired,
    changes: null
  });
  assert.match(validateSummary, /Planned changes: \*\*not computed \(live labels not read\)\*\*/);
  assert.match(validateSummary, /Live labels were not read; no changes were planned\./);
  assert.doesNotMatch(validateSummary, /No label changes are required/);
  const failureSummary = renderSummary({
    mode: "failed",
    manifest: null,
    manifestPath: null,
    desiredLabels: [],
    changes: [{ action: "create", name: "new" }],
    partial: true,
    error: "write failed"
  });
  assert.match(failureSummary, /Prune: \*\*unavailable\*\*/);
  assert.match(failureSummary, /Planned changes: \*\*1\*\*/);
  assert.match(failureSummary, /some changes may already be applied/);
  assert.doesNotMatch(failureSummary, /Post-run exact match/);
  const unverifiedSummary = renderSummary({
    mode: "failed",
    manifest,
    manifestPath: "fixture-labels.json",
    desiredLabels: desired,
    changes: [{ action: "create", name: "new" }],
    verified: false,
    partial: true,
    error: "Post-run verification found 1 remaining difference(s)"
  });
  assert.match(unverifiedSummary, /Mode: `failed`/);
  assert.match(unverifiedSummary, /Post-run exact match: \*\*no\*\*/);
  assert.match(summary, new RegExp(`Labels \\(${desired.length}\\):`));
  for (const label of desired) assert.ok(summary.includes(markdownCode(label.name)), label.name);

  process.stdout.write("SELF-TEST PASS: retry delays, validation and reconciliation fixtures\n");

  // Deletion guard, against a fake GitHub. Each plan also updates and creates
  // a label, so a mutation before the guard would be recorded.
  const fakeIssues = [
    { number: 3, state: "open", labels: ["stale"] },
    { number: 9, state: "closed", pull_request: {}, labels: ["Old-PR"] },
    { number: 10, state: "closed", labels: ["bug"] },
    { number: 12, state: "closed", labels: ["x,y"] },
    // Twelve users: more than the sample, through the filter and the scan.
    ...Array.from({ length: 12 }, (_, index) => ({
      number: 20 + index,
      state: index % 2 === 0 ? "open" : "closed",
      ...(index === 5 ? { pull_request: {} } : {}),
      labels: ["busy", "busy,too"]
    })),
    // Exactly as many users as the sample.
    ...Array.from({ length: 10 }, (_, index) => ({ number: 40 + index, state: "open", labels: ["ten"] }))
  ];
  const mixedLive = structuredClone(desired).slice(1);
  mixedLive[0].color = mixedLive[0].color === "000000" ? "FFFFFF" : "000000";
  const guardPlan = extras => planChanges(desired, [...mixedLive, ...extras.map(name => (
    { name, color: "ABCDEF", description: "extra" }
  ))]);
  const guarded = async (extras, fakeOptions) => {
    const state = { applying: false };
    const changes = guardPlan(extras);
    const outcome = await withFakeGitHub(fakeIssues, () => guardAndApplyChanges("fixture/repo", "token", changes, state), fakeOptions);
    return { ...outcome, changes, state };
  };
  const scanRequests = outcome => outcome.requests.filter(request => (
    request.path.endsWith("/issues") && !request.query.has("labels")
  ));

  const openUse = await guarded(["stale"]);
  assert.ok(openUse.error, "a label on an open issue must not be deleted");
  assert.match(openUse.error.message, /still in use by an issue or pull request: "stale" \(issue #3\)/);
  assert.match(openUse.error.message, /No label was created, updated or deleted/);
  assert.deepEqual(openUse.mutations, [], "no mutation may precede a failed guard");
  assert.equal(openUse.state.applying, false, "a failed guard is not a partial run");
  const openQuery = openUse.requests.find(request => request.path.endsWith("/issues"));
  assert.equal(openQuery.query.get("labels"), "stale");
  assert.equal(openQuery.query.get("state"), "all");
  assert.equal(openQuery.query.get("per_page"), String(USAGE_SAMPLE_SIZE + 1));
  assert.equal(openQuery.query.get("direction"), "asc");
  assert.deepEqual(scanRequests(openUse), [], "a name the filter expresses needs no scan");
  process.stdout.write(`SELF-TEST GUARD (in use, open issue): ${openUse.error.message}\n`);

  const closedPull = await guarded(["old-pr"]);
  assert.ok(closedPull.error, "a label only on a closed pull request must not be deleted");
  assert.match(closedPull.error.message, /"old-pr" \(pull request #9\)/);
  assert.deepEqual(closedPull.mutations, []);

  const busyUsers = "issue #20, issue #21, issue #22, issue #23, issue #24, pull request #25, issue #26, issue #27, issue #28, issue #29, and others";
  const busy = await guarded(["busy"]);
  assert.ok(busy.error.message.includes(`"busy" (${busyUsers})`), "ten users, lowest first, and others");
  assert.deepEqual(busy.mutations, []);
  const ten = await guarded(["ten"]);
  assert.ok(ten.error.message.includes('"ten" (issue #40, issue #41, issue #42, issue #43, issue #44, issue #45, issue #46, issue #47, issue #48, issue #49).'), "exactly ten users, no others");
  process.stdout.write(`SELF-TEST GUARD (usage sample): ${busy.error.message}\n`);

  const commaUnused = await guarded(["a,b"]);
  assert.equal(commaUnused.error, null, "an unused label with a comma is deleted after a complete scan");
  assert.deepEqual(commaUnused.mutations.map(request => request.method), ["PATCH", "POST", "DELETE"]);
  assert.equal(decodeURIComponent(commaUnused.mutations[2].path.split("/labels/")[1]), "a,b");
  assert.ok(!commaUnused.requests.some(request => request.query.get("labels") === "a,b"), "the filter is never asked for a comma");
  const scanPages = scanRequests(commaUnused);
  assert.equal(scanPages.length, 1);
  assert.equal(scanPages[0].query.get("state"), "all");
  assert.equal(scanPages[0].query.get("per_page"), String(ISSUES_PER_PAGE));
  assert.ok(commaUnused.requests.indexOf(scanPages[0]) < commaUnused.requests.indexOf(commaUnused.mutations[0]), "the scan precedes every mutation");

  const commaUsed = await guarded(["x,y"]);
  assert.match(commaUsed.error.message, /still in use by an issue or pull request: "x,y" \(issue #12\)/);
  assert.deepEqual(commaUsed.mutations, []);
  const commaBusy = await guarded(["busy,too"]);
  assert.ok(commaBusy.error.message.includes(`"busy,too" (${busyUsers})`), "the scan samples like the filter");

  // A two-page scan: every page but the last is full.
  const twoPages = await guarded(["x,y"], {
    scanPage: (page, perPage) => (page === 1
      ? Array.from({ length: perPage }, (_, index) => ({ number: 100 + index, labels: [] }))
      : [{ number: 7, pull_request: {}, labels: [{ name: "X,Y" }] }])
  });
  assert.match(twoPages.error.message, /"x,y" \(pull request #7\)/);
  assert.equal(scanRequests(twoPages).length, 2);

  const notArray = await guarded(["a,b", "unused"], { scanPage: () => ({ message: "Server Error" }) });
  assert.match(notArray.error.message, /use cannot be queried reliably: "a,b" \(the issues scan response is not an array\)/);
  assert.doesNotMatch(notArray.error.message, /"unused"/);
  assert.deepEqual(notArray.mutations, [], "a refused name blocks every mutation");
  const badItem = await guarded(["a,b"], { scanPage: () => [{ number: 5, labels: "a,b" }] });
  assert.match(badItem.error.message, /"a,b" \(the issues scan returned a malformed item on page 1\)/);
  assert.deepEqual(badItem.mutations, []);
  const truncated = await guarded(["a,b"], {
    scanPage: (page, perPage) => Array.from({ length: perPage }, (_, index) => (
      { number: (page - 1) * perPage + index + 1, labels: [{ name: "other" }] }
    ))
  });
  assert.match(truncated.error.message, new RegExp(`"a,b" \\(the issues scan reached its ${MAX_ISSUE_SCAN_PAGES}-page limit before the last page\\)`));
  assert.equal(scanRequests(truncated).length, MAX_ISSUE_SCAN_PAGES);
  assert.deepEqual(truncated.mutations, []);
  process.stdout.write(`SELF-TEST GUARD (truncated scan): ${truncated.error.message}\n`);

  const both = await guarded(["stale", "old-pr", "x,y"]);
  assert.match(both.error.message, /"old-pr" \(pull request #9\), "stale" \(issue #3\), "x,y" \(issue #12\)\./);
  assert.deepEqual(both.mutations, []);

  const unused = await guarded(["unused: a/b é"]);
  assert.equal(unused.error, null, "an unused extra label is deleted");
  assert.equal(unused.state.applying, true);
  assert.deepEqual(unused.mutations.map(request => request.method), ["PATCH", "POST", "DELETE"]);
  assert.equal(decodeURIComponent(unused.mutations[2].path.split("/labels/")[1]), "unused: a/b é");
  const unusedQuery = unused.requests.findIndex(request => request.query.get("labels") === "unused: a/b é");
  assert.ok(unusedQuery >= 0 && unusedQuery < unused.requests.indexOf(unused.mutations[0]), "the query precedes every mutation");

  const noDeletion = await withFakeGitHub(fakeIssues, () => guardAndApplyChanges("fixture/repo", "token", guardPlan([]), { applying: false }));
  assert.equal(noDeletion.error, null);
  assert.equal(noDeletion.requests.filter(request => request.method === "GET").length, 0, "no deletion, no query");
  process.stdout.write("SELF-TEST PASS: deletion guard refuses labels in use (open issue, closed pull request, a name with a comma) with up to ten users, and names whose use cannot be determined (malformed or truncated scan), before any mutation; unused extra labels, with or without a comma, are deleted\n");

  // Dry run: the full plan, blocked deletions marked, nothing changed.
  const summaryBase = { manifest, manifestPath: "fixture-labels.json", desiredLabels: desired };
  const previewChanges = guardPlan(["stale", "unused", "x,y"]);
  let preview = null;
  const dryRun = await withFakeGitHub(fakeIssues, async () => {
    preview = await dryRunSummary("fixture/repo", "token", summaryBase, previewChanges);
  });
  assert.equal(dryRun.error, null, "a dry run with a label in use succeeds");
  assert.deepEqual(dryRun.mutations, [], "a dry run changes nothing");
  assert.match(preview, /Mode: `reconcile` \(dry run\)/);
  assert.match(preview, new RegExp(`Planned changes: \\*\\*${previewChanges.length}\\*\\*`));
  assert.match(preview, /Create \/ update \/ delete: \*\*1 \/ 1 \/ 3\*\*/);
  assert.match(preview, /Blocked deletions: \*\*2\*\*/);
  const previewRows = preview.split("\n").filter(line => /^\| (update|create|delete) \|/.test(line)).map(tableCells);
  assert.deepEqual(previewRows.map(cells => cells[0]), previewChanges.map(change => change.action), "every planned change is listed");
  assert.deepEqual(previewRows.filter(cells => cells[0] === "delete"), [
    ["delete", "`stale`", "outside the manifest; blocked: in use by issue #3"],
    ["delete", "`unused`", "outside the manifest"],
    ["delete", "`x,y`", "outside the manifest; blocked: in use by issue #12"]
  ]);
  assert.match(preview, /A reconcile would refuse the blocked deletions and change nothing/);
  let unknownPreview = null;
  const unknown = await withFakeGitHub(fakeIssues, async () => {
    unknownPreview = await dryRunSummary("fixture/repo", "token", summaryBase, guardPlan(["a,b"]));
  }, { scanPage: () => null });
  assert.equal(unknown.error, null);
  assert.deepEqual(unknown.mutations, []);
  assert.ok(unknownPreview.includes("| delete | `a,b` | outside the manifest; blocked: use cannot be queried reliably (the issues scan response is not an array) |"));
  let cleanPreview = null;
  await withFakeGitHub(fakeIssues, async () => {
    cleanPreview = await dryRunSummary("fixture/repo", "token", summaryBase, guardPlan(["unused"]));
  });
  assert.match(cleanPreview, /Blocked deletions: \*\*0\*\*/);
  assert.doesNotMatch(cleanPreview, /A reconcile would refuse/);
  process.stdout.write(`SELF-TEST DRY RUN: ${previewRows.find(cells => cells[1] === "`stale`").join(" | ")}\n`);
  process.stdout.write("SELF-TEST PASS: a reconcile dry run prints the full plan, marks each blocked deletion with its users or the reason its use cannot be determined, and changes nothing\n");

  // Summary values: one code span per value, longer than its backtick runs.
  assert.equal(markdownCode("plain"), "`plain`");
  assert.equal(markdownCode("a`b"), "``a`b``");
  assert.equal(markdownCode("``x`"), "``` ``x` ```");
  assert.equal(markdownCode("a|b"), "`a\\|b`");
  assert.equal(markdownCode("one\r\ntwo\rthree\nfour"), "`one two three four`");
  assert.equal(markdownCode(" padded "), "`  padded  `");
  assert.equal(markdownCode(""), "` `");
  const hostile = "odd `x` | y\r\nz``";
  const hostileSummary = renderSummary({
    mode: "plan",
    manifest,
    manifestPath: "dir|`x`.json",
    desiredLabels: desired,
    changes: [{ action: "delete", name: hostile, currentName: hostile }]
  });
  const hostileRow = hostileSummary.split("\n").find(line => line.startsWith("| delete |"));
  assert.deepEqual(tableCells(hostileRow), ["delete", "``` odd `x` \\| y z`` ```", "outside the manifest"]);
  assert.match(hostileSummary, /Label manifest: ``dir\\\|`x`\.json``/);
  assert.doesNotMatch(hostileSummary, /\r/);
  const hostileFailure = renderSummary({ mode: "failed", manifest, manifestPath: "m", desiredLabels: desired, error: "HTTP 422: `bad` | line\nbreak" });
  assert.match(hostileFailure, /\n``HTTP 422: `bad` \\\| line break``\n/);
  process.stdout.write("SELF-TEST PASS: summary code spans for values with backticks, pipes and line breaks\n");
}

// What the run knew before a failure, so that the failure summary reports it.
const runState = { summaryBase: null, changes: null, applying: false, verified: null };

async function main() {
  const options = parseArguments(process.argv.slice(2));
  if (options.selfTest) {
    await runSelfTest(options.manifest);
    return;
  }

  const manifest = validateManifest(await loadJson(options.manifest));
  const desired = resolveDesired(manifest);
  const summaryBase = {
    manifest,
    manifestPath: options.manifest,
    desiredLabels: desired
  };
  runState.summaryBase = summaryBase;

  if (options.mode === "validate") {
    await publishSummary(renderSummary({ mode: "validate", ...summaryBase, changes: null }));
    return;
  }

  let live;
  if (options.mode === "plan") {
    if (!options.live) throw new Error("--mode plan requires --live");
    const liveDocument = await loadJson(options.live);
    live = Array.isArray(liveDocument) ? liveDocument : liveDocument.labels;
    if (!Array.isArray(live)) throw new Error("live fixture must be an array or contain a labels array");
  } else if (options.mode === "reconcile") {
    if (!options.repository) throw new Error("--mode reconcile requires --repository or GITHUB_REPOSITORY");
    if (!process.env.GITHUB_TOKEN) throw new Error("--mode reconcile requires GITHUB_TOKEN");
    live = await listLiveLabels(options.repository, process.env.GITHUB_TOKEN);
  } else {
    throw new Error("--mode must be validate, plan, or reconcile");
  }

  const changes = planChanges(desired, live, { prune: manifest.prune });
  runState.changes = changes;
  if (options.mode === "reconcile" && options.dryRun) {
    await publishSummary(await dryRunSummary(options.repository, process.env.GITHUB_TOKEN, summaryBase, changes));
    return;
  }
  if (options.mode === "plan" || options.dryRun) {
    await publishSummary(renderSummary({ mode: options.mode, ...summaryBase, changes, dryRun: options.dryRun }));
    return;
  }

  await guardAndApplyChanges(options.repository, process.env.GITHUB_TOKEN, changes, runState);
  const after = await listLiveLabels(options.repository, process.env.GITHUB_TOKEN);
  const remaining = planChanges(desired, after, { prune: manifest.prune });
  const verified = remaining.length === 0;
  if (!verified) {
    runState.verified = false;
    throw new Error(`Post-run verification found ${remaining.length} remaining difference(s)`);
  }
  await publishSummary(renderSummary({ mode: "reconcile", ...summaryBase, changes, verified }));
}

main().catch(async error => {
  const message = error instanceof Error ? error.message : String(error);
  try {
    await publishSummary(renderSummary({
      mode: "failed",
      ...(runState.summaryBase ?? {
        manifest: null,
        manifestPath: null,
        desiredLabels: []
      }),
      changes: runState.changes,
      verified: runState.verified,
      partial: runState.applying,
      error: message
    }));
  } finally {
    process.stderr.write(`${message}\n`);
    process.exitCode = 1;
  }
});
