const MAIN_SHEET = "terras_取引先一覧_顧客_発注先";
const WORKBOOK_KEY = "rcWorkbook";
const PROGRESS_KEY = "rcProgress";

const NO_HIT = "無印";
const HIT = "印あり";
const NO_ISSUE = "反社確認後、問題無し";
const BUILD = "2026-11-30-real-counts";
const MAX_REVIEW_RESULTS = 50;

const state = {
  fileName: "",
  buffer: null,
  workbookHash: "",
  rows: [],
  decisions: {},
  rowChecks: {},
  candidatesByRow: {},
  candidateReviews: {},
  selectedMatchByRow: {},
  expandedByRow: {},
  resultMetaByRow: {},
  index: 0,
  pageData: null,
  selectedCandidate: null,
  pendingDecision: null,
  guided: false,
  guidedState: "Off",
  guidedHint: "",
  lastAction: null,
  lastAutoAdvanceRow: null,
  lastCapturedUrl: "",
};

const $ = (id) => document.getElementById(id);
const ui = {
  fileInput: $("fileInput"),
  fileStatus: $("fileStatus"),
  buildInfo: $("buildInfo"),
  emptyState: $("emptyState"),
  app: $("app"),
  progressText: $("progressText"),
  progressPercent: $("progressPercent"),
  progressBar: $("progressBar"),
  guidedToggle: $("guidedToggle"),
  guidedState: $("guidedState"),
  guidedHint: $("guidedHint"),
  completionNotice: $("completionNotice"),
  rowCounter: $("rowCounter"),
  jumpInput: $("jumpInput"),
  jumpBtn: $("jumpBtn"),
  prevBtn: $("prevBtn"),
  nextBtn: $("nextBtn"),
  rowNo: $("rowNo"),
  rowType: $("rowType"),
  rowName: $("rowName"),
  rowRep: $("rowRep"),
  rowAddress: $("rowAddress"),
  rowCorporate: $("rowCorporate"),
  copyName: $("copyName"),
  existingValues: $("existingValues"),
  rowChecks: $("rowChecks"),
  readPage: $("readPage"),
  pageStatus: $("pageStatus"),
  pageSummary: $("pageSummary"),
  candidatesSection: $("candidatesSection"),
  candidateSummary: $("candidateSummary"),
  candidates: $("candidates"),
  noteInput: $("noteInput"),
  suggested: $("suggested"),
  saveDecision: $("saveDecision"),
  skipRow: $("skipRow"),
  undoDecision: $("undoDecision"),
  historyDetails: $("historyDetails"),
  historyCount: $("historyCount"),
  lastDecision: $("lastDecision"),
  historyList: $("historyList"),
  exportJson: $("exportJson"),
  exportXlsx: $("exportXlsx"),
  resetProgress: $("resetProgress"),
  exportStatus: $("exportStatus"),
  debugOutput: $("debugOutput"),
  decisionButtons: [...document.querySelectorAll("[data-decision]")],
};

const manifestVersion = globalThis.chrome?.runtime?.getManifest?.().version ?? "dev";
ui.buildInfo.textContent = `v${manifestVersion} · ${BUILD}`;

function clean(value) {
  return String(value ?? "").replace(/\s+/g, " ").trim();
}

function normalizeHeader(value) {
  return clean(value).normalize("NFKC").replace(/\s+/g, "");
}

function cellText(cell) {
  const value = cell?.value;
  if (value === null || value === undefined) return "";
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  if (typeof value === "object") {
    if ("hyperlink" in value) return String(value.text ?? value.hyperlink ?? "");
    if ("formula" in value) return String(value.result ?? "");
    if ("richText" in value) return value.richText.map((part) => part.text).join("");
    if ("text" in value) return String(value.text ?? "");
    if ("result" in value) return String(value.result ?? "");
    return String(value);
  }
  return String(value);
}

function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  let binary = "";
  const chunkSize = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + chunkSize));
  }
  return btoa(binary);
}

function base64ToArrayBuffer(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
  return bytes.buffer;
}

async function sha256Hex(buffer) {
  const digest = await crypto.subtle.digest("SHA-256", buffer);
  return [...new Uint8Array(digest)].map((byte) => byte.toString(16).padStart(2, "0")).join("");
}

function downloadBlob(filename, blob) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

function setStatus(message) {
  ui.exportStatus.textContent = message;
}

async function persistWorkbook() {
  if (!state.buffer) return;
  await chrome.storage.local.set({
    [WORKBOOK_KEY]: {
      fileName: state.fileName,
      bufferBase64: arrayBufferToBase64(state.buffer),
      workbookHash: state.workbookHash,
      rows: state.rows,
    },
  });
}

async function persistProgress() {
  await chrome.storage.local.set({
    [PROGRESS_KEY]: {
      decisions: state.decisions,
      rowChecks: state.rowChecks,
      candidatesByRow: state.candidatesByRow,
      candidateReviews: state.candidateReviews,
      selectedMatchByRow: state.selectedMatchByRow,
      expandedByRow: state.expandedByRow,
      resultMetaByRow: state.resultMetaByRow,
      index: state.index,
    },
  });
}

function currentRow() {
  return state.rows[state.index] ?? null;
}

function rowKey(row) {
  return String(row.excelRow);
}

function candidatesFor(row) {
  return state.candidatesByRow[rowKey(row)] ?? [];
}

function reviewsFor(row) {
  return state.candidateReviews[rowKey(row)] ?? {};
}

function selectedMatchFor(row) {
  const key = rowKey(row);
  const selectedId = state.selectedMatchByRow[key];
  const candidates = candidatesFor(row);
  let selected = selectedId
    ? candidates.find((candidate) => candidateKey(candidate) === String(selectedId))
    : null;
  if (!selected && state.decisions[row.excelRow]?.decision === "hit") {
    selected = state.decisions[row.excelRow].candidate ?? null;
  }
  return selected;
}

function mergeCandidate(row, candidate) {
  const key = rowKey(row);
  const list = [...(state.candidatesByRow[key] ?? [])];
  const index = list.findIndex((existing) => {
    if (existing.profileId && candidate.profileId) return String(existing.profileId) === String(candidate.profileId);
    return normalizeName(existing.name) === normalizeName(candidate.name);
  });
  if (index >= 0) {
    list[index] = { ...list[index], ...candidate };
  } else {
    list.push(candidate);
  }
  state.candidatesByRow[key] = list;
  return list[index >= 0 ? index : list.length - 1];
}

function candidateKey(candidate) {
  return candidate?.profileId ? String(candidate.profileId) : normalizeName(candidate?.name ?? "");
}

function hasProfileData(candidate) {
  return Boolean(
    candidate?.profileCaptured ||
      candidate?.names?.length ||
      candidate?.addresses?.length ||
      candidate?.identifiers?.length,
  );
}

function setCandidateMatch(row, candidate) {
  const key = rowKey(row);
  const id = candidateKey(candidate);
  const reviews = { ...reviewsFor(row) };
  if (reviews[id] === "match") {
    delete reviews[id];
    if (state.selectedMatchByRow[key] === id) delete state.selectedMatchByRow[key];
  } else {
    for (const other of Object.keys(reviews)) {
      if (reviews[other] === "match" && other !== id) reviews[other] = "no_match";
    }
    reviews[id] = "match";
    state.selectedMatchByRow[key] = id;
    if (hasProfileData(candidate)) state.expandedByRow[key] = id;
  }
  state.candidateReviews[key] = reviews;
  persistProgress().catch(() => {});
  renderCandidateList(row);
  renderSuggested();
}

function setCandidateNoMatch(row, candidate) {
  const key = rowKey(row);
  const id = candidateKey(candidate);
  const reviews = { ...reviewsFor(row) };
  if (reviews[id] === "no_match") delete reviews[id];
  else reviews[id] = "no_match";
  if (state.selectedMatchByRow[key] === id && reviews[id] !== "match") {
    delete state.selectedMatchByRow[key];
  }
  state.candidateReviews[key] = reviews;
  persistProgress().catch(() => {});
  renderCandidateList(row);
  renderSuggested();
}

function rowAddress(row) {
  const postal = row.postal ? `〒${row.postal} ` : "";
  const region = [row.prefecture, row.city, row.address].filter(Boolean).join(" ");
  return `${postal}${region}`.trim();
}

function looksLikeCompany(name) {
  return /株式会社|有限会社|合同会社|合資会社|合名会社|法人|Inc\.?|Ltd\.?|LLC|Co\.?|Corp/i.test(name ?? "");
}

function normalizeName(value) {
  return String(value ?? "")
    .normalize("NFKC")
    .toLowerCase()
    .replace(/株式会社|有限会社|合同会社|合資会社|合名会社|\(株\)|（株）|㈱/g, "")
    .replace(/[\s\u3000.,，。・:：;；\-ー－_/\\()（）\[\]【】]/g, "");
}

function bigrams(value) {
  const result = [];
  for (let index = 0; index < value.length - 1; index += 1) result.push(value.slice(index, index + 2));
  return result;
}

function diceSimilarity(left, right) {
  if (!left || !right) return 0;
  if (left === right) return 1;
  if (left.includes(right) || right.includes(left)) return 0.9;
  const a = bigrams(left);
  const b = bigrams(right);
  if (a.length < 2 || b.length < 2) return left === right ? 1 : 0;
  const counts = new Map();
  for (const gram of a) counts.set(gram, (counts.get(gram) ?? 0) + 1);
  let overlap = 0;
  for (const gram of b) {
    const count = counts.get(gram) ?? 0;
    if (count > 0) {
      overlap += 1;
      counts.set(gram, count - 1);
    }
  }
  return (2 * overlap) / (a.length + b.length);
}

function candidateNames(candidate) {
  const values = [candidate?.name];
  for (const name of candidate?.names ?? []) {
    values.push(name.name, name.originalScriptName);
  }
  return [...new Set(values.map(clean).filter(Boolean))];
}

function candidateAddressText(candidate) {
  return (candidate?.addresses ?? [])
    .map((address) => [address.ADDRESS, address.CITY, address["STATE / REGION"], address.ZIPCODE, address["COUNTRY/TERRITORY"]].filter(Boolean).join(" "))
    .join(" ");
}

function extractPostalCodes(value) {
  const text = String(value ?? "").normalize("NFKC");
  return [...text.matchAll(/\b(\d{3})[-\u2010-\u2015]?(\d{4})\b/g)].map((match) => `${match[1]}${match[2]}`);
}

function kanjiNumber(value) {
  const text = String(value ?? "").normalize("NFKC");
  if (/^\d+$/.test(text)) return Number(text);
  const digits = { 〇: 0, 一: 1, 二: 2, 三: 3, 四: 4, 五: 5, 六: 6, 七: 7, 八: 8, 九: 9 };
  let total = 0;
  let current = 0;
  for (const char of text) {
    if (digits[char] !== undefined) {
      current = digits[char];
    } else if (char === "十" || char === "百") {
      const unit = char === "十" ? 10 : 100;
      total += (current || 1) * unit;
      current = 0;
    } else if (char === "千") {
      total += (current || 1) * 1000;
      current = 0;
    }
  }
  return total + current;
}

function extractBlockNumbers(value) {
  const text = String(value ?? "")
    .normalize("NFKC")
    .replace(/\b\d{3}[-\u2010-\u2015]?\d{4}\b/g, " ");
  const numbers = [];
  const japanesePattern =
    /([0-9一二三四五六七八九十百]+)\s*丁目\s*([0-9一二三四五六七八九十百]+)\s*番(?:地)?\s*([0-9一二三四五六七八九十百]+)\s*号?/g;
  for (const match of text.matchAll(japanesePattern)) {
    numbers.push([kanjiNumber(match[1]), kanjiNumber(match[2]), kanjiNumber(match[3])]);
  }
  const westernPattern = /(?:^|[^\d])(\d{1,4})\s*[-\u2010-\u2015]\s*(\d{1,4})(?:\s*[-\u2010-\u2015]\s*(\d{1,4}))?(?!\d)/g;
  for (const match of text.matchAll(westernPattern)) {
    numbers.push([Number(match[1]), Number(match[2]), match[3] ? Number(match[3]) : null]);
  }
  return numbers;
}

function compareAddresses(row, candidate) {
  const profileText = candidateAddressText(candidate).trim();
  const rowText = rowAddress(row).trim();
  if (!profileText || !rowText) {
    return { status: "unknown", reasons: [] };
  }

  const rowPostal = digitsOnly(row.postal);
  const profilePostals = extractPostalCodes(profileText);
  const postalMatch = Boolean(rowPostal && profilePostals.includes(rowPostal));

  const rowBlocks = extractBlockNumbers(rowText);
  const profileBlocks = extractBlockNumbers(profileText);
  const blockMatch = rowBlocks.some((left) =>
    profileBlocks.some((right) => left.every((part, index) => part == null || right[index] == null || part === right[index])),
  );
  const bothHaveBlocks = rowBlocks.length > 0 && profileBlocks.length > 0;

  const reasons = [];
  if (postalMatch) reasons.push(`Address postal code matches (${row.postal}).`);
  else if (rowPostal && profilePostals.length) reasons.push(`Address postal code differs (${row.postal} vs ${profilePostals.join(", ")}).`);
  if (blockMatch) reasons.push("Address block number matches.");
  else if (bothHaveBlocks) reasons.push("Address block number differs.");

  if (postalMatch && blockMatch) return { status: "match", reasons };
  if (postalMatch && !bothHaveBlocks) return { status: "partial", reasons };
  if (postalMatch && bothHaveBlocks && !blockMatch) return { status: "different", reasons };
  if (blockMatch) return { status: "partial", reasons };

  const profileNormalized = normalizeName(profileText);
  const city = normalizeName(row.city);
  const street = normalizeName(row.address).slice(0, 10);
  if ((city && profileNormalized.includes(city)) || (street && profileNormalized.includes(street))) {
    reasons.push("Part of the address matches.");
    return { status: "partial", reasons };
  }

  return { status: "different", reasons };
}

function rowChecksFor(row) {
  return state.rowChecks[row.excelRow] ?? {};
}

function renderRowChecks(row) {
  if (!ui.rowChecks) return;
  const check = rowChecksFor(row).name;
  if (!check) {
    ui.rowChecks.textContent = "Search check — Name: not searched";
  } else if (check.zero) {
    ui.rowChecks.textContent = "Search check — Name: 0 results";
  } else {
    ui.rowChecks.textContent = `Search check — Name: ${check.count} result(s)`;
  }
}

function detectQueryTarget(row, query) {
  const normalizedQuery = normalizeName(query);
  if (!normalizedQuery) return "unknown";
  const name = normalizeName(row.name);
  if (name && (normalizedQuery === name || normalizedQuery.includes(name) || name.includes(normalizedQuery))) return "name";
  return "unknown";
}

function markRowCheck(row, target, zero, query, count) {
  if (target === "unknown") return;
  state.rowChecks[row.excelRow] = {
    ...(state.rowChecks[row.excelRow] ?? {}),
    [target]: {
      zero,
      count,
      query,
      at: new Date().toISOString(),
    },
  };
  persistProgress().catch(() => {});
}

function shouldAutoNoHit(_row, target) {
  return target === "name";
}

function autoRecordNoHit(row, page, target, query) {
  const existing = state.decisions[row.excelRow];
  if (existing && existing.decision !== "no_hit") return false;
  if (existing?.decision === "no_hit") {
    state.pendingDecision = "no_hit";
    state.selectedCandidate = null;
    return true;
  }

  state.decisions[row.excelRow] = {
    decision: "no_hit",
    url: null,
    profileId: null,
    profileName: null,
    candidate: null,
    note: `RiskCenter returned 0 results for the column C name search (${query || "query"}).`,
    pageType: "results",
    capturedAt: page.capturedAt,
    auto: true,
    autoTarget: target,
    updatedAt: new Date().toISOString(),
  };
  state.lastAction = {
    excelRow: row.excelRow,
    index: state.index,
    nextIndex: null,
    previousDecision: null,
  };
  if (ui.undoDecision) ui.undoDecision.hidden = !shouldShowUndo();
  state.pendingDecision = "no_hit";
  state.selectedCandidate = null;
  persistProgress().catch(() => {});
  return true;
}
function compareRowToCandidate(row, candidate) {
  if (!row || !candidate) return { label: "check manually", className: "review", reasons: ["No comparison available."] };

  const names = candidateNames(candidate);
  let nameScore = 0;
  for (const name of names) {
    nameScore = Math.max(nameScore, diceSimilarity(normalizeName(row.name), normalizeName(name)));
  }

  let repScore = 0;
  if (row.rep) {
    for (const name of names) {
      repScore = Math.max(repScore, diceSimilarity(normalizeName(row.rep), normalizeName(name)));
    }
  }

  const country = clean(candidate.country);
  const countryConflict = Boolean(country && !/japan|日本/i.test(country));
  const countryMatch = Boolean(country && /japan|日本/i.test(country));

  const rowNumber = digitsOnly(row.corporateNumber);
  const profileNumbers = (candidate.identifiers ?? []).map((identifier) => digitsOnly(identifier.NUMBER)).filter(Boolean);
  const corporateMatch = Boolean(rowNumber && profileNumbers.includes(rowNumber));
  const corporateConflict = Boolean(rowNumber && profileNumbers.length && !corporateMatch);

  const addressComparison = compareAddresses(row, candidate);
  const addressMatch = addressComparison.status === "match";
  const addressConflict = addressComparison.status === "different";

  const candidateType = clean(candidate.type).toLowerCase();
  const rowIsCompany = looksLikeCompany(row.name);
  const typeMismatch =
    (candidateType === "person" && rowIsCompany) ||
    (candidateType === "entity" && !rowIsCompany && !looksLikeCompany(row.rep ?? ""));

  const rowHasJapanese = /[\u3040-\u30ff\u3400-\u9fff]/.test(row.name);
  const candidateHasJapanese = names.some((name) => /[\u3040-\u30ff\u3400-\u9fff]/.test(name));
  const candidateLooksLatin = /^[\x20-\x7E]+$/.test(clean(candidate.name));
  const crossScript = rowHasJapanese && candidateLooksLatin && !candidateHasJapanese;

  const reasons = [];
  if (nameScore >= 0.98) reasons.push("Name matches exactly after normalization.");
  else if (nameScore >= 0.8) reasons.push(`Name similarity is ${Math.round(nameScore * 100)}%.`);
  else reasons.push(`Name similarity is only ${Math.round(nameScore * 100)}%.`);

  if (repScore >= 0.98) reasons.push("Representative name matches exactly.");
  else if (repScore >= 0.8) reasons.push(`Representative similarity is ${Math.round(repScore * 100)}%.`);

  if (countryConflict) reasons.push(`Country differs: result is ${country}, row is Japan.`);
  else if (countryMatch) reasons.push("Country matches Japan.");

  if (corporateMatch) reasons.push("Corporate number matches.");
  else if (corporateConflict) reasons.push(`Corporate number differs: row ${row.corporateNumber}, profile ${profileNumbers.join(", ")}.`);

  for (const reason of addressComparison.reasons) reasons.push(reason);
  if (addressComparison.status === "unknown" && candidateAddressText(candidate)) reasons.push("Address could not be confirmed.");
  if (!candidateAddressText(candidate) && profileNumbers.length === 0) {
    reasons.push("Profile has no address or corporate number; identity cannot be confirmed.");
  }

  if (typeMismatch) reasons.push(`Type differs: result is ${candidate.type}, row looks like ${rowIsCompany ? "an entity" : "an individual"}.`);
  if (crossScript) reasons.push("Result name is in Latin script; open the profile to compare the Japanese original-script name.");
  if (candidate.score) reasons.push(`DJRC name score: ${candidate.score}%.`);
  if (candidate.details) reasons.push(`List/details: ${truncateText(candidate.details, 120)}`);

  const nameExact = nameScore >= 0.98;
  const strongIdentity = corporateMatch || addressComparison.status === "match" || nameExact;
  let label = "check manually";
  let className = "review";
  if (countryConflict || typeMismatch) {
    label = "likely not a match";
    className = "likely-not";
  } else if (corporateConflict || crossScript || addressConflict) {
    label = "check manually";
    className = "review";
  } else if (nameScore < 0.55) {
    label = "likely not a match";
    className = "likely-not";
  } else if (nameScore >= 0.9 && strongIdentity) {
    label = "likely match";
    className = "likely-match";
  }

  return { label, className, reasons, nameScore, repScore, countryConflict, addressMatch, typeMismatch };
}

function summarizeListDetails(lists) {
  const names = (lists ?? []).map((list) => list.NAME).filter(Boolean);
  if (names.length === 0) return "";
  return names.length === 1 ? names[0] : `${names.length} lists`;
}

function truncateText(value, max = 90) {
  const text = String(value ?? "");
  return text.length > max ? `${text.slice(0, max - 1)}…` : text;
}

function candidateFromProfile(profile, url) {
  return {
    profileId: profile.profileId,
    name: profile.name,
    url,
    country: profile.country,
    details: summarizeListDetails(profile.lists),
    score: "",
    type: profile.type,
    names: profile.names,
    addresses: profile.addresses,
    identifiers: profile.identifiers,
    status: profile.status,
    profileCaptured: true,
  };
}

function decisionCounts() {
  let decided = 0;
  let skipped = 0;
  for (const row of state.rows) {
    const decision = state.decisions[row.excelRow]?.decision;
    if (decision === "hit" || decision === "no_hit") decided += 1;
    else if (decision === "skipped") skipped += 1;
  }
  return {
    total: state.rows.length,
    decided,
    skipped,
    unprocessed: state.rows.length - decided - skipped,
  };
}

function isAllDecided() {
  const counts = decisionCounts();
  return counts.total > 0 && counts.decided === counts.total;
}

function renderProgress() {
  const counts = decisionCounts();
  const percent = counts.total ? Math.round((counts.decided / counts.total) * 100) : 0;
  const parts = [`${counts.decided} of ${counts.total} decided`];
  if (counts.skipped > 0) parts.push(`${counts.skipped} skipped`);
  if (counts.unprocessed > 0) parts.push(`${counts.unprocessed} not processed`);
  ui.progressText.textContent = parts.join(" · ");
  ui.progressPercent.textContent = `${percent}%`;
  ui.progressBar.style.width = `${percent}%`;
  ui.rowCounter.textContent = state.rows.length ? `${state.index + 1} / ${state.rows.length}` : "";
  const complete = isAllDecided();
  ui.completionNotice.hidden = !complete;
  ui.completionNotice.textContent = complete ? `All ${counts.total} rows are decided.` : "";
}

function scrollToProgress() {
  requestAnimationFrame(() => {
    ui.progressText.closest(".progress-card")?.scrollIntoView({ block: "start", behavior: "smooth" });
  });
}

function scrollToCompletion() {
  if (!isAllDecided()) return;
  requestAnimationFrame(() => {
    ui.completionNotice?.scrollIntoView({ block: "start", behavior: "smooth" });
  });
}

function renderGuided() {
  if (!ui.guidedToggle) return;
  ui.guidedToggle.textContent = state.guided ? "Pause guided mode" : "Start guided mode";
  ui.guidedToggle.disabled = !state.rows.length;
  ui.guidedState.textContent = state.guidedState || (state.guided ? "On" : "Off");
  ui.guidedHint.textContent = state.guidedHint || "";
}

function historyEntryButton(row, decision) {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "history-entry";

  const top = document.createElement("div");
  top.className = "history-top";
  appendTextElement(top, "span", "pill", `No. ${row.no}`);
  appendTextElement(top, "span", "history-name", row.name);
  const isHit = decision.decision === "hit";
  const isSkipped = decision.decision === "skipped";
  appendTextElement(
    top,
    "span",
    `badge ${isHit ? "match" : isSkipped ? "review" : "not"}`,
    isHit ? "Match" : isSkipped ? "Skipped" : "No match",
  );
  button.appendChild(top);

  const detail = isHit
    ? `Matched: ${decision.profileName || decision.profileId || "profile"}`
    : isSkipped
      ? "No workbook values written."
      : `N=無印 · P=反社確認後、問題無し`;
  appendTextElement(button, "div", "history-detail muted", detail);

  button.addEventListener("click", () => {
    const index = state.rows.findIndex((candidate) => candidate.excelRow === row.excelRow);
    if (index >= 0) goTo(index);
  });
  return button;
}

function renderHistory() {
  if (!ui.historyList || !ui.lastDecision) return;
  const entries = Object.entries(state.decisions)
    .map(([excelRow, decision]) => {
      const row = state.rows.find((candidate) => candidate.excelRow === Number(excelRow));
      return row ? { row, decision } : null;
    })
    .filter(Boolean);

  const lastEntry = [...entries].sort((left, right) => {
    const timeDiff = new Date(right.decision.updatedAt ?? 0) - new Date(left.decision.updatedAt ?? 0);
    return timeDiff || Number(right.row.no) - Number(left.row.no);
  })[0] ?? null;

  const previous = entries
    .filter((entry) => entry !== lastEntry)
    .sort((left, right) => Number(left.row.no) - Number(right.row.no));

  ui.lastDecision.innerHTML = "";
  if (lastEntry) {
    ui.lastDecision.appendChild(historyEntryButton(lastEntry.row, lastEntry.decision));
  } else {
    appendTextElement(ui.lastDecision, "p", "muted", "No decisions yet.");
  }

  ui.historyCount.textContent = `(${previous.length})`;
  ui.historyList.innerHTML = "";
  if (previous.length === 0) {
    appendTextElement(ui.historyList, "p", "muted", "No previous decisions.");
    return;
  }

  for (const { row, decision } of previous) {
    ui.historyList.appendChild(historyEntryButton(row, decision));
  }
}

function setGuidedStatus(label, hint = "") {
  state.guidedState = label;
  state.guidedHint = hint;
  if (ui.guidedState) ui.guidedState.textContent = label;
  if (ui.guidedHint) ui.guidedHint.textContent = hint;
}

function scrollToImportant(pageType) {
  requestAnimationFrame(() => {
    let target = null;
    if (pageType === "results" && !ui.candidatesSection.hidden) {
      const row = currentRow();
      const candidates = row ? candidatesFor(row) : [];
      const reviews = row ? reviewsFor(row) : {};
      if (candidates.length === 0) return;
      const reviewedCount = candidates.filter((candidate) => reviews[candidateKey(candidate)]).length;
      if (reviewedCount === 0) {
        target = ui.candidatesSection;
      } else {
        const firstUnreviewed = candidates.find((candidate) => !reviews[candidateKey(candidate)]);
        if (!firstUnreviewed) return;
        const key = candidateKey(firstUnreviewed);
        target = [...ui.candidates.querySelectorAll(".candidate-row")].find(
          (element) => element.dataset.candidateKey === key,
        ) ?? ui.candidatesSection;
      }
    } else if (pageType === "profile") {
      target = document.querySelector(".candidate-row.expanded-row") || ui.candidatesSection;
    } else if (pageType === "search" && Object.keys(state.decisions).length > 0) {
      target = document.querySelector(".last-decision-block") || ui.historyDetails;
    }
    target?.scrollIntoView({ block: "start", behavior: "smooth" });
  });
}

function renderExistingValues(row) {
  const values = [];
  values.push(`N: ${row.existingN || "—"}`);
  values.push(`O: ${row.existingO || "—"}`);
  values.push(`P: ${row.existingP || "—"}`);
  return values.join(" · ");
}

function renderDecisionButtons() {
  for (const button of ui.decisionButtons) {
    button.classList.toggle("selected", button.dataset.decision === state.pendingDecision);
  }
}

function renderSuggested() {
  const row = currentRow();
  if (!row) {
    ui.suggested.textContent = "";
    return;
  }
  if (!state.pendingDecision) {
    const selected = selectedMatchFor(row);
    ui.suggested.textContent = selected
      ? `Selected match: ${selected.name}\nClick Match to finalize the row.`
      : "Choose a decision after comparing the page.";
    return;
  }
  if (state.pendingDecision === "skipped") {
    ui.suggested.textContent = "Row skipped. No workbook values will be written.";
    return;
  }
  if (state.pendingDecision === "hit") {
    const row = currentRow();
    const selected = row ? selectedMatchFor(row) : null;
    const url = selected?.url ?? "(mark a candidate with ✓ first)";
    ui.suggested.textContent = `N = ${HIT}\nO = ${url}\nP = (blank for later review)`;
  } else {
    ui.suggested.textContent = `N = ${NO_HIT}\nO = (blank)\nP = ${NO_ISSUE}`;
  }
}

function appendTextElement(parent, tag, className, text) {
  const element = document.createElement(tag);
  if (className) element.className = className;
  element.textContent = text;
  parent.appendChild(element);
  return element;
}

function digitsOnly(value) {
  return String(value ?? "").replace(/\D/g, "");
}

function profileNamesText(candidate) {
  const names = candidate?.names ?? [];
  if (names.length === 0) return candidate?.name ?? "";
  return names
    .map((name) => {
      const primary = name.name || "";
      const original = name.originalScriptName || "";
      const value = [primary, original].filter(Boolean).join(" / ");
      return `${value}${name.language ? ` (${name.language})` : ""}`;
    })
    .filter(Boolean)
    .join("\n");
}

function profileAddressesText(candidate) {
  const addresses = candidate?.addresses ?? [];
  if (addresses.length === 0) return "";
  return addresses
    .map((address) =>
      [address.ADDRESS, address.CITY, address["STATE / REGION"], address.ZIPCODE, address["COUNTRY/TERRITORY"]]
        .filter(Boolean)
        .join(", "),
    )
    .join("\n");
}

function profileIdentifiersText(candidate) {
  const identifiers = candidate?.identifiers ?? [];
  if (identifiers.length === 0) return "";
  return identifiers
    .map((identifier) => [identifier.TYPE, identifier.NUMBER].filter(Boolean).join(": "))
    .filter(Boolean)
    .join("\n");
}

function profileListsText(candidate) {
  const parts = [];
  if (candidate?.status?.length) parts.push(...candidate.status);
  for (const list of candidate?.lists ?? []) {
    if (list.NAME) parts.push(`${list.NAME}${list.FROM ? ` (${list.FROM}${list.TO ? ` – ${list.TO}` : ""})` : ""}`);
  }
  return parts.join("\n");
}

function addCompareRow(table, field, rowValue, profileValue, resultLabel, resultClass) {
  const tr = document.createElement("tr");
  appendTextElement(tr, "th", "", field);
  appendTextElement(tr, "td", "", rowValue || "—");
  appendTextElement(tr, "td", "", profileValue || "—");
  const result = appendTextElement(tr, "td", `compare-result ${resultClass}`, resultLabel);
  result.title = resultLabel;
  table.appendChild(tr);
}

function renderProfileComparison(row, candidate, comparison) {
  if (!candidate?.names && !candidate?.addresses && !candidate?.identifiers) return null;

  const table = document.createElement("table");
  table.className = "compare-table";
  const thead = document.createElement("thead");
  const headerRow = document.createElement("tr");
  for (const label of ["Field", "Workbook row", "Profile page", "Field check"]) {
    appendTextElement(headerRow, "th", "", label);
  }
  thead.appendChild(headerRow);
  table.appendChild(thead);
  const tbody = document.createElement("tbody");
  table.appendChild(tbody);

  const nameResult =
    comparison.nameScore >= 0.98
      ? ["Same", "ok"]
      : comparison.crossScript
        ? ["Check manually", "warn"]
        : comparison.nameScore >= 0.55
          ? ["Partial", "warn"]
          : ["Difference", "danger"];
  addCompareRow(tbody, "Name", row.name, profileNamesText(candidate), ...nameResult);

  addCompareRow(
    tbody,
    "Representative",
    row.rep,
    "Not shown on this profile",
    "Not available",
    "muted",
  );

  const rowCountry = row.prefecture ? "Japan" : "";
  const countryResult = !rowCountry || !candidate.country
    ? ["Not available", "muted"]
    : /japan|日本/i.test(candidate.country)
      ? ["Same", "ok"]
      : ["Difference", "danger"];
  addCompareRow(tbody, "Country", rowCountry, candidate.country, ...countryResult);

  const profileAddress = profileAddressesText(candidate);
  const rowAddressText = rowAddress(row);
  const addressComparison = compareAddresses(row, candidate);
  const addressResult =
    addressComparison.status === "match"
      ? ["Same", "ok"]
      : addressComparison.status === "partial"
        ? ["Partial", "warn"]
        : addressComparison.status === "different"
          ? ["Difference", "danger"]
          : ["Not available", "muted"];
  addCompareRow(tbody, "Address", rowAddressText, profileAddress, ...addressResult);

  const rowNumber = digitsOnly(row.corporateNumber);
  const profileNumbers = (candidate.identifiers ?? []).map((identifier) => digitsOnly(identifier.NUMBER)).filter(Boolean);
  const profileNumberText = profileIdentifiersText(candidate);
  let numberResult = ["Not available", "muted"];
  if (rowNumber && profileNumbers.length) {
    numberResult = profileNumbers.includes(rowNumber) ? ["Same", "ok"] : ["Difference", "danger"];
  }
  addCompareRow(tbody, "Corporate number", row.corporateNumber, profileNumberText, ...numberResult);

  const lists = profileListsText(candidate);
  if (lists) addCompareRow(tbody, "Status / lists", "—", lists, "Profile only", "info");

  return table;
}

function renderCandidateRow(row, candidate, options) {
  const comparison = compareRowToCandidate(row, candidate);
  const card = document.createElement("div");
  card.className = "candidate-row";
  card.dataset.candidateKey = candidateKey(candidate);
  if (options.selected) card.classList.add("selected-match");
  if (options.review === "no_match") card.classList.add("reviewed-no-match");

  const main = document.createElement("div");
  main.className = "candidate-main";

  const nameArea = document.createElement("div");
  nameArea.className = "candidate-name-area";
  const name = appendTextElement(nameArea, "div", "candidate-name", candidate.name || "(no name)");
  name.title = candidate.name || "";

  const metaParts = [];
  if (candidate.country) metaParts.push(candidate.country);
  if (candidate.score) metaParts.push(`Score ${candidate.score}`);
  if (candidate.details) metaParts.push(truncateText(candidate.details, 90));
  appendTextElement(nameArea, "div", "candidate-meta", metaParts.join(" · "));
  main.appendChild(nameArea);

  const actions = document.createElement("div");
  actions.className = "candidate-actions";
  const hasProfile = hasProfileData(candidate);
  if (options.expanded && hasProfile) card.classList.add("expanded-row");

  if (hasProfile) {
    const check = document.createElement("button");
    check.type = "button";
    check.className = `icon-button check${options.selected ? " selected" : ""}`;
    check.textContent = "✓";
    check.title = "Use as matched profile";
    check.setAttribute("aria-label", "Use as matched profile");
    check.setAttribute("aria-pressed", options.selected ? "true" : "false");
    check.addEventListener("click", () => setCandidateMatch(row, candidate));
    actions.appendChild(check);

    const cross = document.createElement("button");
    cross.type = "button";
    cross.className = `icon-button cross${options.review === "no_match" ? " selected" : ""}`;
    cross.textContent = "✕";
    cross.title = "Mark as no match";
    cross.setAttribute("aria-label", "Mark as no match");
    cross.setAttribute("aria-pressed", options.review === "no_match" ? "true" : "false");
    cross.addEventListener("click", () => setCandidateNoMatch(row, candidate));
    actions.appendChild(cross);
  }

  if (actions.children.length) main.appendChild(actions);
  card.appendChild(main);

  if (options.expanded && hasProfile) {
    const expanded = document.createElement("div");
    expanded.className = "candidate-expanded";
    const badge = appendTextElement(
      expanded,
      "div",
      `badge ${comparison.className === "likely-match" ? "match" : comparison.className === "likely-not" ? "not" : "review"}`,
      comparison.label,
    );
    badge.title = comparison.label;
    const compareTable = renderProfileComparison(row, candidate, comparison);
    if (compareTable) {
      appendTextElement(expanded, "div", "compare-title", "Side-by-side comparison");
      expanded.appendChild(compareTable);
    }
    const reasons = document.createElement("ul");
    reasons.className = "reasons";
    for (const reason of comparison.reasons) appendTextElement(reasons, "li", "", reason);
    expanded.appendChild(reasons);
    card.appendChild(expanded);
  }

  return card;
}

function renderCandidateList(row) {
  const candidates = candidatesFor(row);
  ui.candidates.innerHTML = "";
  if (!candidates.length) {
    ui.candidatesSection.hidden = true;
    ui.candidateSummary.textContent = "";
    return;
  }

  const key = rowKey(row);
  const reviews = reviewsFor(row);
  const selectedId = state.selectedMatchByRow[key] ?? "";
  const expandedId = state.expandedByRow[key] ?? "";
  const unreviewed = candidates.filter((candidate) => !reviews[candidateKey(candidate)]).length;
  const summary = [
    `${candidates.length} candidate(s)`,
    selectedId ? "1 selected match" : "no selected match",
    unreviewed ? `${unreviewed} unreviewed` : "all reviewed",
  ].join(" · ");

  ui.candidateSummary.textContent = summary;
  ui.candidatesSection.hidden = false;
  for (const candidate of candidates) {
    const id = candidateKey(candidate);
    ui.candidates.appendChild(
      renderCandidateRow(row, candidate, {
        review: reviews[id] ?? null,
        selected: selectedId === id,
        expanded: expandedId === id,
      }),
    );
  }
}

function renderPageData() {
  const row = currentRow();
  const page = state.pageData;
  ui.candidates.innerHTML = "";
  ui.pageSummary.classList.remove("warning");

  if (!row) return;
  if (!page?.ok) {
    ui.pageStatus.textContent = page?.error ? `Capture failed: ${page.error}` : "No page captured.";
    ui.pageSummary.textContent = "";
    ui.candidatesSection.hidden = true;
    return;
  }

  if (page.timedOut) {
    ui.pageStatus.textContent = "Page did not finish loading. Try Read current page again.";
    ui.pageSummary.textContent = page.url ?? "";
    ui.candidatesSection.hidden = true;
    return;
  }

  if (page.pageType === "results") {
    const results = page.results ?? { candidates: [], resultsCount: 0, resultHeading: "", queryName: "", ready: false };
    if (!results.ready) {
      ui.pageStatus.textContent = "Results page is still loading…";
      ui.pageSummary.textContent = "Wait a moment, then click Read current page again.";
      ui.candidatesSection.hidden = true;
      return;
    }
    const target = detectQueryTarget(row, results.queryName);
    const zeroResults =
      Number(results.resultsCount) === 0 &&
      (results.candidates?.length ?? 0) === 0 &&
      Boolean(results.resultHeading || results.ready);

    if (zeroResults) {
      state.candidatesByRow[rowKey(row)] = [];
      state.candidateReviews[rowKey(row)] = {};
      delete state.selectedMatchByRow[rowKey(row)];
      delete state.expandedByRow[rowKey(row)];
      state.resultMetaByRow[rowKey(row)] = { count: 0, shown: 0, tooMany: false, queryName: results.queryName };
      markRowCheck(row, target, true, results.queryName, 0);
      renderRowChecks(row);
      ui.pageSummary.textContent = "";
      const recorded = shouldAutoNoHit(row, target)
        ? autoRecordNoHit(row, page, target, results.queryName)
        : false;
      const existing = state.decisions[row.excelRow];

      if (recorded) {
        ui.pageStatus.textContent = `No results found — recorded No match (N=${NO_HIT}, P=${NO_ISSUE}).`;
        state.selectedCandidate = null;
        renderDecisionButtons();
        renderSuggested();
        renderProgress();
        if (state.guided) queueGuidedAdvance(row);
      } else if (existing && existing.decision !== "no_hit") {
        ui.pageStatus.textContent = "No results found, but an existing decision was kept.";
        ui.pageSummary.textContent = `Existing decision: ${existing.decision}. Choose No match to replace it.`;
      } else {
        ui.pageStatus.textContent = "No results found. Decide manually if the query could not be matched to this row.";
        ui.pageSummary.textContent = results.queryName ? `Search query: ${results.queryName}` : "";
      }

      ui.candidatesSection.hidden = true;
      ui.debugOutput.textContent = JSON.stringify(page, null, 2);
      return;
    }

    markRowCheck(row, target, false, results.queryName, results.resultsCount);
    renderRowChecks(row);
    for (const candidate of results.candidates) mergeCandidate(row, candidate);
    renderCandidateList(row);

    const tooManyResults =
      results.resultsCount > MAX_REVIEW_RESULTS || results.candidates.length < results.resultsCount;
    state.resultMetaByRow[rowKey(row)] = {
      count: results.resultsCount,
      shown: results.candidates.length,
      tooMany: tooManyResults,
      queryName: results.queryName,
    };
    if (tooManyResults) {
      ui.pageStatus.textContent = `Results page · ${results.resultsCount} results (${results.candidates.length} shown)`;
      ui.pageSummary.textContent =
        `This search returned ${results.resultsCount} results; ${results.candidates.length} are shown on this page. Review page by page, or narrow the search for a cleaner list.`;
      ui.pageSummary.classList.add("warning");
      ui.candidateSummary.textContent =
        `${results.candidates.length} shown of ${results.resultsCount} results — too broad`;
    } else {
      ui.pageStatus.textContent = `Results page · ${results.resultsCount} result(s)`;
      ui.pageSummary.textContent = "Open candidate profiles in RiskCenter to review them. ✓/✕ appear after the profile is captured.";
    }
  } else if (page.pageType === "profile") {
    const profile = page.profile;
    const candidate = candidateFromProfile(profile, page.url);
    mergeCandidate(row, candidate);
    state.expandedByRow[rowKey(row)] = candidateKey(candidate);
    const details = [];
    if (profile.profileId) details.push(`Profile ${profile.profileId}`);
    if (profile.type) details.push(profile.type);
    if (profile.country) details.push(profile.country);
    if (profile.status?.length) details.push(profile.status.join(" / "));
    ui.pageStatus.textContent = "Profile page captured";
    ui.pageSummary.textContent = details.join(" · ");
    renderCandidateList(row);
  } else if (page.pageType === "search") {
    ui.pageStatus.textContent = "Search page captured. Run the search, then open a result.";
    ui.pageSummary.textContent = "";
    if (candidatesFor(row).length) renderCandidateList(row);
    else ui.candidatesSection.hidden = true;
  } else {
    ui.pageStatus.textContent = `Captured page type: ${page.pageType}`;
    ui.pageSummary.textContent = page.url ?? "";
    if (candidatesFor(row).length) renderCandidateList(row);
    else ui.candidatesSection.hidden = true;
  }

  renderSuggested();
  ui.debugOutput.textContent = JSON.stringify(page, null, 2);
}

function shouldShowUndo() {
  const action = state.lastAction;
  if (!action) return false;
  if (state.index !== action.index) return false;
  return Boolean(state.decisions[action.excelRow]);
}

function render() {
  const row = currentRow();
  if (!row) {
    ui.emptyState.hidden = false;
    ui.app.hidden = true;
    ui.fileStatus.textContent = "No workbook imported";
    renderGuided();
    return;
  }

  ui.emptyState.hidden = true;
  ui.app.hidden = false;
  ui.fileStatus.textContent = state.fileName;
  ui.rowNo.textContent = `No. ${row.no}`;
  ui.rowType.textContent = row.type || "—";
  ui.rowName.textContent = row.name;
  ui.rowRep.textContent = row.rep ? `代表者: ${row.rep}` : "代表者: —";
  ui.rowAddress.textContent = rowAddress(row) || "—";
  ui.rowCorporate.textContent = row.corporateNumber ? `法人番号: ${row.corporateNumber}` : "法人番号: —";
  ui.existingValues.textContent = `Original workbook: ${renderExistingValues(row)}`;
  renderRowChecks(row);
  ui.jumpInput.max = String(state.rows.length);
  ui.jumpInput.placeholder = row.no;

  const saved = state.decisions[row.excelRow];
  state.pendingDecision = saved?.decision ?? null;
  state.selectedCandidate = saved?.candidate ?? null;
  ui.noteInput.value = saved?.note ?? "";
  renderDecisionButtons();
  renderProgress();
  renderHistory();
  renderGuided();
  ui.undoDecision.hidden = !shouldShowUndo();
  renderSuggested();
  renderPageData();
  if (!state.pageData && candidatesFor(row).length) renderCandidateList(row);

  ui.prevBtn.disabled = state.index <= 0;
  ui.nextBtn.disabled = state.index >= state.rows.length - 1;
  ui.copyName.disabled = !row.name;
}

function goTo(index) {
  if (index < 0 || index >= state.rows.length) return;
  state.index = index;
  state.pageData = null;
  state.selectedCandidate = null;
  persistProgress().catch(() => {});
  render();
}

async function importWorkbook(file) {
  setStatus("Reading workbook...");
  const buffer = await file.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  const worksheet = workbook.getWorksheet(MAIN_SHEET) ?? workbook.worksheets[0];
  if (!worksheet) throw new Error("No worksheet found.");

  const headers = [];
  worksheet.getRow(1).eachCell({ includeEmpty: true }, (cell, column) => {
    headers[column] = normalizeHeader(cellText(cell));
  });
  const find = (predicate, fallback) => {
    for (let column = 1; column < headers.length; column += 1) {
      if (predicate(headers[column] ?? "")) return column;
    }
    return fallback;
  };

  const columns = {
    no: find((header) => header === "No.", 1),
    type: find((header) => header === "顧客/発注", 2),
    name: find((header) => header === "社名/個人名", 3),
    rep: find((header) => header === "代表者", 4),
    postal: find((header) => header === "郵便番号", 5),
    prefecture: find((header) => header === "都道府県", 6),
    city: find((header) => header === "市区郡", 7),
    address: find((header) => header === "町名・番地", 8),
    account: find((header) => header === "口座名義", 9),
    corporate: find((header) => header.startsWith("国税庁リスト上の"), 13),
    n: find((header) => header.startsWith("DowJones") && header.includes("検索結果") && !header.includes("内容"), 14),
    o: find((header) => header.startsWith("DowJones") && header.includes("内容"), 15),
    p: find((header) => header === "判断基準", 16),
    q: find((header) => header === "メモ", 17),
  };

  const rows = [];
  for (let rowNumber = 2; rowNumber <= worksheet.rowCount; rowNumber += 1) {
    const row = worksheet.getRow(rowNumber);
    const name = cellText(row.getCell(columns.name));
    if (!name) continue;
    const no = cellText(row.getCell(columns.no)).replace(/\.0$/, "");
    rows.push({
      excelRow: rowNumber,
      no: no || String(rows.length + 1),
      type: cellText(row.getCell(columns.type)),
      name,
      rep: cellText(row.getCell(columns.rep)),
      postal: cellText(row.getCell(columns.postal)),
      prefecture: cellText(row.getCell(columns.prefecture)),
      city: cellText(row.getCell(columns.city)),
      address: cellText(row.getCell(columns.address)),
      accountName: cellText(row.getCell(columns.account)),
      corporateNumber: cellText(row.getCell(columns.corporate)),
      existingN: cellText(row.getCell(columns.n)),
      existingO: cellText(row.getCell(columns.o)),
      existingP: cellText(row.getCell(columns.p)),
      memo: cellText(row.getCell(columns.q)),
    });
  }

  state.fileName = file.name;
  state.buffer = buffer;
  state.workbookHash = await sha256Hex(buffer);
  state.rows = rows;
  state.index = 0;
  state.decisions = {};
  state.rowChecks = {};
  state.candidatesByRow = {};
  state.candidateReviews = {};
  state.selectedMatchByRow = {};
  state.expandedByRow = {};
  state.resultMetaByRow = {};
  state.pageData = null;
  state.selectedCandidate = null;
  state.guided = false;
  state.guidedState = "Off";
  state.guidedHint = "";
  state.lastAction = null;
  state.lastAutoAdvanceRow = null;
  state.lastCapturedUrl = "";
  await persistWorkbook();
  await persistProgress();
  setStatus(`Imported ${rows.length} rows.`);
  render();
}

async function copyText(value, button) {
  if (!value) return;
  await navigator.clipboard.writeText(value);
  const original = button.textContent;
  button.textContent = "Copied";
  setTimeout(() => {
    button.textContent = original;
  }, 1200);
}

async function captureTab(tabId) {
  try {
    return await chrome.tabs.sendMessage(tabId, { type: "RC_CAPTURE_PAGE" });
  } catch {
    await chrome.scripting.executeScript({ target: { tabId }, files: ["content.js"] });
    return chrome.tabs.sendMessage(tabId, { type: "RC_CAPTURE_PAGE" });
  }
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function captureWhenReady(tabId, timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;
  let last = null;
  while (Date.now() < deadline) {
    try {
      last = await captureTab(tabId);
    } catch (error) {
      last = { ok: false, error: String(error), url: "" };
    }
    if (last?.ok) {
      if (last.pageType === "results" && last.results?.ready) return last;
      if (last.pageType === "profile" && last.profile?.ready) return last;
      if (last.pageType !== "results" && last.pageType !== "profile") return last;
    }
    await sleep(500);
  }
  return last ? { ...last, timedOut: true } : { ok: false, error: "Timed out waiting for the page.", timedOut: true };
}

async function captureCurrentPage() {
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab?.id) throw new Error("No active tab.");
  if (!/^https:\/\/riskcenter\.dowjones\.com\//.test(tab.url ?? "")) {
    throw new Error("The active tab is not RiskCenter. Open a RiskCenter results or profile page first.");
  }
  return captureWhenReady(tab.id);
}

function cloneDecision(decision) {
  return decision ? JSON.parse(JSON.stringify(decision)) : null;
}

function searchUrl() {
  return "https://riskcenter.dowjones.com/search/simple";
}

async function getSearchTab() {
  const [active] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (active?.id && /^https:\/\/riskcenter\.dowjones\.com\//.test(active.url ?? "")) return active;
  return chrome.tabs.create({ url: searchUrl(), active: true });
}

function waitForTabComplete(tabId, timeoutMs = 12000) {
  return new Promise((resolve) => {
    let settled = false;
    const finish = (value) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      chrome.tabs.onUpdated.removeListener(listener);
      resolve(value);
    };
    const listener = (updatedTabId, changeInfo) => {
      if (updatedTabId === tabId && changeInfo.status === "complete") finish(true);
    };
    const timer = setTimeout(() => finish(false), timeoutMs);
    chrome.tabs.onUpdated.addListener(listener);
  });
}

async function navigateTabAndWait(tabId, url) {
  const current = await chrome.tabs.get(tabId).catch(() => null);
  if (current?.url === url && current?.status === "complete") return true;
  const loaded = waitForTabComplete(tabId);
  await chrome.tabs.update(tabId, { url });
  return loaded;
}

function isSimpleSearchUrl(url) {
  try {
    const parsed = new URL(url);
    return parsed.hostname === "riskcenter.dowjones.com" && /\/search\/simple\/?$/.test(parsed.pathname);
  } catch {
    return false;
  }
}

async function waitForTabUrl(tabId, predicate, timeoutMs = 10000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const tab = await chrome.tabs.get(tabId).catch(() => null);
    if (tab?.url && predicate(tab.url)) return true;
    await sleep(200);
  }
  return false;
}

async function goSimpleSearch(tabId) {
  try {
    const result = await chrome.tabs.sendMessage(tabId, { type: "RC_GO_SIMPLE_SEARCH" });
    return Boolean(result?.ok);
  } catch {
    try {
      await chrome.scripting.executeScript({ target: { tabId }, files: ["content.js"] });
      const result = await chrome.tabs.sendMessage(tabId, { type: "RC_GO_SIMPLE_SEARCH" });
      return Boolean(result?.ok);
    } catch {
      return false;
    }
  }
}

async function prefillWhenReady(tabId, name, timeoutMs = 8000) {
  const deadline = Date.now() + timeoutMs;
  let last = null;
  while (Date.now() < deadline) {
    try {
      last = await prefillTab(tabId, name);
      if (last?.ok) return last;
    } catch (error) {
      last = { ok: false, error: String(error) };
    }
    await sleep(300);
  }
  return last ?? { ok: false, error: "Search input did not become ready." };
}

async function prefillTab(tabId, name) {
  try {
    return await chrome.tabs.sendMessage(tabId, { type: "RC_PREFILL_SEARCH", name });
  } catch {
    await chrome.scripting.executeScript({ target: { tabId }, files: ["content.js"] });
    return chrome.tabs.sendMessage(tabId, { type: "RC_PREFILL_SEARCH", name });
  }
}

async function prepareCurrentSearch() {
  const row = currentRow();
  if (!row) return;
  setGuidedStatus("Preparing", `No. ${row.no}…`);
  try {
    const tab = await getSearchTab();
    const current = await chrome.tabs.get(tab.id).catch(() => null);
    if (!isSimpleSearchUrl(current?.url ?? "")) {
      const clicked = await goSimpleSearch(tab.id);
      if (clicked) await waitForTabUrl(tab.id, isSimpleSearchUrl, 10000);
      const afterClick = await chrome.tabs.get(tab.id).catch(() => null);
      if (!isSimpleSearchUrl(afterClick?.url ?? "")) {
        await navigateTabAndWait(tab.id, searchUrl());
      }
    }

    const result = await prefillWhenReady(tab.id, row.name);
    state.lastCapturedUrl = "";
    if (result?.ok) {
      setGuidedStatus("Ready", `Click SEARCH for No. ${row.no}`);
      scrollToImportant("search");
    } else {
      setGuidedStatus("Error", `Could not prefill: ${result?.error ?? "unknown error"}. Use Copy company name.`);
    }
  } catch (error) {
    setGuidedStatus("Error", `Could not prepare search: ${error.message ?? error}`);
  }
}

async function advanceGuided() {
  if (!state.guided) return;
  let nextIndex = -1;
  for (let index = state.index + 1; index < state.rows.length; index += 1) {
    if (!state.decisions[state.rows[index].excelRow]) {
      nextIndex = index;
      break;
    }
  }
  if (nextIndex < 0) {
    const counts = decisionCounts();
    state.guided = false;
    if (counts.decided === counts.total) {
      setGuidedStatus("Done", "All rows are decided.");
    } else if (counts.skipped > 0) {
      setGuidedStatus("Done", `${counts.skipped} skipped · ${counts.unprocessed} not processed.`);
    } else {
      setGuidedStatus("Done", `${counts.unprocessed} rows are not processed.`);
    }
    renderGuided();
    render();
    if (isAllDecided()) scrollToCompletion();
    else scrollToProgress();
    return;
  }
  state.index = nextIndex;
  state.pageData = null;
  state.selectedCandidate = null;
  state.pendingDecision = null;
  state.lastCapturedUrl = "";
  await persistProgress();
  render();
  await prepareCurrentSearch();
}

function queueGuidedAdvance(row) {
  if (!state.guided) return;
  if (state.lastAutoAdvanceRow === row.excelRow) return;
  state.lastAutoAdvanceRow = row.excelRow;
  setTimeout(() => {
    advanceGuided().catch((error) => setGuidedStatus("Error", `Auto-advance failed: ${error.message ?? error}`));
  }, 600);
}

async function commitDecision(decision) {
  const row = currentRow();
  if (!row) return;

  let selected = selectedMatchFor(row);
  const candidates = candidatesFor(row);
  const unreviewed = candidates.filter((candidate) => !reviewsFor(row)[candidateKey(candidate)]).length;

  if (decision === "hit" && !selected) {
    const profileCandidate =
      state.pageData?.pageType === "profile"
        ? candidates.find((candidate) => String(candidate.profileId) === String(state.pageData.profile?.profileId))
        : null;
    if (profileCandidate) {
      const confirmed = window.confirm(
        "No profile is marked as Match. Mark this profile as the matched profile?",
      );
      if (!confirmed) return;
      setCandidateMatch(row, profileCandidate);
      selected = selectedMatchFor(row);
    }
    if (!selected) {
      setStatus(
        state.pageData?.pageType === "results"
          ? "Open a candidate profile, then use ✓ to mark it as the match."
          : "Mark a candidate with the ✓ button first.",
      );
      return;
    }
  }

  if (decision === "hit" && !selected?.url) {
    setStatus("The selected profile has no URL. Reopen the candidate and try again.");
    return;
  }

  if (decision === "no_hit") {
    if (selected) {
      const confirmed = window.confirm(
        "A profile is marked as Match. Clear it and mark this row as No match?",
      );
      if (!confirmed) return;
      const key = rowKey(row);
      const reviews = { ...reviewsFor(row) };
      for (const id of Object.keys(reviews)) {
        if (reviews[id] === "match") reviews[id] = "no_match";
      }
      state.candidateReviews[key] = reviews;
      delete state.selectedMatchByRow[key];
      selected = null;
    } else if (unreviewed > 0) {
      const confirmed = window.confirm(
        `No candidate is marked Match. ${unreviewed} candidate(s) are unreviewed. Mark this row as No match?`,
      );
      if (!confirmed) return;
    }
  }

  const previous = state.decisions[row.excelRow] ?? null;
  state.lastAction = {
    excelRow: row.excelRow,
    index: state.index,
    nextIndex: null,
    previousDecision: cloneDecision(previous),
  };
  state.pendingDecision = decision;
  state.selectedCandidate = decision === "hit" ? selected : null;
  state.decisions[row.excelRow] = {
    decision,
    url: decision === "hit" ? selected.url : null,
    profileId: selected?.profileId ?? null,
    profileName: selected?.name ?? null,
    candidate: decision === "hit" ? selected : null,
    note: ui.noteInput.value.trim(),
    pageType: state.pageData?.pageType ?? null,
    capturedAt: state.pageData?.capturedAt ?? null,
    updatedAt: new Date().toISOString(),
  };
  if (ui.undoDecision) ui.undoDecision.hidden = !shouldShowUndo();
  await persistProgress();
  setStatus(`Saved decision for No. ${row.no}.`);
  renderDecisionButtons();
  renderProgress();

  if (state.guided) {
    await advanceGuided();
  } else {
    render();
    scrollToCompletion();
  }
}

async function skipRow() {
  const row = currentRow();
  if (!row) return;
  const meta = state.resultMetaByRow[rowKey(row)];
  if (!meta?.tooMany) {
    const confirmed = window.confirm(
      `Skip No. ${row.no} ${row.name} without recording a Match/No match decision?`,
    );
    if (!confirmed) return;
  }

  const previous = state.decisions[row.excelRow] ?? null;
  state.lastAction = {
    excelRow: row.excelRow,
    index: state.index,
    nextIndex: null,
    previousDecision: cloneDecision(previous),
  };
  state.pendingDecision = "skipped";
  state.selectedCandidate = null;
  state.decisions[row.excelRow] = {
    decision: "skipped",
    url: null,
    profileId: null,
    profileName: null,
    candidate: null,
    note: "",
    pageType: state.pageData?.pageType ?? null,
    capturedAt: state.pageData?.capturedAt ?? null,
    skipped: true,
    updatedAt: new Date().toISOString(),
  };
  if (ui.undoDecision) ui.undoDecision.hidden = !shouldShowUndo();
  await persistProgress();
  setStatus(`Skipped No. ${row.no}.`);

  if (state.guided) {
    await advanceGuided();
  } else if (state.index < state.rows.length - 1) {
    goTo(state.index + 1);
  } else {
    render();
    scrollToCompletion();
  }
}

async function undoLastDecision() {
  const action = state.lastAction;
  if (!action) return;
  if (action.previousDecision) {
    state.decisions[action.excelRow] = action.previousDecision;
  } else {
    delete state.decisions[action.excelRow];
  }
  state.index = action.index;
  state.pageData = null;
  state.selectedCandidate = null;
  state.pendingDecision = null;
  state.lastAction = null;
  state.lastAutoAdvanceRow = null;
  if (ui.undoDecision) ui.undoDecision.hidden = true;
  await persistProgress();
  render();
  setStatus("Last decision undone.");
  if (state.guided) await prepareCurrentSearch();
}

async function startGuided() {
  if (!state.rows.length) return;
  state.guided = true;
  state.lastAutoAdvanceRow = null;
  state.lastCapturedUrl = "";
  setGuidedStatus("Preparing", "Preparing the current row…");
  renderGuided();
  const row = currentRow();
  if (row && state.decisions[row.excelRow]) {
    await advanceGuided();
  } else {
    await prepareCurrentSearch();
  }
}

function pauseGuided() {
  state.guided = false;
  setGuidedStatus("Paused", "Guided mode paused.");
  renderGuided();
}

async function handleAutoNavigation(details) {
  if (!state.guided || details.frameId !== 0 || !details.url) return;
  if (!/^https:\/\/riskcenter\.dowjones\.com\//.test(details.url)) return;
  if (/\/search\/simple(\?|$)/.test(details.url) || /\/search\/advanced(\?|$)/.test(details.url)) return;
  if (!/(simple-results|advanced-results|\/search\/profile)/.test(details.url)) return;

  const [active] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (active?.id !== details.tabId) return;
  if (state.lastCapturedUrl === details.url) return;
  state.lastCapturedUrl = details.url;

  try {
    setGuidedStatus("Waiting", "Waiting for the results page to load…");
    const page = await captureWhenReady(details.tabId);
    state.pageData = page;
    state.selectedCandidate = null;
    if (page?.timedOut) {
      state.guided = false;
      setGuidedStatus("Error", "The results page did not finish loading. Use Read current page or try again.");
      renderGuided();
    } else if (page?.pageType === "results" && page.results?.ready) {
      const count = Number(page.results.resultsCount) || 0;
      if (count === 0) {
        setGuidedStatus("No hit", "No results — recording No match…");
      } else {
        setGuidedStatus("Review", `${count} result(s) found. Compare and choose a decision.`);
      }
    } else if (page?.pageType === "profile" && page.profile?.ready) {
      setGuidedStatus("Review", "Profile captured. Compare and choose a decision.");
    }
    renderPageData();
    scrollToImportant(page?.pageType);
  } catch (error) {
    setStatus(`Auto-capture failed: ${error.message ?? error}`);
  }
}

function decisionPayload() {
  return {
    schema_version: "1.0",
    workbook: {
      fileName: state.fileName,
      sha256: state.workbookHash,
      sheet: MAIN_SHEET,
      rowCount: state.rows.length,
    },
    exportedAt: new Date().toISOString(),
    decisions: Object.entries(state.decisions)
      .map(([excelRow, decision]) => {
        const row = state.rows.find((candidate) => candidate.excelRow === Number(excelRow));
        if (!row) return null;
        const { candidate, ...audit } = decision;
        return {
          excelRow: row.excelRow,
          no: row.no,
          name: row.name,
          representative: row.rep,
          ...audit,
        };
      })
      .filter(Boolean),
  };
}

async function exportJson() {
  const payload = decisionPayload();
  downloadBlob(
    `${state.fileName.replace(/\.xlsx$/i, "")}_decisions.json`,
    new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" }),
  );
  setStatus(`Exported ${payload.decisions.length} decisions.`);
}

async function exportXlsx() {
  if (!state.buffer) {
    setStatus("Import a workbook first.");
    return;
  }
  if (!window.ExcelJS) {
    setStatus("ExcelJS is not loaded.");
    return;
  }
  const decisions = Object.entries(state.decisions);
  if (decisions.length === 0) {
    setStatus("No decisions saved yet.");
    return;
  }

  setStatus("Writing workbook...");
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(state.buffer);
  const worksheet = workbook.getWorksheet(MAIN_SHEET) ?? workbook.worksheets[0];

  for (const [excelRow, decision] of decisions) {
    const row = state.rows.find((candidate) => candidate.excelRow === Number(excelRow));
    if (!row) continue;
    const nCell = worksheet.getCell(`N${row.excelRow}`);
    const oCell = worksheet.getCell(`O${row.excelRow}`);
    const pCell = worksheet.getCell(`P${row.excelRow}`);

    if (decision.decision === "hit") {
      nCell.value = HIT;
      oCell.value = decision.url ? { text: decision.url, hyperlink: decision.url } : null;
      pCell.value = null;
    } else if (decision.decision === "no_hit") {
      nCell.value = NO_HIT;
      oCell.value = null;
      pCell.value = NO_ISSUE;
    }
  }

  const output = await workbook.xlsx.writeBuffer();
  downloadBlob(
    `${state.fileName.replace(/\.xlsx$/i, "")}_checked.xlsx`,
    new Blob([output], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
  );
  setStatus(`Wrote ${decisions.length} decisions to a new workbook.`);
}

async function restore() {
  const stored = await chrome.storage.local.get([WORKBOOK_KEY, PROGRESS_KEY]);
  const workbook = stored[WORKBOOK_KEY];
  const progress = stored[PROGRESS_KEY];
  if (!workbook?.bufferBase64) {
    render();
    return;
  }
  try {
    state.fileName = workbook.fileName;
    state.buffer = base64ToArrayBuffer(workbook.bufferBase64);
    state.workbookHash = workbook.workbookHash ?? "";
    state.rows = workbook.rows ?? [];
    const rawDecisions = progress?.decisions ?? {};
    const cleanedDecisions = {};
    let removedLegacyDecision = false;
    for (const [key, decision] of Object.entries(rawDecisions)) {
      if ((decision?.auto && decision?.autoTarget === "rep") || decision?.decision === "needs_info") {
        removedLegacyDecision = true;
        continue;
      }
      cleanedDecisions[key] = decision;
    }
    state.decisions = cleanedDecisions;
    state.rowChecks = progress?.rowChecks ?? {};
    state.candidatesByRow = progress?.candidatesByRow ?? {};
    state.candidateReviews = progress?.candidateReviews ?? {};
    state.selectedMatchByRow = progress?.selectedMatchByRow ?? {};
    state.expandedByRow = progress?.expandedByRow ?? {};
    state.resultMetaByRow = progress?.resultMetaByRow ?? {};
    state.index = Math.min(progress?.index ?? 0, Math.max(0, state.rows.length - 1));
    if (removedLegacyDecision) await persistProgress();
    render();
    setStatus(
      removedLegacyDecision
        ? `Restored ${state.rows.length} rows. Removed legacy decisions.`
        : `Restored ${state.rows.length} rows.`,
    );
  } catch (error) {
    setStatus(`Could not restore previous session: ${error}`);
  }
}

ui.fileInput.addEventListener("change", async (event) => {
  const file = event.target.files?.[0];
  if (!file) return;
  try {
    await importWorkbook(file);
  } catch (error) {
    setStatus(`Import failed: ${error}`);
  } finally {
    event.target.value = "";
  }
});

ui.prevBtn.addEventListener("click", () => goTo(state.index - 1));
ui.nextBtn.addEventListener("click", () => goTo(state.index + 1));

ui.jumpBtn.addEventListener("click", () => {
  const value = clean(ui.jumpInput.value);
  if (!value) return;
  const index = state.rows.findIndex((row) => String(row.no) === value);
  if (index >= 0) {
    goTo(index);
  } else {
    setStatus(`No. ${value} was not found.`);
  }
});

ui.jumpInput.addEventListener("keydown", (event) => {
  if (event.key === "Enter") ui.jumpBtn.click();
});

ui.copyName.addEventListener("click", () => {
  const row = currentRow();
  if (row) copyText(row.name, ui.copyName).catch((error) => setStatus(`Copy failed: ${error}`));
});

ui.readPage.addEventListener("click", async () => {
  ui.readPage.disabled = true;
  ui.pageStatus.textContent = "Reading current page...";
  try {
    const page = await captureCurrentPage();
    state.pageData = page;
    state.selectedCandidate = null;
    renderPageData();
    scrollToImportant(page?.pageType);
  } catch (error) {
    ui.pageStatus.textContent = `Capture failed: ${error.message ?? error}`;
  } finally {
    ui.readPage.disabled = false;
  }
});

for (const button of ui.decisionButtons) {
  button.addEventListener("click", () => {
    commitDecision(button.dataset.decision).catch((error) => setStatus(`Decision failed: ${error.message ?? error}`));
  });
}

ui.guidedToggle.addEventListener("click", () => {
  if (state.guided) {
    pauseGuided();
  } else {
    startGuided().catch((error) => setGuidedStatus("Error", `Guided mode failed: ${error.message ?? error}`));
  }
});

ui.undoDecision.addEventListener("click", () => {
  undoLastDecision().catch((error) => setStatus(`Undo failed: ${error.message ?? error}`));
});

ui.skipRow.addEventListener("click", () => {
  skipRow().catch((error) => setStatus(`Skip failed: ${error.message ?? error}`));
});

ui.exportJson.addEventListener("click", exportJson);
ui.exportXlsx.addEventListener("click", () => {
  exportXlsx().catch((error) => setStatus(`Write failed: ${error.message ?? error}`));
});

ui.resetProgress.addEventListener("click", async () => {
  if (!window.confirm("Clear all decisions and search checks? The workbook stays imported.")) return;
  state.decisions = {};
  state.rowChecks = {};
  state.candidatesByRow = {};
  state.candidateReviews = {};
  state.selectedMatchByRow = {};
  state.expandedByRow = {};
  state.resultMetaByRow = {};
  state.index = 0;
  state.pageData = null;
  state.selectedCandidate = null;
  state.pendingDecision = null;
  state.guided = false;
  state.guidedState = "Off";
  state.guidedHint = "";
  state.lastAction = null;
  state.lastAutoAdvanceRow = null;
  state.lastCapturedUrl = "";
  await persistProgress();
  render();
  setStatus("All decisions cleared.");
});

if (chrome.webNavigation?.onHistoryStateUpdated) {
  chrome.webNavigation.onHistoryStateUpdated.addListener((details) => {
    handleAutoNavigation(details).catch(() => {});
  });
}
if (chrome.webNavigation?.onCompleted) {
  chrome.webNavigation.onCompleted.addListener((details) => {
    handleAutoNavigation(details).catch(() => {});
  });
}

restore().catch((error) => {
  setStatus(`Startup failed: ${error.message ?? error}`);
});
