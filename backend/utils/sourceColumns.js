const { canBypassRowLocks } = require("./permissions");

const SOURCE_COLUMN = 15;
const OFFER_COLUMN = 16;
const SECTOR_COLUMN = 17;
const CRM_SOURCES = ["CRM A", "CRM B"];
const PROJECT_SOURCE = "PROJECT";
const SECTOR_OPTIONS = ["STP", "aquatics"];
const normalizeSectorValue = (value) => value === "SCTP" ? "STP" : value;
const isGroupColumn = (colIndex) => colIndex >= 2 && colIndex <= 6;

function validateSourceEdits(cells, patches, role) {
  const getNextValue = (colIndex) => {
    const patch = patches.findLast((entry) => entry.colIndex === colIndex);
    return patch ? patch.value ?? "" : cells[colIndex]?.value ?? "";
  };
  const source = getNextValue(SOURCE_COLUMN);

  for (const patch of patches) {
    if (patch.colIndex < SOURCE_COLUMN) continue;
    if (patch.formula) return "Source, Offer and Sector do not accept formulas";
    const value = patch.value ?? "";
    if (value === "") continue;

    if (patch.colIndex === SOURCE_COLUMN && ![...CRM_SOURCES, PROJECT_SOURCE].includes(value)) {
      return "Select CRM A, CRM B or PROJECT as the source";
    }
    if (patch.colIndex === OFFER_COLUMN && (!CRM_SOURCES.includes(source) || typeof value !== "string")) {
      return "Offer Line / Offer Number accepts text when the source is CRM A or CRM B";
    }
    if (patch.colIndex === SECTOR_COLUMN && (source !== PROJECT_SOURCE || !SECTOR_OPTIONS.includes(normalizeSectorValue(value)))) {
      return "Select STP or aquatics when the source is PROJECT";
    }
  }
  if (!canBypassRowLocks(role) && patches.some((patch) => isGroupColumn(patch.colIndex) && (String(patch.value ?? "").trim() || patch.formula))) {
    const offer = getNextValue(OFFER_COLUMN);
    const sector = normalizeSectorValue(getNextValue(SECTOR_COLUMN));
    const complete = CRM_SOURCES.includes(source)
      ? typeof offer === "string" && offer.trim() !== ""
      : source === PROJECT_SOURCE && SECTOR_OPTIONS.includes(sector);
    if (!complete) return "Complete Source and Offer Line / Offer Number or Sector before selecting groups";
  }
  return null;
}

module.exports = {
  SOURCE_COLUMN, OFFER_COLUMN, SECTOR_COLUMN, CRM_SOURCES, PROJECT_SOURCE, isGroupColumn, normalizeSectorValue, validateSourceEdits,
};
