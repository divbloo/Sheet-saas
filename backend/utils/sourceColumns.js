const SOURCE_COLUMN = 15;
const OFFER_COLUMN = 16;
const SECTOR_COLUMN = 17;
const CRM_SOURCES = ["CRM A", "CRM B"];
const PROJECT_SOURCE = "PROJECT";
const SECTOR_OPTIONS = ["SCTP", "aquatics"];

function validateSourceEdits(cells, patches) {
  const sourcePatch = patches.findLast((patch) => patch.colIndex === SOURCE_COLUMN);
  const source = sourcePatch ? sourcePatch.value ?? "" : cells[SOURCE_COLUMN]?.value ?? "";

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
    if (patch.colIndex === SECTOR_COLUMN && (source !== PROJECT_SOURCE || !SECTOR_OPTIONS.includes(value))) {
      return "Select SCTP or aquatics when the source is PROJECT";
    }
  }
  return null;
}

module.exports = {
  SOURCE_COLUMN, OFFER_COLUMN, SECTOR_COLUMN, CRM_SOURCES, PROJECT_SOURCE, validateSourceEdits,
};
