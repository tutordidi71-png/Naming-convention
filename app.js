
/********************
 * State
 ********************/
let brandMap = [];       // [{brand:"Controlice", abbrev:"CON"}, ...]
let rawMaterials = [];   // [{RawMaterialName:"Citric Acid Anhydrous", RMUniqueNo:"RM-001234"}, ...]

/********************
 * Utilities
 ********************/
function sanitize(value, sep = "_", casing = "Title") {
  if (!value) return "";
  let v = value.trim().replace(/\s+/g, sep).replace(/[\\/:*?"<>|]+/g, "");
  if (casing === "UPPER") v = v.toUpperCase();
  else if (casing === "lower") v = v.toLowerCase();
  else if (casing === "Title") v = v.split(sep).map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(sep);
  return v;
}

function fmtDate(input, format = "YYYY-MM-DD") {
  if (!input) return "";
  // Parse common formats: YYYY-MM-DD, DD/MM/YYYY, MM/DD/YYYY, DD-MM-YYYY
  const tryParse = (s) => {
    const parts = s.split(/[-/]/).map(x => x.trim());
    const candidates = [
      [parts[0], parts[1], parts[2]], // Y-M-D
      [parts[2], parts[1], parts[0]], // D-M-Y
      [parts[2], parts[0], parts[1]]  // M-D-Y
    ];
    for (const [y,m,d] of candidates) {
      const dt = new Date(parseInt(y), parseInt(m)-1, parseInt(d));
      if (!isNaN(dt.getTime())) return dt;
    }
    return null;
  };
  const dt = tryParse(input);
  if (!dt) return "";
  const pad = n => String(n).padStart(2, "0");
  const map = {
    "YYYY-MM-DD": `${dt.getFullYear()}-${pad(dt.getMonth()+1)}-${pad(dt.getDate())}`,
    "YYYYMMDD":   `${dt.getFullYear()}${pad(dt.getMonth()+1)}${pad(dt.getDate())}`,
    "DD-MMM-YYYY": `${pad(dt.getDate())}-${["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][dt.getMonth()]}-${dt.getFullYear()}`
  };
  return map[format] || map["YYYY-MM-DD"];
}

function readExcel(file, callback) {
  const reader = new FileReader();
  reader.onload = (e) => {
    const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" }); // array of objects
    callback(rows);
  };
  reader.readAsArrayBuffer(file);
}

/********************
 * Data loading
 ********************/
document.getElementById("fileBrandMap").addEventListener("change", (e) => {
  const file = e.target.files[0];
  if (!file) return;
  readExcel(file, (rows) => {
    // Expect columns: Brand, Abbreviation
    brandMap = rows
      .filter(r => r.Brand && r.Abbreviation)
      .map(r => ({ brand: String(r.Brand).trim(), abbrev: String(r.Abbreviation).trim() }));

    // Populate Brand Abbrev dropdown
    const ddl = document.getElementById("ddlBrandAbbrev");
    ddl.innerHTML = "<option value=''>Auto</option>";
    brandMap.forEach(b => {
      const opt = document.createElement("option");
      opt.value = b.abbrev;
      opt.textContent = `${b.abbrev} (${b.brand})`;
      ddl.appendChild(opt);
    });

    refreshStatus();
  });
});

document.getElementById("fileRaw").addEventListener("change", (e) => {
  const file = e.target.files[0];
  if (!file) return;
  readExcel(file, (rows) => {
    // Expect columns: RawMaterialName, RMUniqueNo
    rawMaterials = rows
      .filter(r => r.RawMaterialName && r.RMUniqueNo)
      .map(r => ({ RawMaterialName: String(r.RawMaterialName).trim(), RMUniqueNo: String(r.RMUniqueNo).trim() }));
    refreshStatus();
  });
});

function refreshStatus() {
  const msg = [
    brandMap.length ? `BrandMap loaded (${brandMap.length})` : `BrandMap not loaded`,
    rawMaterials.length ? `Unique numbers loaded (${rawMaterials.length})` : `Unique numbers not loaded`
  ].join(" • ");
  document.getElementById("dataStatus").textContent = msg;
}

/********************
 * Abbreviation & unique number logic
 ********************/
function detectBrandAbbrev(text) {
  const lower = (text || "").toLowerCase();
  let match = brandMap.find(b => lower.includes(b.brand.toLowerCase()));
  if (match) return match.abbrev;
  // Fallback: exact first word match
  const first = (text || "").trim().split(/\s+/)[0];
  match = brandMap.find(b => b.brand.toLowerCase() === first.toLowerCase());
  return match ? match.abbrev : "";
}

function lookupUniqueNo(name) {
  if (!name) return "";
  const hit = rawMaterials.find(r => r.RawMaterialName.toLowerCase() === name.trim().toLowerCase());
  return hit ? hit.RMUniqueNo : "";
}

/********************
 * UI helpers
 ********************/
const ddlDocType = document.getElementById("ddlDocType");
function updateDocTypeInfo() {
  const label = ddlDocType.options[ddlDocType.selectedIndex].text; // full name
  const abbr = ddlDocType.value; // abbreviation
  document.getElementById("docTypeInfo").textContent = `Selected: ${label} (abbr used in filename: ${abbr})`;
}
ddlDocType.addEventListener("change", updateDocTypeInfo);
updateDocTypeInfo();

/********************
 * Generate filename
 ********************/
document.getElementById("btnGenerate").addEventListener("click", () => {
  const sep = document.getElementById("ddlSep").value;
  const cas = document.getElementById("ddlCase").value;
  const ext = document.getElementById("txtExt").value || "pdf";
  const tpl = document.getElementById("ddlTemplate").value;

  const DocTypeAbbrev = document.getElementById("ddlDocType").value;
  const Brand = document.getElementById("txtBrand").value;
  const Product = document.getElementById("txtProduct").value;
  const Variant = document.getElementById("txtVariant").value;
  const DosageForm = document.getElementById("txtDosageForm").value;
  const VersionNumber = document.getElementById("txtVersion").value;
  const PackSize = document.getElementById("txtPackSize").value;
  const IssueDate = document.getElementById("txtIssueDate").value;
  const RevisionDate = document.getElementById("txtRevisionDate").value;
  const uniqueInput = document.getElementById("txtUniqueNo").value;

  // Brand abbreviation: dropdown override or auto-detect from Brand/Product
  const chosenAbbrev = document.getElementById("ddlBrandAbbrev").value || detectBrandAbbrev(Brand || Product);

  // Unique number:
  // Auto-lookup from raw materials Excel when DocType is RAW or RMS (you can adjust this to suit your rules)
  let UniqueBrandProductNumber = uniqueInput;
  const autoLookupAllowed = ["RAW", "RMS"].includes(DocTypeAbbrev.toUpperCase());
  if (!UniqueBrandProductNumber && autoLookupAllowed) {
    UniqueBrandProductNumber = lookupUniqueNo(Product) || lookupUniqueNo(Brand);
    if (!UniqueBrandProductNumber && rawMaterials.length) {
      alert("No unique number found in Excel for the provided Brand/Product. You can enter it manually.");
    }
  }

  // Replace date tokens with format hints
  let out = tpl.replace(/\{IssueDate:([^}]+)\}/g, (_, f) => fmtDate(IssueDate, f))
               .replace(/\{RevisionDate:([^}]+)\}/g, (_, f) => fmtDate(RevisionDate, f));

  // Token map (DocumentAbbreviation comes from DocType dropdown value)
  const tokens = {
    DocumentAbbreviation: sanitize(DocTypeAbbrev, sep, cas),
    Brand: sanitize(Brand, sep, cas),
    Product: sanitize(Product, sep, cas),
    Variant: sanitize(Variant, sep, cas),
    DosageForm: sanitize(DosageForm, sep, cas),
    BrandAbbreviation: sanitize(chosenAbbrev, sep, cas),
    UniqueBrandProductNumber: sanitize(UniqueBrandProductNumber, sep, cas),
    VersionNumber: sanitize(VersionNumber, sep, cas),
    PackSize: sanitize(PackSize, sep, cas),
    IssueDate: fmtDate(IssueDate, "YYYY-MM-DD"),
    RevisionDate: fmtDate(RevisionDate, "YYYY-MM-DD")
  };

  // Replace simple tokens
  for (const [k, v] of Object.entries(tokens)) {
    out = out.replace(new RegExp(`\\{${k}\\}`, "g"), v || "");
  }

  // Collapse duplicate separators and trim
  const safeSep = sep.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  out = out.replace(new RegExp(`${safeSep}{2,}`, "g"), sep)
           .replace(new RegExp(`^${safeSep}|${safeSep}$`, "g"), "");

  const filename = `${out}.${ext}`;
  document.getElementById("preview").textContent = filename;
});

/********************
 * Copy to clipboard
 ********************/
document.getElementById("btnCopy").addEventListener("click", async () => {
  const text = document.getElementById("preview").textContent;
  if (!text || /Preview will/.test(text)) return;
  try {
    await navigator.clipboard.writeText(text);
    alert("Copied:\n" + text);
  } catch {
    alert("Copy failed. Please select and copy manually.");
  }
});
