
// State
let brandMap = [];        // [{brand:"Controlice", abbrev:"CON"}]
let rawMaterials = [];    // [{RawMaterialName:"Citric Acid", RMUniqueNo:"RM-001234"}]

// Helpers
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
  const tryParse = (s) => {
    const parts = s.split(/[-/]/).map(x=>x.trim());
    // Try Y-M-D, D-M-Y, M-D-Y
    const variants = [
      [parts[0], parts[1], parts[2]],
      [parts[2], parts[1], parts[0]],
      [parts[2], parts[0], parts[1]]
    ];
    for (const [y,m,d] of variants) {
      const dt = new Date(parseInt(y), parseInt(m)-1, parseInt(d));
      if (!isNaN(dt.getTime())) return dt;
    }
    return null;
  };
  const dt = tryParse(input); if (!dt) return "";
  const pad = n => String(n).padStart(2, "0");
  const map = {
    "YYYY-MM-DD": `${dt.getFullYear()}-${pad(dt.getMonth()+1)}-${pad(dt.getDate())}`,
    "YYYYMMDD":   `${dt.getFullYear()}${pad(dt.getMonth()+1)}${pad(dt.getDate())}`
  };
  return map[format] || map["YYYY-MM-DD"];
}

// Excel parsing
function readExcel(file, callback) {
  const reader = new FileReader();
  reader.onload = (e) => {
    const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
    callback(rows);
  };
  reader.readAsArrayBuffer(file);
}

document.getElementById("fileBrandMap").addEventListener("change", (e) => {
  const f = e.target.files[0]; if (!f) return;
  readExcel(f, (rows) => {
    brandMap = rows.filter(r => r.Brand && r.Abbreviation).map(r => ({brand:String(r.Brand).trim(), abbrev:String(r.Abbreviation).trim()}));
    const ddl = document.getElementById("ddlBrandAbbrev");
    ddl.innerHTML = "<option value=''>Auto</option>";
    brandMap.forEach(b => {
      const opt = document.createElement("option");
      opt.value = b.abbrev; opt.textContent = `${b.abbrev} (${b.brand})`;
      ddl.appendChild(opt);
    });
    refreshStatus();
  });
});
document.getElementById("fileRaw").addEventListener("change", (e) => {
  const f = e.target.files[0]; if (!f) return;
  readExcel(f, (rows) => {
    rawMaterials = rows.filter(r => r.RawMaterialName && r.RMUniqueNo).map(r => ({RawMaterialName:String(r.RawMaterialName).trim(), RMUniqueNo:String(r.RMUniqueNo).trim()}));
    refreshStatus();
  });
});
function refreshStatus() {
  const msg = [
    brandMap.length ? `BrandMap loaded (${brandMap.length})` : `BrandMap not loaded`,
    rawMaterials.length ? `RawMaterials loaded (${rawMaterials.length})` : `RawMaterials not loaded`
  ].join(" • ");
  document.getElementById("dataStatus").textContent = msg;
}

// Auto brand abbreviation
function detectBrandAbbrev(brand, product) {
  const text = (brand || product || "").toLowerCase();
  const hit = brandMap.find(b => text.includes(b.brand.toLowerCase())) ||
              brandMap.find(b => b.brand.toLowerCase() === (brand || "").toLowerCase());
  return hit ? hit.abbrev : "";
}

// RAW unique number lookup
function lookupUniqueNo(rawName) {
  if (!rawName) return "";
  const row = rawMaterials.find(r => r.RawMaterialName.toLowerCase() === rawName.trim().toLowerCase());
  return row ? row.RMUniqueNo : "";
}

// Render template
document.getElementById("btnGenerate").addEventListener("click", () => {
  const sep = document.getElementById("ddlSep").value;
  const cas = document.getElementById("ddlCase").value;
  const ext = document.getElementById("txtExt").value || "pdf";
  const tpl = document.getElementById("ddlTemplate").value;

  const DocType = document.getElementById("ddlDocType").value;
  const Brand = document.getElementById("txtBrand").value;
  const Product = document.getElementById("txtProduct").value;
  const Variant = document.getElementById("txtVariant").value;
  const DosageForm = document.getElementById("txtDosageForm").value;
  const DocumentAbbreviation = document.getElementById("txtDocAbbrev").value || DocType;
  const RegulationCode = document.getElementById("txtRegulation").value;
  const VersionNumber = document.getElementById("txtVersion").value;
  const PackSize = document.getElementById("txtPackSize").value;
  const IssueDate = document.getElementById("txtIssueDate").value;
  const RevisionDate = document.getElementById("txtRevisionDate").value;
  const UniqueBrandProductNumberInput = document.getElementById("txtUniqueNo").value;

  const chosenAbbrev = document.getElementById("ddlBrandAbbrev").value || detectBrandAbbrev(Brand, Product);
  const UniqueBrandProductNumber = DocType === "RAW"
    ? (UniqueBrandProductNumberInput || lookupUniqueNo(Product) || lookupUniqueNo(Brand))
    : UniqueBrandProductNumberInput;

  // Replace date tokens with format hints
  let out = tpl.replace(/\{IssueDate:([^}]+)\}/g, (_, f) => fmtDate(IssueDate, f))
               .replace(/\{RevisionDate:([^}]+)\}/g, (_, f) => fmtDate(RevisionDate, f));

  const tokens = {
    DocType,
    Brand: sanitize(Brand, sep, cas),
    Product: sanitize(Product, sep, cas),
// State
let brandMap = [];        // [{brand:"Controlice", abbrev:"CON"}]
let rawMaterials = [];    // [{RawMaterialName:"Citric Acid", RMUniqueNo:"RM-001234"}]

// Helpers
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
  const tryParse = (s) => {
    const parts = s.split(/[-/]/).map(x=>x.trim());
    // Try Y-M-D, D-M-Y, M-D-Y
    const variants = [
      [parts[0], parts[1], parts[2]],
      [parts[2], parts[1], parts[0]],
      [parts[2], parts[0], parts[1]]
    ];
    for (const [y,m,d] of variants) {
      const dt = new Date(parseInt(y), parseInt(m)-1, parseInt(d));
      if (!isNaN(dt.getTime())) return dt;
    }
    return null;
  };
  const dt = tryParse(input); if (!dt) return "";
  const pad = n => String(n).padStart(2, "0");
  const map = {
    "YYYY-MM-DD": `${dt.getFullYear()}-${pad(dt.getMonth()+1)}-${pad(dt.getDate())}`,
    "YYYYMMDD":   `${dt.getFullYear()}${pad(dt.getMonth()+1)}${pad(dt.getDate())}`
  };
  return map[format] || map["YYYY-MM-DD"];
}

// Excel parsing
function readExcel(file, callback) {
  const reader = new FileReader();
  reader.onload = (e) => {
    const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
    callback(rows);
  };
  reader.readAsArrayBuffer(file);
}

document.getElementById("fileBrandMap").addEventListener("change", (e) => {
  const f = e.target.files[0]; if (!f) return;
  readExcel(f, (rows) => {
    brandMap = rows.filter(r => r.Brand && r.Abbreviation).map(r => ({brand:String(r.Brand).trim(), abbrev:String(r.Abbreviation).trim()}));
    const ddl = document.getElementById("ddlBrandAbbrev");
    ddl.innerHTML = "<option value=''>Auto</option>";
    brandMap.forEach(b => {
      const opt = document.createElement("option");
      opt.value = b.abbrev; opt.textContent = `${b.abbrev} (${b.brand})`;
      ddl.appendChild(opt);
    });
    refreshStatus();
  });
});
document.getElementById("fileRaw").addEventListener("change", (e) => {
  const f = e.target.files[0]; if (!f) return;
  readExcel(f, (rows) => {
    rawMaterials = rows.filter(r => r.RawMaterialName && r.RMUniqueNo).map(r => ({RawMaterialName:String(r.RawMaterialName).trim(), RMUniqueNo:String(r.RMUniqueNo).trim()}));
    refreshStatus();
  });
});
function refreshStatus() {
  const msg = [
    brandMap.length ? `BrandMap loaded (${brandMap.length})` : `BrandMap not loaded`,
    rawMaterials.length ? `RawMaterials loaded (${rawMaterials.length})` : `RawMaterials not loaded`
  ].join(" • ");
  document.getElementById("dataStatus").textContent = msg;
}

// Auto brand abbreviation
function detectBrandAbbrev(brand, product) {
  const text = (brand || product || "").toLowerCase();
  const hit = brandMap.find(b => text.includes(b.brand.toLowerCase())) ||
              brandMap.find(b => b.brand.toLowerCase() === (brand || "").toLowerCase());
  return hit ? hit.abbrev : "";
}

// RAW unique number lookup
function lookupUniqueNo(rawName) {
  if (!rawName) return "";
  const row = rawMaterials.find(r => r.RawMaterialName.toLowerCase() === rawName.trim().toLowerCase());
  return row ? row.RMUniqueNo : "";
}

// Render template
document.getElementById("btnGenerate").addEventListener("click", () => {
  const sep = document.getElementById("ddlSep").value;
  const cas = document.getElementById("ddlCase").value;
  const ext = document.getElementById("txtExt").value || "pdf";
  const tpl = document.getElementById("ddlTemplate").value;

  const DocType = document.getElementById("ddlDocType").value;
  const Brand = document.getElementById("txtBrand").value;
  const Product = document.getElementById("txtProduct").value;
  const Variant = document.getElementById("txtVariant").value;
  const DosageForm = document.getElementById("txtDosageForm").value;
  const DocumentAbbreviation = document.getElementById("txtDocAbbrev").value || DocType;
  const RegulationCode = document.getElementById("txtRegulation").value;
  const VersionNumber = document.getElementById("txtVersion").value;
  const PackSize = document.getElementById("txtPackSize").value;
  const IssueDate = document.getElementById("txtIssueDate").value;
  const RevisionDate = document.getElementById("txtRevisionDate").value;
  const UniqueBrandProductNumberInput = document.getElementById("txtUniqueNo").value;

  const chosenAbbrev = document.getElementById("ddlBrandAbbrev").value || detectBrandAbbrev(Brand, Product);
  const UniqueBrandProductNumber = DocType === "RAW"
    ? (UniqueBrandProductNumberInput || lookupUniqueNo(Product) || lookupUniqueNo(Brand))
    : UniqueBrandProductNumberInput;

  // Replace date tokens with format hints
  let out = tpl.replace(/\{IssueDate:([^}]+)\}/g, (_, f) => fmtDate(IssueDate, f))
               .replace(/\{RevisionDate:([^}]+)\}/g, (_, f) => fmtDate(RevisionDate, f));

  const tokens = {
    DocType,
    Brand: sanitize(Brand, sep, cas),
    Product: sanitize(Product, sep, cas),
    Variant: sanitize(Variant, sep, cas),
    DosageForm: sanitize(DosageForm, sep, cas),
    DocumentAbbreviation: sanitize(DocumentAbbreviation, sep, cas),
    BrandAbbreviation: sanitize(chosenAbbrev, sep, cas),
    UniqueBrandProductNumber: sanitize(UniqueBrandProductNumber, sep, cas),
    VersionNumber: sanitize(VersionNumber, sep, cas),
    PackSize: sanitize(PackSize, sep, cas),
    RegulationCode: sanitize(RegulationCode, sep, cas),
    IssueDate: fmtDate(IssueDate, "YYYY-MM-DD"),
    RevisionDate: fmtDate(RevisionDate, "YYYY-MM-DD")
  };
  for (const [k,v] of Object.entries(tokens)) out = out.replace(new RegExp(`\\{${k}\\}`, "g"), v || "");

  // Clean separators
  const safeSep = sep.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  out = out.replace(new RegExp(`${safeSep}{2,}`, "g"), sep).replace(new RegExp(`^${safeSep}|${safeSep}$`, "g"), "");
  document.getElementById("preview").textContent = `${out}.${ext}`;
});

document.getElementById("btnCopy").addEventListener("click", async () => {
  const txt = document.getElementById("preview").textContent;
  if (!txt) return;
  try { await navigator.clipboard.writeText(txt); alert("Copied!"); }
  catch { alert("Copy failed; please select and copy manually."); }
});

    Variant: sanitize(Variant, sep, cas),
    DosageForm: sanitize(DosageForm, sep, cas),
    DocumentAbbreviation: sanitize(DocumentAbbreviation, sep, cas),
    BrandAbbreviation: sanitize(chosenAbbrev, sep, cas),
    UniqueBrandProductNumber: sanitize(UniqueBrandProductNumber, sep, cas),
    VersionNumber: sanitize(VersionNumber, sep, cas),
    PackSize: sanitize(PackSize, sep, cas),
    RegulationCode: sanitize(RegulationCode, sep, cas),
    IssueDate: fmtDate(IssueDate, "YYYY-MM-DD"),
    RevisionDate: fmtDate(RevisionDate, "YYYY-MM-DD")
  };
  for (const [k,v] of Object.entries(tokens)) out = out.replace(new RegExp(`\\{${k}\\}`, "g"), v || "");

  // Clean separators
  const safeSep = sep.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  out = out.replace(new RegExp(`${safeSep}{2,}`, "g"), sep).replace(new RegExp(`^${safeSep}|${safeSep}$`, "g"), "");
  document.getElementById("preview").textContent = `${out}.${ext}`;
});

document.getElementById("btnCopy").addEventListener("click", async () => {
  const txt = document.getElementById("preview").textContent;
  if (!txt) return;
  try { await navigator.clipboard.writeText(txt); alert("Copied!"); }
  catch { alert("Copy failed; please select and copy manually."); }
});
