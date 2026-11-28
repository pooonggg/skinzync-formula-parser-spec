(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    root.FormulaExcelParser = factory();
  }
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const INCI_ALIASES = [
    "inci name", "inci_name", "inci", "ingredient", "ingredients",
    "substance", "ชื่อสาร", "ชื่อสารที่ใช้", "รายการสาร", "ชื่อสารตาม inci"
  ];
  const PCT_ALIASES = [
    "w/w%", "% w/w", "%w/w", "% conc.", "% conc", "%conc", "percent",
    "percentage", "%", "amount", "conc", "concentration",
    "ปริมาณ", "ปริมาณสาร", "ร้อยละ", "เปอร์เซ็นต์"
  ];
  const CAS_ALIASES = [
    "cas no.", "cas no", "cas_no", "cas number", "cas rn", "cas", "เลข cas", "เลขทะเบียน cas"
  ];
  const FUNC_ALIASES = [
    "function", "functions", "purpose", "purpose of use", "purpose_of_use",
    "หน้าที่", "หน้าที่ของสาร", "วัตถุประสงค์", "วัตถุประสงค์การใช้"
  ];
  const PCPC_ALIASES = ["pcpc name", "pcpc"];
  const RAW_MAT_ALIASES = ["raw material name", "raw material", "trade name", "material name"];

  const CI_RE = /\bCI\s*(?:NO\.?)?\s*(\d{5})\b/i;

  function normHeader(v) {
    return String(v == null ? "" : v).trim().toLowerCase().replace(/\s+/g, " ");
  }

  function matchAny(val, aliases) {
    const n = normHeader(val);
    if (!n) return false;
    return aliases.some(a => n === a || n.includes(a));
  }

  function isPctHeader(val) {
    const n = normHeader(val);
    if (!n) return false;
    if (n === "%" || n === "w/w%" || n === "%w/w" || n === "% w/w") return true;
    return PCT_ALIASES.some(a => a.length > 1 && n.includes(a));
  }

  function cleanCas(val) {
    if (val == null) return [];
    const s = String(val).trim();
    if (!s || ["n/a", "-", "/", "none", "na"].includes(s.toLowerCase())) return [];
    return s.split(/[/,;]+/).map(x => x.trim()).filter(x => x && !["n/a", "-", "none"].includes(x.toLowerCase()));
  }

  function parsePercent(val) {
    if (val == null || val === "") return null;
    if (typeof val === "number" && !Number.isNaN(val)) {
      return Math.round(val * 1e9) / 1e9;
    }
    const s = String(val).trim().replace(/,/g, ".");
    const m = s.match(/-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/);
    if (!m) return null;
    const num = parseFloat(m[0]);
    return Number.isNaN(num) ? null : Math.round(num * 1e9) / 1e9;
  }

  function colLetter(idx) {
    let s = "";
    let n = idx + 1;
    while (n > 0) {
      const r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  // Detect embedded images in .xlsx (ZIP) by counting unique "xl/media/" entries in raw bytes
  function countEmbeddedImages(arrayBuffer) {
    try {
      const bytes = new Uint8Array(arrayBuffer);
      const needle = [120, 108, 47, 109, 101, 100, 105, 97, 47]; // "xl/media/"
      const found = new Set();
      for (let i = 0; i <= bytes.length - needle.length; i++) {
        let ok = true;
        for (let j = 0; j < needle.length; j++) {
          if (bytes[i + j] !== needle[j]) { ok = false; break; }
        }
        if (ok) {
          let name = "";
          for (let k = i; k < Math.min(bytes.length, i + 80); k++) {
            const c = bytes[k];
            if (c < 32 || c > 126) break;
            name += String.fromCharCode(c);
          }
          const m = name.match(/^xl\/media\/[A-Za-z0-9_.-]+\.(?:png|jpe?g|gif|webp|bmp|svg|emf|wmf)/i);
          if (m) found.add(m[0].toLowerCase());
        }
      }
      return found.size;
    } catch (_) {
      return 0;
    }
  }

  function isTotalRow(row, inciCol) {
    const joined = row.map(v => normHeader(v)).join(" ");
    if (/\btotal\b|รวมทั้งหมด|^รวม\b/.test(joined)) return true;
    const inci = inciCol >= 0 ? normHeader(row[inciCol]) : "";
    if (!inci) {
      // Blank INCI cell but numeric ~100 in any cell => summary total row
      const has100 = row.some(v => typeof v === "number" && Math.abs(v - 100) < 1.0);
      if (has100) return true;
    }
    return false;
  }

  function buildFormulaSummary(meta, rawRows) {
    // Detect duplicate INCI names without silently mutating raw rows
    const groups = new Map();
    for (const r of rawRows) {
      if (!groups.has(r.inci_name)) groups.set(r.inci_name, []);
      groups.get(r.inci_name).push(r);
    }
    const duplicate_inci_flags = [];
    for (const [inci, list] of groups.entries()) {
      if (list.length > 1) {
        const sum = Math.round(list.reduce((a, b) => a + (b.percent_ww || 0), 0) * 1e6) / 1e6;
        duplicate_inci_flags.push({
          inci_name: inci,
          occurrences: list.map(x => ({
            row: x.source_ref.row,
            col: x.source_ref.col,
            raw_material: x.raw_material_group || null,
            percent_ww: x.percent_ww
          })),
          proposed_sum_percent: sum,
          action_required: "BRAND_CONFIRM_MERGE"
        });
      }
    }

    // Sort non-colorant descending by percent_ww, keep colorants at bottom in file order
    const nonCi = rawRows.filter(r => !r.is_colorant);
    const ci = rawRows.filter(r => r.is_colorant);
    const allHavePct = rawRows.length > 0 && rawRows.every(r => r.percent_ww !== null);
    const sortedNonCi = allHavePct
      ? [...nonCi].sort((a, b) => (b.percent_ww || 0) - (a.percent_ww || 0))
      : nonCi;
    const ordered = [...sortedNonCi, ...ci];

    const knownPcts = rawRows.filter(r => r.percent_ww !== null).map(r => r.percent_ww);
    const total = knownPcts.length ? Math.round(knownPcts.reduce((a, b) => a + b, 0) * 1e4) / 1e4 : null;

    let sum_status = "no_percent";
    if (total !== null) {
      if (allHavePct) {
        sum_status = Math.abs(total - 100) <= 0.5 ? "ok" : "out_of_range";
      } else {
        sum_status = total > 100.5 ? "out_of_range" : "partial_percent";
      }
    }

    return {
      shade_code: meta.shade_code || null,
      shade_name: meta.shade_name,
      formula_no: meta.formula_no || null,
      source_sheet: meta.source_sheet,
      source_col: meta.source_col || null,
      row_count: ordered.length,
      unique_inci_count: groups.size,
      colorant_count: ci.length,
      total_percent: total,
      sum_status,
      duplicate_inci_flags,
      ingredients: ordered
    };
  }

  function getMergedIngredients(formula) {
    const mergedMap = new Map();
    for (const r of formula.ingredients) {
      if (!mergedMap.has(r.inci_name)) {
        mergedMap.set(r.inci_name, {
          ...r,
          cas_numbers: [...r.cas_numbers],
          merged_from_rows: [r.source_ref.row]
        });
      } else {
        const cur = mergedMap.get(r.inci_name);
        if (r.percent_ww !== null) {
          cur.percent_ww = Math.round(((cur.percent_ww || 0) + r.percent_ww) * 1e6) / 1e6;
        }
        for (const c of r.cas_numbers) {
          if (!cur.cas_numbers.includes(c)) cur.cas_numbers.push(c);
        }
        cur.merged_from_rows.push(r.source_ref.row);
      }
    }
    const list = Array.from(mergedMap.values());
    const nonCi = list.filter(x => !x.is_colorant).sort((a, b) => (b.percent_ww || 0) - (a.percent_ww || 0));
    const ci = list.filter(x => x.is_colorant);
    return [...nonCi, ...ci];
  }

  function parseSheet(ws, sheetName, XLSX) {
    const grid = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
    if (!grid || grid.length === 0) return { layout: "empty", formulas: [], warnings: [], meta: {} };

    // Find header row within top 25 rows
    let headerIdx = -1;
    let inciCol = -1;
    for (let r = 0; r < Math.min(grid.length, 25); r++) {
      const row = grid[r] || [];
      for (let c = 0; c < row.length; c++) {
        if (normHeader(row[c]) === "inci name" || normHeader(row[c]) === "inci_name" || normHeader(row[c]) === "inci") {
          headerIdx = r;
          inciCol = c;
          break;
        }
      }
      if (headerIdx !== -1) break;
    }
    if (headerIdx === -1) {
      // Broader alias scan
      for (let r = 0; r < Math.min(grid.length, 25); r++) {
        const row = grid[r] || [];
        for (let c = 0; c < row.length; c++) {
          if (matchAny(row[c], INCI_ALIASES)) {
            headerIdx = r;
            inciCol = c;
            break;
          }
        }
        if (headerIdx !== -1) break;
      }
    }
    if (headerIdx === -1) {
      return {
        layout: "unrecognized",
        formulas: [],
        warnings: [`ชีต "${sheetName}": ไม่พบแถวหัวตาราง INCI NAME ใน 25 แถวแรก`],
        meta: {}
      };
    }

    const headerRow = grid[headerIdx] || [];
    let casCol = -1, funcCol = -1, pcpcCol = -1;
    const rawMatCols = [];
    const pctCols = [];

    for (let c = 0; c < headerRow.length; c++) {
      const v = headerRow[c];
      if (c === inciCol) continue;
      if (isPctHeader(v)) {
        pctCols.push(c);
      } else if (casCol === -1 && matchAny(v, CAS_ALIASES)) {
        casCol = c;
      } else if (funcCol === -1 && matchAny(v, FUNC_ALIASES)) {
        funcCol = c;
      } else if (pcpcCol === -1 && matchAny(v, PCPC_ALIASES)) {
        pcpcCol = c;
      } else if (c < inciCol && matchAny(v, RAW_MAT_ALIASES)) {
        rawMatCols.push(c);
      }
    }

    // Extract sheet-level metadata from rows above headerIdx
    const meta = {};
    for (let r = 0; r < headerIdx; r++) {
      const row = grid[r] || [];
      const c0 = String(row[0] || "").trim();
      const c1 = String(row[1] || "").trim();
      const c2 = String(row[2] || "").trim();
      const low0 = c0.toLowerCase();
      if (low0.startsWith("product name")) {
        meta.product_name = c1 || c0.replace(/^product name\s*[:：]?\s*/i, "").trim();
      } else if (low0 === "produce" || low0.startsWith("manufacturer") || low0.startsWith("supplier")) {
        meta.manufacturer = c1 || c0.replace(/^(produce|manufacturer|supplier[^:：]*)\s*[:：]?\s*/i, "").trim();
      } else if (low0.startsWith("shade name")) {
        meta.shade_name = c1 || c0.replace(/^shade name\s*[:：]?\s*/i, "").trim();
      }
      if (c2.toLowerCase().startsWith("formula no")) {
        meta.formula_no = c2.replace(/^formula no\s*[:：]?\s*/i, "").trim();
      }
    }

    // Forward-fill merged Raw Material columns vertically
    const merges = ws["!merges"] || [];
    const filledRawMat = new Map(); // key "r,c" -> string
    if (rawMatCols.length > 0) {
      for (const m of merges) {
        if (rawMatCols.includes(m.s.c) && m.s.r > headerIdx) {
          const topVal = grid[m.s.r] ? grid[m.s.r][m.s.c] : null;
          if (topVal != null && String(topVal).trim() !== "") {
            for (let r = m.s.r; r <= m.e.r; r++) {
              filledRawMat.set(`${r},${m.s.c}`, String(topVal).trim());
            }
          }
        }
      }
    }

    function getRawMatLabel(r) {
      if (rawMatCols.length === 0) return null;
      const parts = rawMatCols.map(c => {
        const fromMerge = filledRawMat.get(`${r},${c}`);
        if (fromMerge) return fromMerge;
        const v = grid[r] ? grid[r][c] : null;
        return v != null ? String(v).trim() : "";
      }).filter(Boolean);
      return parts.length ? parts.join(" | ") : null;
    }

    const warnings = [];
    const formulas = [];

    if (pctCols.length >= 2) {
      // === MATRIX MULTI-SHADE LAYOUT ===
      for (const pCol of pctCols) {
        const rAbove1 = headerIdx >= 1 && grid[headerIdx - 1] ? String(grid[headerIdx - 1][pCol] || "").trim() : "";
        const rAbove2 = headerIdx >= 2 && grid[headerIdx - 2] ? String(grid[headerIdx - 2][pCol] || "").trim() : "";
        const shade_code = rAbove2 || null;
        const shade_name = rAbove1 || rAbove2 || `Col ${colLetter(pCol)}`;

        const rows = [];
        for (let r = headerIdx + 1; r < grid.length; r++) {
          const row = grid[r] || [];
          if (isTotalRow(row, inciCol)) break;
          const inciRaw = row[inciCol];
          if (inciRaw == null || String(inciRaw).trim() === "") continue;
          const pct = parsePercent(row[pCol]);
          if (pct === null) continue; // blank cell => shade does not contain this ingredient
          const inci_name = String(inciRaw).trim().toUpperCase();
          rows.push({
            inci_name,
            pcpc_name: pcpcCol >= 0 && row[pcpcCol] ? String(row[pcpcCol]).trim().toUpperCase() : null,
            cas_numbers: casCol >= 0 ? cleanCas(row[casCol]) : [],
            percent_ww: pct,
            function: funcCol >= 0 && row[funcCol] ? String(row[funcCol]).trim() : null,
            is_colorant: CI_RE.test(inci_name),
            raw_material_group: getRawMatLabel(r),
            source_ref: { sheet: sheetName.trim(), row: r + 1, col: colLetter(pCol) }
          });
        }
        formulas.push(buildFormulaSummary({
          shade_code,
          shade_name,
          source_sheet: sheetName.trim(),
          source_col: colLetter(pCol)
        }, rows));
      }
      if (meta.product_name && !meta.product_name.toLowerCase().includes(sheetName.trim().toLowerCase())) {
        warnings.push(`ชื่อสินค้าในเซลล์หัวตาราง ("${meta.product_name}") อาจไม่ตรงกับชื่อชีต ("${sheetName.trim()}")`);
      }
      return { layout: "matrix_multi_shade", formulas, warnings, meta };
    } else {
      // === STANDARD SINGLE-FORMULA SHEET ===
      const pCol = pctCols.length === 1 ? pctCols[0] : -1;
      const rows = [];
      for (let r = headerIdx + 1; r < grid.length; r++) {
        const row = grid[r] || [];
        if (isTotalRow(row, inciCol)) break;
        const inciRaw = row[inciCol];
        if (inciRaw == null || String(inciRaw).trim() === "") continue;
        const inci_name = String(inciRaw).trim().toUpperCase();
        rows.push({
          inci_name,
          pcpc_name: pcpcCol >= 0 && row[pcpcCol] ? String(row[pcpcCol]).trim().toUpperCase() : null,
          cas_numbers: casCol >= 0 ? cleanCas(row[casCol]) : [],
          percent_ww: pCol >= 0 ? parsePercent(row[pCol]) : null,
          function: funcCol >= 0 && row[funcCol] ? String(row[funcCol]).trim() : null,
          is_colorant: CI_RE.test(inci_name),
          raw_material_group: getRawMatLabel(r),
          source_ref: { sheet: sheetName.trim(), row: r + 1, col: pCol >= 0 ? colLetter(pCol) : colLetter(inciCol) }
        });
      }
      formulas.push(buildFormulaSummary({
        shade_name: (meta.shade_name || sheetName).trim(),
        formula_no: meta.formula_no || null,
        source_sheet: sheetName.trim(),
        source_col: pCol >= 0 ? colLetter(pCol) : null
      }, rows));
      return { layout: "multi_sheet_standard", formulas, warnings, meta };
    }
  }

  function parseExcelArrayBuffer(arrayBuffer, fileName, XLSX) {
    const embedded_images_count = countEmbeddedImages(arrayBuffer);
    const wb = XLSX.read(arrayBuffer, { type: "array", cellFormula: false });

    const allFormulas = [];
    const allWarnings = [];
    const layouts = new Set();
    let product_name = null;
    let manufacturer = null;

    if (embedded_images_count > 0) {
      allWarnings.push(`พบภาพแทรกในไฟล์ Excel ${embedded_images_count} รูป — ระบบข้ามการอ่านภาพและอ่านเฉพาะข้อมูลในเซลล์ตามนโยบาย Rule-based`);
    }

    for (const sname of wb.SheetNames) {
      const res = parseSheet(wb.Sheets[sname], sname, XLSX);
      if (res.layout !== "empty") layouts.add(res.layout);
      if (!product_name && res.meta.product_name) product_name = res.meta.product_name;
      if (!manufacturer && res.meta.manufacturer) manufacturer = res.meta.manufacturer;
      allFormulas.push(...res.formulas);
      allWarnings.push(...res.warnings);
    }

    let detected_layout = "unrecognized";
    if (layouts.size === 1) detected_layout = Array.from(layouts)[0];
    else if (layouts.size > 1) detected_layout = "mixed";

    let status = "parsed_ok";
    if (allFormulas.length === 0) {
      status = embedded_images_count > 0 ? "image_only_excel_needs_vision_ai" : "unrecognized_needs_manual_or_ai";
      if (embedded_images_count > 0) {
        allWarnings.push("ไม่พบตารางข้อความในเซลล์ แต่พบภาพแทรก — อาจเป็นไฟล์ที่แปะรูปสูตรลงใน Excel ต้องส่งเข้า Vision AI หรือขอไฟล์ตารางจริงจากโรงงาน");
      }
    }

    return {
      schema_version: "1.0",
      document: {
        file_name: fileName,
        status,
        detected_layout,
        parser_mode: "rule_based",
        images_policy: "ignored_by_rule_based",
        embedded_images_count,
        product_name,
        manufacturer,
        sheet_count: wb.SheetNames.length,
        formula_count: allFormulas.length,
        warnings: allWarnings
      },
      formulas: allFormulas
    };
  }

  return {
    parseExcelArrayBuffer,
    getMergedIngredients
  };
});
