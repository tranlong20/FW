// Danh sách PRESETS được nạp từ presets.js
const STORAGE_KEY = "formatword_pro_state_v38";
const PERSIST_VALUE_IDS = [
  "presetSelect", "fontFamily", "fontSize", "lineSpacing", "firstIndent",
  "spaceBefore", "spaceAfter", "mTop", "mBottom", "mLeft", "mRight",
  "alignment", "pageNumPos", "sizeH1", "sizeH2", "sizeH3", "sizeCaption",
  "citationStyleSelect", "tocDepthSelect", "pagePosV22",
  "ufmAuthor", "ufmTitle", "ufmDocType", "ufmUnit", "ufmCourse",
  "ufmEssayStudentId", "ufmEssayClass", "ufmEssayMonth",
  "ufmFaculty", "ufmStudentId", "ufmMajor", "ufmTrack", "ufmMajorCode", "ufmAdvisor", "ufmYear"
];
const PERSIST_CHECK_IDS = [
  "optAutoClean", "optPageNumber", "optCleanAiWeb", "optRomanPages",
  "optAutoCaption", "optFitMedia", "optAutoToc", "optKeepLandscape",
  "optBoldCaptionLabel", "optItalicCaptionDesc", "optRefHanging",
  "optCheckFrontOrder", "optCleanRefQuotes", "optKeepCoverBlankPage"
];

function saveUiState() {
  try {
    if (typeof localStorage === "undefined") return;
    const state = { values: {}, checks: {} };
    PERSIST_VALUE_IDS.forEach((id) => {
      const el = document.getElementById(id);
      if (el) state.values[id] = el.value;
    });
    PERSIST_CHECK_IDS.forEach((id) => {
      const el = document.getElementById(id);
      if (el) state.checks[id] = !!el.checked;
    });
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch (e) {}
}

function restoreUiState() {
  try {
    if (typeof localStorage === "undefined") return false;
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return false;
    const state = JSON.parse(raw);
    if (!state || typeof state !== "object") return false;

    const savedPreset = state.values?.presetSelect;
    if (savedPreset) {
      selectPreset(savedPreset, true);
    }

    if (state.values) {
      Object.entries(state.values).forEach(([id, val]) => {
        if (id === "presetSelect") return;
        const el = document.getElementById(id);
        if (el && val !== undefined && val !== null) el.value = val;
      });
    }
    if (state.checks) {
      Object.entries(state.checks).forEach(([id, chk]) => {
        const el = document.getElementById(id);
        if (el) el.checked = !!chk;
      });
    }
    if (savedPreset === "custom") {
      updateCustomSummary();
    }
    return true;
  } catch (e) {
    return false;
  }
}

function bindAutoSaveListeners() {
  [...PERSIST_VALUE_IDS, ...PERSIST_CHECK_IDS].forEach((id) => {
    const el = document.getElementById(id);
    if (!el || typeof el.addEventListener !== "function") return;
    el.addEventListener("change", saveUiState);
    if (el.tagName === "INPUT" && el.type !== "checkbox") {
      el.addEventListener("input", saveUiState);
    }
  });
}

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    const restored = restoreUiState();
    if (!restored) selectPreset("ufm", true);
    toggleUfmCoverFields();
    bindAutoSaveListeners();
    showStatus("Đã kết nối Microsoft Word", 2000);
  }
});

function switchTab(tabId, btn) {
  document.querySelectorAll(".panel").forEach((p) => p.classList.remove("active"));
  document.querySelectorAll(".tab").forEach((t) => t.classList.remove("active"));
  const target = document.getElementById("tab-" + tabId);
  if (target) target.classList.add("active");
  if (btn) btn.classList.add("active");
}

function showStatus(msg, timeout = 3000) {
  const el = document.getElementById("status");
  if (el) {
    el.textContent = msg;
    el.classList.add("show");
    if (timeout > 0) {
      setTimeout(() => el.classList.remove("show"), timeout);
    }
  }
  const box = document.getElementById("inlineResultBox");
  if (box) {
    box.style.display = "block";
    box.textContent = msg;
    const isErr = msg.includes("❌") || msg.includes("⚠️");
    box.style.background = isErr ? "#fef2f2" : "#ecfdf5";
    box.style.borderColor = isErr ? "#ef4444" : "#10b981";
    box.style.color = isErr ? "#991b1b" : "#065f46";
  }
}

function showBoxStatus(boxId, message, isError = false) {
  const el = document.getElementById(boxId);
  if (el) {
    el.style.display = "block";
    el.style.background = isError ? "#fef2f2" : "#ecfdf5";
    el.style.color = isError ? "#b91c1c" : "#047857";
    el.style.border = isError ? "1px solid #fecaca" : "1px solid #a7f3d0";
    el.textContent = message;
  } else {
    showStatus(message, 5000);
  }
}

function selectPreset(key, skipSave = false) {
  const sel = document.getElementById("presetSelect");
  if (sel) sel.value = key;
  document.querySelectorAll(".chip").forEach((c) => {
    c.classList.toggle("active", c.dataset.preset === key);
  });

  if (key === "custom") {
    updateCustomSummary();
    if (!skipSave) saveUiState();
    return;
  }

  if (key === "auto_detect") {
    const summaryEl = document.getElementById("presetSummary");
    if (summaryEl) {
      summaryEl.innerHTML =
        "<strong>⚡ Tự động nhận diện theo trang bìa:</strong><br/>Hệ thống sẽ đọc trang bìa khi bạn bấm Chuẩn hóa để tự chọn quy chuẩn trường phù hợp.";
    }
    if (!skipSave) saveUiState();
    return;
  }

  const p = PRESETS[key];
  if (!p) return;

  document.getElementById("fontFamily").value = p.fontFamily;
  document.getElementById("fontSize").value = p.fontSize;
  document.getElementById("lineSpacing").value = p.lineSpacing.toString();
  document.getElementById("spaceBefore").value = p.spaceBefore;
  document.getElementById("spaceAfter").value = p.spaceAfter;
  document.getElementById("firstIndent").value = p.firstIndent;
  document.getElementById("mTop").value = p.mTop;
  document.getElementById("mBottom").value = p.mBottom;
  document.getElementById("mLeft").value = p.mLeft;
  document.getElementById("mRight").value = p.mRight;
  document.getElementById("alignment").value = p.alignment;
  document.getElementById("pageNumPos").value = p.pageNumPos;

  document.getElementById("presetSummary").innerHTML = `<strong>${p.name}:</strong><br/>${p.desc}`;
  if (!skipSave) saveUiState();
}

function markCustom() {
  document.getElementById("presetSelect").value = "custom";
  document.querySelectorAll(".chip").forEach((c) => {
    c.classList.toggle("active", c.dataset.preset === "custom");
  });
  updateCustomSummary();
}

function updateCustomSummary() {
  const f = document.getElementById("fontFamily").value;
  const sz = document.getElementById("fontSize").value;
  const ls = document.getElementById("lineSpacing").value;
  const mL = document.getElementById("mLeft").value;
  const mR = document.getElementById("mRight").value;
  const mT = document.getElementById("mTop").value;
  const mB = document.getElementById("mBottom").value;
  document.getElementById("presetSummary").innerHTML =
    `<strong>Cấu hình tùy chỉnh:</strong><br/>${f} • ${sz}pt • Lề T${mL} - P${mR} - Tr${mT} - D${mB} cm • Giãn dòng ${ls}`;
}

const cmToPt = (cm) => cm * 28.3464567;

function getActiveFontAndSize() {
  return {
    font: document.getElementById("fontFamily")?.value || "Times New Roman",
    size: parseFloat(document.getElementById("fontSize")?.value) || 13
  };
}

async function detectDocumentPreset() {
  let detected = "tieu_chuan_dh";
  await Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items,text");
    const tables = context.document.body.tables;
    tables.load("items");
    await context.sync();

    let coverText = paragraphs.items
      .slice(0, 40)
      .map((p) => p.text || "")
      .join(" ");

    if (tables.items.length > 0) {
      try {
        const firstCell = tables.items[0].getCell(0, 0).body;
        firstCell.load("text");
        await context.sync();
        coverText += " " + (firstCell.text || "");
      } catch (e) {}
    }

    const u = coverText.toUpperCase();
    if (u.includes("TÀI CHÍNH – MARKETING") || u.includes("TÀI CHÍNH - MARKETING") || u.includes("UFM")) {
      detected = (u.includes("THẠC SĨ") || u.includes("SAU ĐẠI HỌC") || u.includes("ĐỀ ÁN TỐT NGHIỆP")) ? "ufm_sdh" : "ufm";
    } else if (u.includes("KINH TẾ TP") || u.includes("UEH")) {
      detected = "ueh";
    } else if (u.includes("NGOẠI THƯƠNG") || u.includes("FTU")) {
      detected = "ftu";
    } else if (u.includes("KINH TẾ QUỐC DÂN") || u.includes("NEU")) {
      detected = "neu";
    } else if (u.includes("BÁCH KHOA HÀ NỘI") || u.includes("HUST")) {
      detected = "hust";
    } else if (u.includes("KHOA HỌC TỰ NHIÊN") || u.includes("HCMUS")) {
      detected = "hcmus";
    } else if (u.includes("CÔNG NGHỆ THÔNG TIN") || u.includes("UIT")) {
      detected = "uit";
    } else if (u.includes("FPT")) {
      detected = "fpt";
    } else if (u.includes("TÔN ĐỨC THẮNG") || u.includes("TDTU")) {
      detected = "tonducthang";
    } else if (u.includes("BÁCH KHOA") || u.includes("HCMUT")) {
      detected = "bku";
    } else if (u.includes("NGOẠI NGỮ") || u.includes("ULIS") || u.includes("HANU")) {
      detected = "ulis";
    } else if (u.includes("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM") || u.includes("QUYẾT ĐỊNH") || u.includes("CÔNG VĂN") || u.includes("THÔNG TƯ")) {
      detected = "nd30";
    }
  });
  return detected;
}

// =========================================================================
// BẢO VỆ SECTION BÌA & MỤC LỤC (KHÔNG PHỤ THUỘC section.body.text)
// =========================================================================
function isCoverTextMarker(upper) {
  if (!upper || upper.length > 2000) return false;
  const hasCoverWord =
    upper.includes("BỘ TÀI CHÍNH") ||
    upper.includes("TRƯỜNG ĐẠI HỌC") ||
    upper.includes("HỌC VIỆN") ||
    upper.includes("LUẬN VĂN") ||
    upper.includes("ĐỀ ÁN TỐT NGHIỆP") ||
    upper.includes("KHÓA LUẬN") ||
    upper.includes("BÁO CÁO THỰC TẬP") ||
    upper.includes("TIỂU LUẬN");
  const hasBodyWord =
    upper.includes("CHƯƠNG 1") ||
    upper.includes("MỤC LỤC") ||
    upper.includes("DANH MỤC TỪ VIẾT TẮT") ||
    upper.includes("DANH MỤC BẢNG") ||
    upper.includes("DANH MỤC HÌNH") ||
    upper.includes("LỜI MỞ ĐẦU") ||
    upper.includes("LỜI CẢM ƠN") ||
    upper.includes("LỜI CAM ĐOAN");
  return hasCoverWord && !hasBodyWord;
}

function hasParagraphOwnSectionBreak(ooxmlStr) {
  // Paragraph.getOoxml() luôn bọc kèm <w:body><w:sectPr/> ở cuối nên chỉ kiểm tra <w:sectPr> bên trong <w:pPr>
  return /<w:pPr\b[^>]*>(?:(?!<\/w:pPr>)[\s\S])*?<w:sectPr\b/i.test(ooxmlStr || "");
}

function parseSingleCellCoverFromTableOoxml(xmlStr) {
  if (!xmlStr) return null;
  const trMatches = xmlStr.match(/<w:tr(?:\s|>|\/)/gi) || [];
  const tcMatches = xmlStr.match(/<w:tc(?:\s|>|\/)/gi) || [];
  if (trMatches.length !== 1 || tcMatches.length !== 1) return null;
  const decodeXml = (s) =>
    s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
  const tMatches = xmlStr.match(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gi) || [];
  const texts = tMatches.map((m) => decodeXml(m.replace(/^<w:t(?:\s[^>]*)?>|<\/w:t>$/gi, "")));
  const fullText = texts.join(" ").replace(/\s+/g, " ").trim();
  const pMatches = xmlStr.match(/<w:p(?:\s|>|\/)/gi) || [];
  const pBlocks = xmlStr.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>|<w:p(?:\s[^>]*)?\/>/gi) || [];
  let lastNonEmpty = "";
  for (let i = pBlocks.length - 1; i >= 0; i--) {
    const pt = (pBlocks[i].match(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gi) || [])
      .map((m) => decodeXml(m.replace(/^<w:t(?:\s[^>]*)?>|<\/w:t>$/gi, "")))
      .join("")
      .trim();
    if (pt) {
      lastNonEmpty = pt;
      break;
    }
  }
  return {
    fullText,
    paraCount: pMatches.length,
    lastText: lastNonEmpty
  };
}

async function inspectCoverState(context, doc) {
  const sections = doc.sections;
  sections.load("items");
  const tables = doc.body.tables;
  tables.load("items");
  await context.sync();

  const checkCount = Math.min(tables.items.length, 6);
  const tblXmlReqs = [];
  for (let i = 0; i < checkCount; i++) {
    tblXmlReqs.push({ tbl: tables.items[i], req: tables.items[i].getRange().getOoxml() });
  }
  if (tblXmlReqs.length > 0) await context.sync();

  const coverTables = [];
  const coverParaCounts = [];
  const coverLastTexts = [];
  for (const item of tblXmlReqs) {
    const info = parseSingleCellCoverFromTableOoxml(item.req.value);
    if (!info) break;
    if (isCoverTextMarker(info.fullText.toUpperCase())) {
      coverTables.push(item.tbl);
      coverParaCounts.push(info.paraCount);
      coverLastTexts.push(info.lastText);
    } else {
      break;
    }
  }

  let coverSectionCount = 0;
  let needsSectionSplitBetweenCovers = false;
  let needsSectionSplitAfterLastCover = false;

  if (coverTables.length > 0) {
    const allParas = doc.body.paragraphs;
    allParas.load("items,text");
    await context.sync();

    if (coverTables.length === 1) {
      const afterPara = allParas.items[coverParaCounts[0]];
      let hasSectPrAfter = false;
      if (afterPara && sections.items.length > 1) {
        try {
          const xmlRes = afterPara.getOoxml();
          await context.sync();
          hasSectPrAfter = hasParagraphOwnSectionBreak(xmlRes.value);
        } catch (e) {}
      }
      coverSectionCount = 1;
      if (!hasSectPrAfter) {
        needsSectionSplitAfterLastCover = true;
      }
    } else if (coverTables.length === 2) {
      const betweenPara = allParas.items[coverParaCounts[0]];
      let hasSectPrBetween = false;
      if (betweenPara && sections.items.length > 1) {
        try {
          const xmlRes = betweenPara.getOoxml();
          await context.sync();
          hasSectPrBetween = hasParagraphOwnSectionBreak(xmlRes.value);
        } catch (e) {}
      }

      // Tìm đoạn ngay sau bảng bìa thứ 2
      let afterLastIdx = coverParaCounts[0] + 1 + coverParaCounts[1];
      if (!hasSectPrBetween && betweenPara && coverLastTexts[0] && (betweenPara.text || "").trim() === coverLastTexts[0]) {
        afterLastIdx = coverParaCounts[0] + coverParaCounts[1];
      } else {
        for (let k = coverParaCounts[0]; k < Math.min(allParas.items.length, coverParaCounts[0] + coverParaCounts[1] + 4); k++) {
          const t = (allParas.items[k]?.text || "").trim();
          if (coverLastTexts[1] && t === coverLastTexts[1] && k + 1 >= coverParaCounts[0] + coverParaCounts[1]) {
            afterLastIdx = k + 1;
            break;
          }
        }
      }

      const afterLastPara = allParas.items[afterLastIdx];
      let hasSectPrAfterLast = false;
      if (afterLastPara && sections.items.length > 1) {
        try {
          const xmlRes = afterLastPara.getOoxml();
          await context.sync();
          hasSectPrAfterLast = hasParagraphOwnSectionBreak(xmlRes.value);
        } catch (e) {}
      }

      if (hasSectPrBetween && sections.items.length > 2) {
        coverSectionCount = 2;
      } else {
        coverSectionCount = 1;
        needsSectionSplitBetweenCovers = !hasSectPrBetween;
      }
      if (!hasSectPrAfterLast) {
        needsSectionSplitAfterLastCover = true;
      }
    }
  } else if (coverTables.length === 0 && sections.items.length > 1) {
    const topParas = doc.body.paragraphs;
    topParas.load("items,text");
    await context.sync();
    const topText = topParas.items
      .slice(0, 15)
      .map((p) => p.text || "")
      .join(" ")
      .toUpperCase();
    if (isCoverTextMarker(topText)) {
      coverSectionCount = 1;
    }
  }

  return {
    sections: sections.items,
    coverTables,
    coverParaCounts,
    hasCoverTables: coverTables.length > 0,
    hasCoverSection: coverSectionCount > 0,
    coverSectionCount,
    needsSectionSplitBetweenCovers,
    needsSectionSplitAfterLastCover,
    startIdx: coverSectionCount
  };
}

async function ensureCoverSectionsSplit(context, doc) {
  let state = await inspectCoverState(context, doc);
  if (!state.hasCoverTables) return state;

  // Luôn tách Section sau bảng bìa cuối cùng nếu chưa có Section Break (Word.Table dùng getRange().insertBreak)
  if (state.sections.length === 1 || state.needsSectionSplitAfterLastCover) {
    const lastCoverTbl = state.coverTables[state.coverTables.length - 1];
    lastCoverTbl.getRange().insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.after);
    await context.sync();
    state = await inspectCoverState(context, doc);
  }

  // Trường hợp có 2 bảng bìa trong cùng 1 Section -> tách thành 2 Section (Section 0: Bìa chính, Section 1: Phụ bìa)
  if (state.coverTables.length === 2 && state.needsSectionSplitBetweenCovers) {
    const allParas = doc.body.paragraphs;
    allParas.load("items,text");
    await context.sync();
    const betweenIdx = state.coverParaCounts[0];
    const betweenPara = allParas.items[betweenIdx];
    if (betweenPara && (betweenPara.text || "").trim() === "") {
      betweenPara.delete();
      await context.sync();
    }
    state.coverTables[0].getRange().insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.after);
    await context.sync();
    state = await inspectCoverState(context, doc);
  }

  return state;
}

async function getContentStartSectionIndex(context, doc) {
  const state = await inspectCoverState(context, doc);
  return state.startIdx;
}

function hideCoverSectionPageNumbers(sec) {
  try {
    sec.pageSetup.differentFirstPageHeaderFooter = true;
  } catch (e) {}
  for (const t of [Word.HeaderFooterType.firstPage, Word.HeaderFooterType.evenPages]) {
    if (!t) continue;
    try { sec.getHeader(t).clear(); } catch (e) {}
    try { sec.getFooter(t).clear(); } catch (e) {}
  }
}

function clearAllSectionHeadersFooters(sec) {
  const hfTypes = [
    Word.HeaderFooterType.primary,
    Word.HeaderFooterType.firstPage,
    Word.HeaderFooterType.evenPages
  ];
  try {
    sec.pageSetup.differentFirstPageHeaderFooter = false;
  } catch (e) {}
  for (const t of hfTypes) {
    if (!t) continue;
    try { sec.getHeader(t).clear(); } catch (e) {}
    try { sec.getFooter(t).clear(); } catch (e) {}
  }
}

function unlinkSectionHeadersFooters(sec) {
  const hfTypes = [
    Word.HeaderFooterType.primary,
    Word.HeaderFooterType.firstPage,
    Word.HeaderFooterType.evenPages
  ];
  for (const t of hfTypes) {
    if (!t) continue;
    try { sec.getHeader(t).isLinkedToPrevious = false; } catch (e) {}
    try { sec.getFooter(t).isLinkedToPrevious = false; } catch (e) {}
  }
}

async function loadContentParagraphs(context, doc, props = "items,text,style,styleBuiltIn") {
  const state = await inspectCoverState(context, doc);
  const allParas = doc.body.paragraphs;
  allParas.load(props);

  let skipCount = 0;
  const coverCellParas = [];
  if (state.coverTables.length > 0) {
    for (const tbl of state.coverTables) {
      const pCol = tbl.getCell(0, 0).body.paragraphs;
      pCol.load("items");
      coverCellParas.push(pCol);
    }
  }
  await context.sync();

  if (coverCellParas.length > 0) {
    for (const col of coverCellParas) {
      skipCount += col.items.length;
    }
    // Bỏ qua thêm đoạn ngắt trang giữa 2 bìa & đoạn trống cuối section bìa
    skipCount += state.coverTables.length;
  }

  const paragraphs = allParas.items.slice(skipCount);
  return {
    paragraphs,
    sections: state.sections,
    startIdx: state.startIdx,
    coverTableCount: state.coverTables.length
  };
}

function isTocParagraph(p) {
  const builtIn = (p.styleBuiltIn ? p.styleBuiltIn.toString() : "").toLowerCase();
  const styleName = (p.style ? p.style.toString() : "").toLowerCase();
  const txt = (p.text || "").trim();
  if (builtIn.includes("toc") || builtIn.includes("tableoffigures")) return true;
  if (styleName.includes("toc") || styleName.includes("mục lục") || styleName.includes("mucluc") || styleName.includes("table of contents") || styleName.includes("table of figures")) return true;
  if (/\t\s*(?:\d+|[ivxlcdm]+)\s*$/i.test(txt)) return true;
  if (/\.{2,}\s*(?:\d+|[ivxlcdm]+)\s*$/i.test(txt)) return true;
  return false;
}

function isHeadingParagraph(p) {
  const builtIn = (p.styleBuiltIn ? p.styleBuiltIn.toString() : "").toLowerCase();
  const styleName = (p.style ? p.style.toString() : "").toLowerCase();
  return builtIn.startsWith("heading") || styleName.startsWith("heading");
}

function isCaptionOrTitleParagraph(p) {
  const txt = (p.text || "").trim();
  if (/^(Bảng|Hình|Biểu đồ|Sơ đồ|Figure|Table)\s+\d+(?:\.\d+)*\s*[:.\-–—]?/i.test(txt)) return true;
  if (/^(Nguồn|Source)\s*[:.]/i.test(txt) && txt.length <= 260) return true;
  if (/^(MỤC LỤC|LỜI CẢM ƠN|LỜI CAM ĐOAN|TÓM TẮT|ABSTRACT|LỜI MỞ ĐẦU|MỞ ĐẦU|KẾT LUẬN|DANH MỤC|TÀI LIỆU THAM KHẢO|REFERENCES|PHỤ LỤC|APPENDIX)\b/i.test(txt) && txt.length <= 80) {
    return true;
  }
  return false;
}

// =========================================================================
// CHUẨN HÓA TÀI LIỆU CHÍNH
// =========================================================================
async function applySelectedStandard() {
  try {
    saveUiState();
    showStatus("⏳ Bước 1/5: Đang nhận diện quy chuẩn & dọn khoảng trắng...", 0);

    const presetSel = document.getElementById("presetSelect");
    if (presetSel && presetSel.value === "auto_detect") {
      const detectedKey = await detectDocumentPreset();
      selectPreset(detectedKey);
    }

    if (document.getElementById("optAutoClean")?.checked) {
      await runSilentClean();
    }

    showStatus("⏳ Bước 2/5: Đang chuẩn hóa font, cỡ chữ, giãn dòng & căn lề...", 0);
    await Word.run(async (context) => {
      const fontFamily = document.getElementById("fontFamily").value;
      const fontSize = parseFloat(document.getElementById("fontSize").value);
      const lineMult = parseFloat(document.getElementById("lineSpacing").value);
      const before = parseFloat(document.getElementById("spaceBefore").value);
      const after = parseFloat(document.getElementById("spaceAfter").value);
      const indent = parseFloat(document.getElementById("firstIndent").value);
      const mTop = parseFloat(document.getElementById("mTop").value);
      const mBottom = parseFloat(document.getElementById("mBottom").value);
      const mLeft = parseFloat(document.getElementById("mLeft").value);
      const mRight = parseFloat(document.getElementById("mRight").value);
      const align = document.getElementById("alignment").value;

      const { paragraphs, sections, startIdx } = await loadContentParagraphs(
        context,
        context.document,
        "items,text,style,styleBuiltIn"
      );

      let hasTableCheck = false;
      let hasPicCheck = false;
      try {
        if (typeof Office !== "undefined" && Office.context?.requirements?.isSetSupported("WordApi", "1.3")) {
          paragraphs.forEach((p) => p.parentTableOrNullObject.load("isNullObject"));
          hasTableCheck = true;
        }
        paragraphs.forEach((p) => p.inlinePictures.load("items"));
        hasPicCheck = true;
        await context.sync();
      } catch (e) {
        hasTableCheck = false;
        hasPicCheck = false;
      }

      for (let idx = startIdx; idx < sections.length; idx++) {
        const sec = sections[idx];
        sec.pageSetup.paperSize = Word.PaperSize.a4;
        sec.pageSetup.topMargin = cmToPt(mTop);
        sec.pageSetup.bottomMargin = cmToPt(mBottom);
        sec.pageSetup.leftMargin = cmToPt(mLeft);
        sec.pageSetup.rightMargin = cmToPt(mRight);
      }

      paragraphs.forEach((p) => {
        p.font.name = fontFamily;
        if (isHeadingParagraph(p) || isTocParagraph(p)) return;
        const inTable = hasTableCheck && p.parentTableOrNullObject && !p.parentTableOrNullObject.isNullObject;
        if (inTable) return;
        if (FRONT_MATTER_TITLE_REGEX.test((p.text || "").trim())) return;

        const hasInlineImg = hasPicCheck && p.inlinePictures && p.inlinePictures.items && p.inlinePictures.items.length > 0;
        if (hasInlineImg) {
          p.firstLineIndent = 0;
          p.leftIndent = 0;
          p.rightIndent = 0;
          p.alignment = Word.Alignment.centered;
          p.spaceBefore = 6;
          p.spaceAfter = 4;
          return;
        }

        p.font.size = fontSize;
        p.lineSpacing = fontSize * lineMult;
        p.spaceBefore = before;
        p.spaceAfter = after;
        if (!isCaptionOrTitleParagraph(p)) {
          p.firstLineIndent = cmToPt(indent);
          p.alignment = align === "Justified" ? Word.Alignment.justified : Word.Alignment.left;
        } else if (/^(Nguồn|Source)\s*[:.]/i.test((p.text || "").trim())) {
          p.firstLineIndent = 0;
        }
      });

      await context.sync();
    });

    const pagePosV22 = document.getElementById("pagePosV22")?.value || "keep";
    if (document.getElementById("optPageNumber")?.checked) {
      showStatus("⏳ Bước 3/5: Đang đánh số trang...", 0);
      const overridePos = pagePosV22 !== "keep" ? pagePosV22.replace("-", "_") : null;
      await applyPageNumbersOnly(true, overridePos);
    }

    await Word.run(async (context) => {
      const doc = context.document;
      const { font: activeFont, size: activeSize } = getActiveFontAndSize();

      const optCleanAiWeb = document.getElementById("optCleanAiWeb")?.checked;
      const optRomanPages = document.getElementById("optRomanPages")?.checked;
      const optAutoCaption = document.getElementById("optAutoCaption")?.checked;
      const optFitMedia = document.getElementById("optFitMedia")?.checked;
      const optKeepLandscape = document.getElementById("optKeepLandscape")?.checked;

      showStatus("⏳ Bước 4/5: Đang xử lý nâng cao (AI/Web, ảnh/bảng, chú thích)...", 0);
      if (optCleanAiWeb) await cleanAiAndWebTraces(context, doc, activeFont, activeSize);
      if (optFitMedia) await fitImagesAndTablesSafe(context, doc, !!optKeepLandscape);
      if (optAutoCaption) await autoGenerateCaptions(context, doc);
      if (optRomanPages) await applyRomanHeaderFooterBeforeChapter1(context, doc);

      const optAutoToc = document.getElementById("optAutoToc")?.checked;
      const optBoldCaptionLabel = document.getElementById("optBoldCaptionLabel")?.checked;
      const optItalicCaptionDesc = document.getElementById("optItalicCaptionDesc")?.checked;
      const optRefHanging = document.getElementById("optRefHanging")?.checked;
      const optCheckFrontOrder = document.getElementById("optCheckFrontOrder")?.checked;

      const hSizes = {
        h1: parseFloat(document.getElementById("sizeH1")?.value) || 14,
        h2: parseFloat(document.getElementById("sizeH2")?.value) || 14,
        h3: parseFloat(document.getElementById("sizeH3")?.value) || 13,
        cap: parseFloat(document.getElementById("sizeCaption")?.value) || 12
      };

      showStatus("⏳ Bước 5/5: Đang chuẩn hóa Heading, Mục lục & trích dẫn...", 0);
      await applyHeadingAndCaptionSizes(context, doc, activeFont, hSizes, optBoldCaptionLabel, optItalicCaptionDesc);

      if (optKeepLandscape) await fitLandscapeAwareMedia(context, doc);
      if (optRefHanging) await formatReferencesHangingIndent(context, doc);

      const citationStyle = document.getElementById("citationStyleSelect")?.value || "apa7";
      const tocDepth = document.getElementById("tocDepthSelect")?.value || "1-4";
      const optCleanRefQuotes = document.getElementById("optCleanRefQuotes")?.checked;

      if (optAutoToc) await insertOrUpdateAcademicToc(context, doc, tocDepth);
      if (optCheckFrontOrder) await checkFrontMatterOrderNotice(context, doc);

      await applyCitationAndTocV22(context, doc, citationStyle, tocDepth, optCleanRefQuotes, {
        skipToc: true,
        applyIndent: !!optRefHanging
      });
      if (!document.getElementById("optPageNumber")?.checked && pagePosV22 !== "keep") {
        await applyPageNumberPositionOOXML(context, doc, pagePosV22);
      }

      await context.sync();
    });

    showStatus("✅ Đã chuẩn hóa tài liệu hoàn tất!");
  } catch (err) {
    showStatus("❌ Lỗi [v3.8]: " + (err?.message || err), 10000);
  }
}

// =========================================================================
// ĐÁNH SỐ TRANG
// =========================================================================
async function applyPageNumbersOnly(silent = false, overridePos = null) {
  try {
    await Word.run(async (context) => {
      const doc = context.document;
      const pagePosV22 = document.getElementById("pagePosV22")?.value || "keep";
      const pos = overridePos || (pagePosV22 !== "keep" ? pagePosV22.replace("-", "_") : document.getElementById("pageNumPos").value);
      const fontFamily = document.getElementById("fontFamily").value;
      const presetKey = document.getElementById("presetSelect").value;
      const hideFirst = presetKey === "apa7" || presetKey === "tap_chi_ld" || presetKey === "ieee" ? false : true;

      const state = await ensureCoverSectionsSplit(context, doc);
      const sections = state.sections;
      const startIdx = state.startIdx;

      for (let i = startIdx; i < sections.length; i++) {
        const sec = sections[i];
        sec.pageSetup.differentFirstPageHeaderFooter = (i === 0) ? hideFirst : false;

        const header = sec.getHeader(Word.HeaderFooterType.primary);
        const footer = sec.getFooter(Word.HeaderFooterType.primary);
        header.clear();
        footer.clear();

        let targetContainer = footer;
        let align = Word.Alignment.centered;
        if (pos === "bottom_right") {
          targetContainer = footer;
          align = Word.Alignment.right;
        } else if (pos === "top_center") {
          targetContainer = header;
          align = Word.Alignment.centered;
        } else if (pos === "top_right") {
          targetContainer = header;
          align = Word.Alignment.right;
        }

        const p = targetContainer.insertParagraph("", Word.InsertLocation.start);
        p.alignment = align;
        p.font.name = fontFamily;
        p.font.size = 12;
        if (typeof p.insertField === "function") {
          p.insertField(Word.InsertLocation.end, Word.FieldType.page);
        } else {
          const pageOoxml = '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:fldSimple w:instr="PAGE"/></w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>';
          p.insertOoxml(pageOoxml, Word.InsertLocation.end);
        }
      }

      // Khóa ẩn số trang trên tất cả Section bìa bằng differentFirstPageHeaderFooter = true + xóa firstPage
      // (Office.js không hỗ trợ LinkToPrevious, nên dùng firstPage riêng cho mỗi trang bìa 1 trang)
      for (let c = 0; c < startIdx; c++) {
        hideCoverSectionPageNumbers(sections[c]);
      }

      await context.sync();
      if (!silent) {
        showStatus(
          startIdx > 0
            ? "✅ Đã đánh số trang tự động (đã ẩn số trang ở 2 trang bìa)!"
            : "✅ Đã cập nhật đánh số trang tự động!"
        );
      }
    });
  } catch (err) {
    if (!silent) showStatus("❌ Lỗi đánh số trang: " + (err?.message || err), 6000);
    else throw err;
  }
}

// =========================================================================
// TAB DỌN DẸP
// =========================================================================
async function runSilentClean() {
  await Word.run(async (context) => {
    const results = context.document.body.search("  ", { matchWildcards: false });
    results.load("items");
    await context.sync();
    let iter = 0;
    while (results.items.length > 0 && iter < 20) {
      iter++;
      results.items.forEach((item) => item.insertText(" ", Word.InsertLocation.replace));
      await context.sync();
      const next = context.document.body.search("  ", { matchWildcards: false });
      next.load("items");
      await context.sync();
      if (next.items.length === 0) break;
      results.items = next.items;
    }

    const puncts = [".", ",", ";", ":", "!", "?"];
    for (const p of puncts) {
      const badSpace = context.document.body.search(" " + p, { matchWildcards: false });
      badSpace.load("items");
      await context.sync();
      badSpace.items.forEach((item) => item.insertText(p, Word.InsertLocation.replace));
      await context.sync();
    }
  });
}

async function removeDoubleSpaces() {
  try {
    await runSilentClean();
    showStatus("✅ Đã xóa khoảng trắng kép & lỗi dấu câu!");
  } catch (err) {
    showStatus("❌ Lỗi dọn khoảng trắng: " + (err?.message || err), 6000);
  }
}

async function removeEmptyLines() {
  try {
    await Word.run(async (context) => {
      const { paragraphs } = await loadContentParagraphs(context, context.document, "items,text");
      const emptyCandidates = [];
      for (let i = paragraphs.length - 2; i >= 0; i--) {
        if ((paragraphs[i].text || "").trim() === "") {
          emptyCandidates.push(paragraphs[i]);
        }
      }

      if (emptyCandidates.length === 0) {
        showStatus("✅ Không có dòng trống thừa nào!");
        return;
      }

      const ooxmlResults = [];
      for (const p of emptyCandidates) {
        p.inlinePictures.load("items");
        ooxmlResults.push({ p, ooxml: p.getOoxml() });
      }
      await context.sync();

      let count = 0;
      for (const item of ooxmlResults) {
        const hasImage = item.p.inlinePictures && item.p.inlinePictures.items.length > 0;
        const xml = item.ooxml.value || "";
        const hasSpecial = /<w:(br|sectPr|drawing|pict|fldSimple|fldChar|instrText|hyperlink|sdt|sym|object|tbl)\b/i.test(xml);
        if (!hasImage && !hasSpecial) {
          item.p.delete();
          count++;
        }
      }
      await context.sync();
      showStatus(`✅ Đã xóa ${count} dòng trống thừa (bảo toàn ảnh & ngắt trang)!`);
    });
  } catch (err) {
    showStatus("❌ Lỗi xóa dòng trống: " + (err?.message || err), 6000);
  }
}

async function fixPunctuationSpaces() {
  try {
    await Word.run(async (context) => {
      const puncts = [".", ",", ";", ":", "!", "?"];
      for (const p of puncts) {
        const badSpace = context.document.body.search(" " + p, { matchWildcards: false });
        badSpace.load("items");
        await context.sync();
        badSpace.items.forEach((item) => item.insertText(p, Word.InsertLocation.replace));
        await context.sync();
      }
      showStatus("✅ Đã chuẩn hóa khoảng trắng dấu câu!");
    });
  } catch (err) {
    showStatus("❌ Lỗi sửa dấu câu: " + (err?.message || err), 6000);
  }
}

async function softBreakToParagraph() {
  try {
    await Word.run(async (context) => {
      let count = 0;
      for (const token of ["^l", "\v"]) {
        const breaks = context.document.body.search(token, { matchWildcards: false });
        breaks.load("items");
        await context.sync();
        if (breaks.items.length > 0) {
          count += breaks.items.length;
          breaks.items.forEach((b) => b.insertText("\r", Word.InsertLocation.replace));
          await context.sync();
        }
      }
      showStatus(`✅ Đã chuyển ${count} ngắt dòng (Shift+Enter) thành Enter!`);
    });
  } catch (err) {
    showStatus("❌ Lỗi chuyển Shift+Enter: " + (err?.message || err), 6000);
  }
}

async function cleanAllErrors() {
  try {
    showStatus("⏳ Đang dọn dẹp toàn bộ lỗi...", 0);
    await softBreakToParagraph();
    await runSilentClean();
    await removeEmptyLines();
    try {
      const { font: activeFont, size: activeSize } = getActiveFontAndSize();
      await Word.run(async (context) => {
        const doc = context.document;
        const bodyOoxml = doc.body.getOoxml();
        await context.sync();
        const res = patchTocStylesAndFieldsOoxml(bodyOoxml.value, {
          fontFamily: activeFont,
          fontSizePt: activeSize,
          replaceMode: "repair_only"
        });
        if (res.changed) {
          doc.body.insertOoxml(res.xml, Word.InsertLocation.replace);
          await context.sync();
        }
      });
    } catch (tocRepairErr) {}
    showStatus("✅ Hoàn tất dọn dẹp toàn bộ văn bản!");
  } catch (err) {
    showStatus("❌ Lỗi dọn dẹp: " + (err?.message || err), 6000);
  }
}

async function changeCase(mode) {
  try {
    await Word.run(async (context) => {
      const range = context.document.getSelection();
      range.load("text");
      await context.sync();
      let txt = range.text;
      if (!txt) {
        showStatus("⚠️ Hãy bôi đen đoạn văn bản cần chuyển đổi trước!");
        return;
      }
      if (mode === "UPPER") txt = txt.toUpperCase();
      else if (mode === "LOWER") txt = txt.toLowerCase();
      else if (mode === "TITLE") {
        txt = txt.toLowerCase().replace(/(^|[\s"“'(])(\p{L})/gu, (m, prefix, ch) => prefix + ch.toUpperCase());
      } else if (mode === "SENTENCE") {
        txt = txt.toLowerCase().replace(/(^\s*|\n\s*|[.!?…]\s+)(\p{L})/gu, (m, prefix, ch) => prefix + ch.toUpperCase());
      }
      range.insertText(txt, Word.InsertLocation.replace);
      await context.sync();
      showStatus("✅ Đã chuyển đổi kiểu chữ!");
    });
  } catch (err) {
    showStatus("❌ Lỗi chuyển đổi chữ: " + (err?.message || err), 6000);
  }
}

// =========================================================================
// HEADING & XOAY HƯỚNG GIẤY
// =========================================================================
function applyHeadingProperties(p, level, textUpperForH1 = false) {
  const builtInMap = {
    1: Word.BuiltInStyleName.heading1,
    2: Word.BuiltInStyleName.heading2,
    3: Word.BuiltInStyleName.heading3,
    4: Word.BuiltInStyleName.heading4
  };
  const h1Size = parseFloat(document.getElementById("sizeH1")?.value) || 14;
  const h2Size = parseFloat(document.getElementById("sizeH2")?.value) || 14;
  const h3Size = parseFloat(document.getElementById("sizeH3")?.value) || 13;
  const sizeMap = { 1: h1Size, 2: h2Size, 3: h3Size, 4: h3Size };

  // Gán style built-in trước, sau đó mới ép Times New Roman & màu đen #000000
  if (builtInMap[level]) {
    p.styleBuiltIn = builtInMap[level];
  } else {
    p.style = `Heading ${level}`;
  }

  if (level === 1 && textUpperForH1) {
    p.insertText((p.text || "").toUpperCase(), Word.InsertLocation.replace);
  }

  const targetSize = sizeMap[level] || 13;
  const isBold = level === 1 || level === 2 || level === 3;
  const isItalic = level === 3 || level === 4;

  p.firstLineIndent = 0;
  p.spaceBefore = 6;
  p.spaceAfter = 6;
  p.alignment = level === 1 ? Word.Alignment.centered : Word.Alignment.left;

  for (const fontObj of [p.font, p.getRange().font]) {
    fontObj.name = "Times New Roman";
    fontObj.color = "#000000";
    fontObj.size = targetSize;
    fontObj.bold = isBold;
    fontObj.italic = isItalic;
  }
}

async function applyHeadingStyle(level) {
  try {
    await Word.run(async (context) => {
      const range = context.document.getSelection();
      const paragraphs = range.paragraphs;
      paragraphs.load("items,text");
      await context.sync();

      if (paragraphs.items.length === 0) {
        showStatus("⚠️ Hãy đặt con trỏ hoặc bôi đen đoạn cần gán Heading!", 4000);
        return;
      }

      paragraphs.items.forEach((p) => applyHeadingProperties(p, level, level === 1));
      await context.sync();
      const msg = `✅ Đã gán Heading ${level} (Times New Roman, màu đen)!`;
      showStatus(msg);
      showBoxStatus("statusToc", msg);
    });
  } catch (err) {
    const errMsg = "❌ Lỗi gán Heading: " + (err?.message || err);
    showStatus(errMsg, 6000);
    showBoxStatus("statusToc", errMsg, true);
  }
}

async function applyHeadingQuick(level) {
  try {
    await Word.run(async (context) => {
      const sel = context.document.getSelection();
      const paras = sel.paragraphs;
      paras.load("items,text");
      await context.sync();

      if (paras.items.length === 0) {
        showStatus("⚠️ Hãy đặt con trỏ hoặc bôi đen đoạn cần gán Heading!", 4000);
        return;
      }

      for (const p of paras.items) {
        applyHeadingProperties(p, level, false);
      }
      await context.sync();
      const msg = `✅ Đã gán Heading ${level} (Times New Roman, màu đen) cho vùng chọn!`;
      showStatus(msg);
      showBoxStatus("statusToc", msg);
    });
  } catch (err) {
    const errMsg = "❌ Lỗi gán Heading: " + (err?.message || err);
    showStatus(errMsg, 4000);
    showBoxStatus("statusToc", errMsg, true);
  }
}

async function insertLandscapeSection() {
  try {
    await Word.run(async (context) => {
      const range = context.document.getSelection();
      range.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.after);
      await context.sync();
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();
      sections.items[sections.items.length - 1].pageSetup.orientation = Word.PageOrientation.landscape;
      await context.sync();
      showStatus("✅ Đã tạo trang mới hướng Ngang (Landscape)!");
    });
  } catch (err) {
    showStatus("❌ Lỗi ngắt trang Ngang: " + (err?.message || err), 6000);
  }
}

async function insertPortraitSection() {
  try {
    await Word.run(async (context) => {
      const range = context.document.getSelection();
      range.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.after);
      await context.sync();
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();
      sections.items[sections.items.length - 1].pageSetup.orientation = Word.PageOrientation.portrait;
      await context.sync();
      showStatus("✅ Đã chuyển về trang hướng Dọc (Portrait)!");
    });
  } catch (err) {
    showStatus("❌ Lỗi ngắt trang Dọc: " + (err?.message || err), 6000);
  }
}

// =========================================================================
// V2.0 - NÂNG CAO & TỰ ĐỘNG HÓA
// =========================================================================
async function cleanAiAndWebTraces(context, doc, targetFont, targetSize) {
  const { paragraphs } = await loadContentParagraphs(context, doc, "items,text,style,styleBuiltIn");

  const batchSize = 40;
  for (let i = 0; i < paragraphs.length; i += batchSize) {
    const chunk = paragraphs.slice(i, i + batchSize);
    for (const p of chunk) {
      if (isTocParagraph(p)) continue;
      try {
        p.font.highlightColor = null;
        p.font.color = "#000000";
        p.font.name = targetFont;
        if (!isHeadingParagraph(p)) {
          p.font.size = targetSize;
        }
      } catch (e) {}
    }
    await context.sync();
  }

  const markdownPatterns = [
    { search: "**", replace: "" },
    { search: "__", replace: "" },
    { search: "`", replace: "" }
  ];

  for (const item of markdownPatterns) {
    const results = doc.body.search(item.search, { matchCase: false, matchWholeWord: false });
    results.load("items");
    await context.sync();
    for (const r of results.items) {
      r.insertText(item.replace, Word.InsertLocation.replace);
    }
    await context.sync();
  }
}

async function fitImagesAndTablesSafe(context, doc, keepLandscape = true) {
  const MAX_PORTRAIT_PT = 15.5 * 28.3465;
  const MAX_LANDSCAPE_PT = 24.5 * 28.3465;

  let hasLandscapeSection = false;
  try {
    const sections = doc.sections;
    sections.load("items");
    await context.sync();
    sections.items.forEach((sec) => sec.load("pageSetup"));
    await context.sync();
    hasLandscapeSection = sections.items.some(
      (sec) => sec.pageSetup && sec.pageSetup.orientation === Word.PageOrientation.landscape
    );
  } catch (e) {}

  let state = { coverTables: [] };
  try {
    state = await inspectCoverState(context, doc);
  } catch (e) {}

  const stats = { totalPics: 0, centeredPics: 0, resizedPics: 0, resizedTables: 0 };

  try {
    let coverPicCount = 0;
    if (state.coverTables.length > 0) {
      try {
        const coverPicCols = state.coverTables.map((tbl) => {
          const col = tbl.getRange().inlinePictures;
          col.load("items");
          return col;
        });
        await context.sync();
        coverPicCount = coverPicCols.reduce((sum, c) => sum + c.items.length, 0);
      } catch (coverPicErr) {
        coverPicCount = 0;
      }
    }

    const inlinePics = doc.body.inlinePictures;
    inlinePics.load("items, width, height");
    await context.sync();

    const targetPics = inlinePics.items.slice(coverPicCount);
    stats.totalPics = targetPics.length;
    const picMeta = targetPics.map((pic) => {
      const p = pic.paragraph;
      p.load("text, alignment, firstLineIndent, leftIndent, rightIndent");
      return { pic, p };
    });
    if (picMeta.length > 0) await context.sync();

    for (const { pic, p } of picMeta) {
      const maxW = keepLandscape && hasLandscapeSection && pic.width > 16.5 * 28.3465
        ? MAX_LANDSCAPE_PT
        : MAX_PORTRAIT_PT;
      if (pic.width > maxW) {
        const ratio = pic.height && pic.width ? pic.height / pic.width : 0.65;
        pic.width = maxW;
        pic.height = Math.round(maxW * ratio);
        stats.resizedPics++;
      }

      try {
        const pTxt = (p.text || "").trim();
        const needsFix =
          p.alignment !== Word.Alignment.centered ||
          Math.abs(p.firstLineIndent || 0) > 0.5 ||
          Math.abs(p.leftIndent || 0) > 0.5 ||
          Math.abs(p.rightIndent || 0) > 0.5;
        if (needsFix || pTxt === "") {
          p.firstLineIndent = 0;
          p.leftIndent = 0;
          p.rightIndent = 0;
          p.alignment = Word.Alignment.centered;
          if (pTxt === "") {
            p.spaceBefore = 6;
            p.spaceAfter = 4;
          }
          if (needsFix) stats.centeredPics++;
        }
      } catch (pErr) {}
    }
    if (picMeta.length > 0) await context.sync();
  } catch (e) {}

  try {
    const tables = doc.body.tables;
    tables.load("items, width");
    await context.sync();

    const skipTables = state.coverTables.length;
    for (let i = skipTables; i < tables.items.length; i++) {
      const tbl = tables.items[i];
      const maxW = keepLandscape && tbl.width > 16.5 * 28.3465 ? MAX_LANDSCAPE_PT : MAX_PORTRAIT_PT;
      if (tbl.width > maxW) {
        tbl.width = maxW;
        stats.resizedTables++;
      }
    }
    await context.sync();
  } catch (e) {}

  return stats;
}

async function autoGenerateCaptions(context, doc) {
  const { paragraphs } = await loadContentParagraphs(context, doc, "items,text,style,styleBuiltIn");

  let chapterNum = 1;
  let figIndex = 0;
  let tblIndex = 0;

  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    if (isTocParagraph(p)) continue;
    const txt = (p.text || "").trim();

    const chapMatch = txt.match(/^(CHƯƠNG|CHUONG|CHAPTER)\s+(\d+)/i);
    if (chapMatch) {
      chapterNum = parseInt(chapMatch[2], 10) || chapterNum;
      figIndex = 0;
      tblIndex = 0;
    }

    if (/^(Hình|Bảng)\s*:/i.test(txt)) {
      if (/^Hình/i.test(txt)) {
        figIndex += 1;
        p.insertText(`Hình ${chapterNum}.${figIndex}`, Word.InsertLocation.start);
      } else {
        tblIndex += 1;
        p.insertText(`Bảng ${chapterNum}.${tblIndex}`, Word.InsertLocation.start);
      }
    }
  }
  await context.sync();
}

async function applyRomanHeaderFooterBeforeChapter1(context, doc) {
  const paragraphs = doc.body.paragraphs;
  paragraphs.load("items, text");
  await context.sync();

  let chapter1Index = -1;
  for (let i = 0; i < paragraphs.items.length; i++) {
    const t = (paragraphs.items[i].text || "").trim();
    if (/^(CHƯƠNG|CHUONG|CHAPTER)\s+1\b/i.test(t)) {
      chapter1Index = i;
      break;
    }
  }

  let createdNewSection = false;
  if (chapter1Index > 0) {
    try {
      paragraphs.items[chapter1Index].insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.before);
      await context.sync();
      createdNewSection = true;
    } catch (e) {}
  }

  try {
    const startIdx = await getContentStartSectionIndex(context, doc);
    const sections = doc.sections;
    sections.load("items");
    await context.sync();

    const targetSec = sections.items[startIdx] || sections.items[0];
    if (!targetSec) return;

    if (createdNewSection && sections.items[startIdx + 1]) {
      try {
        sections.items[startIdx + 1].getHeader(Word.HeaderFooterType.primary).isLinkedToPrevious = false;
        sections.items[startIdx + 1].getFooter(Word.HeaderFooterType.primary).isLinkedToPrevious = false;
      } catch (e) {}
    }

    const header = targetSec.getHeader(Word.HeaderFooterType.primary);
    const footer = targetSec.getFooter(Word.HeaderFooterType.primary);
    header.clear();
    footer.clear();
    const ooxmlRomanPage =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
      '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships></pkg:xmlData></pkg:part>' +
      '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
      '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
      '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:fldSimple w:instr="PAGE \\* roman"/></w:p>' +
      '</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>';
    footer.insertOoxml(ooxmlRomanPage, Word.InsertLocation.end);
    for (let c = 0; c < startIdx; c++) {
      hideCoverSectionPageNumbers(sections.items[c]);
    }
    await context.sync();
  } catch (e) {}
}

// =========================================================================
// V2.1 - CỠ CHỮ ĐỀ MỤC & HỌC THUẬT
// =========================================================================
function isLikelyNumberedHeading(txt, level) {
  if (!txt || txt.length > 140) return false;
  const unitAfterNum = /^(?:%|triệu|tỷ|nghìn|ngàn|trăm|usd|vnd|đồng|cm|mm|km|kg|g|lần|năm|tháng|ngày|tuần|giờ|phút|giây)(?:\s|$|[.,;:!?])/i;
  if (level === 3) {
    const m = txt.match(/^([1-9]\d?\.[1-9]\d?\.[1-9]\d?)\.?\s+(.+)$/);
    if (!m) return false;
    return !unitAfterNum.test(m[2].trim());
  }
  if (level === 2) {
    const m = txt.match(/^([1-9]\d?\.[1-9]\d?)\.?\s+(.+)$/);
    if (!m) return false;
    return !unitAfterNum.test(m[2].trim());
  }
  return false;
}

async function applyHeadingAndCaptionSizes(context, doc, targetFont, hSizes, boldLabel, italicDesc) {
  const { paragraphs } = await loadContentParagraphs(context, doc, "items,text,style,styleBuiltIn");

  const batchSize = 40;
  for (let i = 0; i < paragraphs.length; i += batchSize) {
    const chunk = paragraphs.slice(i, i + batchSize);
    for (const p of chunk) {
      if (isTocParagraph(p)) continue;
      try {
        const st = (p.style || "").toLowerCase();
        const builtIn = (p.styleBuiltIn ? p.styleBuiltIn.toString() : "").toLowerCase();
        const txt = (p.text || "").trim();

        if (st.includes("heading 1") || builtIn === "heading1" || /^(CHƯƠNG|CHUONG|CHAPTER)\s+\d+/i.test(txt)) {
          p.font.name = targetFont || "Times New Roman";
          p.font.color = "#000000";
          p.font.size = hSizes.h1;
          p.font.bold = true;
        } else if (st.includes("heading 4") || builtIn === "heading4") {
          p.font.name = targetFont || "Times New Roman";
          p.font.color = "#000000";
          p.font.size = hSizes.h3;
          p.font.bold = false;
          p.font.italic = true;
        } else if (st.includes("heading 3") || builtIn === "heading3" || isLikelyNumberedHeading(txt, 3)) {
          p.font.name = targetFont || "Times New Roman";
          p.font.color = "#000000";
          p.font.size = hSizes.h3;
          p.font.bold = true;
        } else if (st.includes("heading 2") || builtIn === "heading2" || isLikelyNumberedHeading(txt, 2)) {
          p.font.name = targetFont || "Times New Roman";
          p.font.color = "#000000";
          p.font.size = hSizes.h2;
          p.font.bold = true;
        } else if (/^(Bảng|Hình|Figure|Table)\s+\d+(\.\d+)?\s*[:.]/i.test(txt)) {
          p.font.name = targetFont;
          p.font.size = hSizes.cap;
          if (italicDesc) p.font.italic = true;

          if (boldLabel) {
            const match = txt.match(/^(Bảng|Hình|Figure|Table)\s+\d+(\.\d+)?\s*[:.]?/i);
            if (match) {
              const found = p.search(match[0], { matchCase: false });
              found.load("items");
              await context.sync();
              if (found.items.length > 0) {
                found.items[0].font.bold = true;
                found.items[0].font.italic = false;
              }
            }
          }
        }
      } catch (e) {}
    }
    await context.sync();
  }
}

async function fitLandscapeAwareMedia(context, doc) {
  const MAX_PORTRAIT_PT = 15.5 * 28.3465;
  const MAX_LANDSCAPE_PT = 24.5 * 28.3465;

  let isLandscapeDoc = false;
  try {
    const sections = doc.sections;
    sections.load("items");
    await context.sync();
    sections.items.forEach((sec) => sec.load("pageSetup"));
    await context.sync();
    isLandscapeDoc = sections.items.some(
      (sec) => sec.pageSetup && sec.pageSetup.orientation === Word.PageOrientation.landscape
    );
  } catch (e) {}

  const limitPt = isLandscapeDoc ? MAX_LANDSCAPE_PT : MAX_PORTRAIT_PT;

  try {
    const state = await inspectCoverState(context, doc);
    const tables = doc.body.tables;
    tables.load("items, width");
    await context.sync();
    const skipTables = state.coverTables.length;
    for (let i = skipTables; i < tables.items.length; i++) {
      const tbl = tables.items[i];
      const targetMax = tbl.width > (16.5 * 28.3465) ? MAX_LANDSCAPE_PT : limitPt;
      if (tbl.width > targetMax) {
        tbl.width = targetMax;
      }
    }
    await context.sync();
  } catch (e) {}
}

async function formatReferencesHangingIndent(context, doc) {
  const { paragraphs } = await loadContentParagraphs(context, doc, "items,text,style,styleBuiltIn");

  let inRefSection = false;
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    const txt = (p.text || "").trim();

    if (/^(TÀI LIỆU THAM KHẢO|DANH MỤC TÀI LIỆU THAM KHẢO|REFERENCES)/i.test(txt)) {
      inRefSection = true;
      continue;
    }
    if (inRefSection && /^(PHỤ LỤC|APPENDIX)/i.test(txt)) break;

    if (inRefSection && txt.length > 10) {
      try {
        p.leftIndent = 36;
        p.firstLineIndent = -36;
        p.alignment = Word.Alignment.justified;
      } catch (e) {}
    }
  }
  await context.sync();
}

function buildTocFieldOoxml(depthStr = "1-4", fontFamily = "Times New Roman") {
  const safeDepth = depthStr === "1-3" ? "1-3" : "1-4";
  const font = fontFamily || "Times New Roman";
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
    '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships></pkg:xmlData></pkg:part>' +
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
    '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    '<w:p>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      `<w:r><w:instrText xml:space="preserve"> TOC \\o "${safeDepth}" \\h \\z \\u </w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      `<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:i/><w:color w:val="64748B"/><w:sz w:val="26"/></w:rPr>` +
      '<w:t>Nhấn chuột phải vào đây → chọn Update Field để hiển thị Mục lục</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
    '</w:p>' +
    '</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>'
  );
}

async function insertOrUpdateAcademicToc(context, doc, tocDepth = "1-4") {
  const depthStr = tocDepth === "1-3" ? "1-3" : "1-4";
  const paragraphs = doc.body.paragraphs;
  paragraphs.load("items, text, style, styleBuiltIn");
  await context.sync();

  let tocAnchorIndex = -1;
  let alreadyHasToc = false;

  for (let i = 0; i < paragraphs.items.length; i++) {
    const t = (paragraphs.items[i].text || "").trim();
    if (/^MỤC LỤC$/i.test(t)) {
      tocAnchorIndex = i;
      if (i + 1 < paragraphs.items.length) {
        const nextP = paragraphs.items[i + 1];
        if (isTocParagraph(nextP)) {
          alreadyHasToc = true;
        } else {
          try {
            const nextXml = nextP.getOoxml();
            await context.sync();
            if (/TOC\s+\\o/i.test(nextXml.value || "")) {
              alreadyHasToc = true;
            }
          } catch (e) {}
        }
      }
      break;
    }
  }

  if (tocAnchorIndex !== -1 && !alreadyHasToc) {
    try {
      const { font: activeFont } = getActiveFontAndSize();
      const tocHolder = paragraphs.items[tocAnchorIndex].insertParagraph("", Word.InsertLocation.after);
      tocHolder.getRange().insertOoxml(buildTocFieldOoxml(depthStr, activeFont), Word.InsertLocation.replace);
      await context.sync();
    } catch (e) {}
  } else if (tocAnchorIndex !== -1 && alreadyHasToc) {
    try {
      const { font: activeFont, size: activeSize } = getActiveFontAndSize();
      const bodyOoxml = doc.body.getOoxml();
      await context.sync();
      const res = patchTocStylesAndFieldsOoxml(bodyOoxml.value, {
        fontFamily: activeFont,
        fontSizePt: activeSize,
        replaceMode: "repair_only"
      });
      if (res.changed) {
        doc.body.insertOoxml(res.xml, Word.InsertLocation.replace);
        await context.sync();
      }
    } catch (e) {}
  }
}

async function checkFrontMatterOrderNotice(context, doc) {
  const paragraphs = doc.body.paragraphs;
  paragraphs.load("items, text");
  await context.sync();

  const orderKeys = [
    { key: "LỜI CAM ĐOAN", pos: -1 },
    { key: "LỜI CẢM ƠN", pos: -1 },
    { key: "TÓM TẮT", pos: -1 },
    { key: "MỤC LỤC", pos: -1 },
    { key: "DANH MỤC", pos: -1 },
    { key: "LỜI MỞ ĐẦU", pos: -1 }
  ];

  for (let i = 0; i < Math.min(paragraphs.items.length, 150); i++) {
    const t = (paragraphs.items[i].text || "").trim().toUpperCase();
    for (const item of orderKeys) {
      if (item.pos === -1 && t.startsWith(item.key)) {
        item.pos = i;
      }
    }
  }

  const found = orderKeys.filter((x) => x.pos !== -1);
  for (let i = 1; i < found.length; i++) {
    if (found[i].pos < found[i - 1].pos) {
      showStatus(`⚠️ Gợi ý thứ tự phần đầu: "${found[i].key}" nên đặt sau "${found[i - 1].key}".`, 6000);
      break;
    }
  }
}

// =========================================================================
// V2.2 - TRÍCH DẪN, TOC & VỊ TRÍ SỐ TRANG
// =========================================================================
async function applyCitationAndTocV22(context, doc, styleKey, tocDepth, cleanQuotes, opts = {}) {
  const skipToc = !!opts.skipToc;
  const applyIndent = opts.applyIndent !== false;

  if (!skipToc) {
    await insertOrUpdateAcademicToc(context, doc, tocDepth);
  }

  const paragraphs = doc.body.paragraphs;
  paragraphs.load("items, text");
  await context.sync();

  let inRef = false;
  const isNumberedStyle = (styleKey === "ieee" || styleKey === "tcvn7892" || styleKey === "gbt7714");

  for (let i = 0; i < paragraphs.items.length; i++) {
    const p = paragraphs.items[i];
    const txt = (p.text || "").trim();

    if (/^(TÀI LIỆU THAM KHẢO|DANH MỤC TÀI LIỆU THAM KHẢO|REFERENCES)/i.test(txt)) {
      inRef = true;
      continue;
    }
    if (inRef && /^(PHỤ LỤC|APPENDIX)/i.test(txt)) break;

    if (inRef && txt.length > 8) {
      try {
        if (applyIndent) {
          p.leftIndent = isNumberedStyle ? 24 : 36;
          p.firstLineIndent = isNumberedStyle ? -24 : -36;
          p.alignment = Word.Alignment.justified;
        }

        if (cleanQuotes && (txt.includes('"') || txt.includes("“") || txt.includes("”"))) {
          for (const q of ['"', "“", "”"]) {
            if (txt.includes(q)) {
              const foundQ = p.search(q, { matchWildcards: false });
              foundQ.load("items");
              await context.sync();
              foundQ.items.forEach((item) => item.insertText("", Word.InsertLocation.replace));
            }
          }
          await context.sync();
        }
      } catch (e) {}
    }
  }
  await context.sync();
}

async function applyPageNumberPositionOOXML(context, doc, posKey) {
  const normalized = posKey.replace("_", "-");
  const isTop = normalized.startsWith("top");
  const alignVal = normalized.endsWith("right") ? "right" : "center";

  const pageFieldOoxml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
    '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships></pkg:xmlData></pkg:part>' +
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
    '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    `<w:p><w:pPr><w:jc w:val="${alignVal}"/></w:pPr>` +
    '<w:fldSimple w:instr="PAGE"/>' +
    '</w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>';

  try {
    const state = await ensureCoverSectionsSplit(context, doc);
    const startSecIdx = state.startIdx;
    const sections = state.sections;

    for (let i = startSecIdx; i < sections.length; i++) {
      const sec = sections[i];
      sec.pageSetup.differentFirstPageHeaderFooter = false;

      const header = sec.getHeader(Word.HeaderFooterType.primary);
      const footer = sec.getFooter(Word.HeaderFooterType.primary);
      header.clear();
      footer.clear();

      const targetArea = isTop ? header : footer;
      targetArea.insertOoxml(pageFieldOoxml, Word.InsertLocation.end);
    }

    for (let c = 0; c < startSecIdx; c++) {
      hideCoverSectionPageNumbers(sections[c]);
    }
    await context.sync();
  } catch (e) {}
}

// =========================================================================
// 3 NÚT BẤM RIÊNG (NÂNG CAO / V2.1 / V2.2)
// =========================================================================
async function runAdvancedOnly() {
  try {
    const optCleanAiWeb = document.getElementById("optCleanAiWeb")?.checked;
    const optRomanPages = document.getElementById("optRomanPages")?.checked;
    const optAutoCaption = document.getElementById("optAutoCaption")?.checked;
    const optFitMedia = document.getElementById("optFitMedia")?.checked;
    const optKeepLandscape = document.getElementById("optKeepLandscape")?.checked;

    if (!optCleanAiWeb && !optRomanPages && !optAutoCaption && !optFitMedia) {
      showBoxStatus("statusAdv", "⚠️ Hãy tick ít nhất 1 mục trong Nâng cao & Tự động hóa trước khi bấm.", true);
      return;
    }

    const { font: activeFont, size: activeSize } = getActiveFontAndSize();
    showBoxStatus("statusAdv", "⏳ Đang xử lý Nâng cao & Tự động hóa...");

    await Word.run(async (context) => {
      const doc = context.document;
      if (optCleanAiWeb) await cleanAiAndWebTraces(context, doc, activeFont, activeSize);
      if (optFitMedia) await fitImagesAndTablesSafe(context, doc, !!optKeepLandscape);
      if (optAutoCaption) await autoGenerateCaptions(context, doc);
      if (optRomanPages) await applyRomanHeaderFooterBeforeChapter1(context, doc);
      await context.sync();
    });

    showBoxStatus("statusAdv", "✅ Đã chạy xong Nâng cao & Tự động hóa!");
  } catch (err) {
    showBoxStatus("statusAdv", "❌ Lỗi: " + (err?.message || err), true);
  }
}

async function runAcademicV21Only() {
  try {
    const optAutoToc = document.getElementById("optAutoToc")?.checked;
    const optKeepLandscape = document.getElementById("optKeepLandscape")?.checked;
    const optBoldCaptionLabel = document.getElementById("optBoldCaptionLabel")?.checked;
    const optItalicCaptionDesc = document.getElementById("optItalicCaptionDesc")?.checked;
    const optRefHanging = document.getElementById("optRefHanging")?.checked;
    const optCheckFrontOrder = document.getElementById("optCheckFrontOrder")?.checked;
    const tocDepth = document.getElementById("tocDepthSelect")?.value || "1-4";

    const { font: activeFont } = getActiveFontAndSize();
    const hSizes = {
      h1: parseFloat(document.getElementById("sizeH1")?.value) || 14,
      h2: parseFloat(document.getElementById("sizeH2")?.value) || 14,
      h3: parseFloat(document.getElementById("sizeH3")?.value) || 13,
      cap: parseFloat(document.getElementById("sizeCaption")?.value) || 12
    };

    showBoxStatus("statusV21", "⏳ Đang áp dụng V2.1...");

    await Word.run(async (context) => {
      const doc = context.document;
      await applyHeadingAndCaptionSizes(context, doc, activeFont, hSizes, optBoldCaptionLabel, optItalicCaptionDesc);
      if (optKeepLandscape) await fitLandscapeAwareMedia(context, doc);
      if (optRefHanging) await formatReferencesHangingIndent(context, doc);
      if (optAutoToc) await insertOrUpdateAcademicToc(context, doc, tocDepth);
      if (optCheckFrontOrder) await checkFrontMatterOrderNotice(context, doc);
      await context.sync();
    });

    showBoxStatus("statusV21", "✅ Đã áp dụng Cỡ chữ Đề mục & Học thuật (V2.1)!");
  } catch (err) {
    showBoxStatus("statusV21", "❌ Lỗi V2.1: " + (err?.message || err), true);
  }
}

async function runCitationV22Only() {
  try {
    const citationStyle = document.getElementById("citationStyleSelect")?.value || "apa7";
    const tocDepth = document.getElementById("tocDepthSelect")?.value || "1-4";
    const pagePosV22 = document.getElementById("pagePosV22")?.value || "keep";
    const optCleanRefQuotes = document.getElementById("optCleanRefQuotes")?.checked;

    showBoxStatus("statusV22", "⏳ Đang áp dụng V2.2...");

    await Word.run(async (context) => {
      const doc = context.document;
      await applyCitationAndTocV22(context, doc, citationStyle, tocDepth, optCleanRefQuotes, {
        skipToc: false,
        applyIndent: true
      });
      if (pagePosV22 !== "keep") {
        await applyPageNumberPositionOOXML(context, doc, pagePosV22);
      }
      await context.sync();
    });

    showBoxStatus("statusV22", "✅ Đã áp dụng Trích dẫn & Cấu trúc Mục lục (V2.2)!");
  } catch (err) {
    showBoxStatus("statusV22", "❌ Lỗi V2.2: " + (err?.message || err), true);
  }
}

// =========================================================================
// CHÈN BÌA CHÍNH & PHỤ BÌA UFM (SĐH) - CHUẨN MẪU, TÁCH SECTION ẨN SỐ TRANG
// =========================================================================
function toggleUfmCoverFields() {
  const docType = (document.getElementById("ufmDocType")?.value || "").toUpperCase();
  const isPostgradEssay = docType.includes("TIỂU LUẬN");
  const isLogoEssay = isPostgradEssay && docType.includes("LOGO");
  const isUndergrad = docType.includes("KHÓA LUẬN") || docType.includes("THỰC TẬP");

  const essayBox = document.getElementById("ufmEssayFields");
  if (essayBox) essayBox.style.display = isPostgradEssay ? "flex" : "none";

  const essayLogoExtra = document.getElementById("ufmEssayLogoExtra");
  if (essayLogoExtra) essayLogoExtra.style.display = isLogoEssay ? "flex" : "none";

  const unitEl = document.getElementById("ufmUnit");
  if (unitEl) {
    const curUnit = unitEl.value.trim().toUpperCase();
    if (isLogoEssay && (curUnit === "" || curUnit === "VIỆN CÔNG NGHỆ TÀI CHÍNH NGÂN HÀNG")) {
      unitEl.value = "VIỆN ĐÀO TẠO SAU ĐẠI HỌC";
    } else if (isPostgradEssay && !isLogoEssay && (curUnit === "" || curUnit === "VIỆN ĐÀO TẠO SAU ĐẠI HỌC")) {
      unitEl.value = "VIỆN CÔNG NGHỆ TÀI CHÍNH NGÂN HÀNG";
    }
  }

  const courseEl = document.getElementById("ufmCourse");
  if (courseEl) {
    courseEl.placeholder = isLogoEssay
      ? "Tên môn học (VD: KINH TẾ VĨ MÔ)"
      : "Nhập mỗi tên môn (VD: PHÂN TÍCH TÀI CHÍNH...)";
  }

  const ugBox = document.getElementById("ufmUndergradFields");
  if (ugBox) ugBox.style.display = !isPostgradEssay && isUndergrad ? "grid" : "none";

  const majorBox = document.getElementById("ufmThesisMajorFields");
  if (majorBox) majorBox.style.display = isPostgradEssay ? "none" : "flex";

  const authorEl = document.getElementById("ufmAuthor");
  const titleEl = document.getElementById("ufmTitle");
  const advisorEl = document.getElementById("ufmAdvisor");
  const btnEl = document.getElementById("btnInsertUfmCover");
  if (authorEl) {
    authorEl.placeholder = isLogoEssay
      ? "Học viên thực hiện (VD: NGUYỄN VĂN A)"
      : isPostgradEssay
        ? "<TÊN NHÓM HỌC VIÊN, lớp, mã học> (trống = giữ mẫu)"
        : "Họ và tên tác giả (VD: TRẦN VĂN MINH LONG)";
  }
  if (titleEl) {
    titleEl.placeholder = isLogoEssay
      ? "Chủ đề / Tên đề tài tiểu luận..."
      : isPostgradEssay
        ? "<TÊN TIỂU LUẬN> (trống = giữ mẫu tự điền sau)"
        : "Tên đề tài luận văn / khóa luận...";
  }
  if (advisorEl) {
    advisorEl.placeholder = isLogoEssay
      ? "Giảng viên hướng dẫn (VD: PGS. TS. NGUYỄN VĂN B)"
      : isPostgradEssay
        ? "Giảng viên bộ môn (VD: PGS. TS. PHẠM TIẾN ĐẠT)"
        : "Người hướng dẫn khoa học (VD: PGS. TS. Nguyễn Văn A)";
  }
  if (btnEl) {
    btnEl.textContent = isLogoEssay
      ? "📄 Chèn Bìa Tiểu luận SĐH UFM (Logo & Viền xanh)"
      : isPostgradEssay
        ? "📄 Chèn Bìa Tiểu luận SĐH UFM (1 bìa, ẩn số trang)"
        : "📄 Chèn Bìa chính + Phụ bìa UFM (Ẩn số trang bìa)";
  }
}

function buildUfmCoverPairOoxml(opts) {
  const {
    author, title, docType, major, track, majorCode, advisor, year,
    faculty = "", studentId = "", unit = "VIỆN CÔNG NGHỆ TÀI CHÍNH NGÂN HÀNG", course = "",
    essayStudentId = "", essayClass = "", essayMonth = "",
    mTop, mBottom, mLeft, mRight
  } = opts;

  const upperDocType = (docType || "").toUpperCase();
  const isPostgradEssay = upperDocType.includes("TIỂU LUẬN");
  const isLogoEssay = isPostgradEssay && upperDocType.includes("LOGO");
  const isUndergrad = upperDocType.includes("KHÓA LUẬN") || upperDocType.includes("THỰC TẬP");

  const escapeXml = (str) =>
    String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");

  // Quy đổi kích thước A4 (21.0 x 29.7 cm) sang twips (dxa: 1 cm = 566.9291 dxa)
  const CM_TO_DXA = 566.9291;
  const useCompactEssayMargins = isPostgradEssay && !isLogoEssay;
  const effTop = useCompactEssayMargins ? 2.2 : mTop;
  const effBottom = useCompactEssayMargins ? 2.2 : mBottom;
  const effLeft = useCompactEssayMargins ? 2.2 : mLeft;
  const effRight = useCompactEssayMargins ? 2.2 : mRight;
  const printableWidthCm = Math.max(12, 21.0 - effLeft - effRight);
  const printableHeightCm = Math.max(18, 29.7 - effTop - effBottom);
  const defaultTableWidthDxa = useCompactEssayMargins
    ? Math.round(14.4 * CM_TO_DXA)
    : Math.round(printableWidthCm * CM_TO_DXA);
  // Trừ khoảng 420-1100 dxa cho đoạn trống cuối & viền để trang bìa gọn đúng 1 trang (không đẩy đoạn <sectPr> sang trang 2)
  const frameHeightDxa = Math.round(printableHeightCm * CM_TO_DXA) - (useCompactEssayMargins ? 1100 : 420);
  const frameHeightPt = frameHeightDxa / 20;

  const buildTableXml = (lines, tblOpts = {}) => {
    const {
      borderColor = "000000",
      borderVal = "double",
      borderSz = "12",
      topMar = 320,
      bottomMar = 240,
      leftMar = 260,
      rightMar = 260,
      tableWidthDxa = defaultTableWidthDxa,
      leadingRunXml = ""
    } = tblOpts;

    const innerWidthPt = Math.max(240, (tableWidthDxa - leftMar - rightMar) / 20);
    const flexIdx = lines.findIndex((x) => x.isFlexSpacer);
    if (flexIdx !== -1) {
      const flexItem = lines[flexIdx];
      const baseLines = lines.map((x, idx) => (idx === flexIdx ? { ...x, after: 0 } : x));
      const usedWithoutFlex =
        (topMar + bottomMar) / 20 +
        baseLines.reduce((acc, item) => {
          if (item.customHeightPt) {
            return acc + item.customHeightPt + (item.before || 0) + (item.after || 0);
          }
          const lineText = item.runs
            ? item.runs.map((r) => r.text || "").join(" ")
            : (item.text || "");
          const s = item.size || 13;
          // Ước lượng sát chiều rộng ký tự trung bình Times New Roman để dòng cuối bám đáy khung chuẩn
          const avgCharPt = item.bold ? s * 0.58 : s * 0.50;
          const cpl = Math.max(20, Math.floor(innerWidthPt / avgCharPt));
          const segments = String(lineText).split(/\r?\n/);
          const wl = segments.reduce((sum, seg) => sum + Math.max(1, Math.ceil(seg.length / cpl)), 0);
          const lineMult = (item.lineTwips || 312) / 240;
          return acc + wl * (s * Math.max(1.08, lineMult * 0.96)) + (item.before || 0) + (item.after || 0);
        }, 0);
      flexItem.after = Math.max(18, Math.round(frameHeightPt - usedWithoutFlex - 20));
    }

    const renderTextWithLineBreaks = (txt) => {
      const parts = String(txt || "").split(/\r?\n/);
      return parts
        .map((part, pIdx) => (pIdx > 0 ? "<w:br/>" : "") + `<w:t xml:space="preserve">${escapeXml(part)}</w:t>`)
        .join("");
    };

    const parasXml = lines
      .map((item, idx) => {
        const szHalfPt = Math.round((item.size || 13) * 2);
        const beforeTwips = Math.round((item.before || 0) * 20);
        const afterTwips = Math.round((item.after !== undefined ? item.after : 6) * 20);
        const lineTwips = item.lineTwips || 312;
        const jcVal = item.align || "center";
        const indLeft = item.indentLeftDxa || 0;
        const tabsXml = item.tabPosDxa
          ? `<w:tabs><w:tab w:val="left" w:pos="${item.tabPosDxa}"/></w:tabs>`
          : "";
        const leadXml = idx === 0 && leadingRunXml ? leadingRunXml : "";

        let runsXml = "";
        if (item.customXml) {
          runsXml = item.customXml;
        } else if (Array.isArray(item.runs)) {
          runsXml = item.runs
            .map((r) => {
              if (r.isTab) return "<w:r><w:tab/></w:r>";
              const rBold = r.bold ? "<w:b/><w:bCs/>" : "";
              const rItalic = r.italic ? "<w:i/><w:iCs/>" : "";
              const rSz = Math.round((r.size || item.size || 13) * 2);
              return (
                `<w:r>` +
                  `<w:rPr>` +
                    `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>` +
                    `${rBold}${rItalic}` +
                    `<w:color w:val="000000"/>` +
                    `<w:sz w:val="${rSz}"/><w:szCs w:val="${rSz}"/>` +
                  `</w:rPr>` +
                  `<w:t xml:space="preserve">${escapeXml(r.text || "")}</w:t>` +
                `</w:r>`
              );
            })
            .join("");
        } else {
          const boldXml = item.bold ? "<w:b/><w:bCs/>" : "";
          const italicXml = item.italic ? "<w:i/><w:iCs/>" : "";
          runsXml =
            `<w:r>` +
              `<w:rPr>` +
                `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>` +
                `${boldXml}${italicXml}` +
                `<w:color w:val="000000"/>` +
                `<w:sz w:val="${szHalfPt}"/><w:szCs w:val="${szHalfPt}"/>` +
              `</w:rPr>` +
              renderTextWithLineBreaks(item.text) +
            `</w:r>`;
        }

        return (
          `<w:p>` +
            `<w:pPr>` +
              tabsXml +
              `<w:spacing w:before="${beforeTwips}" w:after="${afterTwips}" w:line="${lineTwips}" w:lineRule="auto"/>` +
              `<w:ind w:left="${indLeft}" w:right="0" w:firstLine="0"/>` +
              `<w:jc w:val="${jcVal}"/>` +
            `</w:pPr>` +
            leadXml +
            runsXml +
          `</w:p>`
        );
      })
      .join("");

    return (
      `<w:tbl>` +
        `<w:tblPr>` +
          `<w:tblW w:w="${tableWidthDxa}" w:type="dxa"/>` +
          `<w:jc w:val="center"/>` +
          `<w:tblBorders>` +
            `<w:top w:val="${borderVal}" w:sz="${borderSz}" w:space="0" w:color="${borderColor}"/>` +
            `<w:left w:val="${borderVal}" w:sz="${borderSz}" w:space="0" w:color="${borderColor}"/>` +
            `<w:bottom w:val="${borderVal}" w:sz="${borderSz}" w:space="0" w:color="${borderColor}"/>` +
            `<w:right w:val="${borderVal}" w:sz="${borderSz}" w:space="0" w:color="${borderColor}"/>` +
          `</w:tblBorders>` +
          `<w:tblLayout w:type="fixed"/>` +
          `<w:tblCellMar>` +
            `<w:top w:w="${topMar}" w:type="dxa"/>` +
            `<w:left w:w="${leftMar}" w:type="dxa"/>` +
            `<w:bottom w:w="${bottomMar}" w:type="dxa"/>` +
            `<w:right w:w="${rightMar}" w:type="dxa"/>` +
          `</w:tblCellMar>` +
        `</w:tblPr>` +
        `<w:tblGrid><w:gridCol w:w="${tableWidthDxa}"/></w:tblGrid>` +
        `<w:tr>` +
          `<w:trPr>` +
            `<w:cantSplit/>` +
            `<w:trHeight w:val="${frameHeightDxa}" w:hRule="atLeast"/>` +
          `</w:trPr>` +
          `<w:tc>` +
            `<w:tcPr>` +
              `<w:tcW w:w="${tableWidthDxa}" w:type="dxa"/>` +
              `<w:vAlign w:val="top"/>` +
            `</w:tcPr>` +
            parasXml +
          `</w:tc>` +
        `</w:tr>` +
      `</w:tbl>`
    );
  };

  const wrapPkg = (bodyInnerXml, extraPartsXml = "") =>
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
        '<pkg:xmlData>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
          '</Relationships>' +
        '</pkg:xmlData>' +
      '</pkg:part>' +
      '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
        '<pkg:xmlData>' +
          '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
            'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
            'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
            '<w:body>' + bodyInnerXml + '</w:body>' +
          '</w:document>' +
        '</pkg:xmlData>' +
      '</pkg:part>' +
      extraPartsXml +
    '</pkg:package>';

  if (isLogoEssay) {
    const unitUpper = (unit || "VIỆN ĐÀO TẠO SAU ĐẠI HỌC").trim().toUpperCase();
    const courseClean = (course || "").replace(/^\s*TIỂU\s+LUẬN\s*(?:MÔN\s*)?[:\-]?\s*/i, "").trim();
    const courseText = courseClean ? courseClean.toUpperCase() : "<TÊN MÔN HỌC>";
    const titleClean = (title || "").replace(/^\s*CHỦ\s+ĐỀ\s*[:\-]?\s*/i, "").trim();
    const titleText = titleClean ? titleClean.toUpperCase() : "<TÊN CHỦ ĐỀ / ĐỀ TÀI TIỂU LUẬN>";
    const advisorClean = (advisor || "").replace(/^\s*GIẢNG\s+VIÊN\s+(?:HƯỚNG\s+DẪN|BỘ\s+MÔN)\s*[:\-]?\s*/i, "").trim();
    const advisorText = advisorClean ? advisorClean.toUpperCase() : "<TÊN GIẢNG VIÊN HƯỚNG DẪN>";
    const authorText = (author || "").trim() ? author.trim().toUpperCase() : "<HỌ VÀ TÊN HỌC VIÊN>";
    const studentIdText = (essayStudentId || "").trim().toUpperCase() || "<MÃ SỐ HỌC VIÊN>";
    const classText = (essayClass || "").trim().toUpperCase() || "<LỚP>";
    const monthText = (essayMonth || "").trim() || "…";
    const yearText = (year || "").trim() || "2026";

    const hasLogoImg = typeof UFM_POSTGRAD_LOGO_PNG_B64 === "string" && UFM_POSTGRAD_LOGO_PNG_B64.length > 100;
    const logoW_Emu = 2850000; // ~7.92 cm (đúng tỉ lệ gốc 3508:2481)
    const logoH_Emu = 2016500; // ~5.60 cm (~159 pt)
    const logoInlineXml = hasLogoImg
      ? `<w:r><w:rPr><w:noProof/></w:rPr><w:drawing>` +
          `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
            `<wp:extent cx="${logoW_Emu}" cy="${logoH_Emu}"/>` +
            `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
            `<wp:docPr id="902" name="UFM_Postgrad_Logo"/>` +
            `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
            `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
              `<pic:pic>` +
                `<pic:nvPicPr><pic:cNvPr id="902" name="ufm_logo.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
                `<pic:blipFill><a:blip r:embed="rIdImgLogo1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
                `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${logoW_Emu}" cy="${logoH_Emu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
              `</pic:pic>` +
            `</a:graphicData></a:graphic>` +
          `</wp:inline>` +
        `</w:drawing></w:r>`
      : "";

    const extraLogoPartsXml = hasLogoImg
      ? '<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
          '<pkg:xmlData>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
              '<Relationship Id="rIdImgLogo1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/ufm_logo.png"/>' +
            '</Relationships>' +
          '</pkg:xmlData>' +
        '</pkg:part>' +
        '<pkg:part pkg:name="/word/media/ufm_logo.png" pkg:contentType="image/png">' +
          '<pkg:binaryData>' + UFM_POSTGRAD_LOGO_PNG_B64 + '</pkg:binaryData>' +
        '</pkg:part>'
      : "";

    const leftMar = 340;
    const rightMar = 340;
    const innerWidthDxa = Math.max(5000, defaultTableWidthDxa - leftMar - rightMar);
    const infoIndentDxa = Math.round(innerWidthDxa * 0.14);
    const infoTabPosDxa = Math.round(innerWidthDxa * 0.52);

    const makeInfoRow = (label, value, valueBold = false, isSpacer = false) => ({
      align: "left",
      indentLeftDxa: infoIndentDxa,
      tabPosDxa: infoTabPosDxa,
      lineTwips: 288,
      size: 13,
      before: 2,
      after: 4,
      isFlexSpacer: isSpacer,
      runs: [
        { text: label, bold: true },
        { isTab: true },
        { text: value, bold: valueBold }
      ]
    });

    const logoEssayLines = [
      { text: "TRƯỜNG ĐẠI HỌC TÀI CHÍNH - MARKETING", size: 14, bold: true, lineTwips: 276, after: 4 },
      { text: unitUpper, size: 14, bold: true, lineTwips: 276, after: 28 },
      ...(hasLogoImg ? [{ customXml: logoInlineXml, customHeightPt: 159, lineTwips: 240, after: 26 }] : []),
      { text: "TIỂU LUẬN", size: 24, bold: true, lineTwips: 240, after: 6 },
      { text: courseText, size: 20, bold: true, lineTwips: 240, after: 22 },
      { text: "CHỦ ĐỀ:", size: 14, bold: true, lineTwips: 240, after: 6 },
      { text: titleText, size: 15, bold: true, lineTwips: 240, after: 36 },
      makeInfoRow("Giảng viên hướng dẫn:", advisorText, true, false),
      makeInfoRow("Học viên thực hiện:", authorText, false, false),
      makeInfoRow("Mã số học viên:", studentIdText, false, false),
      makeInfoRow("Lớp:", classText, false, true),
      { text: `Thành phố Hồ Chí Minh, tháng ${monthText} năm ${yearText}`, size: 13, italic: true, lineTwips: 240, after: 0 }
    ];

    const logoEssayTblXml = buildTableXml(logoEssayLines, {
      borderVal: "double",
      borderColor: "1F4E79",
      borderSz: "12",
      topMar: 420,
      bottomMar: 260,
      leftMar,
      rightMar
    });
    const fullLogoEssayOoxml = wrapPkg(logoEssayTblXml, extraLogoPartsXml);
    return {
      isSingleCover: true,
      mainCoverOoxml: fullLogoEssayOoxml,
      subCoverOoxml: "",
      fullCoversOoxml: fullLogoEssayOoxml
    };
  }

  if (isPostgradEssay) {
    const unitUpper = (unit || "VIỆN CÔNG NGHỆ TÀI CHÍNH NGÂN HÀNG").trim().toUpperCase();
    const authorText = (author || "").trim() || "<TÊN NHÓM HỌC VIÊN, lớp, mã học>";
    const titleText = (title || "").trim() ? title.trim().toUpperCase() : "<TÊN TIỂU LUẬN>";
    const courseClean = (course || "").replace(/^\s*TIỂU\s+LUẬN\s+MÔN\s*[:\-]?\s*/i, "").trim();
    const courseText = courseClean ? courseClean.toUpperCase() : "<TÊN MÔN HỌC>";
    const advisorClean = (advisor || "").replace(/^\s*GIẢNG\s+VIÊN\s+(?:BỘ\s+MÔN|HƯỚNG\s+DẪN)\s*[:\-]?\s*/i, "").trim();
    const advisorText = advisorClean || "<TÊN GIẢNG VIÊN>";

    const hasBorderImg = typeof UFM_ESSAY_BORDER_PNG_B64 === "string" && UFM_ESSAY_BORDER_PNG_B64.length > 100;
    const borderW_Emu = 6131000; // 17.03 cm (căn giữa A4 21.0cm => lề trái/phải 1.985cm)
    const borderH_Emu = 9828000; // 27.30 cm (căn giữa A4 29.7cm => lề trên/dưới 1.20cm, đúng tỉ lệ 990:1587)
    const borderX_Emu = 714500;
    const borderY_Emu = 432000;
    const borderDrawingXml = hasBorderImg
      ? `<w:r><w:drawing>` +
          `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0" behindDoc="1" locked="0" layoutInCell="0" allowOverlap="1">` +
            `<wp:simplePos x="0" y="0"/>` +
            `<wp:positionH relativeFrom="page"><wp:posOffset>${borderX_Emu}</wp:posOffset></wp:positionH>` +
            `<wp:positionV relativeFrom="page"><wp:posOffset>${borderY_Emu}</wp:posOffset></wp:positionV>` +
            `<wp:extent cx="${borderW_Emu}" cy="${borderH_Emu}"/>` +
            `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
            `<wp:wrapNone/>` +
            `<wp:docPr id="901" name="UFM_Essay_Floral_Border"/>` +
            `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
            `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
              `<pic:pic>` +
                `<pic:nvPicPr><pic:cNvPr id="901" name="ufm_border.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
                `<pic:blipFill><a:blip r:embed="rIdImgBorder1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
                `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${borderW_Emu}" cy="${borderH_Emu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
              `</pic:pic>` +
            `</a:graphicData></a:graphic>` +
          `</wp:anchor>` +
        `</w:drawing></w:r>`
      : "";

    const extraBorderPartsXml = hasBorderImg
      ? '<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
          '<pkg:xmlData>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
              '<Relationship Id="rIdImgBorder1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/ufm_border.png"/>' +
            '</Relationships>' +
          '</pkg:xmlData>' +
        '</pkg:part>' +
        '<pkg:part pkg:name="/word/media/ufm_border.png" pkg:contentType="image/png">' +
          '<pkg:binaryData>' + UFM_ESSAY_BORDER_PNG_B64 + '</pkg:binaryData>' +
        '</pkg:part>'
      : "";

    const isLongEssayTitle = titleText.length > 100;
    const essayLines = [
      { text: "TRƯỜNG ĐẠI HỌC TÀI CHÍNH – MARKETING", size: 14, bold: true, after: 4 },
      { text: unitUpper, size: 14, bold: true, after: isLongEssayTitle ? 28 : 44 },
      { text: authorText, size: 13.5, bold: true, after: isLongEssayTitle ? 36 : 56 },
      { text: titleText, size: isLongEssayTitle ? 15 : 16, bold: true, after: isLongEssayTitle ? 40 : 68 },
      { text: `TIỂU LUẬN MÔN ${courseText}`, size: 13.5, bold: true, after: 8 },
      { text: `Giảng viên bộ môn: ${advisorText}`, size: 13.5, bold: true, isFlexSpacer: true },
      { text: `TP. HỒ CHÍ MINH - ${year || "2026"}`, size: 13, bold: true, after: 0 }
    ];
    const essayTblXml = buildTableXml(essayLines, {
      borderVal: hasBorderImg ? "none" : "double",
      borderColor: hasBorderImg ? "000000" : "0B4EA2",
      borderSz: hasBorderImg ? "0" : "16",
      topMar: 1080,
      bottomMar: 180,
      leftMar: 320,
      rightMar: 320,
      leadingRunXml: borderDrawingXml
    });
    const fullEssayOoxml = wrapPkg(essayTblXml, extraBorderPartsXml);
    return {
      isSingleCover: true,
      mainCoverOoxml: fullEssayOoxml,
      subCoverOoxml: "",
      fullCoversOoxml: fullEssayOoxml
    };
  }

  const facultyUpper = faculty.trim().toUpperCase();
  const studentLine = studentId.trim() ? `MSSV: ${studentId.trim().toUpperCase()}` : "";

  const topHeaderLines = isUndergrad && facultyUpper
    ? [
        { text: "BỘ TÀI CHÍNH", size: 13, bold: true, after: 4 },
        { text: "TRƯỜNG ĐẠI HỌC TÀI CHÍNH – MARKETING", size: 14, bold: true, after: 4 },
        { text: facultyUpper, size: 13, bold: true, after: 4 },
        { text: "──────────────────────", size: 11, bold: false, after: 44 }
      ]
    : [
        { text: "BỘ TÀI CHÍNH", size: 13, bold: true, after: 6 },
        { text: "TRƯỜNG ĐẠI HỌC TÀI CHÍNH – MARKETING", size: 14, bold: true, after: 4 },
        { text: "──────────────────────", size: 11, bold: false, after: 56 }
      ];

  const mainCoverLines = [
    ...topHeaderLines,
    { text: author, size: 14, bold: true, after: studentLine ? 6 : 48 },
    ...(isUndergrad && studentLine ? [{ text: studentLine, size: 13, bold: true, after: 42 }] : []),
    { text: title, size: 17, bold: true, after: 56 },
    { text: docType, size: 14, bold: true, isFlexSpacer: true },
    { text: "THÀNH PHỐ HỒ CHÍ MINH – NĂM " + year, size: 13, bold: true, after: 0 }
  ];

  const majorLine = !isUndergrad && track ? `Ngành: ${major} (${track})` : `Ngành: ${major}`;
  const subCoverLines = [
    ...topHeaderLines,
    { text: author, size: 14, bold: true, after: studentLine ? 6 : 32 },
    ...(isUndergrad && studentLine ? [{ text: studentLine, size: 13, bold: true, after: 28 }] : []),
    { text: title, size: 16, bold: true, after: 32 },
    { text: docType, size: 14, bold: true, after: 20 },
    { text: majorLine, size: 13, bold: true, after: isUndergrad ? 24 : 6 },
    ...(!isUndergrad ? [{ text: "Mã số: " + majorCode, size: 13, bold: true, after: 34 }] : []),
    {
      text: (isUndergrad ? "GIẢNG VIÊN HƯỚNG DẪN: " : "NGƯỜI HƯỚNG DẪN KHOA HỌC: ") + advisor.toUpperCase(),
      size: 13,
      bold: true,
      isFlexSpacer: true
    },
    { text: "THÀNH PHỐ HỒ CHÍ MINH – NĂM " + year, size: 13, bold: true, after: 0 }
  ];

  const mainTblXml = buildTableXml(mainCoverLines);
  const subTblXml = buildTableXml(subCoverLines);

  return {
    isSingleCover: false,
    mainCoverOoxml: wrapPkg(mainTblXml),
    subCoverOoxml: wrapPkg(subTblXml),
    fullCoversOoxml: wrapPkg(
      mainTblXml +
      '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:br w:type="page"/></w:r></w:p>' +
      subTblXml
    )
  };
}

function buildUfmCoversOoxml(opts) {
  return buildUfmCoverPairOoxml(opts).fullCoversOoxml;
}

async function insertUfmCovers() {
  try {
    saveUiState();
    const docType = (document.getElementById("ufmDocType")?.value || "LUẬN VĂN THẠC SĨ").trim().toUpperCase();
    const isPostgradEssay = docType.includes("TIỂU LUẬN");
    const isLogoEssay = isPostgradEssay && docType.includes("LOGO");
    const rawAuthor = (document.getElementById("ufmAuthor")?.value || "").trim();
    const rawTitle = (document.getElementById("ufmTitle")?.value || "").trim();
    const rawAdvisor = (document.getElementById("ufmAdvisor")?.value || "").trim();
    const author = isPostgradEssay ? rawAuthor : (rawAuthor || "HỌ VÀ TÊN TÁC GIẢ").toUpperCase();
    const title = isPostgradEssay ? rawTitle : (rawTitle || "TÊN ĐỀ TÀI LUẬN VĂN").toUpperCase();
    const advisor = isPostgradEssay ? rawAdvisor : (rawAdvisor || "........................................");
    const defaultUnit = isLogoEssay ? "VIỆN ĐÀO TẠO SAU ĐẠI HỌC" : "VIỆN CÔNG NGHỆ TÀI CHÍNH NGÂN HÀNG";
    const unit = (document.getElementById("ufmUnit")?.value || defaultUnit).trim();
    const course = (document.getElementById("ufmCourse")?.value || "").trim();
    const essayStudentId = (document.getElementById("ufmEssayStudentId")?.value || "").trim();
    const essayClass = (document.getElementById("ufmEssayClass")?.value || "").trim();
    const essayMonth = (document.getElementById("ufmEssayMonth")?.value || "").trim();
    const faculty = (document.getElementById("ufmFaculty")?.value || "").trim();
    const studentId = (document.getElementById("ufmStudentId")?.value || "").trim();
    const major = (document.getElementById("ufmMajor")?.value || "Tài chính - Ngân hàng").trim();
    const track = (document.getElementById("ufmTrack")?.value || "").trim();
    const majorCode = (document.getElementById("ufmMajorCode")?.value || "8340201").trim();
    const year = (document.getElementById("ufmYear")?.value || "2026").trim();

    showBoxStatus(
      "statusCover",
      isPostgradEssay
        ? "⏳ Đang chèn / cập nhật Bìa Tiểu luận Sau đại học UFM..."
        : "⏳ Đang chèn / cập nhật Bìa chính & Phụ bìa UFM..."
    );

    // Đọc lề hiện tại trên giao diện (mặc định chuẩn UFM SĐH nếu chưa chọn)
    const mTop = parseFloat(document.getElementById("mTop")?.value) || 3.5;
    const mBottom = parseFloat(document.getElementById("mBottom")?.value) || 3.0;
    const mLeft = parseFloat(document.getElementById("mLeft")?.value) || 3.5;
    const mRight = parseFloat(document.getElementById("mRight")?.value) || 2.0;

    const { isSingleCover, mainCoverOoxml, subCoverOoxml } = buildUfmCoverPairOoxml({
      author, title, docType, major, track, majorCode, advisor, year,
      faculty, studentId, unit, course, essayStudentId, essayClass, essayMonth,
      mTop, mBottom, mLeft, mRight
    });

    let isUpdated = false;

    await Word.run(async (context) => {
      const doc = context.document;
      const body = doc.body;

      let state = await inspectCoverState(context, doc);

      if (isSingleCover) {
        if (state.coverTables.length > 0) {
          isUpdated = true;
          // Xóa bảng bìa cũ rồi chèn lại ở đầu body để không kế thừa viền/lề/kiểu bảng của mẫu bìa trước đó
          for (let k = state.coverTables.length - 1; k >= 0; k--) {
            try { state.coverTables[k].delete(); } catch (e) {}
          }
          await context.sync();
          body.insertOoxml(mainCoverOoxml, Word.InsertLocation.start);
          await context.sync();
          await ensureCoverSectionsSplit(context, doc);
        } else {
          body.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.start);
          await context.sync();
          body.insertOoxml(mainCoverOoxml, Word.InsertLocation.start);
          await context.sync();
        }
      } else {
        state = await ensureCoverSectionsSplit(context, doc);
        if (state.coverTables.length > 0) {
          isUpdated = true;
          if (state.coverTables.length >= 2 && state.coverSectionCount === 2) {
            state.coverTables[0].getRange().insertOoxml(mainCoverOoxml, Word.InsertLocation.replace);
            state.coverTables[1].getRange().insertOoxml(subCoverOoxml, Word.InsertLocation.replace);
            await context.sync();
          } else {
            // Trường hợp có 1 bảng bìa cũ -> thay thế bằng Bìa chính + ngắt Section + Phụ bìa
            const firstTbl = state.coverTables[0];
            const lastTbl = state.coverTables[state.coverTables.length - 1];
            const coverRange =
              state.coverTables.length > 1
                ? firstTbl.getRange().expandTo(lastTbl.getRange())
                : firstTbl.getRange();
            coverRange.insertOoxml(mainCoverOoxml, Word.InsertLocation.replace);
            await context.sync();

            const tables = doc.body.tables;
            tables.load("items");
            await context.sync();
            tables.items[0].getRange().insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.after);
            await context.sync();

            const paras = doc.body.paragraphs;
            const mainCellParas = tables.items[0].getCell(0, 0).body.paragraphs;
            paras.load("items");
            mainCellParas.load("items");
            await context.sync();
            const holder = paras.items[mainCellParas.items.length].insertParagraph("", Word.InsertLocation.after);
            holder.getRange().insertOoxml(subCoverOoxml, Word.InsertLocation.replace);
            await context.sync();
          }
        } else {
          // CHƯA CÓ BÌA -> Tách 2 Section đầu (Section 0: Bìa chính, Section 1: Phụ bìa) rồi chèn từng bìa
          body.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.start);
          await context.sync();
          body.insertOoxml(subCoverOoxml, Word.InsertLocation.start);
          await context.sync();
          body.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.start);
          await context.sync();
          body.insertOoxml(mainCoverOoxml, Word.InsertLocation.start);
          await context.sync();
        }
      }

      // Chuẩn hóa khổ giấy A4, lề và ẩn hoàn toàn số trang cho các Section bìa
      const coverCount = isSingleCover ? 1 : 2;
      const sections = doc.sections;
      sections.load("items");
      await context.sync();

      const useCompactEssayMargins = isSingleCover && !isLogoEssay;
      for (let c = 0; c < Math.min(coverCount, sections.items.length); c++) {
        const coverSec = sections.items[c];
        coverSec.pageSetup.paperSize = Word.PaperSize.a4;
        coverSec.pageSetup.topMargin = cmToPt(useCompactEssayMargins ? 2.2 : mTop);
        coverSec.pageSetup.bottomMargin = cmToPt(useCompactEssayMargins ? 2.2 : mBottom);
        coverSec.pageSetup.leftMargin = cmToPt(useCompactEssayMargins ? 2.2 : mLeft);
        coverSec.pageSetup.rightMargin = cmToPt(useCompactEssayMargins ? 2.2 : mRight);
        hideCoverSectionPageNumbers(coverSec);
      }
      if (sections.items.length > coverCount) {
        try {
          sections.items[coverCount].pageSetup.differentFirstPageHeaderFooter = false;
        } catch (e) {}
      }
      await context.sync();

      // Thu nhỏ các đoạn trống ngay sau bảng bìa để tránh tràn trang trắng
      try {
        const allTables = doc.body.tables;
        allTables.load("items");
        const allParas = doc.body.paragraphs;
        allParas.load("items,text");
        await context.sync();
        if (isSingleCover && allTables.items.length >= 1) {
          const mainCellParas = allTables.items[0].getCell(0, 0).body.paragraphs;
          mainCellParas.load("items");
          await context.sync();
          const tp = allParas.items[mainCellParas.items.length];
          if (tp && (tp.text || "").trim() === "") {
            tp.font.size = 2;
            tp.lineSpacing = 2;
            tp.spaceBefore = 0;
            tp.spaceAfter = 0;
            await context.sync();
          }
        } else if (!isSingleCover && allTables.items.length >= 2) {
          const mainCellParas = allTables.items[0].getCell(0, 0).body.paragraphs;
          const subCellParas = allTables.items[1].getCell(0, 0).body.paragraphs;
          mainCellParas.load("items");
          subCellParas.load("items");
          await context.sync();
          const idxAfterMain = mainCellParas.items.length;
          const idxAfterSub = mainCellParas.items.length + 1 + subCellParas.items.length;
          for (const idx of [idxAfterMain, idxAfterSub]) {
            const tp = allParas.items[idx];
            if (tp && (tp.text || "").trim() === "") {
              tp.font.size = 2;
              tp.lineSpacing = 2;
              tp.spaceBefore = 0;
              tp.spaceAfter = 0;
            }
          }
          await context.sync();
        }
      } catch (e) {}
    });

    showBoxStatus(
      "statusCover",
      isPostgradEssay
        ? (isUpdated
            ? "✅ Đã cập nhật / gộp thành 1 Bìa Tiểu luận SĐH UFM (khung hoa văn xanh, ẩn số trang)! Nếu tài liệu đã có Mục lục, bấm tiếp '🏛️ Tự động La Mã Phần đầu (i, ii...) & Chương 1 từ (1)' rồi Update Field Mục lục."
            : "✅ Đã chèn 1 Bìa Tiểu luận SĐH UFM ở trang đầu (ẩn số trang)! Nếu tài liệu đã có Mục lục, bấm tiếp '🏛️ Tự động La Mã Phần đầu (i, ii...) & Chương 1 từ (1)' rồi Update Field Mục lục.")
        : (isUpdated
            ? "✅ Đã cập nhật thông tin mới lên 2 trang bìa UFM (không bị trùng)!"
            : "✅ Đã chèn mới Bìa chính & Phụ bìa UFM (ẩn số trang bìa)!")
    );
  } catch (err) {
    showBoxStatus("statusCover", "❌ Lỗi chèn bìa (dòng " + (err.line || "?") + "): " + err.message, true);
  }
}
function insertRPrChildOrdered(rPr, newEl) {
  const order = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath"
  ];
  const targetIdx = order.indexOf(newEl.localName);
  if (targetIdx === -1) {
    rPr.appendChild(newEl);
    return;
  }
  for (const ch of Array.from(rPr.children || [])) {
    const idx = order.indexOf(ch.localName);
    if (idx > targetIdx) {
      rPr.insertBefore(newEl, ch);
      return;
    }
  }
  rPr.appendChild(newEl);
}

function patchTocStylesAndFieldsOoxml(pkgXmlStr, opts = {}) {
  const {
    fontFamily = "Times New Roman",
    fontSizePt = 13,
    replaceMode = "repair_only", // "repair_only" | "toc" | "caption_B" | "caption_H"
    depthStr = "1-4"
  } = opts;
  const { W_NS, docXml, findPart, bodyEl } = parseBodyOoxmlPackage(pkgXmlStr);
  const safeDepth = depthStr === "1-3" ? "1-3" : "1-4";
  const szHalf = String(Math.round((parseFloat(fontSizePt) || 13) * 2));
  let changed = false;

  const getAttrVal = (el, localName) =>
    (el && ((W_NS ? el.getAttributeNS(W_NS, localName) : "") || el.getAttribute("w:" + localName) || el.getAttribute(localName))) || "";
  const setAttrVal = (el, localName, val) => {
    if (W_NS) el.setAttributeNS(W_NS, "w:" + localName, val);
    else el.setAttribute("w:" + localName, val);
  };
  const normalizeRunPr = (rEl, includeSize = false) => {
    let rPr = Array.from(rEl.children || []).find((c) => c.localName === "rPr");
    if (!rPr) {
      rPr = docXml.createElementNS(W_NS, "w:rPr");
      rEl.insertBefore(rPr, rEl.firstChild || null);
    }
    const existingChildren = Array.from(rPr.children || []);
    const hadHyperlinkStyle = existingChildren.some(
      (c) => c.localName === "rStyle" && /hyperlink/i.test(getAttrVal(c, "val"))
    );
    const oldColor = existingChildren.find((c) => c.localName === "color");
    const oldColorVal = oldColor ? getAttrVal(oldColor, "val").toUpperCase() : "";
    const oldU = existingChildren.find((c) => c.localName === "u");
    const oldUVal = oldU ? getAttrVal(oldU, "val").toLowerCase() : "";
    const oldFonts = existingChildren.find((c) => c.localName === "rFonts");
    const oldAscii = oldFonts ? getAttrVal(oldFonts, "ascii") : "";
    const oldSz = existingChildren.find((c) => c.localName === "sz");
    const oldSzVal = oldSz ? getAttrVal(oldSz, "val") : "";

    if (
      hadHyperlinkStyle ||
      (oldColorVal && oldColorVal !== "000000" && oldColorVal !== "AUTO") ||
      !oldColorVal ||
      (oldUVal && oldUVal !== "none") ||
      oldAscii !== fontFamily ||
      (includeSize && oldSzVal !== szHalf)
    ) {
      changed = true;
    }

    const toRemove = new Set(["color", "u", "rFonts"]);
    if (includeSize) {
      toRemove.add("sz");
      toRemove.add("szCs");
    }
    for (const ch of existingChildren) {
      if (ch.localName === "rStyle" && /hyperlink/i.test(getAttrVal(ch, "val"))) {
        rPr.removeChild(ch);
      } else if (toRemove.has(ch.localName)) {
        rPr.removeChild(ch);
      }
    }

    const rFonts = docXml.createElementNS(W_NS, "w:rFonts");
    setAttrVal(rFonts, "ascii", fontFamily);
    setAttrVal(rFonts, "hAnsi", fontFamily);
    setAttrVal(rFonts, "cs", fontFamily);
    insertRPrChildOrdered(rPr, rFonts);

    const col = docXml.createElementNS(W_NS, "w:color");
    setAttrVal(col, "val", "000000");
    insertRPrChildOrdered(rPr, col);

    const uEl = docXml.createElementNS(W_NS, "w:u");
    setAttrVal(uEl, "val", "none");
    insertRPrChildOrdered(rPr, uEl);

    if (includeSize) {
      const sz = docXml.createElementNS(W_NS, "w:sz");
      setAttrVal(sz, "val", szHalf);
      insertRPrChildOrdered(rPr, sz);
      const szCs = docXml.createElementNS(W_NS, "w:szCs");
      setAttrVal(szCs, "val", szHalf);
      insertRPrChildOrdered(rPr, szCs);
    }
  };

  // 1. Chuẩn hóa styles TOC1..TOC9 & TableofFigures trong /word/styles.xml (nếu có)
  const stylesPart = findPart("/word/styles.xml", "styles+xml");
  if (stylesPart) {
    const tocStyleRegex = /^(?:toc\s*[1-9]|table\s*of\s*figures|tableoffigures|mục lục)$/i;
    for (const st of Array.from(stylesPart.getElementsByTagName("*")).filter((n) => n.localName === "style")) {
      const stId = getAttrVal(st, "styleId");
      const nameEl = Array.from(st.children || []).find((c) => c.localName === "name");
      const stName = nameEl ? getAttrVal(nameEl, "val") : "";
      if (tocStyleRegex.test(stId) || tocStyleRegex.test(stName)) {
        normalizeRunPr(st, true);
      }
    }
  }

  // 2. Bảo đảm mọi trường TOC & Danh mục đều có cờ \h để bấm nhảy link tới đúng vị trí
  const ensureTocHSwitch = (raw) => {
    if (!/\bTOC\b/i.test(raw) || /\s\\h(?=\s|$)/i.test(raw)) return null;
    return raw.replace(/(\bTOC\b(?:\s+\\o\s+"[^"]*")?)/i, "$1 \\h");
  };
  for (const instrEl of Array.from(bodyEl.getElementsByTagName("*")).filter((n) => n.localName === "instrText")) {
    const updatedInstr = ensureTocHSwitch(instrEl.textContent || "");
    if (updatedInstr !== null) {
      instrEl.textContent = updatedInstr;
      instrEl.setAttribute("xml:space", "preserve");
      changed = true;
    }
  }
  for (const fsEl of Array.from(bodyEl.getElementsByTagName("*")).filter((n) => n.localName === "fldSimple")) {
    const updatedFs = ensureTocHSwitch(getAttrVal(fsEl, "instr"));
    if (updatedFs !== null) {
      setAttrVal(fsEl, "instr", updatedFs);
      changed = true;
    }
  }

  const getParaText = (el) =>
    Array.from(el.getElementsByTagName("*"))
      .filter((n) => n.localName === "t")
      .map((n) => n.textContent || "")
      .join("")
      .trim();

  const hasTocSignature = (pEl, insideSdt = false) => {
    if (insideSdt) return true;
    const pPr = Array.from(pEl.children || []).find((c) => c.localName === "pPr");
    const pStyle = pPr ? Array.from(pPr.children || []).find((c) => c.localName === "pStyle") : null;
    const stVal = pStyle ? getAttrVal(pStyle, "val").toLowerCase() : "";
    if (/^(?:toc\d*|tableoffigures|mucluc|mục lục)/.test(stVal)) return true;
    const allDesc = Array.from(pEl.getElementsByTagName("*"));
    if (allDesc.some((n) => n.localName === "hyperlink" && /^_Toc/i.test(getAttrVal(n, "anchor")))) return true;
    if (allDesc.some((n) => n.localName === "instrText" && /\b(?:TOC|PAGEREF)\b|_Toc\d+/i.test(n.textContent || ""))) return true;
    if (allDesc.some((n) => n.localName === "fldSimple" && /\b(?:TOC|PAGEREF)\b|_Toc\d+/i.test(getAttrVal(n, "instr")))) return true;
    const txt = getParaText(pEl);
    if (/^\s*(?:\{\s*)?TOC\s+\\(?:o|h|z|u|f|c)\b/i.test(txt)) return true;
    return false;
  };

  // 3. Tự động sửa chuỗi rác literal "TOC \o ... \u " bị lộ & ép màu đen không gạch chân cho TOC hiện tại
  const leakedTocPrefixRegex = /^(\s*(?:\{\s*)?TOC(?:\s+\\(?:[a-z]+(?:\s+"[^"]*"|\s+[A-Z])?))+\s*\}?\s*)/i;
  for (const pEl of Array.from(bodyEl.getElementsByTagName("*")).filter((n) => n.localName === "p")) {
    let insideSdt = false;
    let curParent = pEl.parentNode;
    while (curParent && curParent !== bodyEl) {
      if (curParent.localName === "sdt") {
        const isTocSdt = Array.from(curParent.getElementsByTagName("*")).some(
          (n) => n.localName === "docPartGallery" && /table of contents|table of figures|toc/i.test(getAttrVal(n, "val"))
        );
        if (isTocSdt) { insideSdt = true; break; }
      }
      curParent = curParent.parentNode;
    }
    if (!hasTocSignature(pEl, insideSdt)) continue;

    // Thu thập các <w:t> nằm ở đầu đoạn trước <w:hyperlink> hoặc <w:tab>
    const leadTNodes = [];
    for (const ch of Array.from(pEl.children || [])) {
      if (ch.localName === "hyperlink") break;
      if (ch.localName !== "r") continue;
      let hitTab = false;
      for (const rc of Array.from(ch.children || [])) {
        if (rc.localName === "tab") { hitTab = true; break; }
        if (rc.localName === "t") leadTNodes.push({ rEl: ch, tEl: rc });
      }
      if (hitTab) break;
    }
    if (leadTNodes.length > 0) {
      const leadJoined = leadTNodes.map((x) => x.tEl.textContent || "").join("");
      const m = leadJoined.match(leakedTocPrefixRegex);
      if (m && m[1]) {
        let toStrip = m[1].length;
        for (const item of leadTNodes) {
          if (toStrip <= 0) break;
          const s = item.tEl.textContent || "";
          if (s.length <= toStrip) {
            toStrip -= s.length;
            item.tEl.textContent = "";
          } else {
            item.tEl.textContent = s.slice(toStrip);
            toStrip = 0;
          }
          if ((item.tEl.textContent || "") === "") {
            const hasSpecialInRun = Array.from(item.rEl.children || []).some(
              (n) => ["fldChar", "instrText", "tab", "br", "drawing", "pict"].includes(n.localName)
            );
            if (!hasSpecialInRun && item.rEl.parentNode === pEl) {
              pEl.removeChild(item.rEl);
            }
          }
        }
        changed = true;
      }
    }

    // Ép màu đen #000000, Times New Roman, tắt gạch chân cho toàn bộ run hiển thị trong dòng TOC
    for (const rEl of Array.from(pEl.getElementsByTagName("*")).filter((n) => n.localName === "r")) {
      const hasVisibleContent = Array.from(rEl.children || []).some(
        (n) => n.localName === "t" || n.localName === "tab"
      );
      if (hasVisibleContent) {
        normalizeRunPr(rEl, false);
      }
    }
  }

  let replacedAnchor = false;
  if (replaceMode !== "repair_only") {
    const anchorRegex =
      replaceMode === "caption_B"
        ? /^DANH MỤC (?:CÁC )?BẢNG(?: BIỂU)?$/i
        : replaceMode === "caption_H"
          ? /^DANH MỤC (?:CÁC )?HÌNH(?: VẼ| ẢNH)?$/i
          : /^MỤC LỤC$/i;

    const topChildren = Array.from(bodyEl.children || []);
    let anchorEl = null;
    for (const ch of topChildren) {
      if (ch.localName !== "p") continue;
      const t = getParaText(ch);
      if (anchorRegex.test(t) && !hasTocSignature(ch, false)) {
        anchorEl = ch;
        break;
      }
    }

    if (anchorEl) {
      const toRemove = [];
      let extractedSectPr = null;
      let sib = anchorEl.nextElementSibling;
      let lookaheadBuf = [];

      const isSectionStop = (txt) =>
        FRONT_MATTER_TITLE_REGEX.test(txt) ||
        /^(?:CHƯƠNG|CHUONG|CHAPTER|PHẦN|PART)\s+(?:1|I)\b/i.test(txt);

      while (sib) {
        if (sib.localName === "sectPr" || sib.localName === "tbl") break;
        if (sib.localName === "sdt") {
          const isTocSdt = Array.from(sib.getElementsByTagName("*")).some(
            (n) =>
              (n.localName === "docPartGallery" && /table of contents|table of figures|toc/i.test(getAttrVal(n, "val"))) ||
              (n.localName === "instrText" && /\bTOC\b/i.test(n.textContent || "")) ||
              (n.localName === "hyperlink" && /^_Toc/i.test(getAttrVal(n, "anchor")))
          );
          if (!isTocSdt) break;
          toRemove.push(...lookaheadBuf, sib);
          lookaheadBuf = [];
          sib = sib.nextElementSibling;
          continue;
        }
        if (sib.localName === "p") {
          const pPr = Array.from(sib.children || []).find((c) => c.localName === "pPr");
          const sectPr = pPr ? Array.from(pPr.children || []).find((c) => c.localName === "sectPr") : null;
          const allDesc = Array.from(sib.getElementsByTagName("*"));
          const hasFldMarker = allDesc.some((n) => ["fldChar", "fldSimple", "instrText"].includes(n.localName));
          const hasMedia = allDesc.some((n) => ["drawing", "pict", "object"].includes(n.localName));
          const txt = getParaText(sib);
          const isTocLine = hasTocSignature(sib, false);

          if (sectPr) {
            if (isTocLine) {
              extractedSectPr = sectPr.cloneNode(true);
              toRemove.push(...lookaheadBuf, sib);
              lookaheadBuf = [];
            }
            break;
          }

          if (isTocLine || hasFldMarker) {
            toRemove.push(...lookaheadBuf, sib);
            lookaheadBuf = [];
            sib = sib.nextElementSibling;
            continue;
          }

          if (txt === "" && !hasMedia && lookaheadBuf.length < 2) {
            lookaheadBuf.push(sib);
            sib = sib.nextElementSibling;
            continue;
          }

          if (isSectionStop(txt) || txt !== "" || hasMedia) break;
        }
        sib = sib.nextElementSibling;
      }

      const insertRef = toRemove.length > 0
        ? toRemove[toRemove.length - 1].nextElementSibling
        : anchorEl.nextElementSibling;
      for (const node of toRemove) {
        if (node.parentNode === bodyEl) bodyEl.removeChild(node);
      }

      const instrCode =
        replaceMode === "caption_B"
          ? " TOC \\h \\z \\f B "
          : replaceMode === "caption_H"
            ? " TOC \\h \\z \\f H "
            : ` TOC \\o "${safeDepth}" \\h \\z \\u `;
      const placeholderText =
        replaceMode === "caption_B"
          ? "Nhấn chuột phải vào đây → chọn Update Field để hiển thị Danh mục Bảng (nên chạy nút Chuẩn hóa chú thích trước)"
          : replaceMode === "caption_H"
            ? "Nhấn chuột phải vào đây → chọn Update Field để hiển thị Danh mục Hình (nên chạy nút Chuẩn hóa chú thích trước)"
            : "Nhấn chuột phải vào đây → chọn Update Field để hiển thị Mục lục";

      const tocP = docXml.createElementNS(W_NS, "w:p");
      const mkRun = (childBuilder) => {
        const r = docXml.createElementNS(W_NS, "w:r");
        childBuilder(r);
        return r;
      };
      tocP.appendChild(mkRun((r) => {
        const fc = docXml.createElementNS(W_NS, "w:fldChar");
        setAttrVal(fc, "fldCharType", "begin");
        r.appendChild(fc);
      }));
      tocP.appendChild(mkRun((r) => {
        const it = docXml.createElementNS(W_NS, "w:instrText");
        it.setAttribute("xml:space", "preserve");
        it.textContent = instrCode;
        r.appendChild(it);
      }));
      tocP.appendChild(mkRun((r) => {
        const fc = docXml.createElementNS(W_NS, "w:fldChar");
        setAttrVal(fc, "fldCharType", "separate");
        r.appendChild(fc);
      }));
      tocP.appendChild(mkRun((r) => {
        const rPr = docXml.createElementNS(W_NS, "w:rPr");
        const rf = docXml.createElementNS(W_NS, "w:rFonts");
        setAttrVal(rf, "ascii", fontFamily);
        setAttrVal(rf, "hAnsi", fontFamily);
        setAttrVal(rf, "cs", fontFamily);
        const iEl = docXml.createElementNS(W_NS, "w:i");
        const col = docXml.createElementNS(W_NS, "w:color");
        setAttrVal(col, "val", "64748B");
        const sz = docXml.createElementNS(W_NS, "w:sz");
        setAttrVal(sz, "val", szHalf);
        rPr.appendChild(rf);
        rPr.appendChild(iEl);
        rPr.appendChild(col);
        rPr.appendChild(sz);
        const t = docXml.createElementNS(W_NS, "w:t");
        t.textContent = placeholderText;
        r.appendChild(rPr);
        r.appendChild(t);
      }));
      tocP.appendChild(mkRun((r) => {
        const fc = docXml.createElementNS(W_NS, "w:fldChar");
        setAttrVal(fc, "fldCharType", "end");
        r.appendChild(fc);
      }));

      bodyEl.insertBefore(tocP, insertRef || null);
      if (extractedSectPr) {
        const secP = docXml.createElementNS(W_NS, "w:p");
        const secPpr = docXml.createElementNS(W_NS, "w:pPr");
        secPpr.appendChild(extractedSectPr);
        secP.appendChild(secPpr);
        bodyEl.insertBefore(secP, insertRef || null);
      }

      replacedAnchor = true;
      changed = true;
    }
  }

  return {
    xml: new XMLSerializer().serializeToString(docXml),
    changed,
    replacedAnchor
  };
}

async function insertTocOnly() {
  try {
    const tocDepth = document.getElementById("tocDepthSelect")?.value || "1-4";
    const depthStr = tocDepth === "1-3" ? "1-3" : "1-4";
    const { font: activeFont, size: activeSize } = getActiveFontAndSize();
    showBoxStatus("statusToc", "⏳ Đang tạo / cập nhật Mục lục...");

    let mode = "inserted_at_cursor";
    await Word.run(async (context) => {
      const doc = context.document;
      let handledViaOoxml = false;
      try {
        const bodyOoxml = doc.body.getOoxml();
        await context.sync();
        const res = patchTocStylesAndFieldsOoxml(bodyOoxml.value, {
          fontFamily: activeFont,
          fontSizePt: activeSize,
          replaceMode: "toc",
          depthStr
        });
        if (res.replacedAnchor) {
          doc.body.insertOoxml(res.xml, Word.InsertLocation.replace);
          await context.sync();
          mode = "updated_existing";
          handledViaOoxml = true;
        }
      } catch (ooxmlErr) {}

      if (!handledViaOoxml) {
        const paragraphs = doc.body.paragraphs;
        paragraphs.load("items, text, style, styleBuiltIn");
        await context.sync();

        let tocAnchorIndex = -1;
        let existingTocParas = [];
        for (let i = 0; i < paragraphs.items.length; i++) {
          const t = (paragraphs.items[i].text || "").trim();
          if (/^MỤC LỤC$/i.test(t) && !isTocParagraph(paragraphs.items[i])) {
            tocAnchorIndex = i;
            if (i + 1 < paragraphs.items.length) {
              const nextP = paragraphs.items[i + 1];
              let hasTocXml = false;
              try {
                const nextXml = nextP.getOoxml();
                await context.sync();
                hasTocXml = /TOC\s+\\[ohzufc]|PAGEREF|_Toc\d+/i.test(nextXml.value || "");
              } catch (e) {}

              if (hasTocXml || isTocParagraph(nextP) || /^\s*TOC\s+\\o\b/i.test((nextP.text || "").trim())) {
                existingTocParas.push(nextP);
                for (let j = i + 2; j < paragraphs.items.length; j++) {
                  const cand = paragraphs.items[j];
                  if (isTocParagraph(cand) || /^\s*TOC\s+\\o\b/i.test((cand.text || "").trim())) {
                    existingTocParas.push(cand);
                  } else {
                    break;
                  }
                }
              }
            }
            break;
          }
        }

        const tocFieldOoxml = buildTocFieldOoxml(depthStr, activeFont);

        if (tocAnchorIndex !== -1) {
          if (existingTocParas.length > 0) {
            for (let k = existingTocParas.length - 1; k >= 1; k--) {
              existingTocParas[k].delete();
            }
            existingTocParas[0].getRange().insertOoxml(tocFieldOoxml, Word.InsertLocation.replace);
            mode = "updated_existing";
          } else {
            const tocHolder = paragraphs.items[tocAnchorIndex].insertParagraph("", Word.InsertLocation.after);
            tocHolder.getRange().insertOoxml(tocFieldOoxml, Word.InsertLocation.replace);
            mode = "inserted_after_heading";
          }
        } else {
          const sel = doc.getSelection();
          const titleP = sel.insertParagraph("MỤC LỤC", Word.InsertLocation.before);
          titleP.font.name = activeFont;
          titleP.font.size = 14;
          titleP.font.bold = true;
          titleP.firstLineIndent = 0;
          titleP.alignment = Word.Alignment.centered;
          titleP.spaceBefore = 0;
          titleP.spaceAfter = 12;
          const tocHolder = titleP.insertParagraph("", Word.InsertLocation.after);
          tocHolder.getRange().insertOoxml(tocFieldOoxml, Word.InsertLocation.replace);
          mode = "inserted_at_cursor";
        }

        await context.sync();
      }
    });

    const msgMap = {
      updated_existing: `✅ Đã cập nhật trường Mục lục (${depthStr}) có link bấm nhảy!\n• Chuột phải → Update Field để nạp số trang.\n• Trong Word: giữ Cmd+Click (Mac) / Ctrl+Click (Win) để nhảy (PDF bấm 1 lần). Nếu chữ xanh gạch chân, bấm nút '🖤 Đen chữ Mục lục (giữ link bấm)'.`,
      inserted_after_heading: `✅ Đã chèn Mục lục (${depthStr}) có link nhảy ngay dưới tiêu đề MỤC LỤC!\n• Chuột phải → Update Field để hiện số trang.`,
      inserted_at_cursor: `✅ Đã tạo tiêu đề MỤC LỤC và chèn Mục lục (${depthStr}) có link nhảy!\n• Chuột phải → Update Field để hiện số trang.`
    };
    showBoxStatus("statusToc", msgMap[mode]);
  } catch (err) {
    showBoxStatus("statusToc", "❌ Lỗi tạo Mục lục: " + (err?.message || err), true);
  }
}

async function formatAllTocBlackKeepLinks() {
  try {
    const { font: activeFont, size: activeSize } = getActiveFontAndSize();
    showBoxStatus("statusToc", "⏳ Đang chuyển chữ Mục lục & Danh mục sang đen chuẩn (vẫn giữ link bấm nhảy)...");
    let updated = false;
    await Word.run(async (context) => {
      const doc = context.document;
      const bodyOoxml = doc.body.getOoxml();
      await context.sync();
      const res = patchTocStylesAndFieldsOoxml(bodyOoxml.value, {
        fontFamily: activeFont,
        fontSizePt: activeSize,
        replaceMode: "repair_only"
      });
      if (res.changed) {
        doc.body.insertOoxml(res.xml, Word.InsertLocation.replace);
        await context.sync();
        updated = true;
      }
    });
    showBoxStatus(
      "statusToc",
      updated
        ? "✅ Đã chuyển toàn bộ Mục lục & Danh mục Bảng/Hình thành chữ ĐEN không gạch chân mà VẪN GIỮ link bấm nhảy!\n• Trên Word: giữ Cmd+Click (Mac) / Ctrl+Click (Win) để nhảy tới mục; khi xuất PDF chỉ cần bấm 1 chạm."
        : "✅ Mục lục & Danh mục hiện đã ở chữ đen chuẩn và sẵn sàng link bấm nhảy (giữ Cmd+Click trên Mac / Ctrl+Click trên Win)!"
    );
  } catch (err) {
    showBoxStatus("statusToc", "❌ Lỗi chỉnh màu đen Mục lục: " + (err?.message || err), true);
  }
}

function buildCaptionListOoxml(label = "Bảng", fontFamily = "Times New Roman") {
  const isFig = label === "Hình";
  const flag = isFig ? "H" : "B";
  const displayLabel = isFig ? "Hình" : "Bảng";
  const font = fontFamily || "Times New Roman";
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
    '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships></pkg:xmlData></pkg:part>' +
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
    '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    '<w:p>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      `<w:r><w:instrText xml:space="preserve"> TOC \\h \\z \\f ${flag} </w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      `<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:i/><w:color w:val="64748B"/><w:sz w:val="26"/></w:rPr>` +
      `<w:t>Nhấn chuột phải vào đây → chọn Update Field để hiển thị Danh mục ${displayLabel} (nên chạy nút Chuẩn hóa chú thích trước)</w:t></w:r>` +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
    '</w:p>' +
    '</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>'
  );
}

function buildNormalizedCaptionOoxml(opts) {
  const {
    labelPart,
    descPart,
    fullTcText,
    flag,
    align = "left",
    fontSizePt = 12,
    boldLabel = true,
    italicDesc = false
  } = opts;

  const escXml = (s) =>
    String(s || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  const escTcArg = (s) => String(s || "").replace(/"/g, '\\"');
  const szHalf = Math.round((fontSizePt || 12) * 2);
  const labelBoldXml = boldLabel ? "<w:b/><w:bCs/>" : "";
  const descItalicXml = italicDesc ? "<w:i/><w:iCs/>" : "";
  const jcVal = align === "center" ? "center" : "left";

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
    '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships></pkg:xmlData></pkg:part>' +
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
    '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    '<w:p>' +
      `<w:pPr><w:spacing w:before="120" w:after="80" w:line="276" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="${jcVal}"/></w:pPr>` +
      '<w:r>' +
        `<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>${labelBoldXml}<w:color w:val="000000"/><w:sz w:val="${szHalf}"/><w:szCs w:val="${szHalf}"/></w:rPr>` +
        `<w:t xml:space="preserve">${escXml(labelPart)}</w:t>` +
      '</w:r>' +
      (descPart
        ? '<w:r>' +
            `<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>${descItalicXml}<w:color w:val="000000"/><w:sz w:val="${szHalf}"/><w:szCs w:val="${szHalf}"/></w:rPr>` +
            `<w:t xml:space="preserve">${escXml(descPart)}</w:t>` +
          '</w:r>'
        : "") +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      `<w:r><w:instrText xml:space="preserve"> TC "${escXml(escTcArg(fullTcText))}" \\f ${flag} \\l 1 </w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
    '</w:p>' +
    '</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>'
  );
}

async function normalizeAllExistingCaptions() {
  try {
    const capSize = parseFloat(document.getElementById("sizeCaption")?.value) || 12;
    const boldLabel = document.getElementById("optBoldCaptionLabel")?.checked !== false;
    const italicDesc = !!document.getElementById("optItalicCaptionDesc")?.checked;
    showBoxStatus("statusToc", "⏳ Đang quét & chuẩn hóa toàn bộ chú thích Bảng/Hình + Nguồn...");

    let tableCount = 0;
    let figureCount = 0;
    let sourceCount = 0;

    await Word.run(async (context) => {
      const doc = context.document;
      const { paragraphs } = await loadContentParagraphs(context, doc, "items,text,style,styleBuiltIn");

      const capRegex = /^(Bảng|Hình|Biểu đồ|Sơ đồ|Table|Figure)\s+(\d+(?:\.\d+)*)\s*([:.\-–—]?)\s*(.*)$/i;
      const srcRegex = /^(Nguồn|Source)\s*([:.]?)\s*(.+)$/i;

      const batchSize = 25;
      for (let i = 0; i < paragraphs.length; i += batchSize) {
        const chunk = paragraphs.slice(i, i + batchSize);
        for (const p of chunk) {
          if (isTocParagraph(p) || isHeadingParagraph(p)) continue;
          const txt = (p.text || "").replace(/\s+/g, " ").trim();
          if (!txt) continue;

          const capMatch = txt.match(capRegex);
          if (capMatch && txt.length <= 260) {
            const rawType = capMatch[1];
            const numStr = capMatch[2];
            const sep = capMatch[3] || ":";
            const desc = (capMatch[4] || "").trim();
            const isTable = /^(Bảng|Table)$/i.test(rawType);
            const normType = isTable
              ? "Bảng"
              : /^Biểu đồ$/i.test(rawType)
                ? "Biểu đồ"
                : /^Sơ đồ$/i.test(rawType)
                  ? "Sơ đồ"
                  : /^Figure$/i.test(rawType)
                    ? "Figure"
                    : "Hình";
            const labelPart = `${normType} ${numStr}${sep}${desc ? " " : ""}`;
            const fullTcText = desc ? `${normType} ${numStr}${sep} ${desc}` : `${normType} ${numStr}`;
            const flag = isTable ? "B" : "H";
            const align = isTable ? "left" : "center";

            const capOoxml = buildNormalizedCaptionOoxml({
              labelPart,
              descPart: desc,
              fullTcText,
              flag,
              align,
              fontSizePt: capSize,
              boldLabel,
              italicDesc
            });
            p.getRange().insertOoxml(capOoxml, Word.InsertLocation.replace);
            if (isTable) tableCount++;
            else figureCount++;
            continue;
          }

          if (srcRegex.test(txt) && txt.length <= 260) {
            p.firstLineIndent = 0;
            p.spaceBefore = 2;
            p.spaceAfter = 6;
            p.font.name = "Times New Roman";
            p.font.color = "#000000";
            p.font.size = Math.max(10, capSize - 1);
            p.font.bold = false;
            p.font.italic = true;
            sourceCount++;
          }
        }
        await context.sync();
      }
      await fitImagesAndTablesSafe(context, doc, true);
    });

    showBoxStatus(
      "statusToc",
      `✅ Đã căn giữa hình ảnh + chuẩn hóa ${tableCount} chú thích Bảng, ${figureCount} chú thích Hình và ${sourceCount} dòng Nguồn! Tiếp theo bấm 📊 Danh mục Bảng / 🖼️ Danh mục Hình → Update Field.`
    );
  } catch (err) {
    showBoxStatus("statusToc", "❌ Lỗi chuẩn hóa chú thích: " + (err?.message || err), true);
  }
}

function patchAlignAndFitImagesOoxml(pkgXmlStr, opts = {}) {
  const { keepLandscape = true } = opts;
  const MAX_PORTRAIT_EMU = 5580000;  // 15.5 cm
  const MAX_LANDSCAPE_EMU = 8820000; // 24.5 cm
  const MAX_PORTRAIT_DXA = 8787;
  const MAX_LANDSCAPE_DXA = 13890;

  const { W_NS, docXml, bodyEl } = parseBodyOoxmlPackage(pkgXmlStr);
  const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

  const getWAttr = (el, localName) =>
    (el && ((W_NS ? el.getAttributeNS(W_NS, localName) : "") || el.getAttribute("w:" + localName) || el.getAttribute(localName))) || "";
  const setWAttr = (el, localName, val) => {
    if (W_NS) el.setAttributeNS(W_NS, "w:" + localName, val);
    else el.setAttribute("w:" + localName, val);
  };
  const getParaText = (el) =>
    Array.from(el.getElementsByTagName("*"))
      .filter((n) => n.localName === "t")
      .map((n) => n.textContent || "")
      .join("")
      .replace(/[\r\n\v\t\s]+/g, " ")
      .trim();

  const isCoverTbl = (tblEl) => {
    const trs = Array.from(tblEl.children || []).filter((c) => c.localName === "tr");
    const tcs = trs[0] ? Array.from(trs[0].children || []).filter((c) => c.localName === "tc") : [];
    return trs.length === 1 && tcs.length === 1 && isCoverTextMarker(getParaText(tblEl).toUpperCase());
  };

  const PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
    "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
    "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"
  ];
  const insertInPprOrder = (pPr, newEl) => {
    const idx = PPR_ORDER.indexOf(newEl.localName);
    for (const ch of Array.from(pPr.children || [])) {
      if (PPR_ORDER.indexOf(ch.localName) > idx) {
        pPr.insertBefore(newEl, ch);
        return;
      }
    }
    pPr.appendChild(newEl);
  };

  // Gom các phần tử top-level của body theo Section để nhận diện Dọc / Ngang
  const sections = [];
  let curBlocks = [];
  for (const ch of Array.from(bodyEl.children || [])) {
    if (ch.localName === "sectPr") {
      sections.push({ blocks: curBlocks, sectPr: ch });
      curBlocks = [];
      continue;
    }
    curBlocks.push(ch);
    if (ch.localName === "p") {
      const pPr = Array.from(ch.children || []).find((c) => c.localName === "pPr");
      const sp = pPr ? Array.from(pPr.children || []).find((c) => c.localName === "sectPr") : null;
      if (sp) {
        sections.push({ blocks: curBlocks, sectPr: sp });
        curBlocks = [];
      }
    }
  }
  if (curBlocks.length > 0) sections.push({ blocks: curBlocks, sectPr: null });

  const stats = { totalPics: 0, centeredPics: 0, resizedPics: 0, resizedTables: 0, fixedSources: 0, changed: false };
  const srcRegex = /^(?:Nguồn|Source)\s*[:.]/i;

  const isSectionLandscape = (sectPr) => {
    if (!sectPr) return false;
    const pgSz = Array.from(sectPr.children || []).find((c) => c.localName === "pgSz");
    if (!pgSz) return false;
    const orient = getWAttr(pgSz, "orient").toLowerCase();
    if (orient === "landscape") return true;
    const w = parseInt(getWAttr(pgSz, "w") || "0", 10);
    const h = parseInt(getWAttr(pgSz, "h") || "0", 10);
    return w > 0 && h > 0 && w > h;
  };

  for (const sec of sections) {
    // Bỏ qua toàn bộ Section Bìa (chứa bảng Bìa hoặc chữ Bìa thuần)
    const secHasCover = sec.blocks.some((b) => {
      if (b.localName === "tbl") return isCoverTbl(b);
      if (b.localName === "p") {
        const txt = getParaText(b);
        return txt.length > 0 && !FRONT_MATTER_TITLE_REGEX.test(txt) && isCoverTextMarker(txt.toUpperCase());
      }
      return false;
    });
    if (secHasCover) continue;

    const isLand = keepLandscape && isSectionLandscape(sec.sectPr);
    const maxEmu = isLand ? MAX_LANDSCAPE_EMU : MAX_PORTRAIT_EMU;
    const maxDxa = isLand ? MAX_LANDSCAPE_DXA : MAX_PORTRAIT_DXA;

    for (const block of sec.blocks) {
      if (block.localName === "tbl") {
        // Kiểm tra chiều rộng bảng vượt lề & xóa thụt bảng nếu có
        const tblPr = Array.from(block.children || []).find((c) => c.localName === "tblPr");
        if (tblPr) {
          const tblW = Array.from(tblPr.children || []).find((c) => c.localName === "tblW");
          if (tblW && (getWAttr(tblW, "type") || "dxa").toLowerCase() === "dxa") {
            const curW = parseInt(getWAttr(tblW, "w") || "0", 10);
            if (curW > maxDxa) {
              setWAttr(tblW, "w", String(maxDxa));
              stats.resizedTables++;
              stats.changed = true;
            }
          }
          const tblInd = Array.from(tblPr.children || []).find((c) => c.localName === "tblInd");
          if (tblInd) {
            const indW = parseInt(getWAttr(tblInd, "w") || "0", 10);
            if (indW !== 0) {
              setWAttr(tblInd, "w", "0");
              stats.changed = true;
            }
          }
        }
      }

      const paras = block.localName === "p"
        ? [block]
        : Array.from(block.getElementsByTagName("*")).filter((n) => n.localName === "p");

      for (const pEl of paras) {
        const txt = getParaText(pEl);
        const allDesc = Array.from(pEl.getElementsByTagName("*"));
        const wpContainers = allDesc.filter((n) => n.localName === "inline" || n.localName === "anchor");
        const vmlShapes = allDesc.filter((n) => n.localName === "pict");

        // Xử lý dòng Nguồn: ... bị thụt đầu dòng
        if (block.localName === "p" && srcRegex.test(txt) && txt.length <= 260) {
          const pPr = Array.from(pEl.children || []).find((c) => c.localName === "pPr");
          const ind = pPr ? Array.from(pPr.children || []).find((c) => c.localName === "ind") : null;
          if (ind && (parseInt(getWAttr(ind, "firstLine") || "0", 10) !== 0 || parseInt(getWAttr(ind, "left") || "0", 10) !== 0)) {
            setWAttr(ind, "left", "0");
            setWAttr(ind, "right", "0");
            setWAttr(ind, "firstLine", "0");
            stats.fixedSources++;
            stats.changed = true;
          }
        }

        if (wpContainers.length === 0 && vmlShapes.length === 0) continue;

        // Tránh đếm trùng trong mc:Fallback khi đã có mc:Choice (drawing)
        const activeWp = wpContainers.filter((wpc) => {
          let cur = wpc.parentNode;
          while (cur && cur !== pEl) {
            if (cur.localName === "Fallback") return false;
            cur = cur.parentNode;
          }
          return true;
        });
        const picCountHere = activeWp.length > 0 ? activeWp.length : vmlShapes.length;
        stats.totalPics += picCountHere;

        let anyScaled = false;
        let anyCentered = false;

        for (const wpc of activeWp) {
          const ext = Array.from(wpc.children || []).find((c) => c.localName === "extent");
          if (ext) {
            const cx = parseInt(ext.getAttribute("cx") || "0", 10);
            const cy = parseInt(ext.getAttribute("cy") || "0", 10);
            if (cx > maxEmu && cy > 0) {
              const ratio = maxEmu / cx;
              const newCx = String(maxEmu);
              const newCy = String(Math.round(cy * ratio));
              ext.setAttribute("cx", newCx);
              ext.setAttribute("cy", newCy);
              // Đồng bộ <a:ext> trong <a:xfrm> bên trong graphicData
              for (const xfrm of Array.from(wpc.getElementsByTagName("*")).filter((n) => n.localName === "xfrm")) {
                const aExt = Array.from(xfrm.children || []).find((c) => c.localName === "ext");
                if (aExt) {
                  aExt.setAttribute("cx", newCx);
                  aExt.setAttribute("cy", newCy);
                }
              }
              anyScaled = true;
            }
          }

          // Nếu là ảnh floating (<wp:anchor>) -> căn giữa theo lề ngang để không bị lệch khi từng kéo tay
          if (wpc.localName === "anchor") {
            let posH = Array.from(wpc.children || []).find((c) => c.localName === "positionH");
            if (posH) {
              const curRel = posH.getAttribute("relativeFrom") || "";
              const alignNode = Array.from(posH.children || []).find((c) => c.localName === "align");
              const curAlign = alignNode ? (alignNode.textContent || "").trim() : "";
              if (curRel !== "margin" || curAlign !== "center") {
                posH.setAttribute("relativeFrom", "margin");
                for (const ch of Array.from(posH.children || [])) posH.removeChild(ch);
                const newAlign = docXml.createElementNS(WP_NS, "wp:align");
                newAlign.textContent = "center";
                posH.appendChild(newAlign);
                anyCentered = true;
              }
            }
          }
        }

        // Căn giữa đoạn chứa hình nếu đoạn không phải câu văn dài chứa icon nhỏ
        const isFigurePara = txt === "" || txt.length <= 20 || /^(?:Hình|Biểu đồ|Sơ đồ|Figure)\b/i.test(txt);
        if (isFigurePara) {
          let pPr = Array.from(pEl.children || []).find((c) => c.localName === "pPr");
          if (!pPr) {
            pPr = docXml.createElementNS(W_NS, "w:pPr");
            pEl.insertBefore(pPr, pEl.firstChild || null);
          }
          const oldInd = Array.from(pPr.children || []).find((c) => c.localName === "ind");
          const oldJc = Array.from(pPr.children || []).find((c) => c.localName === "jc");
          const oldSpacing = Array.from(pPr.children || []).find((c) => c.localName === "spacing");

          const indDirty = !oldInd ||
            parseInt(getWAttr(oldInd, "firstLine") || "0", 10) !== 0 ||
            parseInt(getWAttr(oldInd, "left") || "0", 10) !== 0 ||
            parseInt(getWAttr(oldInd, "right") || "0", 10) !== 0;
          const jcDirty = !oldJc || getWAttr(oldJc, "val").toLowerCase() !== "center";
          const lineRuleExact = oldSpacing && getWAttr(oldSpacing, "lineRule").toLowerCase() === "exact";

          if (indDirty || jcDirty || lineRuleExact) {
            for (const ch of Array.from(pPr.children || [])) {
              if (["ind", "jc"].includes(ch.localName) || (lineRuleExact && ch.localName === "spacing")) {
                pPr.removeChild(ch);
              }
            }
            const newInd = docXml.createElementNS(W_NS, "w:ind");
            setWAttr(newInd, "left", "0");
            setWAttr(newInd, "right", "0");
            setWAttr(newInd, "firstLine", "0");
            insertInPprOrder(pPr, newInd);

            const newJc = docXml.createElementNS(W_NS, "w:jc");
            setWAttr(newJc, "val", "center");
            insertInPprOrder(pPr, newJc);

            if (lineRuleExact) {
              const newSp = docXml.createElementNS(W_NS, "w:spacing");
              setWAttr(newSp, "before", "120");
              setWAttr(newSp, "after", "80");
              setWAttr(newSp, "lineRule", "auto");
              insertInPprOrder(pPr, newSp);
            }
            anyCentered = true;
          }
        }

        if (anyScaled) { stats.resizedPics += picCountHere; stats.changed = true; }
        if (anyCentered) { stats.centeredPics += picCountHere; stats.changed = true; }
      }
    }
  }

  return {
    xml: new XMLSerializer().serializeToString(docXml),
    stats
  };
}

async function alignAllImagesCenterAndFit() {
  try {
    const keepLandscape = document.getElementById("optKeepLandscape")?.checked !== false;
    showBoxStatus("statusToc", "⏳ Đang căn giữa & chỉnh vừa lề toàn bộ Hình ảnh / Bảng...");
    let stats = { totalPics: 0, centeredPics: 0, resizedPics: 0, resizedTables: 0, fixedSources: 0 };

    await Word.run(async (context) => {
      const doc = context.document;
      let ooxmlHandled = false;
      try {
        const bodyOoxml = doc.body.getOoxml();
        await context.sync();
        const res = patchAlignAndFitImagesOoxml(bodyOoxml.value, { keepLandscape });
        stats = res.stats;
        if (res.changed) {
          doc.body.insertOoxml(res.xml, Word.InsertLocation.replace);
          await context.sync();
        }
        ooxmlHandled = stats.totalPics > 0 || stats.resizedTables > 0 || stats.fixedSources > 0;
      } catch (ooxmlErr) {}

      if (!ooxmlHandled) {
        const fallbackStats = await fitImagesAndTablesSafe(context, doc, keepLandscape);
        if (fallbackStats.totalPics > 0 || fallbackStats.resizedTables > 0) {
          stats = { ...stats, ...fallbackStats };
        }
      }
    });

    showBoxStatus(
      "statusToc",
      `✅ Đã rà soát ${stats.totalPics} hình ảnh: căn giữa & xóa thụt lề ${stats.centeredPics} hình, thu gọn ${stats.resizedPics} hình, ${stats.resizedTables} bảng vượt lề & ${stats.fixedSources} dòng Nguồn!`
    );
  } catch (err) {
    showBoxStatus("statusToc", "❌ Lỗi căn giữa hình ảnh: " + (err?.message || err), true);
  }
}

function buildOutlineLevel1TitleOoxml(titleText, fontSizePt = 14) {
  const escXml = (s) =>
    String(s || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  const szHalf = Math.round((fontSizePt || 14) * 2);
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
    '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships></pkg:xmlData></pkg:part>' +
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
    '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    '<w:p>' +
      '<w:pPr>' +
        '<w:spacing w:before="0" w:after="240" w:line="276" w:lineRule="auto"/>' +
        '<w:ind w:left="0" w:right="0" w:firstLine="0"/>' +
        '<w:jc w:val="center"/>' +
        '<w:outlineLvl w:val="0"/>' +
      '</w:pPr>' +
      '<w:r>' +
        `<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="${szHalf}"/><w:szCs w:val="${szHalf}"/></w:rPr>` +
        `<w:t xml:space="preserve">${escXml(titleText)}</w:t>` +
      '</w:r>' +
    '</w:p>' +
    '</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>'
  );
}

function patchParagraphOutlineLevel1Ooxml(pkgXmlStr, titleText, fontSizePt = 14) {
  if (typeof DOMParser === "undefined") {
    return buildOutlineLevel1TitleOoxml(titleText, fontSizePt);
  }
  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const PKG_NS = "http://schemas.openxmlformats.org/office/2006/xmlPackage";
  const docXml = new DOMParser().parseFromString(pkgXmlStr, "application/xml");
  if (docXml.getElementsByTagName("parsererror").length > 0) {
    return buildOutlineLevel1TitleOoxml(titleText, fontSizePt);
  }

  const parts = Array.from(docXml.getElementsByTagNameNS(PKG_NS, "part"));
  const mainPart = parts.find((pt) => pt.getAttribute("pkg:name") === "/word/document.xml" || pt.getAttribute("name") === "/word/document.xml");
  if (!mainPart) return buildOutlineLevel1TitleOoxml(titleText, fontSizePt);

  const pEl = mainPart.getElementsByTagNameNS(W_NS, "p")[0];
  if (!pEl) return buildOutlineLevel1TitleOoxml(titleText, fontSizePt);

  // Giữ nguyên sectPr / pageBreakBefore nếu có trong pPr, chỉ cập nhật định dạng & outlineLvl=0
  let pPr = Array.from(pEl.children).find((el) => el.localName === "pPr");
  if (!pPr) {
    pPr = docXml.createElementNS(W_NS, "w:pPr");
    pEl.insertBefore(pPr, pEl.firstChild);
  }

  const PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
    "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
    "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"
  ];
  const insertInPprOrder = (el) => {
    const idx = PPR_ORDER.indexOf(el.localName);
    for (const ch of Array.from(pPr.children)) {
      if (PPR_ORDER.indexOf(ch.localName) > idx) {
        pPr.insertBefore(el, ch);
        return;
      }
    }
    pPr.appendChild(el);
  };
  const removePpr = (names) => {
    for (const ch of Array.from(pPr.children)) {
      if (names.includes(ch.localName)) pPr.removeChild(ch);
    }
  };

  removePpr(["pStyle", "spacing", "ind", "jc", "outlineLvl"]);

  const spacing = docXml.createElementNS(W_NS, "w:spacing");
  spacing.setAttributeNS(W_NS, "w:before", "0");
  spacing.setAttributeNS(W_NS, "w:after", "240");
  spacing.setAttributeNS(W_NS, "w:line", "276");
  spacing.setAttributeNS(W_NS, "w:lineRule", "auto");
  insertInPprOrder(spacing);

  const ind = docXml.createElementNS(W_NS, "w:ind");
  ind.setAttributeNS(W_NS, "w:left", "0");
  ind.setAttributeNS(W_NS, "w:right", "0");
  ind.setAttributeNS(W_NS, "w:firstLine", "0");
  insertInPprOrder(ind);

  const jc = docXml.createElementNS(W_NS, "w:jc");
  jc.setAttributeNS(W_NS, "w:val", "center");
  insertInPprOrder(jc);

  const outlineLvl = docXml.createElementNS(W_NS, "w:outlineLvl");
  outlineLvl.setAttributeNS(W_NS, "w:val", "0");
  insertInPprOrder(outlineLvl);

  // Loại bỏ các run cũ và tạo 1 run chuẩn Times New Roman, đậm, đen, IN HOA
  for (const ch of Array.from(pEl.children)) {
    if (ch.localName === "r" || ch.localName === "hyperlink") {
      pEl.removeChild(ch);
    }
  }
  const szHalf = String(Math.round((fontSizePt || 14) * 2));
  const rEl = docXml.createElementNS(W_NS, "w:r");
  const rPr = docXml.createElementNS(W_NS, "w:rPr");
  const rFonts = docXml.createElementNS(W_NS, "w:rFonts");
  rFonts.setAttributeNS(W_NS, "w:ascii", "Times New Roman");
  rFonts.setAttributeNS(W_NS, "w:hAnsi", "Times New Roman");
  rFonts.setAttributeNS(W_NS, "w:cs", "Times New Roman");
  const bEl = docXml.createElementNS(W_NS, "w:b");
  const bCsEl = docXml.createElementNS(W_NS, "w:bCs");
  const colEl = docXml.createElementNS(W_NS, "w:color");
  colEl.setAttributeNS(W_NS, "w:val", "000000");
  const szEl = docXml.createElementNS(W_NS, "w:sz");
  szEl.setAttributeNS(W_NS, "w:val", szHalf);
  const szCsEl = docXml.createElementNS(W_NS, "w:szCs");
  szCsEl.setAttributeNS(W_NS, "w:val", szHalf);
  rPr.appendChild(rFonts);
  rPr.appendChild(bEl);
  rPr.appendChild(bCsEl);
  rPr.appendChild(colEl);
  rPr.appendChild(szEl);
  rPr.appendChild(szCsEl);
  const tEl = docXml.createElementNS(W_NS, "w:t");
  tEl.setAttribute("xml:space", "preserve");
  tEl.textContent = titleText;
  rEl.appendChild(rPr);
  rEl.appendChild(tEl);
  pEl.appendChild(rEl);

  return new XMLSerializer().serializeToString(docXml);
}

const FRONT_MATTER_TITLE_REGEX = /^(LỜI CẢM ƠN|LỜI CAM ĐOAN|LỜI NÓI ĐẦU|LỜI MỞ ĐẦU|PHẦN MỞ ĐẦU|TÓM TẮT(?:\s+LUẬN VĂN|\s+KHÓA LUẬN|\s+ĐỀ ÁN)?|ABSTRACT|NHẬN XÉT CỦA .*|PHIẾU (?:NHẬN XÉT|ĐÁNH GIÁ).*|DANH SÁCH (?:NHÓM|THÀNH VIÊN).*|BẢNG PHÂN CÔNG.*|DANH MỤC (?:CÁC )?(?:TỪ |CHỮ )?VIẾT TẮT.*|DANH MỤC (?:CÁC )?BẢNG(?: BIỂU)?|DANH MỤC (?:CÁC )?HÌNH(?: VẼ| ẢNH)?|DANH MỤC (?:CÁC )?(?:SƠ ĐỒ|BIỂU ĐỒ).*|MỤC LỤC)$/i;

function patchFrontMatterOutlineLevelsOoxml(pkgXmlStr, opts = {}) {
  const {
    selectedTexts = [],
    fontSizePt = 14,
    fontFamily = "Times New Roman"
  } = opts;
  const { W_NS, docXml, bodyEl } = parseBodyOoxmlPackage(pkgXmlStr);
  const normText = (s) => String(s || "").replace(/[\r\n\v\t\s]+/g, " ").trim().toUpperCase();
  const selectedSet = new Set((selectedTexts || []).map(normText).filter(Boolean));
  const useSelection = selectedSet.size > 0;
  const szHalf = String(Math.round((parseFloat(fontSizePt) || 14) * 2));

  const getAttrVal = (el, localName) =>
    (el && ((W_NS ? el.getAttributeNS(W_NS, localName) : "") || el.getAttribute("w:" + localName) || el.getAttribute(localName))) || "";
  const setAttrVal = (el, localName, val) => {
    if (W_NS) el.setAttributeNS(W_NS, "w:" + localName, val);
    else el.setAttribute("w:" + localName, val);
  };
  const getParaText = (el) =>
    Array.from(el.getElementsByTagName("*"))
      .filter((n) => n.localName === "t")
      .map((n) => n.textContent || "")
      .join("")
      .replace(/[\r\n\v\t\s]+/g, " ")
      .trim();

  const isCoverTbl = (tblEl) => {
    const trs = Array.from(tblEl.children || []).filter((c) => c.localName === "tr");
    const tcs = trs[0] ? Array.from(trs[0].children || []).filter((c) => c.localName === "tc") : [];
    return trs.length === 1 && tcs.length === 1 && isCoverTextMarker(getParaText(tblEl).toUpperCase());
  };

  const isTocEntry = (pEl, insideSdt = false) => {
    if (insideSdt) return true;
    const pPr = Array.from(pEl.children || []).find((c) => c.localName === "pPr");
    const pStyle = pPr ? Array.from(pPr.children || []).find((c) => c.localName === "pStyle") : null;
    const stVal = pStyle ? getAttrVal(pStyle, "val").toLowerCase() : "";
    if (/^(?:toc\d*|tableoffigures|mucluc|mục lục)/.test(stVal)) return true;
    const allDesc = Array.from(pEl.getElementsByTagName("*"));
    if (allDesc.some((n) => n.localName === "hyperlink" && /^_Toc/i.test(getAttrVal(n, "anchor")))) return true;
    if (allDesc.some((n) => n.localName === "instrText" && /\b(?:TOC|PAGEREF)\b|_Toc\d+/i.test(n.textContent || ""))) return true;
    if (allDesc.some((n) => n.localName === "fldSimple" && /\b(?:TOC|PAGEREF)\b|_Toc\d+/i.test(getAttrVal(n, "instr")))) return true;
    return false;
  };

  const PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
    "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
    "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"
  ];

  const applyOutlineLevel1 = (pEl, titleUpper) => {
    let pPr = Array.from(pEl.children || []).find((c) => c.localName === "pPr");
    if (!pPr) {
      pPr = docXml.createElementNS(W_NS, "w:pPr");
      pEl.insertBefore(pPr, pEl.firstChild || null);
    }
    for (const ch of Array.from(pPr.children || [])) {
      if (["pStyle", "spacing", "ind", "jc", "outlineLvl", "rPr"].includes(ch.localName)) {
        pPr.removeChild(ch);
      }
    }
    const insertOrdered = (el) => {
      const idx = PPR_ORDER.indexOf(el.localName);
      for (const ch of Array.from(pPr.children || [])) {
        if (PPR_ORDER.indexOf(ch.localName) > idx) {
          pPr.insertBefore(el, ch);
          return;
        }
      }
      pPr.appendChild(el);
    };

    const spacing = docXml.createElementNS(W_NS, "w:spacing");
    setAttrVal(spacing, "before", "0");
    setAttrVal(spacing, "after", "240");
    setAttrVal(spacing, "line", "276");
    setAttrVal(spacing, "lineRule", "auto");
    insertOrdered(spacing);

    const ind = docXml.createElementNS(W_NS, "w:ind");
    setAttrVal(ind, "left", "0");
    setAttrVal(ind, "right", "0");
    setAttrVal(ind, "firstLine", "0");
    insertOrdered(ind);

    const jc = docXml.createElementNS(W_NS, "w:jc");
    setAttrVal(jc, "val", "center");
    insertOrdered(jc);

    const outlineLvl = docXml.createElementNS(W_NS, "w:outlineLvl");
    setAttrVal(outlineLvl, "val", "0");
    insertOrdered(outlineLvl);

    for (const ch of Array.from(pEl.children || [])) {
      if (ch.localName === "r" || ch.localName === "hyperlink") {
        pEl.removeChild(ch);
      }
    }
    const rEl = docXml.createElementNS(W_NS, "w:r");
    const rPr = docXml.createElementNS(W_NS, "w:rPr");
    const rf = docXml.createElementNS(W_NS, "w:rFonts");
    setAttrVal(rf, "ascii", fontFamily);
    setAttrVal(rf, "hAnsi", fontFamily);
    setAttrVal(rf, "cs", fontFamily);
    const b = docXml.createElementNS(W_NS, "w:b");
    const bCs = docXml.createElementNS(W_NS, "w:bCs");
    const col = docXml.createElementNS(W_NS, "w:color");
    setAttrVal(col, "val", "000000");
    const sz = docXml.createElementNS(W_NS, "w:sz");
    setAttrVal(sz, "val", szHalf);
    const szCs = docXml.createElementNS(W_NS, "w:szCs");
    setAttrVal(szCs, "val", szHalf);
    rPr.appendChild(rf);
    rPr.appendChild(b);
    rPr.appendChild(bCs);
    rPr.appendChild(col);
    rPr.appendChild(sz);
    rPr.appendChild(szCs);
    const tEl = docXml.createElementNS(W_NS, "w:t");
    tEl.setAttribute("xml:space", "preserve");
    tEl.textContent = titleUpper;
    rEl.appendChild(rPr);
    rEl.appendChild(tEl);
    pEl.appendChild(rEl);
  };

  let updatedCount = 0;
  const updatedTitles = [];
  let stopBeforeCh1 = false;

  const walkBlock = (el, inCover, inTocSdt, allowTableMatch) => {
    if (stopBeforeCh1) return;
    if (el.localName === "tbl") {
      if (isCoverTbl(el)) return;
      for (const ch of Array.from(el.children || [])) {
        walkBlock(ch, inCover, inTocSdt, true);
        if (stopBeforeCh1) break;
      }
      return;
    }
    if (el.localName === "sdt") {
      const isTocSdt = Array.from(el.getElementsByTagName("*")).some(
        (n) => n.localName === "docPartGallery" && /table of contents|table of figures|toc/i.test(getAttrVal(n, "val"))
      );
      for (const ch of Array.from(el.children || [])) {
        walkBlock(ch, inCover, inTocSdt || isTocSdt, allowTableMatch);
        if (stopBeforeCh1) break;
      }
      return;
    }
    if (el.localName === "p") {
      if (inCover || isTocEntry(el, inTocSdt)) return;
      const txt = getParaText(el);
      if (!txt) return;
      const upper = txt.toUpperCase();
      if (!useSelection && !allowTableMatch && /^(?:CHƯƠNG|CHUONG|CHAPTER)\s+1(?:\b|[:.\-\s])|^(?:PHẦN|PART)\s+(?:I|1)(?:\b|[:.\-\s])/i.test(txt)) {
        stopBeforeCh1 = true;
        return;
      }
      const matched = useSelection
        ? selectedSet.has(upper)
        : !isCoverTextMarker(upper) && FRONT_MATTER_TITLE_REGEX.test(txt);
      if (matched) {
        applyOutlineLevel1(el, upper);
        updatedCount++;
        updatedTitles.push(upper);
      }
      return;
    }
    for (const ch of Array.from(el.children || [])) {
      walkBlock(ch, inCover, inTocSdt, allowTableMatch);
      if (stopBeforeCh1) break;
    }
  };

  for (const ch of Array.from(bodyEl.children || [])) {
    if (ch.localName === "sectPr") break;
    walkBlock(ch, false, false, false);
    if (stopBeforeCh1) break;
  }

  return {
    xml: new XMLSerializer().serializeToString(docXml),
    updatedCount,
    updatedTitles
  };
}

async function normalizeFrontMatterHeadings() {
  try {
    const h1Size = parseFloat(document.getElementById("sizeH1")?.value) || 14;
    const { font: activeFont } = getActiveFontAndSize();
    showBoxStatus("statusToc", "⏳ Đang gắn Outline Level 1 cho mục phần đầu (không làm lệch số Chương)...");
    let updatedCount = 0;
    let updatedTitles = [];
    let usedSelection = false;

    await Word.run(async (context) => {
      const doc = context.document;
      const sel = doc.getSelection();
      sel.load("text");
      await context.sync();

      const selectedTexts = [];
      let fallbackTargets = [];
      if ((sel.text || "").trim().length > 0) {
        usedSelection = true;
        const selParas = sel.paragraphs;
        selParas.load("items,text");
        await context.sync();
        for (const p of selParas.items) {
          const txt = (p.text || "").trim();
          if (txt) {
            selectedTexts.push(txt);
            fallbackTargets.push({ p, titleText: txt.toUpperCase() });
          }
        }
      }

      let ooxmlDone = false;
      try {
        const bodyOoxml = doc.body.getOoxml();
        await context.sync();
        const res = patchFrontMatterOutlineLevelsOoxml(bodyOoxml.value, {
          selectedTexts,
          fontSizePt: h1Size,
          fontFamily: activeFont
        });
        updatedCount = res.updatedCount;
        updatedTitles = res.updatedTitles;
        if (updatedCount > 0) {
          doc.body.insertOoxml(res.xml, Word.InsertLocation.replace);
          await context.sync();
          ooxmlDone = true;
        }
      } catch (bodyErr) {}

      if (!ooxmlDone && fallbackTargets.length > 0) {
        for (let idx = fallbackTargets.length - 1; idx >= 0; idx--) {
          const { p, titleText } = fallbackTargets[idx];
          try {
            const pXml = p.getOoxml();
            await context.sync();
            const patchedOoxml = patchParagraphOutlineLevel1Ooxml(pXml.value, titleText, h1Size);
            p.getRange().insertOoxml(patchedOoxml, Word.InsertLocation.replace);
            await context.sync();
            updatedCount++;
            updatedTitles.push(titleText);
          } catch (innerErr) {}
        }
      }
    });

    if (updatedCount === 0) {
      showBoxStatus(
        "statusToc",
        "⚠️ Không tìm thấy đề mục phần đầu phù hợp. Bạn có thể bôi đen trực tiếp dòng tiêu đề rồi bấm lại '📌 Phần đầu vào Mục lục'!",
        true
      );
      return;
    }

    const preview = updatedTitles.slice(0, 6).join(", ") + (updatedTitles.length > 6 ? `, +${updatedTitles.length - 6} mục` : "");
    showBoxStatus(
      "statusToc",
      (usedSelection
        ? `✅ Đã gắn trực tiếp Outline Level 1 cho ${updatedCount} tiêu đề đang bôi đen: ${preview}!\n`
        : `✅ Đã gắn Outline Level 1 cho ${updatedCount} đề mục phần đầu: ${preview}!\n`) +
        `• Heading 1 của Chương 1, 2, 3... hoàn toàn KHÔNG bị ảnh hưởng.\n` +
        `👉 Tiếp theo: bấm '📑 Tạo / Cập nhật Mục lục riêng' (hoặc chuột phải Mục lục → Update Field → chọn Update entire table) để nạp đủ trang i, ii, iii vào Mục lục!`
    );
  } catch (err) {
    showBoxStatus("statusToc", "❌ Lỗi gắn mục phần đầu: " + (err?.message || err), true);
  }
}

async function findAbbrevTableInDoc(context, doc, coverTableCount = 0) {
  const tables = doc.body.tables;
  tables.load("items,rowCount,columnCount");
  await context.sync();

  for (let i = coverTableCount; i < tables.items.length; i++) {
    const tbl = tables.items[i];
    if (tbl.rowCount < 2 || tbl.columnCount < 2 || tbl.columnCount > 4) continue;
    const rows = tbl.rows;
    rows.load("items");
    await context.sync();

    const firstRowCells = rows.items[0].cells;
    firstRowCells.load("items");
    await context.sync();

    const headerBodies = firstRowCells.items.map((c) => {
      c.body.load("text");
      return c.body;
    });
    await context.sync();

    const headerJoined = headerBodies.map((b) => (b.text || "").trim()).join(" | ").toUpperCase();
    if (
      headerJoined.includes("VIẾT TẮT") ||
      headerJoined.includes("KÝ HIỆU") ||
      headerJoined.includes("ABBREVIATION") ||
      (headerJoined.includes("THUẬT NGỮ") && headerJoined.includes("DIỄN GIẢI"))
    ) {
      return { table: tbl, tableIndex: i, rows: rows.items };
    }
  }
  return null;
}

async function formatAndSortAbbrevTable() {
  try {
    const h1Size = parseFloat(document.getElementById("sizeH1")?.value) || 14;
    showBoxStatus("statusToc", "⏳ Đang chuẩn hóa & sắp xếp A–Z bảng Danh mục từ viết tắt...");

    let sortedCount = 0;
    let found = false;

    await Word.run(async (context) => {
      const doc = context.document;
      const state = await inspectCoverState(context, doc);
      const { paragraphs } = await loadContentParagraphs(context, doc, "items,text,style,styleBuiltIn");

      // Gắn Outline Level 1 cho tiêu đề DANH MỤC TỪ VIẾT TẮT nếu có
      for (const p of paragraphs) {
        if (isTocParagraph(p)) continue;
        const t = (p.text || "").trim();
        if (/^DANH MỤC (?:CÁC )?(?:TỪ |CHỮ )?VIẾT TẮT$/i.test(t)) {
          try {
            const pXml = p.getOoxml();
            await context.sync();
            p.getRange().insertOoxml(patchParagraphOutlineLevel1Ooxml(pXml.value, t.toUpperCase(), h1Size), Word.InsertLocation.replace);
            await context.sync();
          } catch (e) {}
          break;
        }
      }

      const foundTbl = await findAbbrevTableInDoc(context, doc, state.coverTables.length);
      if (!foundTbl) return;
      found = true;

      const { table, rows } = foundTbl;
      const colCount = table.columnCount;
      const rowCellMatrix = [];
      for (const r of rows) {
        r.cells.load("items");
      }
      await context.sync();

      for (const r of rows) {
        const cellBodies = r.cells.items.map((c) => {
          c.body.load("text");
          return c.body;
        });
        rowCellMatrix.push({ row: r, cells: r.cells.items, bodies: cellBodies });
      }
      await context.sync();

      // Đọc dữ liệu từ hàng 1 trở đi (giữ nguyên hàng 0 làm header)
      const dataRows = [];
      for (let rIdx = 1; rIdx < rowCellMatrix.length; rIdx++) {
        const vals = rowCellMatrix[rIdx].bodies.map((b) => (b.text || "").replace(/\s+/g, " ").trim());
        if (vals.some((v) => v !== "")) {
          dataRows.push(vals);
        }
      }

      dataRows.sort((a, b) => (a[0] || "").localeCompare(b[0] || "", "vi", { sensitivity: "base" }));
      sortedCount = dataRows.length;

      // Chuẩn hóa độ rộng bảng tối đa 15.5 cm
      try {
        table.load("width");
        await context.sync();
        const maxW = 15.5 * 28.3465;
        if (table.width > maxW) table.width = maxW;
      } catch (e) {}

      // Format hàng tiêu đề (row 0)
      for (let c = 0; c < rowCellMatrix[0].cells.length; c++) {
        const cb = rowCellMatrix[0].bodies[c];
        const cp = cb.paragraphs;
        cp.load("items");
        await context.sync();
        for (const p of cp.items) {
          p.firstLineIndent = 0;
          p.spaceBefore = 3;
          p.spaceAfter = 3;
          p.alignment = Word.Alignment.centered;
          p.font.name = "Times New Roman";
          p.font.color = "#000000";
          p.font.size = 12;
          p.font.bold = true;
        }
      }

      // Ghi lại dữ liệu đã xếp A-Z vào từng ô
      for (let rIdx = 1; rIdx < rowCellMatrix.length; rIdx++) {
        const vals = dataRows[rIdx - 1] || new Array(colCount).fill("");
        for (let c = 0; c < rowCellMatrix[rIdx].bodies.length; c++) {
          const cb = rowCellMatrix[rIdx].bodies[c];
          cb.insertText(vals[c] || "", Word.InsertLocation.replace);
        }
      }
      await context.sync();

      for (let rIdx = 1; rIdx < rowCellMatrix.length; rIdx++) {
        for (let c = 0; c < rowCellMatrix[rIdx].bodies.length; c++) {
          const cp = rowCellMatrix[rIdx].bodies[c].paragraphs;
          cp.load("items");
        }
      }
      await context.sync();

      for (let rIdx = 1; rIdx < rowCellMatrix.length; rIdx++) {
        for (let c = 0; c < rowCellMatrix[rIdx].bodies.length; c++) {
          const cp = rowCellMatrix[rIdx].bodies[c].paragraphs;
          for (const p of cp.items) {
            p.firstLineIndent = 0;
            p.spaceBefore = 2;
            p.spaceAfter = 2;
            p.alignment = Word.Alignment.left;
            p.font.name = "Times New Roman";
            p.font.color = "#000000";
            p.font.size = 12;
            p.font.bold = false;
          }
        }
      }
      await context.sync();
    });

    if (!found) {
      showBoxStatus(
        "statusToc",
        "⚠️ Không tìm thấy bảng Danh mục từ viết tắt (cần có tiêu đề cột chứa 'Từ viết tắt' hoặc 'Ký hiệu').",
        true
      );
      return;
    }

    showBoxStatus(
      "statusToc",
      `✅ Đã chuẩn hóa & sắp xếp ${sortedCount} dòng từ viết tắt theo thứ tự A → Z (Times New Roman 12pt đen, gắn tiêu đề vào Mục lục)!`
    );
  } catch (err) {
    showBoxStatus("statusToc", "❌ Lỗi xử lý bảng Từ viết tắt: " + (err?.message || err), true);
  }
}

async function auditAbbreviationsInDoc() {
  try {
    showBoxStatus("statusToc", "⏳ Đang quét toàn bài đối chiếu với bảng Từ viết tắt...");
    let reportLines = [];
    let isClean = true;

    await Word.run(async (context) => {
      const doc = context.document;
      const state = await inspectCoverState(context, doc);
      const foundTbl = await findAbbrevTableInDoc(context, doc, state.coverTables.length);
      if (!foundTbl) {
        reportLines = ["⚠️ Không tìm thấy bảng Danh mục từ viết tắt trong tài liệu."];
        isClean = false;
        return;
      }

      const { rows } = foundTbl;
      for (const r of rows) r.cells.load("items");
      await context.sync();

      const col0Bodies = [];
      const col1Bodies = [];
      for (let rIdx = 1; rIdx < rows.length; rIdx++) {
        const c0 = rows[rIdx].cells.items[0].body;
        const c1 = rows[rIdx].cells.items[1]?.body;
        c0.load("text");
        if (c1) c1.load("text");
        col0Bodies.push(c0);
        col1Bodies.push(c1);
      }

      const { paragraphs } = await loadContentParagraphs(context, doc, "items,text,style,styleBuiltIn");
      await context.sync();

      const tableTokens = [];
      const typoHints = [];
      for (let idx = 0; idx < col0Bodies.length; idx++) {
        const raw0 = (col0Bodies[idx].text || "").trim();
        const raw1 = col1Bodies[idx] ? (col1Bodies[idx].text || "").trim() : "";
        if (!raw0) continue;
        if (/\(,\s*/.test(raw1)) {
          typoHints.push(`"${raw0}": cột 2 đang có "(, " thừa`);
        }
        const parts = raw0.split(/[\/,;]+/).map((s) => s.trim()).filter(Boolean);
        for (const pt of parts) {
          tableTokens.push({ token: pt, count: 0 });
        }
      }

      const romanStop = new Set(["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "TP", "HCM", "TPHCM", "VN", "USD", "VND"]);
      const bodyTokenCounts = {};
      let inAbbrevArea = false;

      for (const p of paragraphs) {
        const txt = (p.text || "").trim();
        if (!txt || isTocParagraph(p)) continue;
        if (/^DANH MỤC (?:CÁC )?(?:TỪ |CHỮ )?VIẾT TẮT$/i.test(txt)) {
          inAbbrevArea = true;
          continue;
        }
        if (inAbbrevArea && (/^(CHƯƠNG|CHAPTER|DANH MỤC|MỤC LỤC|LỜI)/i.test(txt))) {
          inAbbrevArea = false;
        }
        if (inAbbrevArea) continue;

        // Bỏ qua các đoạn viết IN HOA toàn bộ (tiêu đề chương/bảng biểu) để tránh báo nhầm
        const letters = txt.replace(/[^A-Za-zÀ-ỹ]/g, "");
        const upperCount = (txt.match(/[A-ZÀ-Ỹ]/g) || []).length;
        if (letters.length > 0 && upperCount / letters.length > 0.6) continue;

        for (const item of tableTokens) {
          const esc = item.token.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
          const rx = new RegExp(`(^|[^A-Za-z0-9À-ỹ])${esc}($|[^A-Za-z0-9À-ỹ])`, "g");
          const m = txt.match(rx);
          if (m) item.count += m.length;
        }

        const matches = txt.match(/\b[A-Z]{2,8}\b/g) || [];
        for (const tok of matches) {
          if (romanStop.has(tok)) continue;
          bodyTokenCounts[tok] = (bodyTokenCounts[tok] || 0) + 1;
        }
      }

      const knownSet = new Set(tableTokens.map((x) => x.token.toUpperCase()));
      const missingInTable = Object.entries(bodyTokenCounts)
        .filter(([tok, cnt]) => cnt >= 2 && !knownSet.has(tok.toUpperCase()))
        .sort((a, b) => b[1] - a[1])
        .slice(0, 12)
        .map(([tok, cnt]) => `${tok} (${cnt} lần)`);

      const unusedInBody = tableTokens.filter((x) => x.count === 0).map((x) => x.token);

      if (missingInTable.length === 0 && unusedInBody.length === 0 && typoHints.length === 0) {
        reportLines = ["✅ Bảng Từ viết tắt khớp tốt với nội dung bài, chưa phát hiện thiếu/thừa!"];
      } else {
        isClean = false;
        reportLines = ["🔎 Kết quả kiểm tra Danh mục từ viết tắt:"];
        if (missingInTable.length > 0) {
          reportLines.push(`• Có trong bài (≥2 lần) nhưng CHƯA có trong bảng: ${missingInTable.join(", ")}`);
        }
        if (unusedInBody.length > 0) {
          reportLines.push(`• Có trong bảng nhưng chưa thấy dùng trong bài: ${unusedInBody.join(", ")}`);
        }
        if (typoHints.length > 0) {
          reportLines.push(`• Gợi ý sửa lỗi gõ: ${typoHints.join("; ")}`);
        }
      }
    });

    showBoxStatus("statusToc", reportLines.join("\n"), !isClean);
  } catch (err) {
    showBoxStatus("statusToc", "❌ Lỗi kiểm tra từ viết tắt: " + (err?.message || err), true);
  }
}

async function insertListOfTablesOrFigures(kind = "Bảng") {
  const isFigure = kind === "Hình";
  const label = isFigure ? "Hình" : "Bảng";
  const defaultTitle = isFigure ? "DANH MỤC HÌNH VẼ" : "DANH MỤC BẢNG BIỂU";
  const headingRegex = isFigure
    ? /^(DANH MỤC HÌNH VẼ|DANH MỤC CÁC HÌNH|DANH MỤC HÌNH ẢNH|LIST OF FIGURES)$/i
    : /^(DANH MỤC BẢNG BIỂU|DANH MỤC CÁC BẢNG|DANH MỤC BẢNG|LIST OF TABLES)$/i;

  try {
    const { font: activeFont, size: activeSize } = getActiveFontAndSize();
    showBoxStatus("statusToc", `⏳ Đang tạo / cập nhật ${defaultTitle}...`);

    let mode = "inserted_at_cursor";
    await Word.run(async (context) => {
      const doc = context.document;
      let handledViaOoxml = false;
      try {
        const bodyOoxml = doc.body.getOoxml();
        await context.sync();
        const res = patchTocStylesAndFieldsOoxml(bodyOoxml.value, {
          fontFamily: activeFont,
          fontSizePt: activeSize,
          replaceMode: label === "Hình" ? "caption_H" : "caption_B"
        });
        if (res.replacedAnchor) {
          doc.body.insertOoxml(res.xml, Word.InsertLocation.replace);
          await context.sync();
          mode = "updated_existing";
          handledViaOoxml = true;
        }
      } catch (ooxmlErr) {}

      if (!handledViaOoxml) {
        const paragraphs = doc.body.paragraphs;
        paragraphs.load("items, text, style, styleBuiltIn");
        await context.sync();

        let anchorIdx = -1;
        let existingListParas = [];
        for (let i = 0; i < paragraphs.items.length; i++) {
          const t = (paragraphs.items[i].text || "").trim();
          if (headingRegex.test(t) && !isTocParagraph(paragraphs.items[i])) {
            anchorIdx = i;
            if (i + 1 < paragraphs.items.length) {
              const nextP = paragraphs.items[i + 1];
              let hasTocXml = false;
              try {
                const nextXml = nextP.getOoxml();
                await context.sync();
                hasTocXml = /TOC\s+.*\\(?:c|f)\b|PAGEREF|_Toc\d+/i.test(nextXml.value || "");
              } catch (e) {}

              if (hasTocXml || isTocParagraph(nextP)) {
                existingListParas.push(nextP);
                for (let j = i + 2; j < paragraphs.items.length; j++) {
                  if (isTocParagraph(paragraphs.items[j])) {
                    existingListParas.push(paragraphs.items[j]);
                  } else {
                    break;
                  }
                }
              }
            }
            break;
          }
        }

        const listOoxml = buildCaptionListOoxml(label, activeFont);
        if (anchorIdx !== -1) {
          if (existingListParas.length > 0) {
            for (let k = existingListParas.length - 1; k >= 1; k--) {
              existingListParas[k].delete();
            }
            existingListParas[0].getRange().insertOoxml(listOoxml, Word.InsertLocation.replace);
            mode = "updated_existing";
          } else {
            const holder = paragraphs.items[anchorIdx].insertParagraph("", Word.InsertLocation.after);
            holder.getRange().insertOoxml(listOoxml, Word.InsertLocation.replace);
            mode = "inserted_after_heading";
          }
        } else {
          const sel = doc.getSelection();
          const titleP = sel.insertParagraph(defaultTitle, Word.InsertLocation.before);
          titleP.font.name = activeFont;
          titleP.font.size = 14;
          titleP.font.bold = true;
          titleP.firstLineIndent = 0;
          titleP.alignment = Word.Alignment.centered;
          titleP.spaceBefore = 0;
          titleP.spaceAfter = 12;
          const holder = titleP.insertParagraph("", Word.InsertLocation.after);
          holder.getRange().insertOoxml(listOoxml, Word.InsertLocation.replace);
          mode = "inserted_at_cursor";
        }

        await context.sync();
      }
    });

    const msgMap = {
      updated_existing: `✅ Đã cập nhật ${defaultTitle} có link bấm nhảy!\n• Chuột phải → Update Field để nạp số trang (giữ Cmd+Click trên Mac / Ctrl+Click trên Win để nhảy).`,
      inserted_after_heading: `✅ Đã chèn ${defaultTitle} có link nhảy dưới tiêu đề có sẵn!\n• Chuột phải → Update Field để hiện số trang.`,
      inserted_at_cursor: `✅ Đã tạo ${defaultTitle} có link nhảy tại vị trí con trỏ!\n• Chuột phải → Update Field để hiện số trang.`
    };
    showBoxStatus("statusToc", msgMap[mode]);
  } catch (err) {
    showBoxStatus("statusToc", `❌ Lỗi tạo ${defaultTitle}: ` + (err?.message || err), true);
  }
}

let lastPreflightAutoFixFlags = null;

async function runPreflightCheck() {
  const box = document.getElementById("preflightResultBox");
  const fixBtn = document.getElementById("preflightFixBtn");
  const showPreflight = (lines, isClean, showFixBtn = false) => {
    if (fixBtn) fixBtn.style.display = showFixBtn ? "flex" : "none";
    if (!box) {
      showStatus(lines.join(" | "), 6000);
      return;
    }
    box.style.display = "block";
    box.style.background = isClean ? "#ecfdf5" : "#fffbeb";
    box.style.border = isClean ? "1px solid #10b981" : "1px solid #f59e0b";
    box.style.color = isClean ? "#065f46" : "#92400e";
    box.textContent = lines.join("\n");
  };

  try {
    lastPreflightAutoFixFlags = null;
    showPreflight(["⏳ Đang quét kiểm tra toàn bộ văn bản (không chỉnh sửa file)..."], true, false);

    await Word.run(async (context) => {
      const doc = context.document;
      const { paragraphs, sections, coverTableCount } = await loadContentParagraphs(
        context,
        doc,
        "items,text,style,styleBuiltIn"
      );

      let doubleSpaceParas = 0;
      let badPunctParas = 0;
      let markdownParas = 0;
      const emptyParaRefs = [];
      let hasTocHeading = false;
      let hasTocEntries = false;
      let prevHeadingLevel = 0;
      const headingJumpDetails = [];
      const foundOrder = [];
      const orderKeys = ["LỜI CAM ĐOAN", "LỜI CẢM ƠN", "TÓM TẮT", "MỤC LỤC", "DANH MỤC", "LỜI MỞ ĐẦU"];

      for (let i = 0; i < paragraphs.length; i++) {
        const p = paragraphs[i];
        const rawText = p.text || "";
        const txt = rawText.trim();

        if (txt === "") {
          if (i < paragraphs.length - 1) {
            emptyParaRefs.push(p);
          }
          continue;
        }
        if (isTocParagraph(p)) {
          hasTocEntries = true;
          continue;
        }

        if (/^MỤC LỤC$/i.test(txt)) hasTocHeading = true;
        if (i < 150) {
          const up = txt.toUpperCase();
          for (const k of orderKeys) {
            if (up.startsWith(k) && !foundOrder.includes(k)) foundOrder.push(k);
          }
        }

        if (rawText.includes("  ")) doubleSpaceParas++;
        if (/\s+[.,;:!?]/.test(rawText)) badPunctParas++;
        if (/\*\*|__|`/.test(rawText)) markdownParas++;

        const st = (p.style || "").toLowerCase();
        const builtIn = (p.styleBuiltIn ? p.styleBuiltIn.toString() : "").toLowerCase();
        let lvl = 0;
        if (builtIn === "heading1" || st.includes("heading 1")) lvl = 1;
        else if (builtIn === "heading2" || st.includes("heading 2")) lvl = 2;
        else if (builtIn === "heading3" || st.includes("heading 3")) lvl = 3;
        else if (builtIn === "heading4" || st.includes("heading 4")) lvl = 4;

        if (lvl > 0) {
          if (prevHeadingLevel > 0 && lvl - prevHeadingLevel > 1) {
            const snippet = txt.length > 36 ? txt.slice(0, 36) + "..." : txt;
            headingJumpDetails.push(`"${snippet}" (H${prevHeadingLevel} → H${lvl})`);
          }
          prevHeadingLevel = lvl;
        }
      }

      // Lọc bỏ các đoạn trống thực chất đang chứa ảnh hoặc dấu ngắt trang/ngắt section
      let realEmptyLines = 0;
      if (emptyParaRefs.length > 0) {
        const ooxmlChecks = [];
        for (const ep of emptyParaRefs.slice(0, 80)) {
          ep.inlinePictures.load("items");
          ooxmlChecks.push({ ep, xml: ep.getOoxml() });
        }
        await context.sync();
        for (const item of ooxmlChecks) {
          const hasImg = item.ep.inlinePictures && item.ep.inlinePictures.items.length > 0;
          const xmlVal = item.xml.value || "";
          const hasSpecial = /<w:(br|sectPr|drawing|pict|fldSimple|fldChar|instrText|hyperlink|sdt|sym|object|tbl)\b/i.test(xmlVal);
          if (!hasImg && !hasSpecial) realEmptyLines++;
        }
      }

      let oversizedPics = 0;
      let oversizedTables = 0;
      try {
        const MAX_PORTRAIT_PT = 15.5 * 28.3465;
        sections.forEach((s) => s.load("pageSetup"));
        const pics = doc.body.inlinePictures;
        pics.load("items,width");
        const tbls = doc.body.tables;
        tbls.load("items,width");
        await context.sync();

        const anyLandscape = sections.some(
          (s) => s.pageSetup && s.pageSetup.orientation === Word.PageOrientation.landscape
        );
        const limitPt = anyLandscape ? 24.5 * 28.3465 : MAX_PORTRAIT_PT;
        oversizedPics = pics.items.filter((pic) => pic.width > limitPt).length;
        oversizedTables = tbls.items.slice(coverTableCount || 0).filter((tbl) => tbl.width > limitPt).length;
      } catch (e) {}

      let orderIssue = "";
      const expectedIdx = foundOrder.map((k) => orderKeys.indexOf(k));
      for (let i = 1; i < expectedIdx.length; i++) {
        if (expectedIdx[i] < expectedIdx[i - 1]) {
          orderIssue = `"${foundOrder[i]}" đang đứng trước "${foundOrder[i - 1]}"`;
          break;
        }
      }

      const issues = [];
      if (doubleSpaceParas > 0) {
        issues.push(`• ${doubleSpaceParas} đoạn còn khoảng trắng kép\n  ↳ Cách sửa: Bấm nút "🛠️ Tự động sửa nhanh" bên dưới (hoặc tab Dọn dẹp → Xóa khoảng trắng kép).`);
      }
      if (badPunctParas > 0) {
        issues.push(`• ${badPunctParas} đoạn có dấu cách thừa trước dấu câu (. , ; : ! ?)\n  ↳ Cách sửa: Bấm nút "🛠️ Tự động sửa nhanh" bên dưới (hoặc tab Dọn dẹp → Chuẩn hóa dấu câu).`);
      }
      if (markdownParas > 0) {
        issues.push(`• ${markdownParas} đoạn còn ký tự Markdown (**, __, \`)\n  ↳ Cách sửa: Bấm nút "🛠️ Tự động sửa nhanh" bên dưới (hoặc tick "Xóa dấu vết AI & Web" → Chạy Nâng cao).`);
      }
      if (realEmptyLines > 3) {
        issues.push(`• ${realEmptyLines} dòng trống thừa (do bấm Enter nhiều lần)\n  ↳ Cách sửa: Bấm nút "🛠️ Tự động sửa nhanh" bên dưới (hoặc tab Dọn dẹp → Xóa dòng trống thừa).`);
      }
      if (headingJumpDetails.length > 0) {
        issues.push(`• ${headingJumpDetails.length} chỗ Heading bị nhảy cấp (${headingJumpDetails[0]})\n  ↳ Cách sửa: Bôi đen tiêu đề đó trong Word → vào tab "Trang & Mục lục" chọn đúng Heading tuần tự (1 → 2 → 3 → 4).`);
      }
      if (oversizedPics > 0 || oversizedTables > 0) {
        issues.push(`• ${oversizedPics} ảnh và ${oversizedTables} bảng rộng vượt quá vùng an toàn lề giấy\n  ↳ Cách sửa: Bấm nút "🛠️ Tự động sửa nhanh" bên dưới để tự co giãn vừa khung trang.`);
      }
      if (!hasTocHeading) {
        issues.push("• Chưa thấy tiêu đề 'MỤC LỤC'\n  ↳ Cách sửa: Đặt con trỏ vào trang muốn đặt mục lục → tab 'Trang & Mục lục' → bấm '📑 Tạo / Cập nhật Mục lục riêng'.");
      } else if (!hasTocEntries) {
        issues.push("• Đã có tiêu đề MỤC LỤC nhưng chưa cập nhật số trang\n  ↳ Cách sửa: Chuột phải vào vùng Mục lục trong Word → chọn 'Update Field' → 'Update entire table' (hoặc bấm '📑 Tạo / Cập nhật Mục lục riêng').");
      }
      if (orderIssue) {
        issues.push(`• Thứ tự phần đầu chưa chuẩn: ${orderIssue}\n  ↳ Cách sửa: Di chuyển phần đó trong Word theo thứ tự: Lời cam đoan → Lời cảm ơn → Tóm tắt → Mục lục → Danh mục → Lời mở đầu.`);
      }

      const hasAutoFixable =
        doubleSpaceParas > 0 ||
        badPunctParas > 0 ||
        markdownParas > 0 ||
        realEmptyLines > 3 ||
        oversizedPics > 0 ||
        oversizedTables > 0;

      lastPreflightAutoFixFlags = {
        cleanSpaces: doubleSpaceParas > 0 || badPunctParas > 0,
        cleanMarkdown: markdownParas > 0,
        cleanEmptyLines: realEmptyLines > 3,
        fitMedia: oversizedPics > 0 || oversizedTables > 0
      };

      if (issues.length === 0) {
        showPreflight(["✅ Pre-flight OK: Không phát hiện lỗi định dạng phổ biến nào!"], true, false);
      } else {
        showPreflight([`⚠️ Phát hiện ${issues.length} điểm cần kiểm tra:`, ...issues], false, hasAutoFixable);
      }
    });
  } catch (err) {
    if (fixBtn) fixBtn.style.display = "none";
    if (box) {
      box.style.display = "block";
      box.style.background = "#fef2f2";
      box.style.border = "1px solid #ef4444";
      box.style.color = "#991b1b";
      box.textContent = "❌ Lỗi kiểm tra Pre-flight: " + (err?.message || err);
    }
  }
}

async function fixPreflightAutoIssues() {
  try {
    const flags = lastPreflightAutoFixFlags || {
      cleanSpaces: true,
      cleanMarkdown: true,
      cleanEmptyLines: true,
      fitMedia: true
    };
    showStatus("⏳ Đang tự động sửa các lỗi Pre-flight...", 0);

    if (flags.cleanSpaces) await runSilentClean();
    if (flags.cleanEmptyLines) await removeEmptyLines();

    if (flags.cleanMarkdown || flags.fitMedia) {
      const { font: activeFont, size: activeSize } = getActiveFontAndSize();
      const keepLandscape = !!document.getElementById("optKeepLandscape")?.checked;
      await Word.run(async (context) => {
        const doc = context.document;
        if (flags.cleanMarkdown) await cleanAiAndWebTraces(context, doc, activeFont, activeSize);
        if (flags.fitMedia) await fitImagesAndTablesSafe(context, doc, keepLandscape);
        await context.sync();
      });
    }

    showStatus("✅ Đã tự động xử lý các lỗi sửa nhanh! Đang kiểm tra lại...");
    await runPreflightCheck();
  } catch (err) {
    showStatus("❌ Lỗi khi sửa nhanh: " + (err?.message || err), 6000);
  }
}

// =========================================================================
// PHƯƠNG ÁN 1 & 2: CHIA SECTION LA MÃ (i, ii, iii) TRƯỚC CHƯƠNG 1 & RESET VỀ (1)
// =========================================================================
async function findChapter1AndEnsureSplit(context, doc, opts = {}) {
  const { skipMutation = false } = opts;
  let state = skipMutation ? await inspectCoverState(context, doc) : await ensureCoverSectionsSplit(context, doc);
  const { paragraphs } = await loadContentParagraphs(context, doc, "items,text,style,styleBuiltIn");

  let chapter1Para = null;
  let chapter1Idx = -1;
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    if (isTocParagraph(p)) continue;
    const t = (p.text || "").trim();
    if (/^(CHƯƠNG|CHUONG|CHAPTER)\s+1\b/i.test(t) || /^(PHẦN|PART)\s+(I|1)\b/i.test(t)) {
      // Kiểm tra OOXML của đoạn ứng viên để tuyệt đối không chèn ngắt Section vào giữa dòng Mục lục
      let isRealChapter1 = true;
      try {
        const candXml = p.getOoxml();
        await context.sync();
        const xmlStr = candXml.value || "";
        if (
          /<w:pStyle\b[^>]*w:val="[^"]*toc[^"]*"/i.test(xmlStr) ||
          /<w:docPartGallery\b[^>]*w:val="[^"]*(?:Table of Contents|toc)[^"]*"/i.test(xmlStr) ||
          /\b(?:PAGEREF|TOC\s+\\o)\b|_Toc\d+/i.test(xmlStr)
        ) {
          isRealChapter1 = false;
        }
      } catch (e) {}
      if (!isRealChapter1) continue;
      chapter1Para = p;
      chapter1Idx = i;
      break;
    }
  }

  if (!chapter1Para) {
    return { foundChapter1: false, state, frontIdx: state.startIdx, chapter1SecIdx: state.startIdx };
  }

  if (!skipMutation) {
    // Kiểm tra đoạn ngay trước Chương 1 xem đã có Section Break (<w:sectPr>) chưa
    let alreadySplit = false;
    if (chapter1Idx > 0) {
      try {
        const prevXml = paragraphs[chapter1Idx - 1].getOoxml();
        await context.sync();
        alreadySplit = hasParagraphOwnSectionBreak(prevXml.value);
      } catch (e) {}
    }

    if (!alreadySplit && chapter1Idx > 0) {
      chapter1Para.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.before);
      await context.sync();
      state = await inspectCoverState(context, doc);
    }
  }

  const frontIdx = state.startIdx;
  const chapter1SecIdx = state.sections.length > frontIdx + 1 ? frontIdx + 1 : frontIdx;
  return { foundChapter1: true, state, frontIdx, chapter1SecIdx };
}

function buildSectionPageFieldOoxml(pos, fontFamily, isRoman) {
  const alignVal = pos.endsWith("right") ? "right" : "center";
  const instr = isRoman ? "PAGE \\* roman" : "PAGE";
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
    '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships></pkg:xmlData></pkg:part>' +
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
    '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    `<w:p><w:pPr><w:jc w:val="${alignVal}"/></w:pPr><w:fldSimple w:instr="${instr}"><w:r><w:rPr><w:rFonts w:ascii="${fontFamily}" w:hAnsi="${fontFamily}" w:cs="${fontFamily}"/><w:sz w:val="24"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple></w:p>` +
    '</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>'
  );
}

async function splitAndFormatRomanSafe() {
  try {
    showBoxStatus("statusPageNum", "⏳ PA1: Đang tách Section trước Chương 1 & gắn số trang La Mã (an toàn EndNote)...");
    let foundChap1 = false;

    await Word.run(async (context) => {
      const doc = context.document;
      const { foundChapter1, state, frontIdx, chapter1SecIdx } = await findChapter1AndEnsureSplit(context, doc);
      foundChap1 = foundChapter1;
      const sections = state.sections;

      const fontFamily = document.getElementById("fontFamily")?.value || "Times New Roman";
      const pagePosV22 = document.getElementById("pagePosV22")?.value || "keep";
      const pos = pagePosV22 !== "keep" ? pagePosV22.replace("-", "_") : (document.getElementById("pageNumPos")?.value || "bottom_center");

      const insertPageInSection = (sec, isRoman) => {
        sec.pageSetup.differentFirstPageHeaderFooter = false;
        const header = sec.getHeader(Word.HeaderFooterType.primary);
        const footer = sec.getFooter(Word.HeaderFooterType.primary);
        header.clear();
        footer.clear();

        const isTop = pos.startsWith("top");
        const target = isTop ? header : footer;
        target.insertOoxml(buildSectionPageFieldOoxml(pos, fontFamily, isRoman), Word.InsertLocation.end);
      };

      if (foundChapter1 && chapter1SecIdx > frontIdx) {
        for (let i = frontIdx; i < chapter1SecIdx; i++) {
          insertPageInSection(sections[i], true);
        }
        for (let i = chapter1SecIdx; i < sections.length; i++) {
          insertPageInSection(sections[i], false);
        }
      } else {
        for (let i = frontIdx; i < sections.length; i++) {
          insertPageInSection(sections[i], false);
        }
      }

      for (let c = 0; c < frontIdx; c++) {
        hideCoverSectionPageNumbers(sections[c]);
      }
      await context.sync();
    });

    if (!foundChap1) {
      showBoxStatus(
        "statusPageNum",
        "⚠️ Chưa tìm thấy tiêu đề 'Chương 1' trong văn bản (bỏ qua Mục lục). Hãy gán hoặc gõ tiêu đề Chương 1 rồi bấm lại!",
        true
      );
      return;
    }

    showBoxStatus(
      "statusPageNum",
      "✅ PA1 xong! Đã tách Section trước Chương 1 & ẩn số trang bìa.\n" +
      "👉 Bước cuối trong Word để Mục lục nhảy đúng (i, ii... và 1, 2...):\n" +
      "1) Đặt trỏ ở trang Mục lục → Insert → Page Number → Format Page Numbers → chọn i, ii, iii (Start at: i).\n" +
      "2) Đặt trỏ ở Chương 1 → Insert → Page Number → Format Page Numbers → chọn 1, 2, 3 (Start at: 1).\n" +
      "3) Chuột phải Mục lục → Update Field."
    );
  } catch (err) {
    showBoxStatus("statusPageNum", "❌ Lỗi PA1: " + (err?.message || err), true);
  }
}

function parseBodyOoxmlPackage(pkgXmlStr) {
  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const PKG_NS = "http://schemas.openxmlformats.org/office/2006/xmlPackage";
  const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

  const parser = new DOMParser();
  let docXml = parser.parseFromString(pkgXmlStr, "application/xml");
  if (docXml.getElementsByTagName("parsererror").length > 0) {
    throw new Error("Không phân tích được cấu trúc OOXML của tài liệu.");
  }

  let pkgRoot = docXml.documentElement;
  if (pkgRoot.localName === "document") {
    const wrappedXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
        '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
          '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
          '</Relationships></pkg:xmlData>' +
        '</pkg:part>' +
        '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
          '<pkg:xmlData>' + new XMLSerializer().serializeToString(pkgRoot) + '</pkg:xmlData>' +
        '</pkg:part>' +
      '</pkg:package>';
    docXml = parser.parseFromString(wrappedXml, "application/xml");
    pkgRoot = docXml.documentElement;
  }

  const pkgNs = pkgRoot.namespaceURI || PKG_NS;
  const pkgPrefix = pkgRoot.prefix ? pkgRoot.prefix + ":" : "";
  const getPartAttr = (pt, attrName) =>
    (pkgNs ? pt.getAttributeNS(pkgNs, attrName) : "") ||
    pt.getAttributeNS(PKG_NS, attrName) ||
    pt.getAttribute("pkg:" + attrName) ||
    pt.getAttribute(attrName) ||
    "";
  const setPartAttr = (pt, attrName, val) => {
    if (pkgRoot.prefix) {
      pt.setAttributeNS(pkgNs, pkgPrefix + attrName, val);
    } else {
      pt.setAttribute(attrName, val);
    }
  };
  const normPartName = (s) => String(s || "").replace(/^\/+/, "").toLowerCase();
  const getParts = () => Array.from(pkgRoot.getElementsByTagName("*")).filter((el) => el.localName === "part");
  const findPart = (name, contentTypeHint = "") => {
    const targetNorm = normPartName(name);
    return getParts().find((pt) => {
      const pName = normPartName(getPartAttr(pt, "name"));
      const pType = getPartAttr(pt, "contentType").toLowerCase();
      return pName === targetNorm || (contentTypeHint && pType.includes(contentTypeHint));
    });
  };

  const mainPart = findPart("/word/document.xml", "wordprocessingml.document.main");
  if (!mainPart) {
    const seen = getParts().map((pt) => getPartAttr(pt, "name") || "(noname)").join(", ");
    throw new Error(`Thiếu phần /word/document.xml trong OOXML (root=${pkgRoot.localName}, parts=[${seen}]).`);
  }

  const docEl = mainPart.getElementsByTagNameNS(W_NS, "document")[0] ||
    Array.from(mainPart.getElementsByTagName("*")).find((el) => el.localName === "document");
  if (docEl && !docEl.getAttribute("xmlns:r")) {
    docEl.setAttribute("xmlns:r", R_NS);
  }
  const bodyEl = mainPart.getElementsByTagNameNS(W_NS, "body")[0] ||
    Array.from(mainPart.getElementsByTagName("*")).find((el) => el.localName === "body");
  if (!bodyEl) throw new Error("Không tìm thấy w:body trong document.xml.");

  return {
    W_NS, R_NS, PKG_NS, REL_NS,
    docXml, pkgRoot, pkgNs, pkgPrefix,
    getPartAttr, setPartAttr, normPartName, getParts, findPart,
    mainPart, docEl, bodyEl
  };
}

function patchDocumentOoxmlRomanAndRestart(pkgXmlStr, opts) {
  const { frontIdx, chapter1SecIdx, pos = "bottom_center", fontFamily = "Times New Roman" } = opts;
  const {
    W_NS, R_NS, REL_NS,
    docXml, pkgRoot, pkgNs, pkgPrefix,
    getPartAttr, setPartAttr, normPartName, getParts, findPart,
    bodyEl
  } = parseBodyOoxmlPackage(pkgXmlStr);

  let relsPart = findPart("/word/_rels/document.xml.rels");
  if (!relsPart) {
    relsPart = getParts().find((pt) => normPartName(getPartAttr(pt, "name")).endsWith("document.xml.rels"));
  }
  if (!relsPart) {
    relsPart = docXml.createElementNS(pkgNs, pkgPrefix + "part");
    setPartAttr(relsPart, "name", "/word/_rels/document.xml.rels");
    setPartAttr(relsPart, "contentType", "application/vnd.openxmlformats-package.relationships+xml");
    const xd = docXml.createElementNS(pkgNs, pkgPrefix + "xmlData");
    const relsRoot = docXml.createElementNS(REL_NS, "Relationships");
    relsRoot.setAttribute("xmlns", REL_NS);
    xd.appendChild(relsRoot);
    relsPart.appendChild(xd);
    pkgRoot.appendChild(relsPart);
  }

  let relsEl = relsPart.getElementsByTagNameNS(REL_NS, "Relationships")[0] ||
    Array.from(relsPart.getElementsByTagName("*")).find((el) => el.localName === "Relationships");
  if (!relsEl) {
    const xd = Array.from(relsPart.getElementsByTagName("*")).find((el) => el.localName === "xmlData") || relsPart;
    relsEl = docXml.createElementNS(REL_NS, "Relationships");
    xd.appendChild(relsEl);
  }
  const existingRels = Array.from(relsEl.getElementsByTagName("*")).filter((el) => el.localName === "Relationship");
  const usedIds = new Set(existingRels.map((r) => r.getAttribute("Id") || ""));
  const nextRelId = (prefix) => {
    let n = 1;
    while (usedIds.has(prefix + n)) n++;
    const id = prefix + n;
    usedIds.add(id);
    return id;
  };

  const isTop = pos.startsWith("top");
  const alignVal = pos.endsWith("right") ? "right" : "center";

  const upsertFooterOrHeaderPart = (partName, isHeader, pageFmtXmlText) => {
    const existing = findPart(partName);
    if (existing && existing.parentNode) existing.parentNode.removeChild(existing);

    const pt = docXml.createElementNS(pkgNs, pkgPrefix + "part");
    setPartAttr(pt, "name", partName);
    setPartAttr(
      pt,
      "contentType",
      isHeader
        ? "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
        : "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
    );
    const xd = docXml.createElementNS(pkgNs, pkgPrefix + "xmlData");
    const rootTag = isHeader ? "w:hdr" : "w:ftr";
    const rootEl = docXml.createElementNS(W_NS, rootTag);
    rootEl.setAttribute("xmlns:w", W_NS);
    const pEl = docXml.createElementNS(W_NS, "w:p");
    if (pageFmtXmlText) {
      const pPr = docXml.createElementNS(W_NS, "w:pPr");
      const jc = docXml.createElementNS(W_NS, "w:jc");
      jc.setAttributeNS(W_NS, "w:val", alignVal);
      pPr.appendChild(jc);
      pEl.appendChild(pPr);

      const fld = docXml.createElementNS(W_NS, "w:fldSimple");
      fld.setAttributeNS(W_NS, "w:instr", pageFmtXmlText);

      const r = docXml.createElementNS(W_NS, "w:r");
      const rPr = docXml.createElementNS(W_NS, "w:rPr");
      const rFonts = docXml.createElementNS(W_NS, "w:rFonts");
      rFonts.setAttributeNS(W_NS, "w:ascii", fontFamily);
      rFonts.setAttributeNS(W_NS, "w:hAnsi", fontFamily);
      rFonts.setAttributeNS(W_NS, "w:cs", fontFamily);
      const sz = docXml.createElementNS(W_NS, "w:sz");
      sz.setAttributeNS(W_NS, "w:val", "24");
      rPr.appendChild(rFonts);
      rPr.appendChild(sz);
      const tEl = docXml.createElementNS(W_NS, "w:t");
      tEl.textContent = "1";
      r.appendChild(rPr);
      r.appendChild(tEl);
      fld.appendChild(r);
      pEl.appendChild(fld);
    }
    rootEl.appendChild(pEl);
    xd.appendChild(rootEl);
    pt.appendChild(xd);
    pkgRoot.appendChild(pt);
  };

  const ensureRel = (prefix, isHeader, target) => {
    const typeUrl = isHeader
      ? "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
      : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
    const existing = existingRels.find(
      (r) => (r.getAttribute("Target") || "") === target && (r.getAttribute("Type") || "") === typeUrl
    );
    if (existing) return existing.getAttribute("Id");

    const id = nextRelId(prefix);
    const rel = docXml.createElementNS(REL_NS, "Relationship");
    rel.setAttribute("Id", id);
    rel.setAttribute("Type", typeUrl);
    rel.setAttribute("Target", target);
    relsEl.appendChild(rel);
    return id;
  };

  // Tạo parts & rels riêng: trống cho bìa, La Mã cho Phần đầu, Ả Rập cho Chương 1+
  upsertFooterOrHeaderPart("/word/header_fw_empty.xml", true, "");
  upsertFooterOrHeaderPart("/word/footer_fw_empty.xml", false, "");
  const rIdEmptyHdr = ensureRel("rIdFwEmptyH", true, "header_fw_empty.xml");
  const rIdEmptyFtr = ensureRel("rIdFwEmptyF", false, "footer_fw_empty.xml");

  const romanFile = isTop ? "header_fw_roman.xml" : "footer_fw_roman.xml";
  const arabicFile = isTop ? "header_fw_arabic.xml" : "footer_fw_arabic.xml";
  upsertFooterOrHeaderPart("/word/" + romanFile, isTop, "PAGE");
  upsertFooterOrHeaderPart("/word/" + arabicFile, isTop, "PAGE");
  const rIdRomanArea = ensureRel("rIdFwRom", isTop, romanFile);
  const rIdArabicArea = ensureRel("rIdFwArab", isTop, arabicFile);

  // Helper phân tích khối nội dung trong <w:body> (bỏ qua văn bản bên trong ô bảng khi nhận diện Chương 1 / Phần đầu)
  const getAttrVal = (el, localName) =>
    (el && ((W_NS ? el.getAttributeNS(W_NS, localName) : "") || el.getAttribute("w:" + localName) || el.getAttribute(localName))) || "";

  const getParaText = (pEl) =>
    Array.from(pEl.getElementsByTagName("*"))
      .filter((el) => el.localName === "t")
      .map((t) => t.textContent || "")
      .join("")
      .trim();

  const isTocSdtEl = (sdtEl) =>
    Array.from(sdtEl.getElementsByTagName("*")).some(
      (el) => el.localName === "docPartGallery" && /table of contents|table of figures|toc/i.test(getAttrVal(el, "val"))
    );

  const collectParasNoTable = (node, insideTocSdt, out) => {
    if (!node || node.localName === "tbl") return;
    if (node.localName === "p") {
      out.push({ pEl: node, insideTocSdt });
      return;
    }
    const nextToc = insideTocSdt || (node.localName === "sdt" && isTocSdtEl(node));
    for (const child of Array.from(node.children || [])) {
      collectParasNoTable(child, nextToc, out);
    }
  };

  const isTocParaEl = (pEl, insideTocSdt) => {
    if (insideTocSdt) return true;
    const pPr = Array.from(pEl.children || []).find((el) => el.localName === "pPr");
    if (pPr) {
      const pStyle = Array.from(pPr.children || []).find((el) => el.localName === "pStyle");
      const styleVal = getAttrVal(pStyle, "val").toLowerCase();
      if (styleVal.includes("toc") || styleVal.includes("mucluc") || styleVal.includes("mục lục") || styleVal.includes("tableoffigures")) {
        return true;
      }
    }
    const hasTocField = Array.from(pEl.getElementsByTagName("*")).some((el) => {
      if (el.localName === "fldSimple") return /\b(?:TOC|PAGEREF)\b|_Toc\d+/i.test(getAttrVal(el, "instr"));
      if (el.localName === "instrText") return /\b(?:TOC|PAGEREF)\b|_Toc\d+/i.test(el.textContent || "");
      if (el.localName === "hyperlink") return /^_Toc/i.test(getAttrVal(el, "anchor"));
      return false;
    });
    if (hasTocField) return true;

    const txt = getParaText(pEl);
    const hasTab = /\t/.test(txt) || Array.from(pEl.getElementsByTagName("*")).some((el) => el.localName === "tab");
    if (hasTab && /\s*(?:\d+|[ivxlcdm]+)\s*$/i.test(txt)) return true;
    if (/\.{2,}\s*(?:\d+|[ivxlcdm]+)\s*$/i.test(txt)) return true;
    return false;
  };

  const isChapter1Text = (txt) =>
    /^(?:CHƯƠNG|CHUONG|CHAPTER)\s+1(?:\b|[:.\-\s])|^(?:PHẦN|PART)\s+(?:I|1)(?:\b|[:.\-\s])/i.test(txt);

  const analyzeBlock = (blockEl) => {
    if (blockEl.localName === "tbl") {
      const trs = Array.from(blockEl.children || []).filter((c) => c.localName === "tr");
      const firstRowTcs = trs[0] ? Array.from(trs[0].children || []).filter((c) => c.localName === "tc") : [];
      const tblText = getParaText(blockEl);
      const isCoverTbl = trs.length === 1 && firstRowTcs.length === 1 && isCoverTextMarker(tblText.toUpperCase());
      return {
        isTbl: true,
        isCover: isCoverTbl,
        isFm: false,
        isCh1: false,
        hasVisible: tblText.length > 0,
        sectPrs: []
      };
    }

    const paraItems = [];
    collectParasNoTable(blockEl, false, paraItems);
    let isCh1 = false;
    let isFm = false;
    let combinedText = "";
    const sectPrs = [];

    for (const { pEl, insideTocSdt } of paraItems) {
      const txt = getParaText(pEl);
      if (txt) combinedText += (combinedText ? " " : "") + txt;
      const tocFlag = isTocParaEl(pEl, insideTocSdt);
      if (!tocFlag && txt) {
        if (isChapter1Text(txt)) isCh1 = true;
        if (txt.length <= 120 && FRONT_MATTER_TITLE_REGEX.test(txt)) isFm = true;
      }
      const pPr = Array.from(pEl.children || []).find((el) => el.localName === "pPr");
      if (pPr) {
        const sp = Array.from(pPr.children || []).find((el) => el.localName === "sectPr");
        if (sp) sectPrs.push(sp);
      }
    }

    const isCoverPara = !isFm && !isCh1 && combinedText.length > 0 && isCoverTextMarker(combinedText.toUpperCase());
    const blockDesc = Array.from(blockEl.getElementsByTagName("*"));
    const hasMedia = blockDesc.some(
      (el) => el.localName === "drawing" || el.localName === "pict" || el.localName === "object"
    );
    const hasField = blockDesc.some(
      (el) =>
        el.localName === "fldSimple" ||
        el.localName === "fldChar" ||
        el.localName === "instrText" ||
        el.localName === "hyperlink" ||
        el.localName === "sym"
    );
    return {
      isTbl: false,
      isCover: isCoverPara,
      isFm,
      isCh1,
      hasVisible: combinedText.length > 0 || hasMedia || hasField,
      sectPrs
    };
  };

  // Tự động chèn Section Break trong XML nếu Phần đầu vẫn dính với Bìa hoặc Chương 1 vẫn dính với Phần đầu
  const insertNextPageBreakBefore = (targetEl, prevEl) => {
    if (prevEl && prevEl.localName === "p") {
      const prevInfo = analyzeBlock(prevEl);
      if (prevInfo.sectPrs.length > 0) return;
      if (!prevInfo.hasVisible) {
        for (const br of Array.from(prevEl.getElementsByTagName("*")).filter((e) => e.localName === "br")) {
          if ((getAttrVal(br, "type") || "").toLowerCase() === "page" && br.parentNode) {
            br.parentNode.removeChild(br);
          }
        }
        let pPr = Array.from(prevEl.children || []).find((el) => el.localName === "pPr");
        if (!pPr) {
          pPr = docXml.createElementNS(W_NS, "w:pPr");
          prevEl.insertBefore(pPr, prevEl.firstChild || null);
        }
        const sp = docXml.createElementNS(W_NS, "w:sectPr");
        const tp = docXml.createElementNS(W_NS, "w:type");
        tp.setAttributeNS(W_NS, "w:val", "nextPage");
        sp.appendChild(tp);
        const pPrChange = Array.from(pPr.children || []).find((el) => el.localName === "pPrChange");
        if (pPrChange) pPr.insertBefore(sp, pPrChange);
        else pPr.appendChild(sp);
        return;
      }
    }

    const breakP = docXml.createElementNS(W_NS, "w:p");
    const pPr = docXml.createElementNS(W_NS, "w:pPr");
    const sp = docXml.createElementNS(W_NS, "w:sectPr");
    const tp = docXml.createElementNS(W_NS, "w:type");
    tp.setAttributeNS(W_NS, "w:val", "nextPage");
    sp.appendChild(tp);
    pPr.appendChild(sp);
    breakP.appendChild(pPr);
    bodyEl.insertBefore(breakP, targetEl);
  };

  // Bước 0: Dọn Section Break bị chèn nhầm vào giữa Mục lục (trong <w:sdt> TOC hoặc giữa 2 dòng TOC liên tiếp)
  for (const sdt of Array.from(bodyEl.getElementsByTagName("*")).filter((el) => el.localName === "sdt")) {
    if (!isTocSdtEl(sdt)) continue;
    for (const p of Array.from(sdt.getElementsByTagName("*")).filter((el) => el.localName === "p")) {
      const pPr = Array.from(p.children || []).find((c) => c.localName === "pPr");
      if (!pPr) continue;
      for (const sp of Array.from(pPr.children || []).filter((c) => c.localName === "sectPr")) {
        pPr.removeChild(sp);
      }
    }
  }
  const bodyChildrenSnap = Array.from(bodyEl.children || []);
  let inTocZone = false;
  for (let bi = 0; bi < bodyChildrenSnap.length; bi++) {
    const ch = bodyChildrenSnap[bi];
    if (ch.localName === "sectPr") break;
    const info = analyzeBlock(ch);
    const parasInCh = [];
    collectParasNoTable(ch, false, parasInCh);
    const hasTocEntryHere = parasInCh.some(({ pEl, insideTocSdt }) => isTocParaEl(pEl, insideTocSdt));
    const hasTocHeadingHere = parasInCh.some(({ pEl }) => /^MỤC LỤC$/i.test(getParaText(pEl)));
    if (hasTocHeadingHere || hasTocEntryHere) inTocZone = true;
    else if (info.isCh1 || (info.isFm && !hasTocHeadingHere)) inTocZone = false;

    if (inTocZone && info.sectPrs.length > 0 && ch.localName === "p") {
      let nextHasToc = false;
      for (let bj = bi + 1; bj < bodyChildrenSnap.length; bj++) {
        const nxt = bodyChildrenSnap[bj];
        if (nxt.localName === "sectPr") break;
        const nInfo = analyzeBlock(nxt);
        if (!nInfo.hasVisible && !nInfo.isTbl) continue;
        const nParas = [];
        collectParasNoTable(nxt, false, nParas);
        nextHasToc = nParas.some(({ pEl, insideTocSdt }) => isTocParaEl(pEl, insideTocSdt));
        break;
      }
      if (nextHasToc) {
        const pPr = Array.from(ch.children || []).find((c) => c.localName === "pPr");
        if (pPr) {
          for (const sp of Array.from(pPr.children || []).filter((c) => c.localName === "sectPr")) {
            pPr.removeChild(sp);
          }
        }
        if (!info.hasVisible && ch.parentNode === bodyEl) {
          bodyEl.removeChild(ch);
        }
      }
    }
  }

  // Bước 0b: Dọn section rỗng dư ở cuối tài liệu (do lần chạy trước chèn endBreakP trước <w:body><w:sectPr> rỗng)
  const trailingBodySpInit = Array.from(bodyEl.children || []).find((c) => c.localName === "sectPr");
  if (trailingBodySpInit) {
    const preBodyNodes = Array.from(bodyEl.children || []).filter((c) => c !== trailingBodySpInit);
    let lastVisTopIdx = preBodyNodes.length - 1;
    while (lastVisTopIdx >= 0 && !analyzeBlock(preBodyNodes[lastVisTopIdx]).hasVisible) {
      lastVisTopIdx--;
    }
    const trailingTailNodes = preBodyNodes.slice(lastVisTopIdx + 1);
    const hasDanglingTrailingBreak = trailingTailNodes.some((n) => analyzeBlock(n).sectPrs.length > 0);
    if (hasDanglingTrailingBreak) {
      for (const n of trailingTailNodes) {
        if (n.parentNode === bodyEl) bodyEl.removeChild(n);
      }
    }
  }

  let seenCoverInSec = false;
  let seenNonCoverBeforeCh1 = false;
  let ch1SplitDone = false;
  let prevBlock = null;
  for (const ch of Array.from(bodyEl.children || [])) {
    if (ch.localName === "sectPr") break;
    const info = analyzeBlock(ch);

    if (info.isCover && !seenNonCoverBeforeCh1 && !ch1SplitDone) {
      seenCoverInSec = true;
    }

    // Nếu Cover và Phần đầu (Mục lục, Danh sách nhóm, Lời cảm ơn...) nằm chung 1 Section -> tự tách trước Phần đầu
    if (seenCoverInSec && !ch1SplitDone && (info.isFm || (info.isTbl && !info.isCover))) {
      insertNextPageBreakBefore(ch, prevBlock);
      seenCoverInSec = false;
      seenNonCoverBeforeCh1 = true;
    }

    // Nếu Chương 1 vẫn nằm chung Section với Phần đầu hoặc Cover -> tự tách ngay trước Chương 1
    if (!ch1SplitDone && info.isCh1) {
      if (seenNonCoverBeforeCh1 || seenCoverInSec) {
        insertNextPageBreakBefore(ch, prevBlock);
      }
      ch1SplitDone = true;
    } else if (!info.isCover && info.hasVisible && !ch1SplitDone) {
      seenNonCoverBeforeCh1 = true;
    }

    if (info.sectPrs.length > 0) {
      seenCoverInSec = false;
      seenNonCoverBeforeCh1 = false;
    }
    prevBlock = ch;
  }

  // Thu thập danh sách Section cuối cùng theo đúng thứ tự (0 .. N-1) kèm metadata từng Section
  const sectionsMeta = [];
  let curSecMeta = { hasCover: false, hasFm: false, hasCh1: false };
  for (const ch of Array.from(bodyEl.children || [])) {
    if (ch.localName === "sectPr") {
      sectionsMeta.push({ sp: ch, ...curSecMeta });
      curSecMeta = { hasCover: false, hasFm: false, hasCh1: false };
      continue;
    }
    const info = analyzeBlock(ch);
    if (info.isCover) curSecMeta.hasCover = true;
    if (info.isFm) curSecMeta.hasFm = true;
    if (info.isCh1) curSecMeta.hasCh1 = true;
    for (const sp of info.sectPrs) {
      sectionsMeta.push({ sp, ...curSecMeta });
      curSecMeta = { hasCover: false, hasFm: false, hasCh1: false };
    }
  }

  const detectedChapter1SecIdx = sectionsMeta.findIndex((m) => m.hasCh1);
  const resolvedChapter1SecIdx =
    detectedChapter1SecIdx !== -1
      ? detectedChapter1SecIdx
      : Math.min(chapter1SecIdx, Math.max(0, sectionsMeta.length - 1));

  // Chỉ giữ vùng ẩn số trang cho các Section bìa thuần ở đầu (không bao giờ nuốt Section chứa Mục lục / Phần đầu)
  let resolvedFrontIdx = 0;
  for (let i = 0; i < resolvedChapter1SecIdx; i++) {
    const m = sectionsMeta[i];
    if (m.hasFm || m.hasCh1) break;
    if (m.hasCover || i < frontIdx) {
      resolvedFrontIdx = i + 1;
    } else {
      break;
    }
  }

  const SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr",
    "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType",
    "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg",
    "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"
  ];

  const insertInSectPrOrder = (sectPr, newChild) => {
    const targetIdx = SECTPR_ORDER.indexOf(newChild.localName);
    const children = Array.from(sectPr.children);
    for (const ch of children) {
      const chIdx = SECTPR_ORDER.indexOf(ch.localName);
      if (chIdx > targetIdx) {
        sectPr.insertBefore(newChild, ch);
        return;
      }
    }
    sectPr.appendChild(newChild);
  };

  const removeSectPrChildren = (sectPr, names) => {
    for (const ch of Array.from(sectPr.children)) {
      if (names.includes(ch.localName)) sectPr.removeChild(ch);
    }
  };

  const setRef = (sectPr, tagName, refType, rId) => {
    const el = docXml.createElementNS(W_NS, tagName);
    el.setAttributeNS(W_NS, "w:type", refType);
    el.setAttributeNS(R_NS, "r:id", rId);
    insertInSectPrOrder(sectPr, el);
  };

  const setPgNumType = (sectPr, fmt, startVal) => {
    removeSectPrChildren(sectPr, ["pgNumType"]);
    const el = docXml.createElementNS(W_NS, "w:pgNumType");
    el.setAttributeNS(W_NS, "w:fmt", fmt);
    if (startVal !== undefined && startVal !== null) {
      el.setAttributeNS(W_NS, "w:start", String(startVal));
    }
    insertInSectPrOrder(sectPr, el);
  };

  const cloneXmlNode = (node) => {
    if (typeof node.cloneNode === "function") return node.cloneNode(true);
    const copy = docXml.createElementNS(node.namespaceURI || W_NS, node.tagName);
    for (const a of Array.from(node.attributes || [])) {
      if (a.namespaceURI) copy.setAttributeNS(a.namespaceURI, a.name, a.value);
      else copy.setAttribute(a.name, a.value);
    }
    for (const ch of Array.from(node.children || [])) {
      copy.appendChild(cloneXmlNode(ch));
    }
    if ((!node.children || node.children.length === 0) && node.textContent !== undefined) {
      copy.textContent = node.textContent;
    }
    return copy;
  };

  // Word Body.insertOoxml(..., Replace) thường giữ nguyên <w:pgNumType> cũ ở <w:body><w:sectPr> cuối tài liệu.
  // Chỉ tách endBreakP khi <w:body><w:sectPr> cuối chưa có start="1" sẵn; nếu đã có start="1" thì dùng trực tiếp để tránh đẻ trang trắng cuối file trong Compatibility Mode.
  const finalBodySp =
    resolvedChapter1SecIdx === sectionsMeta.length - 1 &&
    sectionsMeta[resolvedChapter1SecIdx] &&
    sectionsMeta[resolvedChapter1SecIdx].sp.parentNode === bodyEl
      ? sectionsMeta[resolvedChapter1SecIdx].sp
      : null;
  const finalPgNumEl = finalBodySp
    ? Array.from(finalBodySp.children || []).find((c) => c.localName === "pgNumType")
    : null;
  const finalAlreadyStartsAt1 =
    !!finalPgNumEl &&
    (getAttrVal(finalPgNumEl, "fmt") || "").toLowerCase() === "decimal" &&
    getAttrVal(finalPgNumEl, "start") === "1";

  if (finalBodySp && !finalAlreadyStartsAt1) {
    const trailingSp = finalBodySp;
    const inlineSp = docXml.createElementNS(W_NS, "w:sectPr");
    for (const ch of Array.from(trailingSp.children || [])) {
      if (["headerReference", "footerReference", "titlePg", "pgNumType", "type"].includes(ch.localName)) continue;
      inlineSp.appendChild(cloneXmlNode(ch));
    }
    const endBreakP = docXml.createElementNS(W_NS, "w:p");
    const endPPr = docXml.createElementNS(W_NS, "w:pPr");
    const endSpacing = docXml.createElementNS(W_NS, "w:spacing");
    endSpacing.setAttributeNS(W_NS, "w:before", "0");
    endSpacing.setAttributeNS(W_NS, "w:after", "0");
    endSpacing.setAttributeNS(W_NS, "w:line", "24");
    endSpacing.setAttributeNS(W_NS, "w:lineRule", "exact");
    const endRPr = docXml.createElementNS(W_NS, "w:rPr");
    const endSz = docXml.createElementNS(W_NS, "w:sz");
    endSz.setAttributeNS(W_NS, "w:val", "2");
    endRPr.appendChild(endSz);
    endPPr.appendChild(endSpacing);
    endPPr.appendChild(endRPr);
    endPPr.appendChild(inlineSp);
    endBreakP.appendChild(endPPr);
    bodyEl.insertBefore(endBreakP, trailingSp);

    // Đảm bảo section cuối (<w:body><w:sectPr>) nối tiếp ngay trên trang cuối (continuous) và không đẻ trang trắng
    removeSectPrChildren(trailingSp, ["type"]);
    const contType = docXml.createElementNS(W_NS, "w:type");
    contType.setAttributeNS(W_NS, "w:val", "continuous");
    insertInSectPrOrder(trailingSp, contType);

    sectionsMeta[resolvedChapter1SecIdx].sp = inlineSp;
    sectionsMeta.push({ sp: trailingSp, hasCover: false, hasFm: false, hasCh1: false });
  }

  sectionsMeta.forEach((meta, idx) => {
    const sp = meta.sp;
    removeSectPrChildren(sp, ["headerReference", "footerReference", "titlePg"]);
    if (idx < resolvedFrontIdx) {
      // Bìa chính & Phụ bìa: gắn header/footer trống riêng, không số trang
      removeSectPrChildren(sp, ["pgNumType"]);
      setRef(sp, "w:headerReference", "default", rIdEmptyHdr);
      setRef(sp, "w:footerReference", "default", rIdEmptyFtr);
    } else if (idx >= resolvedFrontIdx && idx < resolvedChapter1SecIdx) {
      // Toàn bộ Phần đầu trước Chương 1 (Danh sách nhóm, Mục lục, Từ viết tắt, Bảng biểu, Hình vẽ, Lời mở đầu): La Mã (i, ii, iii...)
      setRef(sp, "w:headerReference", "default", isTop ? rIdRomanArea : rIdEmptyHdr);
      setRef(sp, "w:footerReference", "default", isTop ? rIdEmptyFtr : rIdRomanArea);
      setPgNumType(sp, "lowerRoman", idx === resolvedFrontIdx ? 1 : null);
    } else {
      // Từ Chương 1 trở đi: số Ả Rập (1, 2, 3...), Chương 1 bắt đầu lại từ 1 trên trang mới
      if (idx === resolvedChapter1SecIdx) {
        const typeEl = Array.from(sp.children || []).find((el) => el.localName === "type");
        if (typeEl && (getAttrVal(typeEl, "val") || "").toLowerCase() === "continuous") {
          typeEl.setAttributeNS(W_NS, "w:val", "nextPage");
        }
      }
      setRef(sp, "w:headerReference", "default", isTop ? rIdArabicArea : rIdEmptyHdr);
      setRef(sp, "w:footerReference", "default", isTop ? rIdEmptyFtr : rIdArabicArea);
      if (idx === resolvedChapter1SecIdx) {
        setPgNumType(sp, "decimal", 1);
      } else {
        setPgNumType(sp, "decimal", null);
      }
    }
  });

  return new XMLSerializer().serializeToString(docXml);
}

async function applyAutoRomanAndRestartOoxml() {
  try {
    showBoxStatus("statusPageNum", "⏳ Đang tự động chia Section, đánh số La Mã (i, ii...) & Reset Chương 1 về (1)...");
    showBoxStatus("statusToc", "⏳ Đang tự động chia Section, đánh số La Mã (i, ii...) & Reset Chương 1 về (1)...");
    let foundChap1 = false;

    await Word.run(async (context) => {
      const doc = context.document;
      const { foundChapter1, frontIdx, chapter1SecIdx } = await findChapter1AndEnsureSplit(context, doc, { skipMutation: true });
      foundChap1 = foundChapter1;
      if (!foundChapter1) return;

      const bodyOoxml = doc.body.getOoxml();
      await context.sync();

      const fontFamily = document.getElementById("fontFamily")?.value || "Times New Roman";
      const pagePosV22 = document.getElementById("pagePosV22")?.value || "keep";
      const pos = pagePosV22 !== "keep" ? pagePosV22.replace("-", "_") : (document.getElementById("pageNumPos")?.value || "bottom_center");

      const patchedXml = patchDocumentOoxmlRomanAndRestart(bodyOoxml.value, {
        frontIdx,
        chapter1SecIdx,
        pos,
        fontFamily
      });

      doc.body.insertOoxml(patchedXml, Word.InsertLocation.replace);
      await context.sync();

      // Đồng bộ lại header/footer cho section cuối cùng (phòng trường hợp Word giữ <w:body><w:sectPr> cũ)
      try {
        const secs = doc.sections;
        secs.load("items");
        await context.sync();
        const lastSec = secs.items[secs.items.length - 1];
        if (lastSec) {
          lastSec.pageSetup.differentFirstPageHeaderFooter = false;
          const isTop = pos.startsWith("top");
          const hdr = lastSec.getHeader(Word.HeaderFooterType.primary);
          const ftr = lastSec.getFooter(Word.HeaderFooterType.primary);
          hdr.clear();
          ftr.clear();
          (isTop ? hdr : ftr).insertOoxml(buildSectionPageFieldOoxml(pos, fontFamily, false), Word.InsertLocation.end);
          await context.sync();
        }
      } catch (e) {}
    });

    if (!foundChap1) {
      const warnMsg = "⚠️ Chưa tìm thấy tiêu đề 'Chương 1' trong văn bản (bỏ qua Mục lục). Hãy đặt tiêu đề Chương 1 rồi bấm lại!";
      showBoxStatus("statusPageNum", warnMsg, true);
      showBoxStatus("statusToc", warnMsg, true);
      return;
    }

    const okMsg =
      "✅ Hoàn tất! Toàn bộ Phần đầu (Mục lục, Từ viết tắt, Bảng biểu, Hình vẽ, Lời mở đầu...) đã đánh số La Mã (i, ii, iii...), Chương 1 bắt đầu từ trang 1 và 2 trang bìa đã ẩn số trang.\n" +
      "👉 Hãy chuột phải vào Mục lục → Update Field → Update entire table để Mục lục nhảy sang số i, ii... và 1, 2...!";
    showBoxStatus("statusPageNum", okMsg);
    showBoxStatus("statusToc", okMsg);
  } catch (err) {
    const errMsg = "❌ Lỗi tự động La Mã / Reset Chương 1 (nếu file có EndNote/công thức phức tạp hãy dùng nút PA1): " + (err?.message || err);
    showBoxStatus("statusPageNum", errMsg, true);
    showBoxStatus("statusToc", errMsg, true);
  }
}

function patchCleanBlankPagesOoxml(pkgXmlStr, opts = {}) {
  const { keepOneAfterCover = true } = opts;
  const { W_NS, docXml, bodyEl } = parseBodyOoxmlPackage(pkgXmlStr);

  const getAttrVal = (el, localName) =>
    (el && ((W_NS ? el.getAttributeNS(W_NS, localName) : "") || el.getAttribute("w:" + localName) || el.getAttribute(localName))) || "";

  const getText = (el) =>
    Array.from(el.getElementsByTagName("*"))
      .filter((n) => n.localName === "t")
      .map((t) => t.textContent || "")
      .join("")
      .trim();

  const inspectEl = (el) => {
    const text = getText(el);
    const allDesc = Array.from(el.getElementsByTagName("*"));
    const hasMedia = allDesc.some((n) => n.localName === "drawing" || n.localName === "pict" || n.localName === "object");
    const hasField = allDesc.some(
      (n) =>
        n.localName === "fldSimple" ||
        n.localName === "fldChar" ||
        n.localName === "instrText" ||
        n.localName === "hyperlink" ||
        n.localName === "sym"
    );
    const pageBreaks = allDesc.filter((n) => n.localName === "br" && (getAttrVal(n, "type") || "").toLowerCase() === "page");
    const pPr = el.localName === "p" ? Array.from(el.children || []).find((c) => c.localName === "pPr") : null;
    const hasPageBreakBefore = pPr ? Array.from(pPr.children || []).some((c) => c.localName === "pageBreakBefore") : false;
    const hasSectPr = pPr ? Array.from(pPr.children || []).some((c) => c.localName === "sectPr") : false;

    const hasVisible = text.length > 0 || hasMedia || hasField;
    let isCover = false;
    let isEmptyTbl = false;
    if (el.localName === "tbl") {
      const trs = Array.from(el.children || []).filter((c) => c.localName === "tr");
      const tcs = trs[0] ? Array.from(trs[0].children || []).filter((c) => c.localName === "tc") : [];
      isCover = trs.length === 1 && tcs.length === 1 && isCoverTextMarker(text.toUpperCase());
      isEmptyTbl = !hasVisible;
    } else if (el.localName === "p") {
      isCover = text.length > 0 && !FRONT_MATTER_TITLE_REGEX.test(text) && isCoverTextMarker(text.toUpperCase());
    }

    return {
      el,
      isTbl: el.localName === "tbl",
      isPara: el.localName === "p",
      text,
      hasVisible,
      isCover,
      isEmptyTbl,
      pageBreaks,
      hasPageBreak: pageBreaks.length > 0 || hasPageBreakBefore,
      hasPageBreakBefore,
      hasSectPr
    };
  };

  // Nhóm các phần tử top-level của <w:body> theo từng Section
  const sections = [];
  let curBlocks = [];
  for (const ch of Array.from(bodyEl.children || [])) {
    if (ch.localName === "sectPr") {
      sections.push({ blocks: curBlocks, isTrailing: true });
      curBlocks = [];
      continue;
    }
    const meta = inspectEl(ch);
    curBlocks.push(meta);
    if (meta.hasSectPr) {
      sections.push({ blocks: curBlocks, isTrailing: false });
      curBlocks = [];
    }
  }
  if (curBlocks.length > 0) {
    sections.push({ blocks: curBlocks, isTrailing: true });
  }

  const setWAttr = (el, localName, val) => {
    if (W_NS) el.setAttributeNS(W_NS, "w:" + localName, val);
    else el.setAttribute("w:" + localName, val);
  };
  const makeWEl = (localName) =>
    W_NS ? docXml.createElementNS(W_NS, "w:" + localName) : docXml.createElement("w:" + localName);

  const PPR_ORDER_CLEAN = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
    "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
    "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"
  ];
  const insertPprChildOrdered = (pPr, newEl) => {
    const idx = PPR_ORDER_CLEAN.indexOf(newEl.localName);
    for (const ch of Array.from(pPr.children || [])) {
      if (PPR_ORDER_CLEAN.indexOf(ch.localName) > idx) {
        pPr.insertBefore(newEl, ch);
        return;
      }
    }
    pPr.appendChild(newEl);
  };

  let removedCount = 0;
  const removeNode = (node) => {
    if (node && node.parentNode) {
      node.parentNode.removeChild(node);
      removedCount++;
    }
  };
  const stripInlinePageBreaks = (pEl) => {
    for (const br of Array.from(pEl.getElementsByTagName("*")).filter((n) => n.localName === "br")) {
      if ((getAttrVal(br, "type") || "").toLowerCase() === "page" && br.parentNode) {
        br.parentNode.removeChild(br);
        removedCount++;
      }
    }
  };
  const stripPageBreakBefore = (pEl) => {
    const pPr = Array.from(pEl.children || []).find((c) => c.localName === "pPr");
    if (!pPr) return;
    for (const pb of Array.from(pPr.children || []).filter((c) => c.localName === "pageBreakBefore")) {
      pPr.removeChild(pb);
      removedCount++;
    }
  };
  // Thu nhỏ đoạn rỗng giữ <w:sectPr/> sau bảng Bìa xuống 1pt để không bị tràn thành 1 trang trắng thừa (Page 2)
  const shrinkEmptySectPrPara = (pEl) => {
    if (!pEl || pEl.localName !== "p") return;
    let pPr = Array.from(pEl.children || []).find((c) => c.localName === "pPr");
    if (!pPr) {
      pPr = makeWEl("pPr");
      pEl.insertBefore(pPr, pEl.firstChild);
    }
    stripPageBreakBefore(pEl);
    let snapEl = Array.from(pPr.children || []).find((c) => c.localName === "snapToGrid");
    const snapDisabled = snapEl && getAttrVal(snapEl, "val") === "0";
    if (!snapEl) {
      snapEl = makeWEl("snapToGrid");
      insertPprChildOrdered(pPr, snapEl);
    }
    setWAttr(snapEl, "val", "0");

    let spEl = Array.from(pPr.children || []).find((c) => c.localName === "spacing");
    const alreadyCompact =
      spEl &&
      getAttrVal(spEl, "line") === "20" &&
      getAttrVal(spEl, "lineRule") === "exact" &&
      (getAttrVal(spEl, "after") === "0" || getAttrVal(spEl, "after") === "");
    if (!spEl) {
      spEl = makeWEl("spacing");
      insertPprChildOrdered(pPr, spEl);
    }
    setWAttr(spEl, "before", "0");
    setWAttr(spEl, "after", "0");
    setWAttr(spEl, "line", "20");
    setWAttr(spEl, "lineRule", "exact");

    let rPr = Array.from(pPr.children || []).find((c) => c.localName === "rPr");
    if (!rPr) {
      rPr = makeWEl("rPr");
      insertPprChildOrdered(pPr, rPr);
    }
    let szEl = Array.from(rPr.children || []).find((c) => c.localName === "sz");
    const szCompact = szEl && getAttrVal(szEl, "val") === "2";
    if (!szEl) {
      szEl = makeWEl("sz");
      rPr.appendChild(szEl);
    }
    setWAttr(szEl, "val", "2");
    let szCsEl = Array.from(rPr.children || []).find((c) => c.localName === "szCs");
    if (!szCsEl) {
      szCsEl = makeWEl("szCs");
      rPr.appendChild(szCsEl);
    }
    setWAttr(szCsEl, "val", "2");

    // Đổi oddPage/evenPage (nếu có) thành nextPage để Word không tự chèn thêm trang trắng chẵn/lẻ
    const sectPr = Array.from(pPr.children || []).find((c) => c.localName === "sectPr");
    let fixedSectType = false;
    if (sectPr) {
      for (const tpNode of Array.from(sectPr.children || []).filter((c) => c.localName === "type")) {
        const tv = (getAttrVal(tpNode, "val") || "").toLowerCase();
        if (tv === "oddpage" || tv === "evenpage") {
          setWAttr(tpNode, "val", "nextPage");
          fixedSectType = true;
        }
      }
    }

    if (!alreadyCompact || !szCompact || !snapDisabled || fixedSectType) {
      removedCount++;
    }
  };
  const capOversizedCoverTableHeight = (tblEl) => {
    if (!tblEl || tblEl.localName !== "tbl") return;
    const allDesc = Array.from(tblEl.getElementsByTagName("*"));
    const hasBorderNone = allDesc.some(
      (n) => n.localName === "top" && n.parentNode?.localName === "tblBorders" && getAttrVal(n, "val") === "none"
    );
    const maxCoverTrH = hasBorderNone ? 13250 : 13650;
    for (const trH of allDesc.filter((n) => n.localName === "trHeight")) {
      const curH = parseInt(getAttrVal(trH, "val") || "0", 10);
      if (curH > maxCoverTrH) {
        setWAttr(trH, "val", String(maxCoverTrH));
        removedCount++;
      }
    }
  };

  let seenCover = false;
  let inPostCoverZone = false;
  let keptCoverBlank = false;

  for (const sec of sections) {
    // 1. Luôn xóa các bảng rỗng hoàn toàn (dấu tích ô khung bìa bị xóa chữ thủ công)
    const active = [];
    for (const b of sec.blocks) {
      if (b.isEmptyTbl) {
        removeNode(b.el);
      } else {
        active.push(b);
      }
    }

    const secHasCover = active.some((b) => b.isCover);
    const secHasRealContent = active.some((b) => b.hasVisible);

    if (secHasCover) {
      seenCover = true;
      inPostCoverZone = true;
      // Hạ nhẹ trHeight bảng bìa nếu quá sát đáy & thu nhỏ đoạn giữ <w:sectPr/> để không tràn thành Page 2
      for (const b of active) {
        if (b.isCover && b.isTbl) capOversizedCoverTableHeight(b.el);
      }
      let lastVisIdx = -1;
      for (let i = active.length - 1; i >= 0; i--) {
        if (active[i].hasVisible) { lastVisIdx = i; break; }
      }
      for (let i = lastVisIdx + 1; i < active.length; i++) {
        const b = active[i];
        if (!b.isPara || b.hasVisible) continue;
        if (b.hasSectPr) {
          stripInlinePageBreaks(b.el);
          shrinkEmptySectPrPara(b.el);
        } else {
          removeNode(b.el);
        }
      }
      continue;
    }

    if (!secHasRealContent) {
      // Toàn bộ Section hoàn toàn trống (trang trắng)
      if (seenCover && inPostCoverZone && keepOneAfterCover && !keptCoverBlank) {
        keptCoverBlank = true;
        // Giữ tối đa 1 trang trắng lót sau Bìa: dọn bớt các đoạn rỗng/ngắt trang dư bên trong
        for (let i = 0; i < active.length; i++) {
          const b = active[i];
          if (b.hasSectPr) {
            stripInlinePageBreaks(b.el);
            shrinkEmptySectPrPara(b.el);
          } else {
            removeNode(b.el);
          }
        }
      } else {
        // Xóa sạch trang trắng dư (trang thứ 2, 3... sau bìa, trang trắng đầu file khi xóa bìa tay, hoặc section rỗng thừa)
        for (const b of active) {
          removeNode(b.el);
        }
      }
      continue;
    }

    // Section có nội dung thật
    let firstVisIdx = active.findIndex((b) => b.hasVisible);
    let lastVisIdx = active.length - 1;
    while (lastVisIdx >= 0 && !active[lastVisIdx].hasVisible) lastVisIdx--;

    // Xử lý khoảng trống / ngắt trang ngay đầu Section trước nội dung đầu tiên
    for (let i = 0; i < firstVisIdx; i++) {
      const b = active[i];
      if (!b.isPara || b.hasSectPr) continue;
      if (seenCover && inPostCoverZone && keepOneAfterCover && !keptCoverBlank && b.hasPageBreak) {
        keptCoverBlank = true;
        // Nếu đoạn đầu có nhiều hơn 1 <w:br type="page"> -> chỉ giữ 1
        while (b.pageBreaks.length > 1) {
          const extraBr = b.pageBreaks.pop();
          if (extraBr.parentNode) { extraBr.parentNode.removeChild(extraBr); removedCount++; }
        }
      } else {
        removeNode(b.el);
      }
    }
    if (seenCover && inPostCoverZone && firstVisIdx >= 0 && active[firstVisIdx]) {
      const firstVisEl = active[firstVisIdx].el;
      if (keptCoverBlank || !keepOneAfterCover) {
        if (active[firstVisIdx].isPara) {
          stripPageBreakBefore(firstVisEl);
          stripInlinePageBreaks(firstVisEl);
        } else if (firstVisEl.localName === "sdt") {
          const firstSdtP = Array.from(firstVisEl.getElementsByTagName("*")).find((n) => n.localName === "p");
          if (firstSdtP) {
            stripPageBreakBefore(firstSdtP);
            stripInlinePageBreaks(firstSdtP);
          }
        }
      }
    }
    inPostCoverZone = false;

    // Dọn ngắt trang kép & dòng trống thừa liên tiếp giữa nội dung
    let prevWasBreak = false;
    let emptyRun = 0;
    for (let i = firstVisIdx; i <= lastVisIdx; i++) {
      const b = active[i];
      if (!b.isPara || b.hasVisible) {
        prevWasBreak = b.hasPageBreakBefore;
        emptyRun = 0;
        continue;
      }
      if (b.hasSectPr) {
        stripInlinePageBreaks(b.el);
        prevWasBreak = true;
        emptyRun = 0;
        continue;
      }
      if (b.hasPageBreak) {
        const nextHasBreak =
          i + 1 < active.length && (active[i + 1].hasSectPr || active[i + 1].hasPageBreakBefore);
        if (prevWasBreak || nextHasBreak) {
          removeNode(b.el);
        } else {
          prevWasBreak = true;
        }
        emptyRun = 0;
        continue;
      }
      emptyRun++;
      if (emptyRun >= 2) {
        removeNode(b.el);
      }
    }

    // Dọn đoạn rỗng / ngắt trang thừa sau khối nội dung cuối cùng trong Section
    for (let i = lastVisIdx + 1; i < active.length; i++) {
      const b = active[i];
      if (!b.isPara) continue;
      if (b.hasSectPr) {
        stripInlinePageBreaks(b.el);
      } else {
        removeNode(b.el);
      }
    }
  }

  // Gộp & xóa sạch mọi Section trắng hoàn toàn ở cuối tài liệu (ví dụ trang trắng cuối đánh số '1' tự mọc lại khi mở file)
  const trailingBodySectPr = Array.from(bodyEl.children || []).find((c) => c.localName === "sectPr");
  if (trailingBodySectPr) {
    const secStates = sections.map((sec) => {
      const liveBlocks = sec.blocks.filter((b) => b.el && b.el.parentNode === bodyEl);
      const hasCover = liveBlocks.some((b) => inspectEl(b.el).isCover);
      const hasReal = liveBlocks.some((b) => inspectEl(b.el).hasVisible);
      return { sec, liveBlocks, hasCover, hasReal };
    });
    let lastContentSecIdx = -1;
    for (let i = secStates.length - 1; i >= 0; i--) {
      if (secStates[i].hasReal || secStates[i].hasCover) {
        lastContentSecIdx = i;
        break;
      }
    }
    const preserveLoneCoverBlank =
      keptCoverBlank && lastContentSecIdx === 0 && secStates.length === 2;

    if (lastContentSecIdx !== -1 && lastContentSecIdx < secStates.length - 1 && !preserveLoneCoverBlank) {
      // Xóa mọi block còn sót ở các section rỗng sau section nội dung cuối cùng
      for (let i = lastContentSecIdx + 1; i < secStates.length; i++) {
        for (const b of secStates[i].liveBlocks) {
          removeNode(b.el);
        }
      }

      // Tìm <w:sectPr> kết thúc của section nội dung cuối cùng và gộp về <w:body><w:sectPr>
      const lastState = secStates[lastContentSecIdx];
      let closingBlock = null;
      let closingSectPr = null;
      for (let i = lastState.liveBlocks.length - 1; i >= 0; i--) {
        const blk = lastState.liveBlocks[i];
        if (blk.el.localName !== "p") continue;
        const pPr = Array.from(blk.el.children || []).find((c) => c.localName === "pPr");
        const sp = pPr ? Array.from(pPr.children || []).find((c) => c.localName === "sectPr") : null;
        if (sp) {
          closingBlock = blk.el;
          closingSectPr = sp;
          break;
        }
      }

      if (closingSectPr) {
        for (const ch of Array.from(trailingBodySectPr.children || [])) {
          if (ch.localName !== "sectPrChange") trailingBodySectPr.removeChild(ch);
        }
        const changeNode = Array.from(trailingBodySectPr.children || []).find((c) => c.localName === "sectPrChange");
        for (const ch of Array.from(closingSectPr.children || [])) {
          if (ch.localName === "sectPrChange") continue;
          const cloned = typeof ch.cloneNode === "function" ? ch.cloneNode(true) : ch;
          if (changeNode) trailingBodySectPr.insertBefore(cloned, changeNode);
          else trailingBodySectPr.appendChild(cloned);
        }
        const pPr = closingSectPr.parentNode;
        if (pPr) pPr.removeChild(closingSectPr);
        removedCount++;

        const refreshedClosing = inspectEl(closingBlock);
        if (!refreshedClosing.hasVisible && closingBlock.parentNode === bodyEl) {
          removeNode(closingBlock);
        }
      }
    }
  }

  return {
    xml: new XMLSerializer().serializeToString(docXml),
    removedCount,
    keptCoverBlank
  };
}

async function cleanBlankPagesAndEmptyBreaks() {
  try {
    saveUiState();
    const keepOneAfterCover = document.getElementById("optKeepCoverBlankPage")?.checked !== false;
    showStatus("⏳ Đang quét & xóa trang trắng / ngắt trang rỗng thừa...", 0);
    showBoxStatus("statusClean", "⏳ Đang quét & xóa trang trắng / ngắt trang rỗng thừa...");

    let resultStats = { removedCount: 0, keptCoverBlank: false };
    await Word.run(async (context) => {
      const doc = context.document;
      const bodyOoxml = doc.body.getOoxml();
      await context.sync();

      const res = patchCleanBlankPagesOoxml(bodyOoxml.value, { keepOneAfterCover });
      resultStats = res;
      if (res.removedCount > 0) {
        doc.body.insertOoxml(res.xml, Word.InsertLocation.replace);
        await context.sync();
      }
    });

    const msg =
      resultStats.removedCount > 0
        ? `✅ Đã dọn sạch ${resultStats.removedCount} trang trắng / bảng rỗng / dấu ngắt trang thừa!` +
          (resultStats.keptCoverBlank ? "\n• Đã giữ lại đúng 1 trang trắng lót ngay sau Bìa theo tùy chọn." : "")
        : "✅ Tài liệu sạch, không phát hiện trang trắng hay ngắt trang rỗng thừa nào!";
    showStatus(msg.split("\n")[0], 4500);
    showBoxStatus("statusClean", msg);
  } catch (err) {
    const errMsg = "❌ Lỗi xóa trang trắng: " + (err?.message || err);
    showStatus(errMsg, 6000);
    showBoxStatus("statusClean", errMsg, true);
  }
}
// Gắn toàn bộ hàm xử lý nút ra global window
window.switchTab = switchTab;
window.selectPreset = selectPreset;
window.markCustom = markCustom;
window.applySelectedStandard = applySelectedStandard;
window.runPreflightCheck = runPreflightCheck;
window.fixPreflightAutoIssues = fixPreflightAutoIssues;
window.applyPageNumbersOnly = applyPageNumbersOnly;
window.splitAndFormatRomanSafe = splitAndFormatRomanSafe;
window.applyAutoRomanAndRestartOoxml = applyAutoRomanAndRestartOoxml;
window.removeDoubleSpaces = removeDoubleSpaces;
window.removeEmptyLines = removeEmptyLines;
window.fixPunctuationSpaces = fixPunctuationSpaces;
window.softBreakToParagraph = softBreakToParagraph;
window.cleanBlankPagesAndEmptyBreaks = cleanBlankPagesAndEmptyBreaks;
window.cleanAllErrors = cleanAllErrors;
window.changeCase = changeCase;
window.applyHeadingStyle = applyHeadingStyle;
window.applyHeadingQuick = applyHeadingQuick;
window.insertTocOnly = insertTocOnly;
window.formatAllTocBlackKeepLinks = formatAllTocBlackKeepLinks;
window.normalizeAllExistingCaptions = normalizeAllExistingCaptions;
window.alignAllImagesCenterAndFit = alignAllImagesCenterAndFit;
window.insertListOfTablesOrFigures = insertListOfTablesOrFigures;
window.normalizeFrontMatterHeadings = normalizeFrontMatterHeadings;
window.formatAndSortAbbrevTable = formatAndSortAbbrevTable;
window.auditAbbreviationsInDoc = auditAbbreviationsInDoc;
window.toggleUfmCoverFields = toggleUfmCoverFields;
window.insertLandscapeSection = insertLandscapeSection;
window.insertPortraitSection = insertPortraitSection;
window.runAdvancedOnly = runAdvancedOnly;
window.runAcademicV21Only = runAcademicV21Only;
window.runCitationV22Only = runCitationV22Only;
window.insertUfmCovers = insertUfmCovers;
