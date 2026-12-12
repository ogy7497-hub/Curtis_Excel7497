(function () {
  "use strict";

  const CurtisState = {
    fileName: "통합 문서1.xlsx",
    viewMode: "normal", // 'normal' | 'pagebreak' | 'printlayout'
    orientation: "portrait",
    fitOnePageWide: false,
    manualRowBreaks: new Set(),
    clipboardCells: null, // { rows, cols, isCut, sourceRange }
    autosaveTimer: null
  };

  // Essential Office & Sales Excel Functions Catalog
  const OFFICE_SALES_FUNCTIONS = [
    {
      code: "SUM",
      label: "SUM (합계)",
      desc: "지정한 범위나 숫자의 총합을 구합니다. 예: =SUM(A1:A10)",
      template: (col, r1, r2) => `=SUM(${col}${r1}:${col}${r2})`
    },
    {
      code: "SUMIFS",
      label: "SUMIFS (다중 조건 합계)",
      desc: "여러 조건을 모두 만족하는 행의 합계를 구합니다. (영업 실적·거래처별 매출 합산 필수) 예: =SUMIFS(E2:E20,A2:A20,"영업1팀",B2:B20,">=2026-01-01")",
      template: (col, r1, r2) => `=SUMIFS(${col}${r1}:${col}${r2},A${r1}:A${r2},"조건")`
    },
    {
      code: "COUNTIFS",
      label: "COUNTIFS (다중 조건 개수)",
      desc: "여러 조건을 모두 만족하는 셀의 개수를 셉니다. (건수·달성 건수 집계) 예: =COUNTIFS(A2:A20,"완료",C2:C20,">0")",
      template: (col, r1, r2) => `=COUNTIFS(${col}${r1}:${col}${r2},"조건")`
    },
    {
      code: "AVERAGEIFS",
      label: "AVERAGEIFS (다중 조건 평균)",
      desc: "여러 조건을 만족하는 값들의 평균을 구합니다. 예: =AVERAGEIFS(D2:D20,B2:B20,"서울")",
      template: (col, r1, r2) => `=AVERAGEIFS(${col}${r1}:${col}${r2},A${r1}:A${r2},"조건")`
    },
    {
      code: "IF",
      label: "IF (조건 판별)",
      desc: "조건이 참이면 첫 번째 값, 거짓이면 두 번째 값을 반환합니다. 예: =IF(D2>=1000000,"목표달성","미달")",
      template: (col, r1) => `=IF(${col}${r1}>=100,"달성","미달")`
    },
    {
      code: "IFS",
      label: "IFS (다중 조건 분기)",
      desc: "여러 조건을 순서대로 검사해 처음 참이 되는 값을 반환합니다. 예: =IFS(A2>=90,"A",A2>=80,"B",TRUE,"C")",
      template: (col, r1) => `=IFS(${col}${r1}>=90,"우수",${col}${r1}>=70,"보통",TRUE,"미흡")`
    },
    {
      code: "VLOOKUP",
      label: "VLOOKUP (세로 값 찾기)",
      desc: "표의 첫 열에서 값을 찾은 뒤 같은 행의 지정된 열 값을 가져옵니다. (단가표·품목코드 조회) 예: =VLOOKUP(A2,$G$2:$I$50,2,FALSE)",
      template: (col, r1) => `=VLOOKUP(A${r1},${col}2:${col}20,2,FALSE)`
    },
    {
      code: "XLOOKUP",
      label: "XLOOKUP (최신 검색 함수)",
      desc: "검색 범위에서 값을 찾아 반환 범위의 해당 값을 가져옵니다. (오른쪽/왼쪽 열 모두 조회 가능) 예: =XLOOKUP(A2,B2:B50,C2:C50,"없음",0)",
      template: (col, r1) => `=XLOOKUP(A${r1},B2:B50,${col}2:${col}50,"없음",0)`
    },
    {
      code: "INDEX_MATCH",
      label: "INDEX / MATCH (유연한 교차 조회)",
      desc: "행과 열 번호를 정확히 찾아 원하는 위치의 값을 가져옵니다. 예: =INDEX(C2:C50,MATCH(A2,B2:B50,0))",
      template: (col, r1) => `=INDEX(${col}2:${col}50,MATCH(A${r1},B2:B50,0))`
    },
    {
      code: "ROUND",
      label: "ROUND (반올림)",
      desc: "지정한 자릿수로 숫자를 반올림합니다. (부가세·단가 계산 필수) 예: =ROUND(C2*0.1,0)",
      template: (col, r1) => `=ROUND(${col}${r1},0)`
    },
    {
      code: "ROUNDUP",
      label: "ROUNDUP / ROUNDDOWN (올림·내림)",
      desc: "숫자를 지정 자릿수에서 올림(ROUNDUP) 또는 내림(ROUNDDOWN)합니다. 예: =ROUNDUP(C2/12,0)",
      template: (col, r1) => `=ROUNDUP(${col}${r1},0)`
    },
    {
      code: "EOMONTH",
      label: "EOMONTH (월말 날짜 계산)",
      desc: "기준일로부터 몇 개월 전/후의 말일 날짜를 구합니다. (결제일·마감일 계산) 예: =EOMONTH(A2,0)",
      template: (col, r1) => `=EOMONTH(${col}${r1},0)`
    },
    {
      code: "WORKDAY",
      label: "WORKDAY / NETWORKDAYS (영업일 계산)",
      desc: "주말을 제외한 영업일 기준 날짜(WORKDAY) 또는 영업일 수(NETWORKDAYS)를 계산합니다.",
      template: (col, r1) => `=WORKDAY(${col}${r1},5)`
    },
    {
      code: "TEXT",
      label: "TEXT (날짜·숫자 서식 변환)",
      desc: "숫자나 날짜를 지정한 텍스트 형식(YYYY-MM-DD, #,##0 등)으로 바꿉니다. 예: =TEXT(A2,"yyyy-mm-dd")",
      template: (col, r1) => `=TEXT(${col}${r1},"#,##0")`
    },
    {
      code: "LEFT_RIGHT_MID",
      label: "LEFT / RIGHT / MID (문자열 추출)",
      desc: "품목코드·사업자번호·날짜 문자열에서 원하는 부분만 추출합니다. 예: =LEFT(A2,4)",
      template: (col, r1) => `=LEFT(${col}${r1},4)`
    },
    {
      code: "PMT",
      label: "PMT (할부·대출 상환금 계산)",
      desc: "일정 이율과 기간 기준 정기 상환액을 구합니다. (리스·할부 견적) 예: =PMT(0.05/12,36,-10000000)",
      template: () => `=PMT(0.05/12,36,-10000000)`
    },
    {
      code: "NPV_IRR",
      label: "NPV / IRR (순현재가치·수익률)",
      desc: "현금흐름 표를 바탕으로 투자 순현재가치(NPV) 또는 내부수익률(IRR)을 계산합니다.",
      template: (col, r1, r2) => `=NPV(0.05,${col}${r1}:${col}${r2})`
    }
  ];

  function toast(msg) {
    if (window.AndroidBridge && window.AndroidBridge.showToast) {
      window.AndroidBridge.showToast(msg);
    } else {
      const el = document.getElementById("autosave-status");
      if (el) el.textContent = msg;
    }
  }

  function setAutosaveLabel(text) {
    const el = document.getElementById("autosave-status");
    if (el) el.textContent = text;
  }

  function updateFileNameUI(name) {
    CurtisState.fileName = name || "통합 문서1.xlsx";
    const el = document.getElementById("current-filename");
    if (el) el.textContent = CurtisState.fileName;
  }

  function commitActiveCellEdit() {
    try {
      if (window.luckysheet && typeof luckysheet.exitEditMode === "function") {
        luckysheet.exitEditMode();
      }
    } catch (_) {}
  }

  // Starts with clean BLANK sheets (no sample pre-filled data)
  function getBlankSheets() {
    return [
      {
        name: "Sheet1",
        color: "#107c41",
        index: "0",
        status: 1,
        order: 0,
        row: 80,
        column: 26,
        celldata: [],
        config: {}
      }
    ];
  }

  // Evaluate formulas using HyperFormula for broad Excel function compatibility (XLOOKUP, SUMIFS, COUNTIFS, EOMONTH, PMT, etc.)
  function evaluateFormulasWithHyperFormula(sheets) {
    if (!window.HyperFormula || !Array.isArray(sheets) || sheets.length === 0) {
      return sheets;
    }

    try {
      const hfSheetNames = [];
      const hfSheetData = {};
      const usedNames = new Set();

      sheets.forEach((s, idx) => {
        let base = (s.name || `Sheet${idx + 1}`).replace(/[\[\]*:/?\]/g, "_").trim() || `Sheet${idx + 1}`;
        let unique = base;
        let n = 1;
        while (usedNames.has(unique.toLowerCase())) {
          unique = `${base}_${n++}`;
        }
        usedNames.add(unique.toLowerCase());
        hfSheetNames.push({ index: idx, rawName: s.name, hfName: unique });

        const rows = Math.max(Number(s.row || 80), 100);
        const cols = Math.max(Number(s.column || 26), 30);
        const matrix = Array.from({ length: rows }, () => Array(cols).fill(null));

        // Populate from celldata or data
        if (Array.isArray(s.celldata) && s.celldata.length > 0) {
          s.celldata.forEach((item) => {
            if (item.r < rows && item.c < cols && item.v) {
              const rawFormula = typeof item.v.f === "string" && item.v.f.trim()
                ? (item.v.f.trim().startsWith("=") ? item.v.f.trim() : "=" + item.v.f.trim())
                : null;
              if (rawFormula) {
                matrix[item.r][item.c] = rawFormula;
              } else if (item.v.v !== undefined && item.v.v !== null && item.v.v !== "") {
                matrix[item.r][item.c] = item.v.v;
              }
            }
          });
        } else if (Array.isArray(s.data)) {
          for (let r = 0; r < Math.min(s.data.length, rows); r++) {
            const rowArr = s.data[r];
            if (!rowArr) continue;
            for (let c = 0; c < Math.min(rowArr.length, cols); c++) {
              const cell = rowArr[c];
              if (!cell) continue;
              const rawFormula = typeof cell.f === "string" && cell.f.trim()
                ? (cell.f.trim().startsWith("=") ? cell.f.trim() : "=" + cell.f.trim())
                : null;
              if (rawFormula) {
                matrix[r][c] = rawFormula;
              } else if (cell.v !== undefined && cell.v !== null && cell.v !== "") {
                matrix[r][c] = cell.v;
              }
            }
          }
        }

        hfSheetData[unique] = matrix;
      });

      const hf = window.HyperFormula.buildFromSheets(hfSheetData, {
        licenseKey: "gpl-v3",
        useColumnIndex: false
      });

      sheets.forEach((s, idx) => {
        const meta = hfSheetNames[idx];
        const sheetId = hf.getSheetId(meta.hfName);
        if (sheetId === undefined) return;

        const rows = Math.max(Number(s.row || 80), 100);
        const cols = Math.max(Number(s.column || 26), 30);

        if (Array.isArray(s.data) && s.data.length > 0) {
          for (let r = 0; r < Math.min(s.data.length, rows); r++) {
            const rowArr = s.data[r];
            if (!rowArr) continue;
            for (let c = 0; c < Math.min(rowArr.length, cols); c++) {
              const cell = rowArr[c];
              if (!cell) continue;
              const hasFormula = typeof cell.f === "string" && cell.f.trim().startsWith("=");
              const valIsFormula = typeof cell.v === "string" && cell.v.trim().startsWith("=");
              if (hasFormula || valIsFormula) {
                const formulaStr = hasFormula ? cell.f.trim() : cell.v.trim();
                cell.f = formulaStr;
                const evaluated = hf.getCellValue({ sheet: sheetId, row: r, col: c });
                if (evaluated && typeof evaluated === "object" && evaluated.type) {
                  cell.v = evaluated.value || "#ERROR!";
                  cell.m = String(cell.v);
                } else if (evaluated !== undefined && evaluated !== null) {
                  cell.v = evaluated;
                  cell.m = formatDisplayNumber(evaluated, cell.ct && cell.ct.fa);
                }
              }
            }
          }
        } else if (Array.isArray(s.celldata)) {
          s.celldata.forEach((item) => {
            const cell = item.v;
            if (!cell) return;
            const hasFormula = typeof cell.f === "string" && cell.f.trim().startsWith("=");
            const valIsFormula = typeof cell.v === "string" && cell.v.trim().startsWith("=");
            if (hasFormula || valIsFormula) {
              const formulaStr = hasFormula ? cell.f.trim() : cell.v.trim();
              cell.f = formulaStr;
              const evaluated = hf.getCellValue({ sheet: sheetId, row: item.r, col: item.c });
              if (evaluated && typeof evaluated === "object" && evaluated.type) {
                cell.v = evaluated.value || "#ERROR!";
                cell.m = String(cell.v);
              } else if (evaluated !== undefined && evaluated !== null) {
                cell.v = evaluated;
                cell.m = formatDisplayNumber(evaluated, cell.ct && cell.ct.fa);
              }
            }
          });
        }
      });

      hf.destroy();
    } catch (err) {
      console.warn("HyperFormula evaluation warning:", err);
    }

    return sheets;
  }

  function formatDisplayNumber(val, numFmt) {
    if (typeof val === "number" && !isNaN(val)) {
      if (numFmt && numFmt.includes("%")) {
        return (val * 100).toFixed(1) + "%";
      }
      if (numFmt && numFmt.includes("#,##0")) {
        const prefix = numFmt.includes("₩") ? "₩" : "";
        return prefix + val.toLocaleString("ko-KR", { maximumFractionDigits: 4 });
      }
      return String(Math.round(val * 1e8) / 1e8);
    }
    return String(val ?? "");
  }

  function scheduleAutosave() {
    if (CurtisState.autosaveTimer) clearTimeout(CurtisState.autosaveTimer);
    setAutosaveLabel("저장 중...");
    CurtisState.autosaveTimer = setTimeout(() => {
      saveToNativeStorage();
    }, 800);
  }

  function saveToNativeStorage() {
    try {
      if (!window.luckysheet || typeof luckysheet.getAllSheets !== "function") return;
      const rawSheets = luckysheet.getAllSheets();
      const serializableSheets = rawSheets.map((s) => {
        const copy = Object.assign({}, s);
        if (s.data && typeof luckysheet.transToCellData === "function") {
          copy.celldata = luckysheet.transToCellData(s.data);
          delete copy.data;
        }
        return copy;
      });
      const payload = JSON.stringify({
        fileName: CurtisState.fileName,
        orientation: CurtisState.orientation,
        fitOnePageWide: CurtisState.fitOnePageWide,
        manualRowBreaks: Array.from(CurtisState.manualRowBreaks),
        sheets: serializableSheets
      });
      if (window.AndroidBridge && window.AndroidBridge.saveAutosaveJson) {
        window.AndroidBridge.saveAutosaveJson(payload);
      } else {
        localStorage.setItem("curtis_excel_v1", payload);
      }
      setAutosaveLabel("자동 저장됨");
    } catch (e) {
      console.warn("Autosave error:", e);
    }
  }

  function loadFromNativeStorage() {
    try {
      let raw = "";
      if (window.AndroidBridge && window.AndroidBridge.loadAutosaveJson) {
        raw = window.AndroidBridge.loadAutosaveJson();
      } else {
        raw = localStorage.getItem("curtis_excel_v1") || "";
      }
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      if (parsed && Array.isArray(parsed.sheets) && parsed.sheets.length > 0) {
        return parsed;
      }
    } catch (_) {}
    return null;
  }

  function initLuckysheetWithData(sheets, title) {
    commitActiveCellEdit();
    try {
      if (window.luckysheet && typeof luckysheet.destroy === "function") {
        luckysheet.destroy();
      }
    } catch (_) {}

    updateFileNameUI(title || "통합 문서1.xlsx");
    const prepared = evaluateFormulasWithHyperFormula(sheets);

    luckysheet.create({
      container: "luckysheet",
      lang: "en",
      showinfobar: false,
      showtoolbar: true,
      showsheetbar: true,
      showstatisticBar: true,
      enableAddRow: true,
      enableAddBackTop: false,
      row: 80,
      column: 26,
      data: prepared,
      hook: {
        cellUpdated: function (r, c, oldVal, newVal, isRefresh) {
          if (!isRefresh && newVal && typeof newVal.v === "string" && newVal.v.trim().startsWith("=")) {
            const formulaText = newVal.v.trim();
            newVal.f = formulaText;
            const currentSheets = luckysheet.getAllSheets();
            const evaluatedSheets = evaluateFormulasWithHyperFormula(currentSheets);
            const activeIdx = evaluatedSheets.findIndex((s) => String(s.status) === "1");
            const activeSheet = evaluatedSheets[activeIdx >= 0 ? activeIdx : 0];
            if (activeSheet && activeSheet.data && activeSheet.data[r] && activeSheet.data[r][c]) {
              const resObj = activeSheet.data[r][c];
              luckysheet.setCellValue(r, c, {
                f: formulaText,
                v: resObj.v,
                m: resObj.m
              }, { isRefresh: true });
            }
          }
          scheduleAutosave();
        },
        updated: function () {
          scheduleAutosave();
        },
        sheetActivate: function () {
          if (CurtisState.viewMode !== "normal") {
            renderPageBreakOverlay();
          }
        }
      }
    });

    setTimeout(localizeTooltipsToKorean, 300);
  }

  function localizeTooltipsToKorean() {
    const map = {
      "Undo": "실행 취소",
      "Redo": "다시 실행",
      "Format painter": "서식 복사",
      "Clear format": "서식 지우기",
      "Currency": "회계 표시 형식",
      "Percentage": "백분율",
      "Font": "글꼴",
      "Font size": "글꼴 크기",
      "Bold": "굵게",
      "Italic": "기울임꼴",
      "Strikethrough": "취소선",
      "Underline": "밑줄",
      "Text color": "글꼴 색",
      "Fill color": "채우기 색",
      "Borders": "테두리",
      "Merge cells": "병합하고 가운데 맞춤",
      "Horizontal align": "가로 맞춤",
      "Vertical align": "세로 맞춤",
      "Text wrap": "텍스트 줄 바꿈",
      "Text rotation": "방향",
      "Insert image": "그림 삽입",
      "Comment": "새 메모",
      "Pivot table": "피벗 테이블",
      "Function": "함수 삽입",
      "Freeze": "틀 고정",
      "Filter and sort": "정렬 및 필터",
      "Conditional format": "조건부 서식",
      "Data Verification": "데이터 유효성 검사",
      "Find and Replace": "찾기 및 선택"
    };
    document.querySelectorAll("[title]").forEach((el) => {
      const t = el.getAttribute("title");
      if (!t) return;
      for (const [en, ko] of Object.entries(map)) {
        if (t.toLowerCase().startsWith(en.toLowerCase())) {
          el.setAttribute("title", ko);
          break;
        }
      }
    });
  }

  function colIndexToLetter(col) {
    let c = col;
    let s = "";
    while (c >= 0) {
      s = String.fromCharCode(65 + (c % 26)) + s;
      c = Math.floor(c / 26) - 1;
    }
    return s;
  }

  function getActiveSheetSnapshot() {
    commitActiveCellEdit();
    const sheets = luckysheet.getAllSheets();
    const sheet = sheets.find((s) => String(s.status) === "1") || sheets[0];
    const config = sheet.config || {};
    const merges = config.merge || {};
    const colLen = config.columnlen || {};
    const rowLen = config.rowlen || {};

    let grid = sheet.data;
    if (!grid || !grid.length) {
      grid = [];
      (sheet.celldata || []).forEach((item) => {
        if (!grid[item.r]) grid[item.r] = [];
        grid[item.r][item.c] = item.v;
      });
    }

    let maxRow = 14;
    let maxCol = 7;
    for (let r = 0; r < grid.length; r++) {
      const rowArr = grid[r];
      if (!rowArr) continue;
      for (let c = 0; c < rowArr.length; c++) {
        const cell = rowArr[c];
        if (cell && ((cell.v !== undefined && cell.v !== null && String(cell.v) !== "") || cell.f || cell.bg)) {
          if (r > maxRow) maxRow = r;
          if (c > maxCol) maxCol = c;
        }
      }
    }
    Object.values(merges).forEach((m) => {
      if (m.r + m.rs - 1 > maxRow) maxRow = m.r + m.rs - 1;
      if (m.c + m.cs - 1 > maxCol) maxCol = m.c + m.cs - 1;
    });

    return { sheet, grid, merges, colLen, rowLen, maxRow, maxCol };
  }

  function computePageBreaks(snapshot) {
    const isLandscape = CurtisState.orientation === "landscape";
    const printableWidthPx = isLandscape ? 1020 : 710;
    const printableHeightPx = isLandscape ? 670 : 980;

    const colWidths = [];
    for (let c = 0; c <= snapshot.maxCol; c++) {
      colWidths.push(Number(snapshot.colLen[c] || 92));
    }

    const rowHeights = [];
    for (let r = 0; r <= snapshot.maxRow; r++) {
      rowHeights.push(Number(snapshot.rowLen[r] || 25));
    }

    const colPages = [];
    if (CurtisState.fitOnePageWide) {
      colPages.push({ start: 0, end: snapshot.maxCol });
    } else {
      let startC = 0;
      let accW = 0;
      for (let c = 0; c <= snapshot.maxCol; c++) {
        if (accW + colWidths[c] > printableWidthPx && c > startC) {
          colPages.push({ start: startC, end: c - 1 });
          startC = c;
          accW = colWidths[c];
        } else {
          accW += colWidths[c];
        }
      }
      colPages.push({ start: startC, end: snapshot.maxCol });
    }

    const rowPages = [];
    let startR = 0;
    let accH = 0;
    for (let r = 0; r <= snapshot.maxRow; r++) {
      if (accH + rowHeights[r] > printableHeightPx && r > startR) {
        rowPages.push({ start: startR, end: r - 1, manual: false });
        startR = r;
        accH = rowHeights[r];
      } else {
        accH += rowHeights[r];
      }

      if (CurtisState.manualRowBreaks.has(r) && r < snapshot.maxRow) {
        rowPages.push({ start: startR, end: r, manual: true });
        startR = r + 1;
        accH = 0;
      }
    }
    if (startR <= snapshot.maxRow) {
      rowPages.push({ start: startR, end: snapshot.maxRow, manual: false });
    }

    return { colWidths, rowHeights, colPages, rowPages };
  }

  function buildMergeLookup(merges) {
    const masterMap = {};
    const coveredSet = new Set();
    Object.values(merges).forEach((m) => {
      masterMap[`${m.r}_${m.c}`] = { rs: m.rs, cs: m.cs };
      for (let rr = m.r; rr < m.r + m.rs; rr++) {
        for (let cc = m.c; cc < m.c + m.cs; cc++) {
          if (rr !== m.r || cc !== m.c) {
            coveredSet.add(`${rr}_${cc}`);
          }
        }
      }
    });
    return { masterMap, coveredSet };
  }

  function cellToTdHtml(cell, extraClass, rowSpan, colSpan, widthPx) {
    const styles = [];
    if (widthPx) styles.push(`width:${widthPx}px`);
    let text = "";
    if (cell) {
      text = cell.m !== undefined && cell.m !== null ? String(cell.m) : (cell.v !== undefined && cell.v !== null ? String(cell.v) : "");
      if (cell.bg) styles.push(`background:${cell.bg}`);
      if (cell.fc) styles.push(`color:${cell.fc}`);
      if (cell.bl) styles.push("font-weight:700");
      if (cell.it) styles.push("font-style:italic");
      if (cell.un) styles.push("text-decoration:underline");
      if (cell.fs) styles.push(`font-size:${Math.min(Number(cell.fs), 18)}px`);
      const ht = String(cell.ht ?? "");
      if (ht === "0") styles.push("text-align:center");
      else if (ht === "2") styles.push("text-align:right");
      else styles.push("text-align:left");
    }
    const spanAttrs = `${rowSpan > 1 ? ` rowspan="${rowSpan}"` : ""}${colSpan > 1 ? ` colspan="${colSpan}"` : ""}`;
    const classAttr = extraClass ? ` class="${extraClass}"` : "";
    const styleAttr = styles.length ? ` style="${styles.join(";")}"` : "";
    const escaped = text
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
    return `<td${classAttr}${spanAttrs}${styleAttr}>${escaped}</td>`;
  }

  function renderPageBreakOverlay() {
    const container = document.getElementById("pb-pages-container");
    const badge = document.getElementById("pb-summary-badge");
    const titleEl = document.getElementById("pb-mode-title");
    if (!container) return;

    const snap = getActiveSheetSnapshot();
    const pb = computePageBreaks(snap);
    const totalPages = pb.rowPages.length * pb.colPages.length;
    const orientText = CurtisState.orientation === "landscape" ? "A4 가로" : "A4 세로";
    const scaleText = CurtisState.fitOnePageWide ? "1페이지 너비 맞춤" : "자동";

    if (badge) badge.textContent = `${snap.sheet.name} · 총 ${totalPages}페이지 (${orientText}, ${scaleText})`;

    const { masterMap, coveredSet } = buildMergeLookup(snap.merges);

    if (CurtisState.viewMode === "pagebreak") {
      if (titleEl) titleEl.textContent = "페이지 나누기 미리 보기";
      const colBreakEnds = new Set(pb.colPages.slice(0, -1).map((p) => p.end));
      const rowBreakMap = new Map();
      pb.rowPages.slice(0, -1).forEach((p) => {
        rowBreakMap.set(p.end, p.manual ? "manual" : "auto");
      });

      let html = '<div class="pb-unified-wrapper">';
      html += '<table class="pb-sheet-table"><thead><tr><th class="pb-col-hdr" style="width:44px">행/열</th>';
      for (let c = 0; c <= snap.maxCol; c++) {
        const cls = colBreakEnds.has(c) ? "pb-col-hdr pb-break-right-auto" : "pb-col-hdr";
        html += `<th class="${cls}" style="width:${pb.colWidths[c]}px">${colIndexToLetter(c)}</th>`;
      }
      html += "</tr></thead><tbody>";

      for (let r = 0; r <= snap.maxRow; r++) {
        const rBreakType = rowBreakMap.get(r);
        const trClass = rBreakType === "manual"
          ? ' class="pb-break-bottom-manual"'
          : (rBreakType === "auto" ? ' class="pb-break-bottom-auto"' : "");
        const manualMark = CurtisState.manualRowBreaks.has(r) ? " ✂" : "";
        html += `<tr${trClass} style="height:${pb.rowHeights[r]}px">`;
        html += `<td class="pb-row-hdr" onclick="CurtisActions.toggleRowBreakAt(${r})">${r + 1}${manualMark}</td>`;

        for (let c = 0; c <= snap.maxCol; c++) {
          const key = `${r}_${c}`;
          if (coveredSet.has(key)) continue;
          const m = masterMap[key];
          const rs = m ? m.rs : 1;
          const cs = m ? m.cs : 1;
          const endCol = c + cs - 1;
          const tdCls = colBreakEnds.has(endCol) ? "pb-break-right-auto" : "";
          const cell = snap.grid[r] ? snap.grid[r][c] : null;
          html += cellToTdHtml(cell, tdCls, rs, cs, null);
        }
        html += "</tr>";
      }
      html += "</tbody></table>";

      let pageNum = 1;
      let topOffset = 26;
      pb.rowPages.forEach((rp) => {
        let blockH = 0;
        for (let r = rp.start; r <= rp.end; r++) blockH += pb.rowHeights[r];

        let leftOffset = 44;
        pb.colPages.forEach((cp) => {
          let blockW = 0;
          for (let c = cp.start; c <= cp.end; c++) blockW += pb.colWidths[c];
          html += `<div class="pb-watermark" style="top:${topOffset}px;left:${leftOffset}px;width:${blockW}px;height:${blockH}px;">${pageNum}페이지</div>`;
          leftOffset += blockW;
          pageNum++;
        });
        topOffset += blockH;
      });

      html += "</div>";
      container.innerHTML = html;
    } else {
      if (titleEl) titleEl.textContent = "페이지 레이아웃 미리 보기";
      const paperWidth = CurtisState.orientation === "landscape" ? 960 : 700;
      let html = '<div class="a4-cards-stack">';
      let pageNum = 1;

      pb.rowPages.forEach((rp) => {
        pb.colPages.forEach((cp) => {
          html += `<div class="a4-paper-card" style="width:${paperWidth}px">`;
          html += `<div class="a4-paper-header"><span>${CurtisState.fileName} — ${snap.sheet.name}</span><span>${pageNum} / ${totalPages} 페이지 (${orientText})</span></div>`;
          html += buildPageTableHtml(snap, rp, cp, pb.colWidths);
          html += "</div>";
          pageNum++;
        });
      });

      html += "</div>";
      container.innerHTML = html;
    }
  }

  function buildPageTableHtml(snap, rp, cp, colWidths) {
    let html = '<table class="print-page-table"><tbody>';
    for (let r = rp.start; r <= rp.end; r++) {
      html += "<tr>";
      for (let c = cp.start; c <= cp.end; c++) {
        const cell = snap.grid[r] ? snap.grid[r][c] : null;
        html += cellToTdHtml(cell, "", 1, 1, colWidths[c]);
      }
      html += "</tr>";
    }
    html += "</tbody></table>";
    return html;
  }

  function triggerPrintOrPdf() {
    const snap = getActiveSheetSnapshot();
    const pb = computePageBreaks(snap);
    const totalPages = pb.rowPages.length * pb.colPages.length;
    const printBox = document.getElementById("print-render-container");
    if (!printBox) return;

    let html = "";
    let pageNum = 1;
    pb.rowPages.forEach((rp) => {
      pb.colPages.forEach((cp) => {
        html += '<div class="native-print-page">';
        html += `<div style="display:flex;justify-content:space-between;font-size:11px;color:#475569;margin-bottom:8px;"><span>${CurtisState.fileName} (${snap.sheet.name})</span><span>${pageNum} / ${totalPages} 페이지</span></div>`;
        html += buildPageTableHtml(snap, rp, cp, pb.colWidths);
        html += "</div>";
        pageNum++;
      });
    });

    printBox.innerHTML = html;
    document.body.classList.add("printing-active");

    const jobName = CurtisState.fileName.replace(/\.[^.]+$/, "") + "_CurtisExcel";
    if (window.AndroidBridge && window.AndroidBridge.printCurrentDocument) {
      setTimeout(() => {
        window.AndroidBridge.printCurrentDocument(jobName, CurtisState.orientation === "landscape");
      }, 120);
    } else {
      window.print();
      document.body.classList.remove("printing-active");
    }
  }

  window.onAfterPrintDialog = function () {
    document.body.classList.remove("printing-active");
  };

  function hexToArgb(hex) {
    if (!hex || typeof hex !== "string") return null;
    const clean = hex.trim().replace("#", "");
    if (clean.length === 3) {
      return ("FF" + clean[0] + clean[0] + clean[1] + clean[1] + clean[2] + clean[2]).toUpperCase();
    }
    if (clean.length === 6) {
      return ("FF" + clean).toUpperCase();
    }
    return null;
  }

  async function exportWorkbookAsXlsx() {
    commitActiveCellEdit();
    saveToNativeStorage();

    if (!window.ExcelJS) {
      toast("엑셀 내보내기 모듈이 준비되지 않았습니다.");
      return;
    }

    try {
      const wb = new ExcelJS.Workbook();
      wb.creator = "Curtis Excel";
      const allSheets = evaluateFormulasWithHyperFormula(luckysheet.getAllSheets());

      allSheets.forEach((lsSheet, sIdx) => {
        const safeName = (lsSheet.name || `Sheet${sIdx + 1}`).replace(/[\/?*\[\]:]/g, "_").slice(0, 28);
        const ws = wb.addWorksheet(safeName, {
          pageSetup: {
            paperSize: 9,
            orientation: CurtisState.orientation,
            fitToPage: CurtisState.fitOnePageWide,
            fitToWidth: 1,
            fitToHeight: 0
          }
        });

        const cfg = lsSheet.config || {};
        const colLen = cfg.columnlen || {};
        Object.keys(colLen).forEach((cKey) => {
          const cIdx = Number(cKey) + 1;
          ws.getColumn(cIdx).width = Math.max(8, Math.round(Number(colLen[cKey]) / 7.2));
        });

        const rowLen = cfg.rowlen || {};
        Object.keys(rowLen).forEach((rKey) => {
          const rIdx = Number(rKey) + 1;
          ws.getRow(rIdx).height = Math.max(15, Math.round(Number(rowLen[rKey]) * 0.75));
        });

        let grid = lsSheet.data;
        if (!grid || !grid.length) {
          grid = [];
          (lsSheet.celldata || []).forEach((item) => {
            if (!grid[item.r]) grid[item.r] = [];
            grid[item.r][item.c] = item.v;
          });
        }

        for (let r = 0; r < grid.length; r++) {
          const rowArr = grid[r];
          if (!rowArr) continue;
          for (let c = 0; c < rowArr.length; c++) {
            const cell = rowArr[c];
            if (!cell) continue;

            const hasVal = cell.v !== undefined && cell.v !== null && String(cell.v) !== "";
            const hasFormula = typeof cell.f === "string" && cell.f.trim().startsWith("=");
            const hasStyle = cell.bg || cell.bl || cell.it || cell.fc;
            if (!hasVal && !hasFormula && !hasStyle) continue;

            const wsCell = ws.getCell(r + 1, c + 1);

            if (hasFormula) {
              const numRes = Number(cell.v);
              wsCell.value = {
                formula: cell.f.trim().substring(1),
                result: !isNaN(numRes) && cell.v !== "" ? numRes : (cell.v ?? "")
              };
            } else if (hasVal) {
              const numVal = Number(cell.v);
              if (typeof cell.v === "number" || (!isNaN(numVal) && String(cell.v).trim() !== "" && (!cell.ct || cell.ct.t !== "s"))) {
                wsCell.value = numVal;
              } else {
                wsCell.value = String(cell.v);
              }
            }

            const fontObj = { name: "Malgun Gothic", size: Number(cell.fs || 11) };
            if (cell.bl) fontObj.bold = true;
            if (cell.it) fontObj.italic = true;
            if (cell.un) fontObj.underline = true;
            const fcArgb = hexToArgb(cell.fc);
            if (fcArgb) fontObj.color = { argb: fcArgb };
            wsCell.font = fontObj;

            const bgArgb = hexToArgb(cell.bg);
            if (bgArgb) {
              wsCell.fill = {
                type: "pattern",
                pattern: "solid",
                fgColor: { argb: bgArgb }
              };
            }

            const ht = String(cell.ht ?? "");
            const alignObj = { vertical: "middle" };
            if (ht === "0") alignObj.horizontal = "center";
            else if (ht === "2") alignObj.horizontal = "right";
            else if (ht === "1") alignObj.horizontal = "left";
            if (String(cell.tb) === "2") alignObj.wrapText = true;
            wsCell.alignment = alignObj;

            if (cell.ct && cell.ct.fa && cell.ct.fa !== "General" && cell.ct.fa !== "@") {
              wsCell.numFmt = cell.ct.fa;
            }
          }
        }

        const merges = cfg.merge || {};
        Object.values(merges).forEach((m) => {
          try {
            ws.mergeCells(m.r + 1, m.c + 1, m.r + m.rs, m.c + m.cs);
          } catch (_) {}
        });
      });

      const buffer = await wb.xlsx.writeBuffer();
      const bytes = new Uint8Array(buffer);
      const base64 = uint8ToBase64(bytes);
      const outName = CurtisState.fileName.toLowerCase().endsWith(".xlsx")
        ? CurtisState.fileName
        : CurtisState.fileName.replace(/\.[^.]+$/, "") + ".xlsx";

      if (window.AndroidBridge && window.AndroidBridge.saveBase64File) {
        window.AndroidBridge.saveBase64File(
          outName,
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          base64
        );
      } else {
        const blob = new Blob([bytes], {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        });
        const a = document.createElement("a");
        a.href = URL.createObjectURL(blob);
        a.download = outName;
        a.click();
      }
    } catch (err) {
      toast("엑셀 저장 오류: " + err.message);
    }
  }

  function exportActiveSheetAsCsv() {
    const snap = getActiveSheetSnapshot();
    const lines = [];
    for (let r = 0; r <= snap.maxRow; r++) {
      const cols = [];
      for (let c = 0; c <= snap.maxCol; c++) {
        const cell = snap.grid[r] ? snap.grid[r][c] : null;
        const txt = cell ? String(cell.m ?? cell.v ?? "") : "";
        if (txt.includes(",") || txt.includes('"') || txt.includes("
")) {
          cols.push('"' + txt.replace(/"/g, '""') + '"');
        } else {
          cols.push(txt);
        }
      }
      lines.push(cols.join(","));
    }
    const csvWithBom = "﻿" + lines.join("
");
    const bytes = new TextEncoder().encode(csvWithBom);
    const base64 = uint8ToBase64(bytes);
    const csvName = (snap.sheet.name || "Sheet1") + ".csv";

    if (window.AndroidBridge && window.AndroidBridge.saveBase64File) {
      window.AndroidBridge.saveBase64File(csvName, "text/csv", base64);
    } else {
      const blob = new Blob([bytes], { type: "text/csv;charset=utf-8" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = csvName;
      a.click();
    }
  }

  function uint8ToBase64(bytes) {
    let binary = "";
    const chunkSize = 0x8000;
    for (let i = 0; i < bytes.length; i += chunkSize) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunkSize));
    }
    return btoa(binary);
  }

  function base64ToUint8(base64) {
    const bin = atob(base64);
    const arr = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) {
      arr[i] = bin.charCodeAt(i);
    }
    return arr;
  }

  // Open real .xlsx / .xls / .csv files cleanly (with LuckyExcel first, SheetJS reliable fallback)
  function importExcelBytes(bytes, fileName) {
    const lower = (fileName || "").toLowerCase();

    if (lower.endsWith(".xlsx") && window.LuckyExcel && typeof LuckyExcel.transformExcelToLucky === "function") {
      let finished = false;
      const safetyTimer = setTimeout(() => {
        if (!finished) {
          finished = true;
          importViaSheetJsFallback(bytes, fileName);
        }
      }, 2500);

      try {
        const fileObj = new File([bytes], fileName, {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        });
        LuckyExcel.transformExcelToLucky(
          fileObj,
          function (exportJson) {
            if (finished) return;
            finished = true;
            clearTimeout(safetyTimer);
            if (exportJson && Array.isArray(exportJson.sheets) && exportJson.sheets.length > 0) {
              CurtisState.manualRowBreaks.clear();
              initLuckysheetWithData(exportJson.sheets, fileName);
              saveToNativeStorage();
              toast("엑셀 파일을 열었습니다: " + fileName);
            } else {
              importViaSheetJsFallback(bytes, fileName);
            }
          },
          function () {
            if (finished) return;
            finished = true;
            clearTimeout(safetyTimer);
            importViaSheetJsFallback(bytes, fileName);
          }
        );
        return;
      } catch (_) {
        clearTimeout(safetyTimer);
      }
    }

    importViaSheetJsFallback(bytes, fileName);
  }

  function importViaSheetJsFallback(bytes, fileName) {
    if (!window.XLSX) {
      toast("파일을 읽을 수 없습니다.");
      return;
    }
    try {
      const wb = XLSX.read(bytes, { type: "array", cellFormula: true });
      const convertedSheets = wb.SheetNames.map((name, idx) => {
        const ws = wb.Sheets[name];
        const ref = ws["!ref"] ? XLSX.utils.decode_range(ws["!ref"]) : { s: { r: 0, c: 0 }, e: { r: 30, c: 12 } };
        const celldata = [];
        for (let r = ref.s.r; r <= ref.e.r; r++) {
          for (let c = ref.s.c; c <= ref.e.c; c++) {
            const addr = XLSX.utils.encode_cell({ r, c });
            const cell = ws[addr];
            if (!cell) continue;
            const vObj = {
              v: cell.v ?? "",
              m: cell.w !== undefined ? String(cell.w) : String(cell.v ?? "")
            };
            if (cell.f) {
              vObj.f = cell.f.startsWith("=") ? cell.f : "=" + cell.f;
            }
            celldata.push({ r, c, v: vObj });
          }
        }
        return {
          name: name,
          index: String(idx),
          status: idx === 0 ? 1 : 0,
          order: idx,
          row: Math.max(80, ref.e.r + 20),
          column: Math.max(26, ref.e.c + 8),
          celldata: celldata,
          config: {}
        };
      });

      CurtisState.manualRowBreaks.clear();
      initLuckysheetWithData(convertedSheets, fileName);
      saveToNativeStorage();
      toast("파일 열기 완료: " + fileName);
    } catch (e) {
      toast("파일 열기 실패: " + (e.message || "지원되는 엑셀 파일인지 확인하세요."));
    }
  }

  window.onNativeFileReady = function () {
    if (!window.AndroidBridge) return;
    const b64 = window.AndroidBridge.consumeImportedBase64();
    const name = window.AndroidBridge.consumeImportedFileName() || "통합 문서.xlsx";
    if (b64) {
      importExcelBytes(base64ToUint8(b64), name);
    }
  };

  window.onNativeSaveSuccess = function (savedName) {
    if (savedName) {
      updateFileNameUI(savedName);
      saveToNativeStorage();
    }
  };

  window.handleHardwareBack = function () {
    const fxModal = document.getElementById("fx-wizard-modal");
    if (fxModal && !fxModal.classList.contains("hidden")) {
      window.CurtisUI.closeFunctionWizard();
      return true;
    }
    if (CurtisState.viewMode !== "normal") {
      window.CurtisUI.setViewMode("normal");
      return true;
    }
    return false;
  };

  function getPrimarySelection() {
    const ranges = (window.luckysheet && luckysheet.getRange && luckysheet.getRange()) || [];
    if (ranges.length > 0) return ranges[0];
    return { row: [0, 0], column: [0, 0] };
  }

  function mutateSelectedCells(mutator) {
    commitActiveCellEdit();
    const sel = getPrimarySelection();
    for (let r = sel.row[0]; r <= sel.row[1]; r++) {
      for (let c = sel.column[0]; c <= sel.column[1]; c++) {
        const cur = luckysheet.getCellValue(r, c, { type: "object" }) || { v: "", m: "" };
        const updated = Object.assign({}, cur);
        mutator(updated, r, c);
        luckysheet.setCellValue(r, c, updated);
      }
    }
    scheduleAutosave();
  }

  function populateFunctionWizardDropdown() {
    const selEl = document.getElementById("fx-select");
    if (!selEl || selEl.options.length > 0) return;
    OFFICE_SALES_FUNCTIONS.forEach((fn, i) => {
      const opt = document.createElement("option");
      opt.value = String(i);
      opt.textContent = fn.label;
      selEl.appendChild(opt);
    });
  }

  window.CurtisUI = {
    switchRibbonTab: function (tabId) {
      document.querySelectorAll(".ribbon-tab").forEach((b) => {
        b.classList.toggle("active", b.getAttribute("data-tab") === tabId);
      });
      document.querySelectorAll(".ribbon-pane").forEach((p) => {
        p.classList.toggle("active", p.id === "pane-" + tabId);
      });
      const body = document.getElementById("excel-ribbon-body");
      if (body && body.classList.contains("collapsed")) {
        body.classList.remove("collapsed");
        setTimeout(() => luckysheet.resize && luckysheet.resize(), 60);
      }
    },

    toggleRibbonCollapse: function () {
      const body = document.getElementById("excel-ribbon-body");
      if (!body) return;
      body.classList.toggle("collapsed");
      setTimeout(() => luckysheet.resize && luckysheet.resize(), 60);
    },

    setViewMode: function (mode) {
      commitActiveCellEdit();
      CurtisState.viewMode = mode;
      const overlay = document.getElementById("page-break-overlay");
      if (overlay) {
        overlay.classList.toggle("hidden", mode === "normal");
      }

      document.getElementById("pill-normal")?.classList.toggle("active", mode === "normal");
      document.getElementById("pill-pagebreak")?.classList.toggle("active", mode !== "normal");
      document.getElementById("btn-view-normal")?.classList.toggle("active-toggle", mode === "normal");
      document.getElementById("btn-view-pagebreak")?.classList.toggle("active-toggle", mode === "pagebreak");
      document.getElementById("btn-view-printlayout")?.classList.toggle("active-toggle", mode === "printlayout");

      if (mode !== "normal") {
        renderPageBreakOverlay();
      } else {
        setTimeout(() => luckysheet.resize && luckysheet.resize(), 50);
      }
    },

    openFunctionWizard: function () {
      populateFunctionWizardDropdown();
      const modal = document.getElementById("fx-wizard-modal");
      if (modal) modal.classList.remove("hidden");
      this.onFunctionSelectChange();
    },

    closeFunctionWizard: function () {
      document.getElementById("fx-wizard-modal")?.classList.add("hidden");
    },

    onFunctionSelectChange: function () {
      const selEl = document.getElementById("fx-select");
      const descBox = document.getElementById("fx-desc-box");
      const inputEl = document.getElementById("fx-formula-input");
      if (!selEl || !descBox || !inputEl) return;
      const idx = Number(selEl.value || 0);
      const fn = OFFICE_SALES_FUNCTIONS[idx] || OFFICE_SALES_FUNCTIONS[0];
      descBox.textContent = fn.desc;

      const gridSel = getPrimarySelection();
      const r = gridSel.row[0];
      const c = gridSel.column[0];
      const colLet = colIndexToLetter(c);
      const r1 = 2;
      const r2 = Math.max(2, r);
      inputEl.value = fn.template(colLet, r1, r2);
    },

    applyFunctionWizard: function () {
      const inputEl = document.getElementById("fx-formula-input");
      if (!inputEl) return;
      const rawFormula = inputEl.value.trim();
      if (!rawFormula) return;
      const formula = rawFormula.startsWith("=") ? rawFormula : "=" + rawFormula;
      const gridSel = getPrimarySelection();
      luckysheet.setCellValue(gridSel.row[0], gridSel.column[0], { f: formula });
      const evaluated = evaluateFormulasWithHyperFormula(luckysheet.getAllSheets());
      const activeIdx = evaluated.findIndex((s) => String(s.status) === "1");
      const active = evaluated[activeIdx >= 0 ? activeIdx : 0];
      if (active && active.data && active.data[gridSel.row[0]] && active.data[gridSel.row[0]][gridSel.column[0]]) {
        const res = active.data[gridSel.row[0]][gridSel.column[0]];
        luckysheet.setCellValue(gridSel.row[0], gridSel.column[0], { f: formula, v: res.v, m: res.m }, { isRefresh: true });
      }
      this.closeFunctionWizard();
      scheduleAutosave();
    }
  };

  window.CurtisActions = {
    renameWorkbook: function () {
      const next = prompt("통합 문서 이름을 입력하세요:", CurtisState.fileName);
      if (next && next.trim()) {
        const clean = next.trim().toLowerCase().endsWith(".xlsx") ? next.trim() : next.trim() + ".xlsx";
        updateFileNameUI(clean);
        scheduleAutosave();
      }
    },

    undo: function () {
      commitActiveCellEdit();
      document.querySelector("#luckysheet-icon-undo")?.click();
    },

    redo: function () {
      commitActiveCellEdit();
      document.querySelector("#luckysheet-icon-redo")?.click();
    },

    openFile: function () {
      commitActiveCellEdit();
      if (window.AndroidBridge && window.AndroidBridge.requestOpenFile) {
        window.AndroidBridge.requestOpenFile();
      } else {
        document.getElementById("fallback-file-input")?.click();
      }
    },

    exportXlsx: function () {
      exportWorkbookAsXlsx();
    },

    exportCsv: function () {
      exportActiveSheetAsCsv();
    },

    printOrPdf: function () {
      triggerPrintOrPdf();
    },

    newBlankWorkbook: function () {
      if (!confirm("새 빈 통합 문서를 만드시겠습니까?")) return;
      CurtisState.manualRowBreaks.clear();
      initLuckysheetWithData(getBlankSheets(), "통합 문서1.xlsx");
      saveToNativeStorage();
    },

    cutRange: function () {
      const sel = getPrimarySelection();
      const data = [];
      for (let r = sel.row[0]; r <= sel.row[1]; r++) {
        const rowItems = [];
        for (let c = sel.column[0]; c <= sel.column[1]; c++) {
          rowItems.push(luckysheet.getCellValue(r, c, { type: "object" }) || null);
          luckysheet.setCellValue(r, c, "");
        }
        data.push(rowItems);
      }
      CurtisState.clipboardCells = { rows: data.length, cols: (data[0] || []).length, data };
      scheduleAutosave();
    },

    copyRange: function () {
      const sel = getPrimarySelection();
      const data = [];
      for (let r = sel.row[0]; r <= sel.row[1]; r++) {
        const rowItems = [];
        for (let c = sel.column[0]; c <= sel.column[1]; c++) {
          rowItems.push(luckysheet.getCellValue(r, c, { type: "object" }) || null);
        }
        data.push(rowItems);
      }
      CurtisState.clipboardCells = { rows: data.length, cols: (data[0] || []).length, data };
      toast("선택 영역을 복사했습니다.");
    },

    pasteRange: function () {
      if (!CurtisState.clipboardCells) return;
      const sel = getPrimarySelection();
      const startR = sel.row[0];
      const startC = sel.column[0];
      CurtisState.clipboardCells.data.forEach((rowArr, rOff) => {
        rowArr.forEach((cellObj, cOff) => {
          if (cellObj) {
            luckysheet.setCellValue(startR + rOff, startC + cOff, Object.assign({}, cellObj));
          } else {
            luckysheet.setCellValue(startR + rOff, startC + cOff, "");
          }
        });
      });
      const evaluated = evaluateFormulasWithHyperFormula(luckysheet.getAllSheets());
      const activeIdx = evaluated.findIndex((s) => String(s.status) === "1");
      if (activeIdx >= 0 && evaluated[activeIdx].data) {
        initLuckysheetWithData(evaluated, CurtisState.fileName);
      }
      scheduleAutosave();
    },

    toggleBold: function () {
      const sel = getPrimarySelection();
      const first = luckysheet.getCellValue(sel.row[0], sel.column[0], { type: "object" });
      const next = first && first.bl ? 0 : 1;
      mutateSelectedCells((cell) => { cell.bl = next; });
    },

    toggleItalic: function () {
      const sel = getPrimarySelection();
      const first = luckysheet.getCellValue(sel.row[0], sel.column[0], { type: "object" });
      const next = first && first.it ? 0 : 1;
      mutateSelectedCells((cell) => { cell.it = next; });
    },

    toggleUnderline: function () {
      const sel = getPrimarySelection();
      const first = luckysheet.getCellValue(sel.row[0], sel.column[0], { type: "object" });
      const next = first && first.un ? 0 : 1;
      mutateSelectedCells((cell) => { cell.un = next; });
    },

    mergeSelected: function () {
      commitActiveCellEdit();
      try {
        const sel = getPrimarySelection();
        const sheets = luckysheet.getAllSheets();
        const active = sheets.find((s) => String(s.status) === "1") || sheets[0];
        const key = `${sel.row[0]}_${sel.column[0]}`;
        if (active.config && active.config.merge && active.config.merge[key]) {
          luckysheet.cancelRangeMerge();
        } else {
          luckysheet.setRangeMerge("all");
        }
        scheduleAutosave();
      } catch (_) {}
    },

    applyBorder: function (borderType) {
      commitActiveCellEdit();
      try {
        const sel = getPrimarySelection();
        luckysheet.setRangeFormat("bd", {
          borderType: borderType,
          style: "1",
          color: "#334155",
          range: [sel]
        });
        scheduleAutosave();
      } catch (_) {}
    },

    applyNumberFormat: function (fmt) {
      commitActiveCellEdit();
      try {
        luckysheet.setRangeFormat("ct", { fa: fmt, t: "n" });
        scheduleAutosave();
      } catch (_) {}
    },

    insertRow: function () {
      commitActiveCellEdit();
      const sel = getPrimarySelection();
      if (luckysheet.insertRow) {
        luckysheet.insertRow(sel.row[0], { number: 1 });
        scheduleAutosave();
      }
    },

    deleteRow: function () {
      commitActiveCellEdit();
      const sel = getPrimarySelection();
      if (luckysheet.deleteRow) {
        luckysheet.deleteRow(sel.row[0], sel.row[1]);
        scheduleAutosave();
      }
    },

    insertCol: function () {
      commitActiveCellEdit();
      const sel = getPrimarySelection();
      if (luckysheet.insertColumn) {
        luckysheet.insertColumn(sel.column[0], { number: 1 });
        scheduleAutosave();
      }
    },

    deleteCol: function () {
      commitActiveCellEdit();
      const sel = getPrimarySelection();
      if (luckysheet.deleteColumn) {
        luckysheet.deleteColumn(sel.column[0], sel.column[1]);
        scheduleAutosave();
      }
    },

    addNewSheet: function () {
      commitActiveCellEdit();
      if (luckysheet.setSheetAdd) {
        luckysheet.setSheetAdd();
        scheduleAutosave();
      }
    },

    applyTableStyle: function () {
      mutateSelectedCells((cell) => {
        cell.bl = 1;
        cell.bg = "#107c41";
        cell.fc = "#ffffff";
        cell.ht = 0;
      });
    },

    insertTodayDate: function () {
      const d = new Date();
      const str = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
      const sel = getPrimarySelection();
      luckysheet.setCellValue(sel.row[0], sel.column[0], str);
      scheduleAutosave();
    },

    insertNowTime: function () {
      const d = new Date();
      const str = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")} ${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}`;
      const sel = getPrimarySelection();
      luckysheet.setCellValue(sel.row[0], sel.column[0], str);
      scheduleAutosave();
    },

    insertQuickFormula: function (code) {
      const found = OFFICE_SALES_FUNCTIONS.find((f) => f.code === code) || OFFICE_SALES_FUNCTIONS[0];
      const sel = getPrimarySelection();
      const r = sel.row[0];
      const c = sel.column[0];
      const colLet = colIndexToLetter(c);
      const formula = found.template(colLet, 2, Math.max(2, r));
      luckysheet.setCellValue(r, c, { f: formula });
      const evaluated = evaluateFormulasWithHyperFormula(luckysheet.getAllSheets());
      const activeIdx = evaluated.findIndex((s) => String(s.status) === "1");
      const active = evaluated[activeIdx >= 0 ? activeIdx : 0];
      if (active && active.data && active.data[r] && active.data[r][c]) {
        const res = active.data[r][c];
        luckysheet.setCellValue(r, c, { f: formula, v: res.v, m: res.m }, { isRefresh: true });
      }
      scheduleAutosave();
      toast(`${formula} 적용됨`);
    },

    recalculateAll: function () {
      commitActiveCellEdit();
      const evaluated = evaluateFormulasWithHyperFormula(luckysheet.getAllSheets());
      initLuckysheetWithData(evaluated, CurtisState.fileName);
      saveToNativeStorage();
      toast("모든 수식을 다시 계산했습니다.");
    },

    sortAsc: function () {
      document.querySelector("#luckysheet-icon-sort")?.click();
    },

    sortDesc: function () {
      document.querySelector("#luckysheet-icon-sort")?.click();
    },

    toggleFilter: function () {
      document.querySelector("#luckysheet-icon-filter")?.click();
    },

    addOrEditComment: function () {
      document.querySelector("#luckysheet-icon-comment")?.click();
    },

    openFindReplace: function () {
      document.querySelector("#luckysheet-icon-searchReplace")?.click();
    },

    freezeFirstRow: function () {
      commitActiveCellEdit();
      if (luckysheet.setHorizontalFrozen) {
        luckysheet.setHorizontalFrozen(false);
        toast("첫 행 틀 고정이 적용되었습니다.");
      }
    },

    freezeAtSelection: function () {
      commitActiveCellEdit();
      const sel = getPrimarySelection();
      if (luckysheet.setBothFrozen) {
        luckysheet.setBothFrozen(true, { range: { row_focus: sel.row[0], column_focus: sel.column[0] } });
        toast("선택 셀 기준 틀 고정이 적용되었습니다.");
      }
    },

    unfreeze: function () {
      commitActiveCellEdit();
      if (luckysheet.cancelFrozen) {
        luckysheet.cancelFrozen();
        toast("틀 고정이 해제되었습니다.");
      }
    },

    setOrientation: function (orient) {
      CurtisState.orientation = orient;
      document.getElementById("btn-orient-portrait")?.classList.toggle("active-toggle", orient === "portrait");
      document.getElementById("btn-orient-landscape")?.classList.toggle("active-toggle", orient === "landscape");
      if (CurtisState.viewMode !== "normal") renderPageBreakOverlay();
      scheduleAutosave();
    },

    setFitOnePageWide: function (fit) {
      CurtisState.fitOnePageWide = fit;
      document.getElementById("btn-scale-normal")?.classList.toggle("active-toggle", !fit);
      document.getElementById("btn-scale-fitwidth")?.classList.toggle("active-toggle", fit);
      if (CurtisState.viewMode !== "normal") renderPageBreakOverlay();
      scheduleAutosave();
    },

    toggleFitWidthInPreview: function () {
      this.setFitOnePageWide(!CurtisState.fitOnePageWide);
    },

    toggleManualRowBreak: function () {
      const sel = getPrimarySelection();
      this.toggleRowBreakAt(sel.row[0]);
    },

    toggleRowBreakAt: function (rowIdx) {
      if (CurtisState.manualRowBreaks.has(rowIdx)) {
        CurtisState.manualRowBreaks.delete(rowIdx);
      } else {
        CurtisState.manualRowBreaks.add(rowIdx);
      }
      if (CurtisState.viewMode !== "normal") renderPageBreakOverlay();
      scheduleAutosave();
    },

    clearManualBreaks: function () {
      CurtisState.manualRowBreaks.clear();
      if (CurtisState.viewMode !== "normal") renderPageBreakOverlay();
      scheduleAutosave();
    },

    setZoom: function (ratio) {
      if (luckysheet.setSheetZoom) {
        luckysheet.setSheetZoom(ratio);
      }
    }
  };

  document.addEventListener("DOMContentLoaded", function () {
    const fileInput = document.getElementById("fallback-file-input");
    if (fileInput) {
      fileInput.addEventListener("change", function (ev) {
        const f = ev.target.files && ev.target.files[0];
        if (!f) return;
        const reader = new FileReader();
        reader.onload = function (e) {
          importExcelBytes(new Uint8Array(e.target.result), f.name);
        };
        reader.readAsArrayBuffer(f);
        fileInput.value = "";
      });
    }

    const saved = loadFromNativeStorage();
    if (saved) {
      CurtisState.orientation = saved.orientation || "portrait";
      CurtisState.fitOnePageWide = Boolean(saved.fitOnePageWide);
      CurtisState.manualRowBreaks = new Set(saved.manualRowBreaks || []);
      initLuckysheetWithData(saved.sheets, saved.fileName || "통합 문서1.xlsx");
    } else {
      initLuckysheetWithData(getBlankSheets(), "통합 문서1.xlsx");
    }
  });
})();
