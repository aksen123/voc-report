"use client";
import { useMemo, useState } from "react";
import * as XLSX from "xlsx-js-style";
import { Download, FileSpreadsheet, Upload } from "lucide-react";
type R = Record<string, string>;
type A = { counselor: string; customer: string };
const keys = [
  "고객사명",
  "협력사명",
  "상담명",
  "상담자명",
  "상담일자",
  "상담구분",
  "우선순위",
  "분류",
  "상담내용",
];
// 분류 열이 없는 예전 파일은 빈칸으로 처리
const optionalKeys = ["분류"];
const aliases: Record<string, string[]> = {
  고객사명: ["고객사명", "고객사", "상담기관"],
  협력사명: ["협력사명", "협력사"],
  상담명: ["상담명", "상담제목"],
  상담자명: ["상담자명", "상담자", "상담사", "담당자", "상담사(담당자)"],
  상담일자: ["상담일자", "상담일시"],
  상담구분: ["상담구분", "구분"],
  우선순위: ["우선순위"],
  분류: ["분류"],
  상담내용: ["상담내용", "내용"],
};
const norm = (v: unknown) =>
  String(v ?? "")
    .trim()
    .replace(/\s+/g, " ");
const head = (v: unknown) => norm(v).replace(/\s/g, "").toLowerCase();
const formatContent = (v: string) =>
  v.replace(/\s*(?:->|→)\s*/g, "\n→ ").trim();
const kind = (v: string) => {
  const x = head(v);
  if (["일반", "일반상담"].includes(x)) return "일반상담";
  if (["클레임", "클레임상담"].includes(x)) return "클레임상담";
  return x ? v.trim() : "미분류";
};
const isHeader = (k: string) => (v: unknown) =>
  aliases[k].some((a) => head(a) === head(v));
// 원본 셀의 배경색(RGB). 색이 없거나 테마 색이면 빈 문자열
function fillOf(cell: XLSX.CellObject | undefined) {
  const s = cell?.s as { patternType?: string; fgColor?: { rgb?: string } } | undefined;
  if (s?.patternType !== "solid" || !s.fgColor?.rgb) return "";
  const rgb = s.fgColor.rgb.slice(-6).toUpperCase();
  return rgb === "FFFFFF" ? "" : rgb;
}
// 엑셀 기본 셀 스타일(나쁨·보통·좋음)은 글자색도 함께 맞춤
const styleFontColors: Record<string, string> = {
  FFC7CE: "9C0006",
  FFEB9C: "9C5700",
  C6EFCE: "006100",
};
// 상담 행별 원본 배경색 (키: 상담일자·상담구분 등)
const rowFills = new WeakMap<R, Record<string, string>>();
function readSheet(wb: XLSX.WorkBook, sheetName: string, headerKeys: string[]) {
  const ws = wb.Sheets[sheetName];
  // blankrows: 행 번호와 시트 행이 어긋나지 않도록 빈 행도 유지
  const data = XLSX.utils.sheet_to_json<unknown[]>(ws, {
    header: 1,
    defval: "",
    raw: false,
    blankrows: true,
  });
  const start = XLSX.utils.decode_range(ws["!ref"] ?? "A1").s;
  const fills = data.map((row, r) =>
    row.map((_, c) => fillOf(ws[XLSX.utils.encode_cell({ r: start.r + r, c: start.c + c })])),
  );
  // 제목 행("2026. 09월 상담이력관리") 아래에 있는 헤더 행을 찾음
  const headerRow = data.findIndex((r) => headerKeys.every((k) => r.some(isHeader(k))));
  const i = headerRow >= 0 ? headerRow : data.findIndex((r) => r.some((v) => norm(v)));
  if (i < 0) throw Error(`${sheetName} 시트에 데이터가 없습니다.`);
  // 헤더 위 제목 행 텍스트 (날짜가 없을 때 월 추출용)
  const title = data.slice(0, i).flat().map(norm).filter(Boolean).join(" ");
  return { headers: data[i].map(norm), data: data.slice(i + 1), fills: fills.slice(i + 1), title };
}

// "2026-11-03", "2026. 11월" 등에서 연·월 추출
const periodOf = (v: string) => {
  const m = v.match(/(\d{4})\s*[-./년]\s*(\d{1,2})/);
  return m ? `${m[1]}. ${m[2].padStart(2, "0")}월` : "";
};
const looksLikeDate = (v: string) => /\d{1,4}\s*[-./년]\s*\d{1,2}/.test(v);

const findSheet = (wb: XLSX.WorkBook, preferredName: string, fallbackIndex: number) =>
  wb.SheetNames.find((name) => head(name) === head(preferredName)) ??
  wb.SheetNames[fallbackIndex];

function readEnterprisePartners(wb: XLSX.WorkBook) {
  const preferred = wb.SheetNames.find((name) => head(name) === head("대기업협력사"));
  const sheetName = preferred ?? wb.SheetNames[2];
  if (!sheetName) return [];
  const data = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[sheetName], {
    header: 1,
    defval: "",
    raw: false,
  });
  // "협력사명 (대기업)"처럼 괄호 설명이 붙은 헤더도 허용
  const isPartnerHeader = (value: unknown) => head(value).startsWith("협력사");
  const headerRow = data.findIndex((row) => row.some(isPartnerHeader));
  if (headerRow < 0) throw Error("대기업협력사 시트에서 협력사명 열을 찾을 수 없습니다.");
  const partnerColumn = data[headerRow].findIndex(isPartnerHeader);
  return data
    .slice(headerRow + 1)
    .map((row) => norm(row[partnerColumn]))
    .filter(Boolean);
}
function source(p: ReturnType<typeof readSheet>) {
  const ix: Record<string, number> = {};
  keys.forEach((k) => {
    ix[k] = p.headers.findIndex(isHeader(k));
    if (ix[k] < 0 && !optionalKeys.includes(k)) throw Error(`필수 열을 찾을 수 없습니다: ${k}`);
  });
  return p.data
    .map((r, i) => ({ r, fill: p.fills[i] ?? [] }))
    .filter(({ r }) => r.some((v) => norm(v)))
    .map(({ r, fill }) => {
      const row = Object.fromEntries(
        keys.map((k) => [
          k,
          ix[k] < 0
            ? ""
            : k === "상담내용"
              ? formatContent(norm(r[ix[k]]))
              : norm(r[ix[k]]),
        ]),
      ) as R;
      rowFills.set(row, Object.fromEntries(keys.map((k) => [k, ix[k] < 0 ? "" : (fill[ix[k]] ?? "")])));
      return row;
    });
}
function assign(p: ReturnType<typeof readSheet>) {
  const c = p.headers.findIndex(isHeader("상담자명")),
    u = p.headers.findIndex(isHeader("고객사명"));
  if (c < 0 || u < 0)
    throw Error("담당 고객사 파일에는 상담사(담당자), 고객사 열이 필요합니다.");
  // 담당자 칸이 첫 행에만 적혀 있는 경우(병합/생략) 위 값을 이어서 사용
  let counselor = "";
  return p.data
    .map((r) => {
      counselor = norm(r[c]) || counselor;
      return { counselor, customer: norm(r[u]) };
    })
    .filter((x) => x.counselor && x.customer);
}
const centerColumns = new Set(["우선순위", "상담자명", "상담일시", "상담구분", "분류"]);
const border = {
  top: { style: "thin", color: { rgb: "111827" } },
  bottom: { style: "thin", color: { rgb: "111827" } },
  left: { style: "thin", color: { rgb: "111827" } },
  right: { style: "thin", color: { rgb: "111827" } },
};
function sheet(
  title: string,
  headers: string[],
  rows: string[][],
  color = "F7C85E",
  highlightRows = new Set<number>(),
  cellFills: string[][] = [],
) {
  const ws = XLSX.utils.aoa_to_sheet([[title], [], headers, ...rows]);
  ws["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: headers.length - 1 } }];
  ws["!autofilter"] = {
    ref: `A3:${XLSX.utils.encode_col(headers.length - 1)}${rows.length + 3}`,
  };
  ws["!cols"] = headers.map((h) => ({
    wch: h === "상담내용" ? 70 : h.includes("명") ? 24 : 14,
  }));
  headers.forEach((_, c) => {
    const t = ws[XLSX.utils.encode_cell({ r: 0, c })];
    if (t)
      t.s = {
        font: { bold: true, sz: 16 },
        alignment: { horizontal: "center" },
      };
    const h = ws[XLSX.utils.encode_cell({ r: 2, c })];
    if (h)
      h.s = {
        fill: { fgColor: { rgb: color } },
        font: { bold: true },
        border,
        alignment: { horizontal: "center" },
      };
  });
  rows.forEach((_, ri) =>
    headers.forEach((__, c) => {
      const x = ws[XLSX.utils.encode_cell({ r: ri + 3, c })];
      // 강조 행(협력사별 개수 등)은 초록 배경 + 굵게 + 가운데 정렬
      if (x && highlightRows.has(ri)) {
        x.s = {
          border,
          fill: { fgColor: { rgb: "C6E0B4" } },
          font: { bold: true },
          alignment: { horizontal: "left", vertical: "center" },
        };
        return;
      }
      // 짧은 값 열(우선순위·상담자·날짜·분류)만 가운데, 나머지는 왼쪽 정렬
      const fill = cellFills[ri]?.[c];
      if (x)
        x.s = {
          border,
          ...(fill && {
            fill: { fgColor: { rgb: fill } },
            ...(styleFontColors[fill] && { font: { color: { rgb: styleFontColors[fill] } } }),
          }),
          alignment:
            headers[c] === "상담내용"
              ? { horizontal: "left", vertical: "top", wrapText: true }
              : {
                  horizontal: centerColumns.has(headers[c]) ? "center" : "left",
                  vertical: "center",
                  wrapText: true,
                },
        };
    }),
  );
  const contentIndex = headers.indexOf("상담내용");
  ws["!rows"] = [
    { hpt: 28 },
    { hpt: 8 },
    { hpt: 22 },
    ...rows.map((r, ri) => {
      if (highlightRows.has(ri)) return { hpt: 24 };
      const v = contentIndex >= 0 ? (r[contentIndex] ?? "") : "";
      const lines = Math.max(
        1,
        v
          .split("\n")
          .reduce((n, line) => n + Math.max(1, Math.ceil(line.length / 65)), 0),
      );
      return { hpt: Math.min(180, Math.max(42, lines * 18)) };
    }),
  ];
  return ws;
}

// 글자 폭 계산 (한글·전각 문자는 영문의 약 2배)
const textWidth = (v: string) =>
  [...v].reduce((w, ch) => w + (/[\u1100-\u11ff\u2e80-\ua4cf\uac00-\ud7af\uf900-\ufaff\uff00-\uffef]/.test(ch) ? 1.8 : 1), 0);
// 자동 맞춤 대신 고정할 열 너비 (엑셀 "열 너비" 창에 보이는 값 기준)
const fixedWidths: [string, number][] = [
  ["상담일시", 13.14],
  ["고객사명", 35.43],
  ["우선순위", 11.57],
  ["협력사명", 44.57], // "협력사명 (시장)", "협력사명 (대기업)" 포함
];
// 엑셀의 "열 너비 자동 맞춤"·"행 높이 자동 맞춤"과 같은 효과
function autofit(ws: XLSX.WorkSheet) {
  const range = XLSX.utils.decode_range(ws["!ref"] ?? "A1");
  // 제목처럼 병합된 셀은 열 너비 계산에서 제외
  const merged = new Set<string>();
  (ws["!merges"] ?? []).forEach((m) => {
    for (let r = m.s.r; r <= m.e.r; r++)
      for (let c = m.s.c; c <= m.e.c; c++) merged.add(XLSX.utils.encode_cell({ r, c }));
  });
  const widths: number[] = [];
  const contentRows = new Set<number>();
  Object.keys(ws).forEach((address) => {
    if (address.startsWith("!") || merged.has(address)) return;
    const text = String(ws[address].v ?? "");
    if (!text.trim()) return;
    const { r, c } = XLSX.utils.decode_cell(address);
    contentRows.add(r);
    const bold = (ws[address].s as { font?: { bold?: boolean } } | undefined)?.font?.bold;
    const w = Math.max(...text.split("\n").map(textWidth)) * (bold ? 1.1 : 1);
    widths[c] = Math.max(widths[c] ?? 0, w);
  });
  const prev = ws["!cols"] ?? [];
  // 필터 버튼·여백을 위해 +3, 너무 긴 상담내용은 100에서 줄바꿈
  ws["!cols"] = Array.from({ length: range.e.c + 1 }, (_, c) => ({
    wch: widths[c] ? Math.min(100, Math.max(8, Math.ceil(widths[c] + 3))) : (prev[c]?.wch ?? 8),
  }));
  // 헤더가 고정 너비 대상이면 그 값으로 덮어씀 (+5/7은 엑셀이 저장할 때 붙이는 여백)
  Object.keys(ws).forEach((address) => {
    if (address.startsWith("!") || merged.has(address)) return;
    // 굵은 글씨(헤더) 칸만 대상으로, 상담 내용 값은 무시
    if (!(ws[address].s as { font?: { bold?: boolean } } | undefined)?.font?.bold) return;
    const name = head(ws[address].v);
    const fixed = fixedWidths.find(([key]) => name.startsWith(key));
    if (fixed) ws["!cols"]![XLSX.utils.decode_cell(address).c] = { width: fixed[1] + 5 / 7 };
  });
  // 내용이 있는 행은 높이를 지정하지 않아 엑셀이 자동으로 맞춤 (제목·빈 간격 행만 고정)
  const rowInfo = ws["!rows"] ?? [];
  contentRows.forEach((r) => delete rowInfo[r]);
  ws["!rows"] = rowInfo;
}

function mainSummarySheet(title: string, left: string[][], complaints: string[][]) {
  const rowCount = Math.max(left.length, complaints.length + 1);
  const complaintTotal = complaints.reduce((sum, row) => sum + Number(row[1] || 0), 0);
  const body = Array.from({ length: rowCount }, (_, index) => {
    const leftRow = left[index] ?? ["", ""];
    const rightRow = index < complaints.length
      ? complaints[index]
      : index === complaints.length
        ? ["총합계", String(complaintTotal)]
        : ["", ""];
    return [...leftRow, "", ...rightRow];
  });
  const ws = XLSX.utils.aoa_to_sheet([
    [title],
    [],
    ["TOTAL 상담", "", "", "고객사별 클레임", ""],
    ["상담자 / 상담기관", "상담 수", "", "고객사", "상담 수"],
    ...body,
  ]);
  ws["!merges"] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 4 } },
    { s: { r: 2, c: 0 }, e: { r: 2, c: 1 } },
    { s: { r: 2, c: 3 }, e: { r: 2, c: 4 } },
  ];
  ws["!cols"] = [{ wch: 34 }, { wch: 10 }, { wch: 5 }, { wch: 34 }, { wch: 10 }];
  ws["!rows"] = [{ hpt: 30 }, { hpt: 10 }, { hpt: 22 }, { hpt: 22 }, ...body.map(() => ({ hpt: 20 }))];
  const titleCell = ws.A1;
  if (titleCell) titleCell.s = { font: { bold: true, sz: 16 }, alignment: { horizontal: "center" } };
  ["A3", "D3"].forEach((ref) => {
    if (ws[ref]) ws[ref].s = { font: { bold: true }, alignment: { horizontal: "center" } };
  });
  [0, 1].forEach((c) => {
    const cell = ws[XLSX.utils.encode_cell({ r: 3, c })];
    if (cell) cell.s = { fill: { fgColor: { rgb: "CDE3A4" } }, font: { bold: true }, border, alignment: { horizontal: "center" } };
  });
  [3, 4].forEach((c) => {
    const cell = ws[XLSX.utils.encode_cell({ r: 3, c })];
    if (cell) cell.s = { fill: { fgColor: { rgb: "D89B9B" } }, font: { bold: true }, border, alignment: { horizontal: "center" } };
  });
  body.forEach((row, index) => {
    const excelRow = index + 4;
    [0, 1, 3, 4].forEach((c) => {
      const cell = ws[XLSX.utils.encode_cell({ r: excelRow, c })];
      if (cell) cell.s = { border, alignment: { vertical: "center", horizontal: c === 1 || c === 4 ? "center" : "left" } };
    });
    if (row[0] && !row[0].startsWith("  ")) {
      [0, 1].forEach((c) => {
        const cell = ws[XLSX.utils.encode_cell({ r: excelRow, c })];
        if (cell) cell.s = { ...cell.s, fill: { fgColor: { rgb: "E2EFCB" } }, font: { bold: true } };
      });
    }
    if (row[3] === "총합계") {
      [3, 4].forEach((c) => {
        const cell = ws[XLSX.utils.encode_cell({ r: excelRow, c })];
        if (cell) cell.s = { ...cell.s, fill: { fgColor: { rgb: "E7C1C1" } }, font: { bold: true } };
      });
    }
  });
  return ws;
}

function partnerSummarySheet(
  title: string,
  market: [string, R[]][],
  enterprise: [string, R[]][],
  summaries: Record<string, string>,
) {
  const section = (label: string, entries: [string, R[]][]) => [
    [label, "건수", "요약"],
    ...entries.map(([name, rows]) => [name, `${rows.length}건`, summaries[name] ?? ""]),
  ];
  const marketRows = section("협력사명 (시장)", market);
  const enterpriseRows = section("협력사명 (대기업)", enterprise);
  const enterpriseHeaderRow = marketRows.length + 3;
  const values = [[title], [], ...marketRows, [], ...enterpriseRows];
  const ws = XLSX.utils.aoa_to_sheet(values);
  ws["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 2 } }];
  ws["!cols"] = [{ wch: 38 }, { wch: 10 }, { wch: 72 }];
  ws["!rows"] = values.map((_, index) => ({ hpt: index === 0 ? 30 : index === 1 || index === marketRows.length + 2 ? 9 : 24 }));
  if (ws.A1) ws.A1.s = { font: { bold: true, sz: 16 }, alignment: { horizontal: "center" } };
  [2, enterpriseHeaderRow].forEach((row) => {
    [0, 1, 2].forEach((column) => {
      const cell = ws[XLSX.utils.encode_cell({ r: row, c: column })];
      if (cell) cell.s = { fill: { fgColor: { rgb: "D8CCE9" } }, font: { bold: true }, border, alignment: { horizontal: "center" } };
    });
  });
  values.forEach((_, row) => {
    if (row <= 2 || row === enterpriseHeaderRow || row === marketRows.length + 2) return;
    [0, 1, 2].forEach((column) => {
      const cell = ws[XLSX.utils.encode_cell({ r: row, c: column })];
      if (cell) cell.s = { border, alignment: { vertical: column === 2 ? "top" : "center", horizontal: column === 1 ? "center" : "left", wrapText: true } };
    });
  });
  return ws;
}
// 브라우저·엑셀 라이브러리의 영문 오류를 한글 안내로 바꿈
function errorMessage(e: unknown) {
  const reselect = "\n엑셀에서 파일을 저장하고 닫은 뒤 파일을 다시 선택해주세요.";
  if (e instanceof DOMException) {
    if (e.name === "NotReadableError")
      return `파일을 선택한 뒤 파일이 수정·저장되었거나 다른 프로그램(엑셀, OneDrive 동기화 등)이 사용 중이라 읽을 수 없습니다.${reselect}`;
    if (e.name === "NotFoundError")
      return "선택한 파일을 찾을 수 없습니다. 파일이 이동되거나 삭제되었는지 확인한 뒤 다시 선택해주세요.";
    return `파일을 읽지 못했습니다.${reselect}`;
  }
  const text = e instanceof Error ? e.message : "";
  if (/[가-힣]/.test(text)) return text;
  if (/password|encrypt/i.test(text))
    return "암호가 걸린 파일은 읽을 수 없습니다. 엑셀에서 암호를 해제하고 저장한 뒤 다시 선택해주세요.";
  if (/unsupported|zip|corrupt|invalid|signature|cfb/i.test(text))
    return "엑셀 파일 형식을 읽을 수 없습니다. 파일이 손상되지 않았는지 확인하고, 엑셀에서 .xlsx 형식으로 다시 저장한 뒤 선택해주세요.";
  return "파일을 처리하는 중 오류가 발생했습니다. 파일 형식(.xlsx)과 시트 구성을 확인한 뒤 다시 시도해주세요.";
}
export default function Home() {
  const [file, setFile] = useState<File | null>(null),
    [rows, setRows] = useState<R[]>([]),
    [as, setAs] = useState<A[]>([]),
    [enterprisePartners, setEnterprisePartners] = useState<string[]>([]),
    [titlePeriod, setTitlePeriod] = useState(""),
    [msg, setMsg] = useState(""),
    [sum, setSum] = useState<Record<string, string>>({});
  const partners = useMemo(() => {
    const m = new Map<string, R[]>();
    rows
      .filter((r) => r.협력사명)
      .forEach((r) => m.set(r.협력사명, [...(m.get(r.협력사명) ?? []), r]));
    return [...m].sort(
      (a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0], "ko"),
    );
  }, [rows]);
  async function analyze() {
    if (!file) return setMsg("통합 XLSX 파일을 선택해주세요.");
    try {
      const wb = XLSX.read(await file.arrayBuffer(), {
          type: "array",
          cellDates: true,
          cellStyles: true, // 원본 셀 배경색을 읽기 위해 필요
        }),
        consultationSheet = findSheet(wb, "상담내역", 0),
        assignmentSheet = findSheet(wb, "담당고객사", 1);
      if (!consultationSheet)
        throw Error("상담내역 시트를 찾을 수 없습니다.");
      if (!assignmentSheet)
        throw Error("담당고객사 시트를 찾을 수 없습니다.");
      const r1 = readSheet(wb, consultationSheet, ["고객사명", "상담명", "상담내용"]),
        r2 = readSheet(wb, assignmentSheet, ["상담자명", "고객사명"]),
        enterprise = readEnterprisePartners(wb),
        all = source(r1),
        a = assign(r2),
        // 담당고객사 시트의 담당자(팀원) 상담만 남김
        team = [...new Set(a.map((x) => x.counselor))],
        teamSet = new Set(team.map(head)),
        s = all.filter((r) => teamSet.has(head(r.상담자명))),
        dups = a.map((x) => x.customer).filter((x, i, z) => z.indexOf(x) !== i);
      if (dups.length)
        throw Error(`중복 고객사: ${[...new Set(dups)].join(", ")}`);
      if (!s.length)
        throw Error(
          `상담내역에 담당자(${team.join(", ")})의 상담이 없습니다. 상담자명을 확인해주세요.`,
        );
      setRows(s);
      setAs(a);
      setEnterprisePartners(enterprise);
      setTitlePeriod(periodOf(r1.title));
      const u = [
        ...new Set(
          s
            .map((r) => kind(r.상담구분))
            .filter((x) => !["일반상담", "클레임상담"].includes(x)),
        ),
      ];
      const teamInfo = `전체 ${all.length}건 중 팀원(${team.join(", ")}) 상담 ${s.length}건을 확인했습니다.`;
      const badDates = s.map((r) => r.상담일자).filter((v) => v && !looksLikeDate(v));
      const warnings = [
        u.length ? `확인할 상담구분: ${u.join(", ")}` : "",
        badDates.length
          ? `⚠ 상담일시 열에 날짜가 아닌 값이 ${badDates.length}건 있습니다 (예: ${[...new Set(badDates)].slice(0, 3).join(", ")}). 원본 파일의 상담일시 열을 확인해주세요.`
          : "",
      ].filter(Boolean);
      setMsg(
        warnings.length
          ? `${teamInfo}\n${warnings.join("\n")}`
          : `${teamInfo} 대기업 협력사 ${enterprise.length}개를 불러왔습니다.`,
      );
    } catch (e) {
      setRows([]);
      if (e instanceof DOMException) setFile(null);
      setMsg(errorMessage(e));
    }
  }
  function download() {
    // 상담일시에서 월을 못 찾으면 원본 제목("2026. 11월 상담이력관리")에서 가져옴
    const period =
        rows.map((r) => periodOf(r.상담일자)).find(Boolean) || titlePeriod || "월간",
      wb = XLSX.utils.book_new();
    const allH = [
      "고객사명",
      "상담명",
      "상담자명",
      "상담일시",
      "상담구분",
      "우선순위",
      "분류",
      "상담내용",
      "협력사명",
    ];
    XLSX.utils.book_append_sheet(
      wb,
      sheet(
        `${period} 상담이력관리`,
        allH,
        rows.map((r) => [
          r.고객사명,
          r.상담명,
          r.상담자명,
          r.상담일자,
          r.상담구분,
          r.우선순위,
          r.분류,
          r.상담내용,
          r.협력사명,
        ]),
        undefined,
        undefined,
        // 원본 파일의 셀 배경색(클레임=보통, 중대=나쁨 등)을 그대로 옮김
        rows.map((r) => {
          const f = rowFills.get(r) ?? {};
          return [
            f.고객사명, f.상담명, f.상담자명, f.상담일자, f.상담구분,
            f.우선순위, f.분류, f.상담내용, f.협력사명,
          ].map((v) => v ?? "");
        }),
      ),
      "전체",
    );
    // 협력사별 상담 행 뒤에 "OO 개수" 행을 붙여 초록색으로 강조
    const enterpriseSet = new Set(enterprisePartners.map(head));
    const enterprisePartnerRows = partners.filter(([name]) => enterpriseSet.has(head(name)));
    const marketPartnerRows = partners.filter(([name]) => !enterpriseSet.has(head(name)));
    const partnerRows: string[][] = [];
    const partnerCountRows = new Set<number>();
    [...marketPartnerRows, ...enterprisePartnerRows].forEach(([name, rs]) => {
      rs.forEach((r) =>
        partnerRows.push([
          r.상담일자,
          r.고객사명,
          r.상담명,
          r.우선순위,
          r.협력사명,
          r.상담내용,
        ]),
      );
      partnerCountRows.add(partnerRows.length);
      partnerRows.push(["", "", "", "", `${name} 개수`, String(rs.length)]);
    });
    XLSX.utils.book_append_sheet(
      wb,
      sheet(
        `${period} 협력사`,
        ["상담일시", "고객사명", "상담명", "우선순위", "협력사명", "상담내용"],
        partnerRows,
        undefined,
        partnerCountRows,
      ),
      "협력사",
    );
    const ch = [
      "고객사명",
      "상담명",
      "상담자명",
      "상담일시",
      "우선순위",
      "분류",
      "상담내용",
    ];
    const consultationRow = (r: R) => [
      r.고객사명,
      r.상담명,
      r.상담자명,
      r.상담일자,
      r.우선순위,
      r.분류,
      r.상담내용,
    ];
    XLSX.utils.book_append_sheet(
      wb,
      sheet(
        "일반 상담",
        ch,
        rows.filter((r) => kind(r.상담구분) === "일반상담").map(consultationRow),
      ),
      "일반상담",
    );
    // 클레임은 분류별로 묶고 "OO 개수" 행을 붙여 강조 (협력사 시트와 같은 방식)
    const claimGroups = new Map<string, R[]>();
    rows
      .filter((r) => kind(r.상담구분) === "클레임상담")
      .forEach((r) => {
        const category = r.분류 || "미분류";
        claimGroups.set(category, [...(claimGroups.get(category) ?? []), r]);
      });
    const claimRows: string[][] = [];
    const claimCountRows = new Set<number>();
    [...claimGroups]
      .sort(
        (a, b) =>
          Number(a[0] === "미분류") - Number(b[0] === "미분류") ||
          b[1].length - a[1].length ||
          a[0].localeCompare(b[0], "ko"),
      )
      .forEach(([category, rs]) => {
        rs.forEach((r) => claimRows.push(consultationRow(r)));
        claimCountRows.add(claimRows.length);
        claimRows.push(["", "", "", "", "", `${category} 개수`, String(rs.length)]);
      });
    XLSX.utils.book_append_sheet(
      wb,
      sheet("클레임 상담", ch, claimRows, undefined, claimCountRows),
      "클레임상담",
    );
    XLSX.utils.book_append_sheet(
      wb,
      partnerSummarySheet(
        `${period} 협력사 요약`,
        marketPartnerRows,
        enterprisePartnerRows,
        sum,
      ),
      "협력사 요약",
    );
    const cnt = new Map<string, number>();
    rows.forEach((r) => cnt.set(r.고객사명, (cnt.get(r.고객사명) ?? 0) + 1));
    const cm = new Map<string, A[]>();
    as.forEach((a) => cm.set(a.counselor, [...(cm.get(a.counselor) ?? []), a]));
    const left: string[][] = [];
    [...cm]
      .map(([c, x]) => ({
        c,
        x,
        t: x.reduce((n, a) => n + (cnt.get(a.customer) ?? 0), 0),
      }))
      .sort((a, b) => b.t - a.t || a.c.localeCompare(b.c, "ko"))
      .forEach(({ c, x, t }) => {
        left.push([c, String(t)]);
        x.sort(
          (a, b) =>
            (cnt.get(b.customer) ?? 0) - (cnt.get(a.customer) ?? 0) ||
            a.customer.localeCompare(b.customer, "ko"),
        ).forEach((a) =>
          left.push([`  ${a.customer}`, String(cnt.get(a.customer) ?? 0)]),
        );
      });
    const cr = [
      ...new Set(
        rows
          .filter((r) => kind(r.상담구분) === "클레임상담")
          .map((r) => r.고객사명),
      ),
    ]
      .map((c) => [
        c,
        String(
          rows.filter(
            (r) => r.고객사명 === c && kind(r.상담구분) === "클레임상담",
          ).length,
        ),
      ])
      .sort(
        (a, b) => Number(b[1]) - Number(a[1]) || a[0].localeCompare(b[0], "ko"),
      );
    XLSX.utils.book_append_sheet(
      wb,
      mainSummarySheet(
        `FS사업2본부 ${period} 상담이력관리 요약`,
        left,
        cr,
      ),
      "메인요약",
    );
    // 모든 시트에 같은 글꼴을 적용하고 기존 크기·굵기 등은 유지
    wb.SheetNames.forEach((name) => {
      const ws = wb.Sheets[name];
      Object.keys(ws).forEach((address) => {
        if (address.startsWith("!")) return;
        const cell = ws[address];
        cell.s = { ...cell.s, font: { ...cell.s?.font, name: "맑은 고딕" } };
      });
      autofit(ws);
    });
    XLSX.writeFile(wb, `VOC_${period.replace(/[ .]/g, "")}.xlsx`);
  }
  return (
    <main className="min-h-screen bg-slate-950 px-4 py-8 text-slate-100">
      <div className="mx-auto max-w-6xl">
        <header className="mb-8 flex items-center gap-4">
          <span className="rounded-2xl bg-amber-400 p-3 text-slate-950">
            <FileSpreadsheet />
          </span>
          <div>
            <h1 className="text-2xl font-bold">VOC 월간 보고서 생성기</h1>
            <p className="text-sm text-slate-400">
              파일은 브라우저 안에서만 처리됩니다.
            </p>
          </div>
        </header>
        <section>
          <Box title="통합 VOC 파일" file={file} set={setFile} />
          <p className="mt-3 text-sm leading-6 text-slate-400">
            시트 구성: 1. 상담내역(분류 포함) · 2. 담당고객사 · 3. 대기업협력사(선택)
          </p>
        </section>
        <button
          onClick={analyze}
          className="mt-4 w-full rounded-xl bg-amber-400 p-4 font-bold text-slate-950"
        >
          파일 확인하기
        </button>
        {msg && (
          <p className="mt-4 whitespace-pre-wrap break-words rounded-xl border border-slate-700 bg-slate-900 p-4">
            {msg}
          </p>
        )}
        {rows.length > 0 && (
          <section className="mt-8 rounded-2xl border border-slate-800 bg-slate-900 p-5">
            <div className="mb-5 flex flex-wrap items-center justify-between gap-3">
              <div>
                <h2 className="text-lg font-bold">협력사 요약 작성</h2>
                <p className="text-sm text-slate-400">
                  건수가 많은 순서입니다. 대기업 목록에 없으면 시장으로 분류됩니다.
                </p>
              </div>
              <button
                onClick={download}
                className="flex shrink-0 items-center gap-2 rounded-xl bg-emerald-400 px-5 py-3 font-bold text-slate-950"
              >
                <Download size={18} />
                XLSX 다운로드
              </button>
            </div>
            <div className="space-y-3">
              {partners.map(([n, rs]) => (
                <div
                  key={n}
                  className="grid gap-2 rounded-xl border border-slate-800 bg-slate-950 p-4 md:grid-cols-[250px_60px_minmax(0,1fr)]"
                >
                  <b className="break-words">{n}</b>
                  <span className="text-amber-300">{rs.length}건</span>
                  <textarea
                    className="min-h-20 w-full min-w-0 rounded-lg border border-slate-700 bg-slate-900 p-3"
                    placeholder="요약을 직접 입력하세요"
                    value={sum[n] ?? ""}
                    onChange={(e) =>
                      setSum((s) => ({ ...s, [n]: e.target.value }))
                    }
                  />
                </div>
              ))}
            </div>
          </section>
        )}
      </div>
    </main>
  );
}
function Box({
  title,
  file,
  set,
}: {
  title: string;
  file: File | null;
  set: (f: File | null) => void;
}) {
  return (
    <label
      className={`relative flex cursor-pointer flex-col items-center justify-center gap-2 rounded-2xl border-2 border-dashed p-8 text-center transition-colors hover:border-amber-400 ${
        file ? "border-amber-400/60 bg-amber-400/5" : "border-slate-700 bg-slate-900"
      }`}
    >
      <input
        className="sr-only"
        type="file"
        accept=".xlsx,.xls"
        onChange={(e) => {
          set(e.target.files?.[0] ?? null);
          // 같은 파일을 다시 선택해도 onChange가 발생하도록 초기화
          e.target.value = "";
        }}
      />
      {file ? (
        <FileSpreadsheet className="size-8 text-amber-400" />
      ) : (
        <Upload className="size-8 text-amber-400" />
      )}
      <b>{title}</b>
      <p
        className={`max-w-full truncate text-sm ${file ? "font-medium text-amber-300" : "text-slate-400"}`}
      >
        {file?.name ?? "클릭해서 XLSX 파일 선택"}
      </p>
    </label>
  );
}
