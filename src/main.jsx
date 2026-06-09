import React, { useMemo, useRef, useState } from "react";
import { createRoot } from "react-dom/client";
import * as XLSX from "xlsx";
import * as pdfjsLib from "pdfjs-dist";
import JSZip from "jszip";
import {
  AlertTriangle,
  Archive,
  BookOpen,
  Brain,
  Building2,
  Check,
  ClipboardList,
  Download,
  Edit3,
  FilePlus2,
  Files,
  FolderOpen,
  HelpCircle,
  Home,
  Library,
  MessageSquareText,
  PackagePlus,
  Play,
  Plus,
  RotateCcw,
  Save,
  Search,
  Sparkles,
  Trash2,
  Upload,
  WalletCards,
  X,
  Zap
} from "lucide-react";

pdfjsLib.GlobalWorkerOptions.workerSrc = "https://esm.sh/pdfjs-dist@4.10.38/build/pdf.worker.mjs";

const PRODUCT_TYPES = [
  { id: "ktp-network", title: "КТП-10/0,4 звичайна", subtitle: "Для розподільчих мереж", voltages: "10/0,4 кВ", icon: Zap },
  { id: "ktp-renewables", title: "КТП для СЕС, ВЕС, BESS", subtitle: "ВН 6, 10, 35 кВ; НН 0,4, 0,69, 0,8 кВ", voltages: "6/10/35 кВ - 0,4/0,69/0,8 кВ", icon: Sparkles },
  { id: "krpz-10", title: "КРПЗ-10кВ", subtitle: "Комплектний розподільчий пристрій зовнішнього встановлення", voltages: "10 кВ", icon: ClipboardList },
  { id: "krpz-35", title: "КРПЗ-35кВ", subtitle: "Комірки, РЗА, власні потреби, будівельна частина", voltages: "35 кВ", icon: Building2 },
  { id: "modular-building", title: "Модульний будинок", subtitle: "Сендвіч-панелі або бетон", voltages: "окремий розрахунок", icon: Home }
];

const TYPICAL_SECTIONS = PRODUCT_TYPES.map(({ id, title, subtitle }) => ({ id, title, subtitle }));
const KRPZ_IDS = ["krpz-10", "krpz-35"];

const BASE_MISSING = [
  "тип і комплектність основного обладнання",
  "кількість, типи та призначення комірок",
  "силові трансформатори або межа поставки по трансформаторах",
  "трансформатор власних потреб: у комірці чи зовнішній",
  "повітряний чи кабельний ввід, прохідні ізолятори або кінцеві муфти",
  "релейний захист, автоматика, телемеханіка, SCADA та протоколи зв'язку",
  "оперативний струм, АКБ, зарядний пристрій, шафа власних потреб",
  "обігрів, вентиляція, освітлення, розетки та допоміжні кола",
  "затратні матеріали, клеми, кабель, наконечники, шини, маркування",
  "ЗІП: склад, кількість, окрема позиція або включення в комплект",
  "пожежна безпека та необхідний рівень вогнестійкості",
  "експертизи, паспорти, протоколи випробувань, розробка інструкцій",
  "доставка, пакування, розвантаження, габарити та транспортні обмеження",
  "фундамент, закладні, отвори під кабельні вводи, драбини та майданчики",
  "покриття корпусу, фарба, колір RAL, антикорозійне виконання",
  "тип даху: похилий або прямий, водовідведення, снігове/вітрове навантаження",
  "резервне місце в комірках/шафах та можливість розширення"
];

const FIELD_RULES = [
  { key: "voltageHv", label: "Напруга ВН", applies: "all", required: true, patterns: [/35\s*кв/i, /10\s*кв/i, /6\s*кв/i], options: ["6 кВ", "10 кВ", "35 кВ"] },
  { key: "voltageLv", label: "Напруга НН", applies: "ktp", patterns: [/0[,\.]4\s*кв/i, /0[,\.]69\s*кв/i, /0[,\.]8\s*кв/i], options: ["0,4 кВ", "0,69 кВ", "0,8 кВ", "інша напруга НН"] },
  { key: "transformer", label: "Силовий трансформатор", applies: "ktp", patterns: [/силов.{0,20}трансформатор/i, /\bтмг\b/i, /\bтм\b/i, /\d+\s*ква/i], options: ["1 трансформатор", "2 трансформатори", "без трансформатора у поставці"] },
  { key: "tvp", label: "ТВП", applies: "all", required: true, patterns: [/твп/i, /трансформатор власних потреб/i, /власн.{0,10}потреб/i], options: ["ТВП у комірці", "ТВП зовнішній", "ТВП не потрібен", "уточнити тип ТВП за проєктом"] },
  { key: "inputType", label: "Тип вводу", applies: "all", required: true, patterns: [/повітр.{0,10}ввід/i, /кабельн.{0,10}ввід/i, /прохідн.{0,15}ізолятор/i, /муфт/i], options: ["кабельний ввід", "повітряний ввід", "обидва варіанти", "уточнити за схемою"] },
  { key: "building", label: "Корпус/будинок", applies: "all", patterns: [/сендв/i, /бетон/i, /бмктп/i, /модуль/i, /корпус/i], options: ["сендвіч-панелі", "бетон", "металевий корпус", "не входить у поставку"] },
  { key: "relay", label: "РЗА", applies: "all", patterns: [/рза/i, /релей/i, /захист/i, /термінал/i], options: ["мікропроцесорний термінал", "електромеханічні реле", "уточнити за проєктом"] },
  { key: "scada", label: "SCADA/зв'язок", applies: "all", patterns: [/scada/i, /скада/i, /modbus/i, /iec\s*60870/i, /телемехан/i], options: ["Modbus TCP/RTU", "IEC 60870-5-104", "без SCADA", "уточнити у замовника"] },
  { key: "zip", label: "ЗІП", applies: "all", patterns: [/\bзіп\b/i, /запасн.{0,20}част/i], options: ["включити ЗІП окремою позицією", "включити ЗІП у комплект", "ЗІП не потрібен", "уточнити склад ЗІП"] },
  { key: "fire", label: "Пожежна безпека", applies: "all", patterns: [/пожеж/i, /вогне/i, /дим/i], options: ["сигналізація", "автоматичне пожежогасіння", "уточнити рівень вимог"] },
  { key: "delivery", label: "Доставка", applies: "all", patterns: [/достав/i, /транспорт/i, /адрес/i], options: ["включити доставку", "самовивіз", "уточнити адресу"] }
];

const DEFAULT_ROWS = [
  ["Проєктування та опрацювання ТЗ", "компл.", "", "аналіз вимог, структура КП"],
  ["Комплект основного обладнання ВН", "компл.", "", "комірки, апарати, блокування"],
  ["Комплект НН/власних потреб", "компл.", "", "автомати, облік, освітлення, обігрів"],
  ["Релейний захист та автоматика", "компл.", "", "РЗА, сигналізація, оперативний струм"],
  ["Корпус/модульний будинок", "компл.", "", "сендвіч/бетон/метал за уточненням"],
  ["Документація та випробування", "компл.", "", "паспорти, протоколи, інструкції"],
  ["Доставка та пакування", "компл.", "", "без монтажу"]
];

const LIBRARY_CATEGORIES = ["ПУЕ", "ПБЕЕ", "ПБЕЕС", "ПТЕЕС", "ДСТУ", "IEC", "ДБН", "Інші норми та правила", "Каталоги виробників", "Фото", "Відео", "Навчальні матеріали"];

const DEFAULT_EXPERTS = [
  {
    id: "expert-krpz10-ktp04",
    title: "Експерт КРПЗ-10кВ + КТП-0,4кВ",
    productTypes: ["krpz-10"],
    purpose: "Аудит опитувальних листів, однолінійних схем і ТЗ для формування КП без цін.",
    stages: [
      "Витяг фактів з тексту та файлів",
      "Перевірка повноти вихідних даних",
      "Інженерний аудит суперечностей",
      "Формування складу КП",
      "Формування питань замовнику",
      "Контроль перед експортом Excel"
    ],
    checklist: [
      { key: "shortCircuit", label: "Струм КЗ на шинах 10 кВ", patterns: [/струм кз/i, /iкз/i, /коротк/i], critical: true },
      { key: "cells", label: "Кількість і призначення комірок", patterns: [/комір/i, /ячей/i, /ввід/i, /фідер/i, /секці/i], critical: true },
      { key: "inputType", label: "Тип вводу: кабельний або повітряний", patterns: [/кабельн.{0,10}ввід/i, /повітр.{0,10}ввід/i, /прохідн.{0,12}ізолят/i], critical: true },
      { key: "tvp", label: "ТВП: у комірці чи зовні", patterns: [/твп/i, /трансформатор власних потреб/i], critical: true },
      { key: "relay", label: "РЗА: функції, термінали, живлення", patterns: [/рза/i, /мтз/i, /зз/i, /уров/i, /50bf/i, /термінал/i], critical: true },
      { key: "ctvt", label: "ТС/ТН: коефіцієнти, класи, навантаження", patterns: [/тс/i, /тн/i, /трансформатор струму/i, /трансформатор напруг/i, /5p20/i, /0[,\.]5s/i], critical: true },
      { key: "metering", label: "Облік / АСКОЕ", patterns: [/аское/i, /облік/i, /лічиль/i, /0[,\.]2s/i, /0[,\.]5s/i], critical: false },
      { key: "scada", label: "SCADA / телемеханіка / протокол", patterns: [/scada/i, /скада/i, /телемехан/i, /modbus/i, /60870/i, /61850/i], critical: false },
      { key: "auxDc", label: "Оперативний струм, АКБ, зарядний пристрій", patterns: [/оперативн.{0,10}струм/i, /акб/i, /зарядн/i, /dc/i, /220\s*в/i], critical: false },
      { key: "fatDocs", label: "FAT, протоколи, паспорти, документація", patterns: [/fat/i, /протокол/i, /паспорт/i, /випроб/i, /інструкц/i], critical: false },
      { key: "zip", label: "ЗІП", patterns: [/\bзіп\b/i, /запасн.{0,20}част/i], critical: false }
    ],
    schema: {
      detected: [{ key: "string", label: "string", value: "string", source_refs: ["file/page/fragment"] }],
      missing: [{ key: "string", label: "string", severity: "critical|important|optional", reason: "string" }],
      contradictions: [{ issue: "string", source_refs: ["string"], recommendation: "string" }],
      questions: [{ question: "string", options: ["string"], reason: "string", target: "customer|designer|internal" }],
      proposal_items: [{ name: "string", unit: "string", qty: "string", note: "string", source: "detected|assumption|typical" }],
      assumptions: [{ text: "string", risk: "string" }],
      source_refs: [{ source: "string", fragment: "string" }]
    }
  }
];

function loadState() {
  try {
    const raw = localStorage.getItem("rp-cost-app-v1");
    return raw ? JSON.parse(raw) : null;
  } catch {
    return null;
  }
}

function saveState(state) {
  localStorage.setItem("rp-cost-app-v1", JSON.stringify(state));
}

function makeProject() {
  return {
    id: crypto.randomUUID(),
    name: `КП ${new Date().toLocaleDateString("uk-UA")}`,
    productType: "ktp-network",
    sourceText: "",
    extraNotes: "",
    files: [],
    answers: [],
    rows: DEFAULT_ROWS.map((row, index) => ({ id: crypto.randomUUID(), index: index + 1, name: row[0], unit: row[1], qty: row[2], note: row[3], price: "" })),
    analysisStarted: false,
    expertDraft: null,
    analyzedAt: null,
    createdAt: new Date().toISOString()
  };
}

function migrateProject(project) {
  return {
    ...makeProject(),
    ...project,
    extraNotes: project.extraNotes || "",
    files: project.files || [],
    answers: (project.answers || []).map((answer) => ({ ...answer, key: answer.key || answer.question || answer.id, status: answer.status || "active" })),
    rows: project.rows || makeProject().rows,
    analysisStarted: project.analysisStarted || false
  };
}

function appliesToProduct(rule, productType) {
  if (rule.applies === "all") return true;
  if (rule.applies === "ktp") return !KRPZ_IDS.includes(productType) && productType !== "modular-building";
  return true;
}

function activeAnswers(project) {
  return (project.answers || []).filter((item) => item.status !== "canceled");
}

function fullText(project) {
  const fileText = (project.files || []).map((file) => `${file.name} ${file.extractedText || ""}`).join(" ");
  const answers = activeAnswers(project).map((item) => item.answer).join(" ");
  return `${project.sourceText || ""} ${project.extraNotes || ""} ${fileText} ${answers}`.toLowerCase();
}

function analyzeProject(project, memory) {
  const text = fullText(project);
  const rules = FIELD_RULES.filter((rule) => appliesToProduct(rule, project.productType));
  const currentAnswers = activeAnswers(project);
  const answeredKeys = new Set(currentAnswers.map((item) => item.key));
  const found = rules.filter((rule) => rule.patterns.some((pattern) => pattern.test(text)) || answeredKeys.has(rule.key));
  const absentRules = rules.filter((rule) => !found.some((item) => item.key === rule.key) && !answeredKeys.has(rule.key));
  const missing = [...BASE_MISSING].filter((item) => {
    if (KRPZ_IDS.includes(project.productType) && item.toLowerCase().includes("низьковольт")) return false;
    return !found.some((rule) => item.toLowerCase().includes(rule.label.toLowerCase()));
  });

  absentRules.forEach((rule) => {
    if (!missing.some((item) => item.toLowerCase().includes(rule.label.toLowerCase()))) {
      missing.unshift(rule.label);
    }
  });

  const suggestions = absentRules.map((rule) => ({
    id: rule.key,
    key: rule.key,
    question: `Уточніть: ${rule.label}?`,
    options: rule.options
  }));

  const matchedMemory = (memory || []).filter((item) => item.status !== "canceled" && (text.includes(String(item.topic || "").toLowerCase()) || item.productType === project.productType)).slice(0, 5);
  const structured = [
    ["Тип виробу", PRODUCT_TYPES.find((type) => type.id === project.productType)?.title || ""],
    ["Виявлені дані", found.map((rule) => rule.label).join(", ") || "поки не виявлено"],
    ["Додаткові вказівки", project.extraNotes || "немає"],
    ["Файли від замовника", (project.files || []).map((file) => `${file.name}${file.extractedText ? " (текст витягнуто)" : ""}`).join(", ") || "файли не додано"],
    ["Відповіді/уточнення", currentAnswers.map((item) => `${item.question}: ${item.answer}`).join("; ") || "немає"]
  ];

  return { found, missing, suggestions, matchedMemory, structured };
}

async function extractFile(file) {
  const ext = file.name.split(".").pop()?.toLowerCase();
  const base = {
    id: crypto.randomUUID(),
    name: file.name,
    size: file.size,
    type: file.type || "невідомо",
    addedAt: new Date().toISOString()
  };

  try {
    if (["txt", "csv", "md", "json", "xml"].includes(ext)) {
      const text = await file.text();
      return { ...base, extractedText: text.slice(0, 30000), analysisNote: "текст файлу проаналізовано" };
    }
    if (["xlsx", "xls"].includes(ext)) {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: "array" });
      const text = workbook.SheetNames.map((name) => XLSX.utils.sheet_to_csv(workbook.Sheets[name])).join("\n");
      return { ...base, extractedText: text.slice(0, 30000), analysisNote: "таблицю Excel проаналізовано" };
    }
    if (ext === "pdf") {
      const text = await extractPdfText(file);
      return {
        ...base,
        extractedText: `${file.name}\n${text}`.slice(0, 60000),
        analysisNote: text.trim() ? `PDF проаналізовано, витягнуто ${text.length} символів` : "PDF додано, але текст не знайдено; ймовірно це скан або креслення без текстового шару"
      };
    }
    if (ext === "docx") {
      const text = await extractDocxText(file);
      return {
        ...base,
        extractedText: `${file.name}\n${text}`.slice(0, 60000),
        analysisNote: text.trim() ? `DOCX проаналізовано, витягнуто ${text.length} символів` : "DOCX додано, але текст не знайдено"
      };
    }
    if (ext === "doc") {
      return { ...base, extractedText: file.name, analysisNote: "DOC додано; старий формат DOC у браузері поки аналізується за назвою файлу" };
    }
  } catch (error) {
    return { ...base, extractedText: file.name, analysisNote: `файл додано, текст не витягнуто: ${error.message}` };
  }
  return { ...base, extractedText: file.name, analysisNote: "файл додано; аналізується назва та метадані" };
}

async function extractPdfText(file) {
  const buffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
  const pages = [];
  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber);
    const content = await page.getTextContent();
    pages.push(content.items.map((item) => item.str || "").join(" "));
  }
  return pages.join("\n");
}

async function extractDocxText(file) {
  const buffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(buffer);
  const xml = await zip.file("word/document.xml")?.async("string");
  if (!xml) return "";
  return xml
    .replace(/<w:tab\/>/g, " ")
    .replace(/<\/w:p>/g, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/\s+\n/g, "\n")
    .replace(/[ \t]{2,}/g, " ")
    .trim();
}

function ensureDerivedRows(project) {
  const text = fullText(project);
  const rows = [...project.rows];
  if (/\bзіп\b/i.test(text) && !rows.some((row) => /зіп/i.test(row.name))) {
    rows.push({ id: crypto.randomUUID(), index: rows.length + 1, name: "ЗІП", unit: "компл.", qty: "", note: "склад уточнити або прийняти типовий", price: "" });
  }
  if (/scada|скада|modbus|iec\s*60870/i.test(text) && !/без\s*scada|без\s*скада/i.test(text) && !rows.some((row) => /scada|телемехан/i.test(row.name))) {
    rows.push({ id: crypto.randomUUID(), index: rows.length + 1, name: "SCADA / телемеханіка", unit: "компл.", qty: "", note: "протокол та обсяг сигналів уточнити", price: "" });
  }
  return rows;
}

function buildExpertDraft(project, expert) {
  const text = fullText(project);
  const sourceRefs = [
    ...(project.sourceText ? [{ source: "Текстове ТЗ", fragment: project.sourceText.slice(0, 400) }] : []),
    ...(project.extraNotes ? [{ source: "Додаткові вказівки", fragment: project.extraNotes.slice(0, 400) }] : []),
    ...(project.files || []).map((file) => ({ source: file.name, fragment: (file.extractedText || file.analysisNote || "").slice(0, 400) }))
  ];
  const detected = [];
  const missing = [];

  expert.checklist.forEach((item) => {
    const found = item.patterns.some((pattern) => pattern.test(text));
    if (found) {
      detected.push({
        key: item.key,
        label: item.label,
        value: "знайдено у вхідних даних",
        source_refs: sourceRefs.filter((source) => item.patterns.some((pattern) => pattern.test(source.fragment || source.source))).map((source) => source.source).slice(0, 3)
      });
    } else {
      missing.push({
        key: item.key,
        label: item.label,
        severity: item.critical ? "critical" : "important",
        reason: item.critical ? "критично впливає на комплектність або можливість коректного підбору" : "впливає на склад КП або примітки"
      });
    }
  });

  const questions = missing.slice(0, 8).map((item) => ({
    key: item.key,
    question: `У документах не знайдено: ${item.label}. Уточнити?`,
    options: suggestedOptions(item.key),
    reason: item.reason,
    target: "customer"
  }));

  const proposalItems = [
    { name: "Експертне опрацювання ОЛ/схем/ТЗ", unit: "компл.", qty: "1", note: `Експерт: ${expert.title}`, source: "detected" },
    ...detected.map((item) => ({ name: item.label, unit: "компл.", qty: "", note: "включити/перевірити за результатом аналізу", source: "detected" }))
  ];

  return {
    expertId: expert.id,
    expertTitle: expert.title,
    generatedAt: new Date().toISOString(),
    stages: expert.stages,
    detected,
    missing,
    contradictions: findSimpleContradictions(project, detected),
    questions,
    proposal_items: proposalItems,
    assumptions: missing.filter((item) => item.severity !== "critical").slice(0, 5).map((item) => ({ text: `${item.label} прийняти за типовим рішенням до уточнення`, risk: "може змінити комплектацію або примітки КП" })),
    source_refs: sourceRefs
  };
}

function suggestedOptions(key) {
  const map = {
    shortCircuit: ["надати Iкз від живлячої ПС", "прийняти типовий рівень для 10 кВ до уточнення", "уточнити в ОСР"],
    cells: ["надати однолінійну схему", "надати перелік комірок", "прийняти типовий склад за аналогом"],
    inputType: ["кабельний ввід", "повітряний ввід", "обидва варіанти"],
    tvp: ["ТВП у комірці", "ТВП зовнішній", "ТВП не потрібен"],
    relay: ["мікропроцесорні термінали", "за проєктом РЗА", "мінімальний типовий комплект"],
    ctvt: ["надати коефіцієнти та класи", "прийняти типові для обліку/захисту", "уточнити у проєктанта"],
    scada: ["Modbus TCP/RTU", "IEC 60870-5-104", "без SCADA"],
    zip: ["ЗІП окремою позицією", "ЗІП у комплекті", "ЗІП не потрібен"]
  };
  return map[key] || ["надати дані", "прийняти типове рішення", "не враховувати"];
}

function findSimpleContradictions(project, detected) {
  const text = fullText(project);
  const issues = [];
  if (KRPZ_IDS.includes(project.productType) && /0[,\.](4|69|8)\s*кв/i.test(text) && !/ктп/i.test(text)) {
    issues.push({
      issue: "Для КРПЗ знайдено напругу НН без явного зв'язку з КТП",
      source_refs: ["зведений текст ТЗ/файлів"],
      recommendation: "не ставити питання про НН для КРПЗ; уточнювати тільки якщо у поставці є КТП або власні потреби 0,4 кВ"
    });
  }
  if (/без\s*scada|без\s*скада/i.test(text) && /modbus|60870|61850|телемехан/i.test(text)) {
    issues.push({
      issue: "Одночасно знайдено 'без SCADA' і згадки протоколів/телемеханіки",
      source_refs: ["зведений текст ТЗ/файлів"],
      recommendation: "уточнити, чи потрібна телемеханіка без верхнього рівня SCADA, або SCADA виключена повністю"
    });
  }
  return issues;
}

function mergeProposalItems(rows, proposalItems) {
  const nextRows = [...rows];
  proposalItems.forEach((item) => {
    if (!nextRows.some((row) => row.name.toLowerCase() === item.name.toLowerCase())) {
      nextRows.push({ id: crypto.randomUUID(), index: nextRows.length + 1, name: item.name, unit: item.unit, qty: item.qty, note: item.note, price: "" });
    }
  });
  return nextRows;
}

function App() {
  const initial = loadState();
  const initialProjects = initial?.projects?.length ? initial.projects.map(migrateProject) : [makeProject()];
  const [activeSection, setActiveSection] = useState("calculator");
  const [projects, setProjects] = useState(initialProjects);
  const [activeProjectId, setActiveProjectId] = useState(initial?.activeProjectId || initialProjects[0]?.id);
  const [memory, setMemory] = useState(initial?.memory || []);
  const [library, setLibrary] = useState(initial?.library || []);
  const [prices, setPrices] = useState(initial?.prices || []);
  const [typicals, setTypicals] = useState(initial?.typicals || []);
  const [experts, setExperts] = useState(initial?.experts || DEFAULT_EXPERTS);
  const [search, setSearch] = useState("");

  const activeProject = projects.find((project) => project.id === activeProjectId) || projects[0];
  const analysis = useMemo(() => analyzeProject(activeProject, memory), [activeProject, memory]);

  function persist(next = {}) {
    saveState({
      projects: next.projects || projects,
      activeProjectId: next.activeProjectId || activeProjectId,
      memory: next.memory || memory,
      library: next.library || library,
      prices: next.prices || prices,
      typicals: next.typicals || typicals,
      experts: next.experts || experts
    });
  }

  function updateProject(patch) {
    const nextProjects = projects.map((project) => (project.id === activeProject.id ? { ...project, ...patch } : project));
    setProjects(nextProjects);
    persist({ projects: nextProjects });
  }

  function addProject() {
    const project = makeProject();
    const nextProjects = [project, ...projects];
    setProjects(nextProjects);
    setActiveProjectId(project.id);
    persist({ projects: nextProjects, activeProjectId: project.id });
  }

  async function acceptFiles(files, target = "project") {
    const mapped = await Promise.all(Array.from(files).map(extractFile));
    if (target === "library") {
      const next = [...mapped.map((file) => ({ ...file, category: "Інші норми та правила" })), ...library];
      setLibrary(next);
      persist({ library: next });
      return;
    }
    if (target === "prices") {
      const next = [...mapped, ...prices];
      setPrices(next);
      persist({ prices: next });
      return;
    }
    if (target.startsWith("typical:")) {
      const section = target.replace("typical:", "");
      const next = [...mapped.map((file) => ({ ...file, section })), ...typicals];
      setTypicals(next);
      persist({ typicals: next });
      return;
    }
    updateProject({ files: [...mapped, ...activeProject.files], analysisStarted: false });
  }

  function startAnalysis() {
    const expert = experts.find((item) => item.productTypes.includes(activeProject.productType)) || experts[0];
    const draft = buildExpertDraft(activeProject, expert);
    const rows = mergeProposalItems(activeProject.rows, draft.proposal_items);
    updateProject({ expertDraft: draft, analysisStarted: true, analyzedAt: new Date().toISOString(), rows });
  }

  function answerQuestion(question, answer, key) {
    const canceledSameKey = activeProject.answers.map((item) => (item.key === key && item.status !== "canceled" ? { ...item, status: "canceled", canceledAt: new Date().toISOString() } : item));
    const entry = { id: crypto.randomUUID(), key, question, answer, status: "active", at: new Date().toISOString() };
    const nextAnswers = [entry, ...canceledSameKey];
    const nextMemory = [
      { id: crypto.randomUUID(), key, topic: question.replace("Уточніть: ", "").replace("?", ""), answer, status: "active", productType: activeProject.productType, sourceProject: activeProject.name, at: new Date().toISOString() },
      ...memory
    ];
    const nextProject = { ...activeProject, answers: nextAnswers };
    nextProject.rows = ensureDerivedRows(nextProject);
    const nextProjects = projects.map((project) => (project.id === activeProject.id ? nextProject : project));
    setProjects(nextProjects);
    setMemory(nextMemory);
    persist({ projects: nextProjects, memory: nextMemory });
  }

  function cancelAnswer(id) {
    const nextProjects = projects.map((project) => {
      if (project.id !== activeProject.id) return project;
      return { ...project, answers: project.answers.map((item) => (item.id === id ? { ...item, status: "canceled", canceledAt: new Date().toISOString() } : item)) };
    });
    setProjects(nextProjects);
    persist({ projects: nextProjects });
  }

  function restoreAnswer(id) {
    const answer = activeProject.answers.find((item) => item.id === id);
    if (!answer) return;
    const nextAnswers = activeProject.answers.map((item) => {
      if (item.key === answer.key && item.id !== id && item.status !== "canceled") return { ...item, status: "canceled", canceledAt: new Date().toISOString() };
      if (item.id === id) return { ...item, status: "active", restoredAt: new Date().toISOString() };
      return item;
    });
    updateProject({ answers: nextAnswers });
  }

  function updateAnswer(id, value) {
    updateProject({ answers: activeProject.answers.map((item) => (item.id === id ? { ...item, answer: value, editedAt: new Date().toISOString(), status: "active" } : item)) });
  }

  function addRow() {
    updateProject({ rows: [...activeProject.rows, { id: crypto.randomUUID(), index: activeProject.rows.length + 1, name: "Нова позиція", unit: "компл.", qty: "", note: "", price: "" }] });
  }

  function updateRow(id, patch) {
    updateProject({ rows: activeProject.rows.map((row) => (row.id === id ? { ...row, ...patch } : row)) });
  }

  function exportExcel() {
    const type = PRODUCT_TYPES.find((item) => item.id === activeProject.productType);
    const currentAnswers = activeAnswers(activeProject);
    const rows = ensureDerivedRows(activeProject);
    const wb = XLSX.utils.book_new();
    wb.Props = { Title: activeProject.name, Subject: "Комерційна пропозиція без цін", Author: "Калькулятор РП", CreatedDate: new Date() };

    const summary = [
      ["Комерційна пропозиція без цін"],
      ["Назва КП", activeProject.name],
      ["Розділ", type?.title || ""],
      ["Напруга/клас", type?.voltages || ""],
      ["Дата аналізу", activeProject.analyzedAt ? new Date(activeProject.analyzedAt).toLocaleString("uk-UA") : ""],
      [],
      ["Структуровані дані"],
      ...analysis.structured,
      [],
      ["Ключові відсутні дані"],
      ...analysis.missing.map((item, index) => [index + 1, item]),
      [],
      ["Актуальні уточнення"],
      ...currentAnswers.map((item, index) => [index + 1, item.question, item.answer])
    ];
    const wsSummary = XLSX.utils.aoa_to_sheet(summary);
    wsSummary["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 5 } }];
    wsSummary["!cols"] = [{ wch: 8 }, { wch: 34 }, { wch: 75 }, { wch: 18 }, { wch: 18 }, { wch: 22 }];
    wsSummary["!freeze"] = { xSplit: 0, ySplit: 1 };
    XLSX.utils.book_append_sheet(wb, wsSummary, "Резюме");

    const composition = [["№", "Позиція", "Од.", "К-сть", "Вартість", "Примітка"], ...rows.map((row, index) => [index + 1, row.name, row.unit, row.qty, row.price, row.note])];
    const wsComposition = XLSX.utils.aoa_to_sheet(composition);
    wsComposition["!cols"] = [{ wch: 6 }, { wch: 42 }, { wch: 12 }, { wch: 12 }, { wch: 16 }, { wch: 58 }];
    wsComposition["!autofilter"] = { ref: `A1:F${composition.length}` };
    wsComposition["!freeze"] = { xSplit: 0, ySplit: 1 };
    XLSX.utils.book_append_sheet(wb, wsComposition, "Склад КП");

    const missing = [["№", "Дані відсутні у ТЗ", "Вплив"], ...analysis.missing.map((item, index) => [index + 1, item, "впливає на комплектність або вартість"])];
    const wsMissing = XLSX.utils.aoa_to_sheet(missing);
    wsMissing["!cols"] = [{ wch: 6 }, { wch: 86 }, { wch: 38 }];
    wsMissing["!autofilter"] = { ref: `A1:C${missing.length}` };
    XLSX.utils.book_append_sheet(wb, wsMissing, "Дані відсутні у ТЗ");

    const questions = [["Статус", "Питання", "Відповідь", "Дата"], ...activeProject.answers.map((item) => [item.status === "canceled" ? "скасовано" : "актуально", item.question, item.answer, new Date(item.at).toLocaleString("uk-UA")])];
    const wsQuestions = XLSX.utils.aoa_to_sheet(questions);
    wsQuestions["!cols"] = [{ wch: 14 }, { wch: 42 }, { wch: 56 }, { wch: 20 }];
    wsQuestions["!autofilter"] = { ref: `A1:D${questions.length}` };
    XLSX.utils.book_append_sheet(wb, wsQuestions, "Питання");

    const files = [["Файл", "Тип", "Розмір, байт", "Аналіз"], ...(activeProject.files || []).map((file) => [file.name, file.type, file.size, file.analysisNote || "додано"])];
    const wsFiles = XLSX.utils.aoa_to_sheet(files);
    wsFiles["!cols"] = [{ wch: 62 }, { wch: 24 }, { wch: 14 }, { wch: 64 }];
    XLSX.utils.book_append_sheet(wb, wsFiles, "Файли");

    if (activeProject.expertDraft) {
      const draft = activeProject.expertDraft;
      const expertRows = [
        ["Експерт", draft.expertTitle],
        ["Дата", new Date(draft.generatedAt).toLocaleString("uk-UA")],
        [],
        ["Виявлено"],
        ["Ключ", "Параметр", "Значення", "Джерела"],
        ...draft.detected.map((item) => [item.key, item.label, item.value, item.source_refs.join(", ")]),
        [],
        ["Відсутні дані"],
        ["Ключ", "Параметр", "Критичність", "Причина"],
        ...draft.missing.map((item) => [item.key, item.label, item.severity, item.reason]),
        [],
        ["Суперечності"],
        ["Проблема", "Рекомендація"],
        ...draft.contradictions.map((item) => [item.issue, item.recommendation]),
        [],
        ["Питання"],
        ["Питання", "Варіанти", "Причина"],
        ...draft.questions.map((item) => [item.question, item.options.join(" / "), item.reason])
      ];
      const wsExpert = XLSX.utils.aoa_to_sheet(expertRows);
      wsExpert["!cols"] = [{ wch: 24 }, { wch: 58 }, { wch: 26 }, { wch: 70 }];
      XLSX.utils.book_append_sheet(wb, wsExpert, "Експертний аналіз");
    }

    const mem = [["Тема", "Відповідь", "КП", "Дата"], ...(memory || []).map((item) => [item.topic, item.answer, item.sourceProject, item.at ? new Date(item.at).toLocaleString("uk-UA") : ""])];
    const wsMemory = XLSX.utils.aoa_to_sheet(mem);
    wsMemory["!cols"] = [{ wch: 34 }, { wch: 58 }, { wch: 28 }, { wch: 20 }];
    XLSX.utils.book_append_sheet(wb, wsMemory, "Пам'ять");

    XLSX.writeFile(wb, `${activeProject.name.replace(/[\\/:*?"<>|]/g, "_")}.xlsx`);
  }

  return (
    <div className="app">
      <Sidebar activeSection={activeSection} setActiveSection={setActiveSection} />
      <main className="main">
        <Header activeProject={activeProject} addProject={addProject} exportExcel={exportExcel} />
        {activeSection === "calculator" && (
          <Calculator
            activeProject={activeProject}
            projects={projects}
            setActiveProjectId={(id) => {
              setActiveProjectId(id);
              persist({ activeProjectId: id });
            }}
            updateProject={updateProject}
            acceptFiles={acceptFiles}
            analysis={analysis}
            startAnalysis={startAnalysis}
            answerQuestion={answerQuestion}
            cancelAnswer={cancelAnswer}
            restoreAnswer={restoreAnswer}
            updateAnswer={updateAnswer}
            addRow={addRow}
            updateRow={updateRow}
          />
        )}
        {activeSection === "prices" && <DropSection title="Для прайсів" icon={WalletCards} items={prices} acceptFiles={(files) => acceptFiles(files, "prices")} />}
        {activeSection === "typicals" && <Typicals typicals={typicals} acceptFiles={acceptFiles} />}
        {activeSection === "experts" && <ExpertsSection experts={experts} />}
        {activeSection === "library" && <LibrarySection library={library} acceptFiles={(files) => acceptFiles(files, "library")} search={search} setSearch={setSearch} />}
        {activeSection === "memory" && <MemorySection memory={memory} />}
      </main>
    </div>
  );
}

function Sidebar({ activeSection, setActiveSection }) {
  const nav = [
    ["calculator", "Розрахунок КП", ClipboardList],
    ["prices", "Для прайсів", WalletCards],
    ["typicals", "Для типових рішень", Archive],
    ["experts", "Бібліотека експертів", Brain],
    ["library", "Бібліотека", Library],
    ["memory", "Пам'ять навчання", Brain]
  ];
  return (
    <aside className="sidebar">
      <div className="brand">
        <div className="brandIcon"><Zap size={22} /></div>
        <div><strong>Калькулятор РП</strong><span>КП без цін</span></div>
      </div>
      <nav>
        {nav.map(([id, label, Icon]) => <button className={activeSection === id ? "nav active" : "nav"} key={id} onClick={() => setActiveSection(id)}><Icon size={18} />{label}</button>)}
      </nav>
    </aside>
  );
}

function Header({ activeProject, addProject, exportExcel }) {
  return (
    <header className="topbar">
      <div><p>Поточний розрахунок</p><h1>{activeProject.name}</h1></div>
      <div className="actions">
        <button className="iconBtn" title="Новий розрахунок" onClick={addProject}><Plus size={18} /></button>
        <button className="primary" onClick={exportExcel}><Download size={18} /> Excel</button>
      </div>
    </header>
  );
}

function Calculator(props) {
  const { activeProject, projects, setActiveProjectId, updateProject, acceptFiles, analysis, startAnalysis, answerQuestion, cancelAnswer, restoreAnswer, updateAnswer, addRow, updateRow } = props;
  const showAnalysis = activeProject.analysisStarted;
  const draft = activeProject.expertDraft;
  const answeredKeys = new Set(activeAnswers(activeProject).map((item) => item.key));
  const openMissing = (draft?.missing || []).filter((item) => !answeredKeys.has(item.key));
  const missingKeys = new Set(openMissing.map((item) => item.key));
  const openQuestions = (draft?.questions || analysis.suggestions).filter((item) => !answeredKeys.has(item.key || item.question) && !missingKeys.has(item.key));
  return (
    <section className="grid">
      <div className="panel span7">
        <div className="panelHead">
          <div><h2>Вхідні дані</h2><p>ТЗ замовника, коментарі, вимоги до КП, файли, схема або усний опис.</p></div>
          <select value={activeProject.id} onChange={(event) => setActiveProjectId(event.target.value)}>
            {projects.map((project) => <option key={project.id} value={project.id}>{project.name}</option>)}
          </select>
        </div>
        <div className="formGrid">
          <label>Назва КП<input value={activeProject.name} onChange={(event) => updateProject({ name: event.target.value })} /></label>
          <label>Розділ<select value={activeProject.productType} onChange={(event) => updateProject({ productType: event.target.value, analysisStarted: false })}>{PRODUCT_TYPES.map((type) => <option value={type.id} key={type.id}>{type.title}</option>)}</select></label>
        </div>
        <textarea value={activeProject.sourceText} onChange={(event) => updateProject({ sourceText: event.target.value, analysisStarted: false })} placeholder="Вставте сюди вимоги замовника..." />
        <FileDrop files={activeProject.files} onFiles={(files) => acceptFiles(files, "project")} />
        <div className="analysisActions">
          <button className="primary analysisBtn" onClick={startAnalysis}><Play size={18} />Почати</button>
        </div>
      </div>

      <div className="panel span5 analysisPanel">
        <div className="panelHead"><div><h2>Аналіз</h2><p>Виявлені дані, суперечності, відсутні дані та питання.</p></div><Sparkles size={20} /></div>
        {!showAnalysis ? <EmptyAnalysis /> : (
          <>
            <AnalysisSummary title="Виявлено" items={(draft?.detected || analysis.found).map((item) => item.label)} empty="Поки не виявлено фактів" kind="ok" />
            <AnalysisSummary title="Суперечності" items={(draft?.contradictions || []).map((item) => item.issue)} empty="Суперечностей не знайдено" kind="warn" />
            <h3>Дані відсутні у ТЗ</h3>
            <div className="analysisQuestions">
              {openMissing.slice(0, 12).map((item) => (
                <MissingQuestion key={item.key} item={item} answerQuestion={answerQuestion} />
              ))}
              {!openMissing.length && <p className="muted">Критичних відсутніх даних не знайдено або вже надані відповіді.</p>}
            </div>
            {!!openQuestions.length && <>
              <h3>Додаткові питання</h3>
              <div className="analysisQuestions">
                {openQuestions.slice(0, 8).map((item, index) => (
                  <QuestionCard key={item.key || item.question || index} item={{ ...item, key: item.key || item.question || `q-${index}` }} answerQuestion={answerQuestion} />
                ))}
              </div>
            </>}
            <h3>Відповіді</h3>
            <AnswerMemory answers={activeProject.answers} matchedMemory={[]} cancelAnswer={cancelAnswer} restoreAnswer={restoreAnswer} updateAnswer={updateAnswer} />
          </>
        )}
      </div>

      <div className="panel span12">
        <div className="panelHead"><div><h2>Склад комерційної пропозиції</h2><p>Вартість поки не заповнюється. Позиції експортуються в Excel.</p></div><button className="secondary" onClick={addRow}><PackagePlus size={18} />Позиція</button></div>
        <div className="table">
          <div className="tr head"><span>№</span><span>Позиція</span><span>Од.</span><span>К-сть</span><span>Вартість</span><span>Примітка</span></div>
          {activeProject.rows.map((row, index) => <div className="tr" key={row.id}><span>{index + 1}</span><input value={row.name} onChange={(event) => updateRow(row.id, { name: event.target.value })} /><input value={row.unit} onChange={(event) => updateRow(row.id, { unit: event.target.value })} /><input value={row.qty} onChange={(event) => updateRow(row.id, { qty: event.target.value })} /><input value={row.price} placeholder="-" onChange={(event) => updateRow(row.id, { price: event.target.value })} /><input value={row.note} onChange={(event) => updateRow(row.id, { note: event.target.value })} /></div>)}
        </div>
      </div>
    </section>
  );
}

function EmptyAnalysis() {
  return <div className="emptyBox"><Play size={22} /><strong>Аналіз ще не запущено</strong><p>Додайте текст або файли й натисніть кнопку “Почати аналіз”.</p></div>;
}

function FileAnalysis({ files }) {
  if (!files?.length) return null;
  return <div className="fileAnalysis"><h3>Аналіз файлів</h3>{files.map((file) => <p key={file.id}><strong>{file.name}</strong><span>{file.analysisNote || "файл додано"}</span></p>)}</div>;
}

function AnalysisSummary({ title, items, empty, kind }) {
  return (
    <div className="analysisBlock">
      <h3>{title}</h3>
      {items.length ? (
        <div className="miniChips">
          {items.slice(0, 10).map((item) => <span className={kind === "warn" ? "chip warn" : "chip ok"} key={item}>{kind === "warn" ? <AlertTriangle size={13} /> : <Check size={13} />}{item}</span>)}
        </div>
      ) : <p className="muted">{empty}</p>}
    </div>
  );
}

function MissingQuestion({ item, answerQuestion }) {
  const question = `Уточніть: ${item.label}?`;
  return (
    <div className={item.severity === "critical" ? "missingQuestion critical" : "missingQuestion"}>
      <div>
        <strong>{item.label}</strong>
        <span>{item.reason}</span>
      </div>
      <div className="optionRow compactOptions">
        {suggestedOptions(item.key).map((option) => <button key={option} onClick={() => answerQuestion(question, option, item.key)}>{option}</button>)}
      </div>
      <InlineAnswer onSave={(answer) => answerQuestion(question, answer, item.key)} />
    </div>
  );
}

function QuestionCard({ item, answerQuestion }) {
  return (
    <div className="question">
      <strong>{item.question}</strong>
      <div className="optionRow">{item.options.map((option) => <button key={option} onClick={() => answerQuestion(item.question, option, item.key)}>{option}</button>)}</div>
      <InlineAnswer onSave={(answer) => answerQuestion(item.question, answer, item.key)} />
    </div>
  );
}

function InlineAnswer({ onSave }) {
  const [value, setValue] = useState("");
  return <div className="inlineAnswer"><input value={value} onChange={(event) => setValue(event.target.value)} placeholder="своя відповідь або коментар" /><button title="Зберегти відповідь" onClick={() => { if (value.trim()) { onSave(value.trim()); setValue(""); } }}><Save size={16} /></button></div>;
}

function AnswerMemory({ answers, matchedMemory, cancelAnswer, restoreAnswer, updateAnswer }) {
  const [editingId, setEditingId] = useState(null);
  const [draft, setDraft] = useState("");
  const items = [...(answers || []), ...(matchedMemory || [])].slice(0, 12);
  if (!items.length) return <p className="muted">Пам'ять наповниться після відповідей на питання.</p>;
  return (
    <div className="history compactHistory">
      {items.map((item) => {
        const canceled = item.status === "canceled";
        const editable = Boolean(item.question);
        return (
          <div key={item.id} className={canceled ? "historyItem canceled" : "historyItem"}>
            <span>{item.question || item.topic}</span>
            {editingId === item.id ? <div className="editLine"><input value={draft} onChange={(event) => setDraft(event.target.value)} /><button onClick={() => { updateAnswer(item.id, draft); setEditingId(null); }}><Check size={14} /></button></div> : <strong>{item.answer}</strong>}
            {editable && <div className="miniActions">
              <button title="Редагувати" onClick={() => { setEditingId(item.id); setDraft(item.answer); }}><Edit3 size={13} /></button>
              {canceled ? <button title="Повернути" onClick={() => restoreAnswer(item.id)}><RotateCcw size={13} /></button> : <button title="Скасувати" onClick={() => cancelAnswer(item.id)}><X size={13} /></button>}
            </div>}
          </div>
        );
      })}
    </div>
  );
}

function ExpertDraftPanel({ draft }) {
  return (
    <div className="panel span12 expertDraft">
      <div className="panelHead">
        <div>
          <h2>Експертна чернетка</h2>
          <p>{draft.expertTitle} · {new Date(draft.generatedAt).toLocaleString("uk-UA")}</p>
        </div>
        <Brain size={20} />
      </div>
      <div className="expertGrid">
        <ExpertList title="Виявлено" items={draft.detected.map((item) => `${item.label}: ${item.value}`)} empty="Поки не виявлено фактів" />
        <ExpertList title="Відсутні дані" items={draft.missing.map((item) => `${item.severity === "critical" ? "Критично: " : ""}${item.label}`)} empty="Критичних відсутніх даних немає" />
        <ExpertList title="Суперечності" items={draft.contradictions.map((item) => item.issue)} empty="Суперечностей не знайдено" />
        <ExpertList title="Питання" items={draft.questions.map((item) => `${item.question} (${item.options.join(" / ")})`)} empty="Питань немає" />
      </div>
    </div>
  );
}

function ExpertList({ title, items, empty }) {
  return (
    <div className="expertBox">
      <h3>{title}</h3>
      {items.length ? <ul>{items.slice(0, 10).map((item) => <li key={item}>{item}</li>)}</ul> : <p className="muted">{empty}</p>}
    </div>
  );
}

function FileDrop({ files, onFiles }) {
  const inputRef = useRef(null);
  return (
    <div className="drop" onDragOver={(event) => event.preventDefault()} onDrop={(event) => { event.preventDefault(); onFiles(event.dataTransfer.files); }}>
      <Upload size={22} />
      <div><strong>Перетягніть файли сюди</strong><p>або відкрийте провідник</p></div>
      <button className="secondary" onClick={() => inputRef.current?.click()}><FolderOpen size={16} />Файли</button>
      <input ref={inputRef} type="file" multiple onChange={(event) => onFiles(event.target.files)} />
      {!!files?.length && <div className="fileList">{files.map((file) => <span key={file.id} title={file.analysisNote}><Files size={14} />{file.name}</span>)}</div>}
    </div>
  );
}

function DropSection({ title, icon: Icon, items, acceptFiles }) {
  return <section className="panel"><div className="panelHead"><div><h2>{title}</h2><p>Тут можна накопичувати файли для майбутнього підключення цін і типових позицій.</p></div><Icon size={22} /></div><FileDrop files={items} onFiles={acceptFiles} /></section>;
}

function ExpertsSection({ experts }) {
  return (
    <section className="grid">
      {experts.map((expert) => (
        <div className="panel span12" key={expert.id}>
          <div className="panelHead">
            <div>
              <h2>{expert.title}</h2>
              <p>{expert.purpose}</p>
            </div>
            <Brain size={22} />
          </div>
          <div className="expertGrid">
            <div className="expertBox">
              <h3>Ланцюжок промптів</h3>
              <ol>{expert.stages.map((stage) => <li key={stage}>{stage}</li>)}</ol>
            </div>
            <div className="expertBox">
              <h3>Чеклист</h3>
              <ul>{expert.checklist.map((item) => <li key={item.key}>{item.critical ? "Критично: " : ""}{item.label}</li>)}</ul>
            </div>
            <div className="expertBox wide">
              <h3>JSON-схема відповіді</h3>
              <pre>{JSON.stringify(expert.schema, null, 2)}</pre>
            </div>
          </div>
        </div>
      ))}
    </section>
  );
}

function Typicals({ typicals, acceptFiles }) {
  return <section className="grid">{TYPICAL_SECTIONS.map((section) => <div className="panel span6" key={section.id}><div className="panelHead"><div><h2>{section.title}</h2><p>{section.subtitle}</p></div><FilePlus2 size={20} /></div><FileDrop files={typicals.filter((item) => item.section === section.id)} onFiles={(files) => acceptFiles(files, `typical:${section.id}`)} /></div>)}</section>;
}

function LibrarySection({ library, acceptFiles, search, setSearch }) {
  const filtered = library.filter((item) => `${item.name} ${item.category}`.toLowerCase().includes(search.toLowerCase()));
  return (
    <section className="panel">
      <div className="panelHead"><div><h2>Бібліотека</h2><p>ПУЕ, ПБЕЕ, ПБЕЕС, ПТЕЕС, ДСТУ, IEC, ДБН, каталоги, фото, відео та інші матеріали.</p></div><BookOpen size={22} /></div>
      <div className="search"><Search size={18} /><input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="пошук по бібліотеці" /></div>
      <FileDrop files={filtered} onFiles={acceptFiles} />
      <div className="categoryGrid">{LIBRARY_CATEGORIES.map((category) => <div className="category" key={category}><strong>{category}</strong><span>{library.filter((item) => item.category === category || item.name.toLowerCase().includes(category.toLowerCase())).length} файлів</span></div>)}</div>
    </section>
  );
}

function MemorySection({ memory }) {
  return (
    <section className="panel">
      <div className="panelHead"><div><h2>Пам'ять навчання</h2><p>Уточнення з відповідей використовуються під час наступних аналізів.</p></div><Brain size={22} /></div>
      <div className="memoryList">{memory.map((item) => <div className="memory" key={item.id}><HelpCircle size={18} /><div><strong>{item.topic}</strong><p>{item.answer}</p><span>{item.sourceProject} · {item.at ? new Date(item.at).toLocaleString("uk-UA") : ""}</span></div></div>)}{!memory.length && <p className="muted">Поки що немає збережених відповідей.</p>}</div>
    </section>
  );
}

createRoot(document.getElementById("root")).render(<App />);
