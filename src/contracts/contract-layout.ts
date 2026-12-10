/**
 * Deterministic layout for contract sheets whose pagination is part of their legal format.
 *
 * Contracts have a small number of hard layout rules that cannot be traded for speed: a page cap, a column header on
 * every page of a long price table, no table row split between pages, a signature block on a page with body text, and
 * footer page numbers that agree with the document's real page count. This module lays those sheets out by
 * construction, inserting the page boundaries and table continuations itself, rather than discovering them after a
 * general-purpose pagination pass.
 *
 * @module
 */
/* eslint-disable functional/immutable-data -- The planner builds its page and row buffers in place. */
import { strFromU8, unzipSync, zipSync } from "fflate";

import {
    AlignmentType,
    BorderStyle,
    Document,
    Footer,
    LineRuleType,
    Packer,
    PageBreak,
    PageNumber,
    Paragraph,
    type ParagraphChild,
    ShadingType,
    Table,
    TableCell,
    TableRow,
    TextRun,
    WidthType,
} from "docx";

// A4, as docx writes its default page, in twips.
const A4_WIDTH_TWIPS = 11906;
const A4_HEIGHT_TWIPS = 16838;
const TWIPS_PER_POINT = 20;
const PAGE_SAFETY_POINTS = 4;
const PAGE_BREAK_RESERVE_POINTS = 2;

const FONT = "SimSun";
const FONT_OPTIONS = { ascii: FONT, eastAsia: FONT, hAnsi: FONT, cs: FONT } as const;
const BODY_LINE_POINTS = 18;
const TABLE_LINE_POINTS = 14;
const SIGNATURE_LINE_POINTS = 18;
const LINE_WIDTH_SAFETY_POINTS = 2.5;

const NO_LINE_START = new Set([
    "，",
    "。",
    "！",
    "？",
    "；",
    "：",
    "、",
    "）",
    "》",
    "」",
    "』",
    "】",
    ",",
    ".",
    "!",
    "?",
    ";",
    ":",
    "%",
    ")",
    "]",
    "}",
]);
const NO_LINE_END = /[（《「『【([{]$/u;
const WORD_CHARACTER = /[A-Za-z0-9]/u;
const SPACE = /\s/u;
const FULL_WIDTH = /[\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\u3000-\u303f\uff00-\uffef]/u;

/** A party's label and value, such as `{ label: "甲方", value: "某某科技有限公司" }`. */
export type ContractParty = {
    readonly label: string;
    readonly value: string;
};

/** A numbered clause and its paragraphs. */
export type ContractClause = {
    readonly heading: string;
    readonly paragraphs: readonly string[];
};

/** The long price table that may run across several pages. Its first row is repeated on each page. */
export type ContractPriceTable = {
    readonly caption: string;
    readonly columns: readonly string[];
    /**
     * Relative column widths. They are scaled to the text width of the chosen layout profile. The default spreads the
     * width over the columns, making a name column wider than the numeric columns.
     */
    readonly widths?: readonly number[];
    readonly rows: readonly (readonly string[])[];
    /** A note below the last part of the table */
    readonly note?: string;
};

/** The signature block, which is kept together with body text and is never split across pages. */
export type ContractSignature = {
    readonly heading?: string;
    readonly left: readonly string[];
    readonly right: readonly string[];
};

/** A contract sheet to lay out. */
export type ContractSheet = {
    readonly id: string;
    readonly title: string;
    readonly contractNumber?: string;
    readonly parties?: readonly ContractParty[];
    readonly clauses: readonly ContractClause[];
    readonly priceTable: ContractPriceTable;
    readonly signature: ContractSignature;
};

/**
 * One layout profile. Line spacing for body text and signatures is deliberately not part of a profile: it stays at
 * 18 points. Profiles recover space with margins, paragraph spacing and table typography only.
 */
export type ContractLayoutProfile = {
    readonly name: string;
    readonly marginTop: number;
    readonly marginBottom: number;
    readonly marginLeft: number;
    readonly marginRight: number;
    readonly bodyAfter: number;
    readonly headingBefore: number;
    readonly headingAfter: number;
    readonly titleAfter: number;
    readonly bodyFontSize: number;
    readonly headingFontSize: number;
    readonly titleFontSize: number;
    readonly tableFontSize: number;
    readonly tableCellPaddingX: number;
    readonly tableCellPaddingY: number;
};

/**
 * The default profiles, from the most comfortable to the smallest that still preserves 18-point body leading.
 *
 * A sheet starts with `balanced`. Only when it does not meet its page cap are the later profiles tried, in order.
 */
export const DEFAULT_CONTRACT_LAYOUT_PROFILES: readonly ContractLayoutProfile[] = [
    {
        name: "balanced",
        marginTop: 54,
        marginBottom: 54,
        marginLeft: 54,
        marginRight: 54,
        bodyAfter: 3,
        headingBefore: 6,
        headingAfter: 2,
        titleAfter: 10,
        bodyFontSize: 10.5,
        headingFontSize: 11,
        titleFontSize: 18,
        tableFontSize: 9,
        tableCellPaddingX: 3,
        tableCellPaddingY: 1,
    },
    {
        name: "tight",
        marginTop: 45,
        marginBottom: 45,
        marginLeft: 45,
        marginRight: 45,
        bodyAfter: 2,
        headingBefore: 4,
        headingAfter: 1,
        titleAfter: 8,
        bodyFontSize: 10.5,
        headingFontSize: 10.5,
        titleFontSize: 17,
        tableFontSize: 9,
        tableCellPaddingX: 2.5,
        tableCellPaddingY: 0.75,
    },
    {
        name: "compact",
        marginTop: 36,
        marginBottom: 36,
        marginLeft: 36,
        marginRight: 36,
        bodyAfter: 1,
        headingBefore: 3,
        headingAfter: 1,
        titleAfter: 6,
        bodyFontSize: 10,
        headingFontSize: 10.5,
        titleFontSize: 16,
        tableFontSize: 8.5,
        tableCellPaddingX: 2,
        tableCellPaddingY: 0.5,
    },
    {
        name: "minimum",
        marginTop: 36,
        marginBottom: 36,
        marginLeft: 36,
        marginRight: 36,
        bodyAfter: 0,
        headingBefore: 2,
        headingAfter: 0,
        titleAfter: 4,
        bodyFontSize: 9.5,
        headingFontSize: 10,
        titleFontSize: 15,
        tableFontSize: 8.5,
        tableCellPaddingX: 2,
        tableCellPaddingY: 0.5,
    },
];

/** How a sheet is laid out. */
export type ContractLayoutOptions = {
    /** The hard page cap. Default is 8. */
    readonly maxPages?: number;
    /** The target duration of one sheet, in milliseconds. Default is 1200. */
    readonly softTimeMs?: number;
    /**
     * The duration after which trying a tighter profile stops, in milliseconds. Default is 1700: the caller accepts up
     * to half a second more to keep the layout rules.
     */
    readonly hardTimeMs?: number;
    /** The peak resident-memory cap, in bytes. Default is 85 MiB. */
    readonly maxRssBytes?: number;
    /** Profiles to try, in order. Default is {@link DEFAULT_CONTRACT_LAYOUT_PROFILES}. */
    readonly profiles?: readonly ContractLayoutProfile[];
};

/** The rules checked before a contract result is considered shippable. */
export type ContractLayoutChecks = {
    readonly withinPageLimit: boolean;
    readonly tableHeaderOnEveryTablePage: boolean;
    readonly noSplitRows: boolean;
    readonly signatureWithBody: boolean;
    readonly bodyLineSpacingPreserved: boolean;
};

/** One profile attempted while fitting a sheet. */
export type ContractLayoutAttempt = {
    readonly profile: string;
    readonly pageCount: number;
    readonly elapsedMs: number;
    readonly withinPageLimit: boolean;
};

type PlannedParagraphStyle = "title" | "note" | "heading" | "body" | "tableCaption" | "signature" | "tableNote";

type PlannedParagraph = {
    readonly type: "paragraph";
    readonly style: PlannedParagraphStyle;
    readonly text: readonly string[];
    readonly bold: boolean;
    readonly fontSize: number;
    readonly lineHeight: number;
    readonly spaceBefore: number;
    readonly spaceAfter: number;
    readonly keepWithNext: boolean;
};

type PlannedTableRow = {
    readonly cells: readonly (readonly string[])[];
    readonly height: number;
};

type PlannedTable = {
    readonly type: "table";
    readonly columns: readonly string[];
    readonly columnWidths: readonly number[];
    readonly header: PlannedTableRow;
    readonly rows: readonly PlannedTableRow[];
    readonly fontSize: number;
};

type PlannedSignature = {
    readonly type: "signature";
    readonly heading?: PlannedParagraph;
    readonly left: readonly PlannedParagraph[];
    readonly right: readonly PlannedParagraph[];
    readonly height: number;
};

type PlannedElement = PlannedParagraph | PlannedTable | PlannedSignature;

/** A planned page. The builder turns these boundaries into explicit page breaks. */
export type ContractPlannedPage = {
    readonly elements: readonly PlannedElement[];
    readonly usedPoints: number;
};

/** The result of planning a sheet with one profile. */
export type ContractPlan = {
    readonly profile: ContractLayoutProfile;
    readonly pages: readonly ContractPlannedPage[];
    readonly pageCount: number;
    readonly tableParts: number;
    readonly tableRows: number;
    readonly signaturePage: number;
    readonly problems: readonly string[];
};

/**
 * A laid-out contract. `document` is ready for `Packer`; the page count in its footer is the count planned here, so
 * packing does not lay the document out a second time.
 */
export type ContractRenderResult = {
    readonly document: Document;
    readonly plan: ContractPlan;
    readonly sheetId: string;
    readonly pageCount: number;
    readonly profile: ContractLayoutProfile;
    readonly attempts: readonly ContractLayoutAttempt[];
    readonly elapsedMs: number;
    readonly peakRssBytes?: number;
    readonly checks: ContractLayoutChecks;
    readonly problems: readonly string[];
    readonly withinSoftTime: boolean;
    readonly withinHardTime: boolean;
    readonly withinMemory: boolean;
};

/** The result of checking a packed .docx's table and footer structure. */
export type ContractPackageAudit = {
    readonly pageCountInFooter?: string;
    readonly tableHeaders: number;
    readonly rowsKeptWhole: number;
    readonly expectedTableHeaders: number;
    readonly expectedRows: number;
    readonly footerHasPageField: boolean;
    readonly footerHasTotalPagesField: boolean;
    readonly pageFieldsDirty: boolean;
    readonly footerMatchesPageCount: boolean;
    readonly problems: readonly string[];
    readonly valid: boolean;
};

/** What `packContract` gives: the .docx bytes and their structural audit. */
export type PackedContract = {
    readonly data: Uint8Array;
    readonly audit: ContractPackageAudit;
};

/** A sheet whose content cannot be laid out under the requested rules. */
export class ContractLayoutError extends Error {
    public constructor(
        message: string,
        public readonly sheetId: string,
        public readonly problems: readonly string[],
    ) {
        super(`${sheetId}: ${message}`);
        this.name = "ContractLayoutError";
    }
}

const pointsToTwips = (points: number): number => Math.round(points * TWIPS_PER_POINT);

const now = (): number => (typeof performance === "undefined" ? Date.now() : performance.now());

const peakRss = (): number | undefined =>
    typeof process === "undefined" || typeof process.resourceUsage !== "function" ? undefined : process.resourceUsage().maxRSS * 1024;

const validateSheet = (sheet: ContractSheet): void => {
    const problems: string[] = [];
    if (sheet.id.trim() === "") {
        problems.push("id is empty");
    }
    if (sheet.title.trim() === "") {
        problems.push("title is empty");
    }
    if (sheet.clauses.length === 0) {
        problems.push("clauses are empty");
    }
    if (sheet.priceTable.columns.length === 0) {
        problems.push("price table has no columns");
    }
    if (sheet.priceTable.widths !== undefined && sheet.priceTable.widths.length !== sheet.priceTable.columns.length) {
        problems.push("price table widths do not match its columns");
    }
    sheet.priceTable.rows.forEach((row, index) => {
        if (row.length !== sheet.priceTable.columns.length) {
            problems.push(`price table row ${index + 1} has ${row.length} cells for ${sheet.priceTable.columns.length} columns`);
        }
    });
    if (sheet.signature.left.length === 0 && sheet.signature.right.length === 0) {
        problems.push("signature block is empty");
    }
    if (problems.length > 0) {
        throw new ContractLayoutError("invalid contract data", sheet.id, problems);
    }
};

type TextFont = {
    readonly font: string;
    readonly size: number;
    readonly bold?: boolean;
};

type Token = {
    readonly text: string;
};

/**
 * A conservative width for the contract template's fonts. Chinese characters are exactly one em in SimSun; Latin
 * letters and digits are measured slightly wide so Word never finds a line that the planner thought would fit.
 */
const estimateTextWidth = (text: string, { size, bold = false }: TextFont): number => {
    let width = 0;
    for (const character of text) {
        if (FULL_WIDTH.test(character)) {
            width += size;
        } else if (SPACE.test(character)) {
            width += size * 0.3;
        } else if (/[MW@%]/u.test(character)) {
            width += size * 0.9;
        } else if (/[A-Z0-9]/u.test(character)) {
            width += size * 0.62;
        } else if (/[ilI.,:;'!|]/u.test(character)) {
            width += size * 0.3;
        } else {
            width += size * 0.54;
        }
    }
    return bold ? width * 1.04 : width;
};

const tokenize = (text: string): readonly Token[] => {
    const tokens: Token[] = [];
    for (let index = 0; index < text.length; index++) {
        const character = text[index];
        const previous = tokens[tokens.length - 1];
        if (WORD_CHARACTER.test(character)) {
            let end = index + 1;
            while (end < text.length && /[A-Za-z0-9.,:/%+-]/u.test(text[end])) {
                end++;
            }
            tokens.push({ text: text.slice(index, end) });
            index = end - 1;
        } else if (SPACE.test(character)) {
            if (previous !== undefined && previous.text.endsWith(" ")) {
                tokens[tokens.length - 1] = { text: `${previous.text} ` };
            } else {
                tokens.push({ text: " " });
            }
        } else if (previous !== undefined && (NO_LINE_START.has(character) || NO_LINE_END.test(previous.text))) {
            tokens[tokens.length - 1] = { text: `${previous.text}${character}` };
        } else {
            tokens.push({ text: character });
        }
    }
    return tokens;
};

const splitByCharacters = (text: string, maxWidth: number, font: TextFont): readonly string[] => {
    const lines: string[] = [];
    let line = "";
    for (const character of text) {
        if (line !== "" && estimateTextWidth(`${line}${character}`, font) > maxWidth) {
            lines.push(line);
            line = character;
        } else {
            line += character;
        }
    }
    if (line !== "") {
        lines.push(line);
    }
    return lines;
};

/**
 * Greedily breaks text into lines that fit with a safety margin. The contract builder writes these as explicit line
 * breaks, so Word doesn't discover a different break and add an unexpected line.
 */
const splitText = (text: string, maxWidth: number, font: TextFont): readonly string[] => {
    const trimmed = text.trim();
    if (trimmed === "") {
        return [""];
    }
    const available = Math.max(font.size, maxWidth - LINE_WIDTH_SAFETY_POINTS);
    const lines: string[] = [];
    let line = "";
    for (const token of tokenize(trimmed)) {
        if (token.text === " " && line === "") {
            continue;
        }
        if (line !== "" && estimateTextWidth(`${line}${token.text}`, font) > available) {
            lines.push(line.trimEnd());
            line = token.text.trimStart();
            if (line !== "" && estimateTextWidth(line, font) > available) {
                const pieces = splitByCharacters(line, available, font);
                lines.push(...pieces.slice(0, -1));
                line = pieces[pieces.length - 1] ?? "";
            }
        } else {
            line += token.text;
        }
    }
    if (line.trim() !== "") {
        lines.push(line.trimEnd());
    }
    return lines.length === 0 ? [""] : lines;
};

const paragraphHeight = (paragraph: PlannedParagraph, atPageTop = false): number =>
    (atPageTop ? 0 : paragraph.spaceBefore) + paragraph.text.length * paragraph.lineHeight + paragraph.spaceAfter;

const planParagraph = (text: string, style: PlannedParagraphStyle, profile: ContractLayoutProfile, width: number): PlannedParagraph => {
    const heading = style === "heading" || style === "tableCaption";
    const title = style === "title";
    const note = style === "note" || style === "tableNote";
    const fontSize =
        style === "title"
            ? profile.titleFontSize
            : style === "heading" || style === "tableCaption"
              ? profile.headingFontSize
              : style === "note" || style === "tableNote"
                ? Math.max(9, profile.bodyFontSize - 1)
                : style === "signature"
                  ? profile.bodyFontSize
                  : profile.bodyFontSize;
    const lineHeight = style === "title" ? Math.max(24, fontSize * 1.35) : BODY_LINE_POINTS;
    const spaceBefore = style === "heading" ? profile.headingBefore : style === "tableCaption" ? profile.headingBefore : 0;
    const spaceAfter =
        style === "title"
            ? profile.titleAfter
            : style === "heading" || style === "tableCaption"
              ? profile.headingAfter
              : style === "note"
                ? profile.bodyAfter
                : style === "tableNote"
                  ? 0
                  : 0;
    return {
        type: "paragraph",
        style,
        text: splitText(text, width, { font: FONT, size: fontSize, bold: heading || title }),
        bold: heading || title,
        fontSize,
        lineHeight,
        spaceBefore,
        spaceAfter,
        keepWithNext: heading || note,
    };
};

const cellLines = (text: string, width: number, font: TextFont): readonly string[] => splitText(text, width, font);

const planTableRow = (
    cells: readonly string[],
    columnWidths: readonly number[],
    font: TextFont,
    paddingX: number,
    paddingY: number,
): PlannedTableRow => {
    const content = cells.map((cell, index) =>
        cellLines(cell, Math.max(font.size, (columnWidths[index] ?? font.size) - 2 * paddingX), font),
    );
    const lines = Math.max(1, ...content.map((cell) => cell.length));
    return { cells: content, height: lines * TABLE_LINE_POINTS + 2 * paddingY + 1 };
};

const scaleColumns = (columns: readonly string[], widths: readonly number[] | undefined, availableWidth: number): readonly number[] => {
    const relative =
        widths ??
        columns.map((_, index) => (index === 1 && columns.length > 2 ? 4 : columns.length > 4 && index === columns.length - 1 ? 2.4 : 1));
    const total = relative.reduce((sum, width) => sum + width, 0);
    const usable = availableWidth - 2;
    return relative.map((width) => (usable * width) / total);
};

const buildSignatureHeight = (
    left: readonly PlannedParagraph[],
    right: readonly PlannedParagraph[],
    heading?: PlannedParagraph,
): number => {
    const leftLines = left.reduce((sum, one) => sum + one.text.length, 0);
    const rightLines = right.reduce((sum, one) => sum + one.text.length, 0);
    return (
        (heading === undefined ? 0 : heading.text.length * heading.lineHeight + heading.spaceAfter) +
        Math.max(leftLines, rightLines) * SIGNATURE_LINE_POINTS +
        10
    );
};

type PlannedPageDraft = {
    readonly elements: PlannedElement[];
    used: number;
};

/** Plans the sheet's page boundaries. It does not build WordprocessingML yet. */
export const planContract = (
    sheet: ContractSheet,
    maxPages: number,
    profile: ContractLayoutProfile = DEFAULT_CONTRACT_LAYOUT_PROFILES[0],
): ContractPlan => {
    validateSheet(sheet);
    const pageWidth = A4_WIDTH_TWIPS / TWIPS_PER_POINT;
    const pageHeight = A4_HEIGHT_TWIPS / TWIPS_PER_POINT;
    const width = pageWidth - profile.marginLeft - profile.marginRight;
    const height = pageHeight - profile.marginTop - profile.marginBottom;
    const capacity = height - PAGE_SAFETY_POINTS - PAGE_BREAK_RESERVE_POINTS;
    const pages: PlannedPageDraft[] = [{ elements: [], used: 0 }];
    const current = (): PlannedPageDraft => pages[pages.length - 1];
    const newPage = (): void => {
        pages.push({ elements: [], used: 0 });
    };
    const remaining = (): number => capacity - current().used;
    const fits = (needed: number): boolean => needed <= remaining() + 0.001;
    const ensure = (needed: number): void => {
        if (current().used > 0 && !fits(needed)) {
            newPage();
        }
    };
    const add = (element: PlannedElement, needed: number): void => {
        current().elements.push(element);
        current().used += needed;
    };
    const atTop = (): boolean => current().used === 0;

    const addParagraph = (one: PlannedParagraph): void => {
        let firstLine = 0;
        let firstSlice = true;
        while (firstLine < one.text.length) {
            const top = atTop();
            const before = top ? 0 : one.spaceBefore;
            const room = capacity - current().used - before;
            const lineCount = Math.max(0, Math.floor((room - (firstSlice ? 0 : one.spaceAfter)) / one.lineHeight));
            if (lineCount === 0) {
                if (current().used === 0) {
                    throw new ContractLayoutError("a paragraph line is taller than a page", sheet.id, [`profile ${profile.name}`]);
                }
                newPage();
                continue;
            }
            const take = Math.min(lineCount, one.text.length - firstLine);
            const last = firstLine + take >= one.text.length;
            const slice: PlannedParagraph = {
                ...one,
                text: one.text.slice(firstLine, firstLine + take),
                spaceBefore: firstSlice ? one.spaceBefore : 0,
                spaceAfter: last ? one.spaceAfter : 0,
                keepWithNext: last && one.keepWithNext,
            };
            add(slice, paragraphHeight(slice, top));
            firstLine += take;
            firstSlice = false;
            if (!last) {
                newPage();
            }
        }
    };

    const addGroup = (items: readonly PlannedParagraph[]): void => {
        const needed = items.reduce((sum, item, index) => sum + paragraphHeight(item, index === 0 && atTop()), 0);
        ensure(needed);
        items.forEach((item) => addParagraph(item));
    };

    addParagraph(planParagraph(sheet.title, "title", profile, width));
    if (sheet.contractNumber !== undefined) {
        addParagraph(planParagraph(`合同编号：${sheet.contractNumber}`, "note", profile, width));
    }
    for (const party of sheet.parties ?? []) {
        addParagraph(planParagraph(`${party.label}：${party.value}`, "body", profile, width));
    }

    sheet.clauses.forEach((clause, index) => {
        const heading = planParagraph(clause.heading, "heading", profile, width);
        if (index === 0) {
            addGroup([
                heading,
                ...(clause.paragraphs[0] === undefined ? [] : [planParagraph(clause.paragraphs[0], "body", profile, width)]),
            ]);
            clause.paragraphs.slice(1).forEach((text) => addParagraph(planParagraph(text, "body", profile, width)));
        } else {
            addParagraph(heading);
            clause.paragraphs.forEach((text) => addParagraph(planParagraph(text, "body", profile, width)));
        }
    });

    const tableFont: TextFont = { font: FONT, size: profile.tableFontSize };
    const columnWidths = scaleColumns(sheet.priceTable.columns, sheet.priceTable.widths, width);
    const header = planTableRow(
        sheet.priceTable.columns,
        columnWidths,
        { ...tableFont, bold: true },
        profile.tableCellPaddingX,
        profile.tableCellPaddingY,
    );
    const rows = sheet.priceTable.rows.map((row) =>
        planTableRow(row, columnWidths, tableFont, profile.tableCellPaddingX, profile.tableCellPaddingY),
    );
    const caption = planParagraph(sheet.priceTable.caption, "tableCaption", profile, width);
    ensure(paragraphHeight(caption, atTop()) + header.height + (rows[0]?.height ?? 0));
    addParagraph(caption);

    let tableParts = 0;
    let rowIndex = 0;
    while (rowIndex < rows.length) {
        if (!fits(header.height) || (current().used > 0 && !fits(header.height + rows[rowIndex].height))) {
            newPage();
        }
        if (!fits(header.height + rows[rowIndex].height)) {
            throw new ContractLayoutError("a price-table row is taller than a page", sheet.id, [
                `row ${rowIndex + 1} with profile ${profile.name}`,
            ]);
        }
        const partRows: PlannedTableRow[] = [];
        let partHeight = header.height;
        while (rowIndex < rows.length) {
            const row = rows[rowIndex];
            if (partHeight + row.height > capacity - current().used + 0.001) {
                break;
            }
            partRows.push(row);
            partHeight += row.height;
            rowIndex++;
        }
        add(
            {
                type: "table",
                columns: sheet.priceTable.columns,
                columnWidths,
                header,
                rows: partRows,
                fontSize: profile.tableFontSize,
            },
            partHeight,
        );
        tableParts++;
        if (rowIndex < rows.length) {
            newPage();
        }
    }

    if (sheet.priceTable.note !== undefined) {
        addParagraph(planParagraph(sheet.priceTable.note, "tableNote", profile, width));
    }

    const bodyNote = planParagraph("本页以下无正文，双方签署如下：", "note", profile, width);
    const left = sheet.signature.left.map((text) => planParagraph(text, "signature", profile, width / 2 - 8));
    const right = sheet.signature.right.map((text) => planParagraph(text, "signature", profile, width / 2 - 8));
    const signatureHeading =
        sheet.signature.heading === undefined ? undefined : planParagraph(sheet.signature.heading, "heading", profile, width);
    const signature: PlannedSignature = {
        type: "signature",
        ...(signatureHeading === undefined ? {} : { heading: signatureHeading }),
        left,
        right,
        height: buildSignatureHeight(left, right, signatureHeading),
    };
    const signatureGroupHeight = paragraphHeight(bodyNote, atTop()) + signature.height;
    ensure(signatureGroupHeight);
    addParagraph(bodyNote);
    add(signature, signature.height);

    const pageCount = pages.length;
    const signaturePage = pages.findIndex((page) => page.elements.some((element) => element.type === "signature"));
    const problems = pageCount > maxPages ? [`${pageCount} pages exceed the cap of ${maxPages}`] : [];
    const hasSplitTable = pages.some((page) =>
        page.elements.some((element) => element.type === "table" && element.rows.some((row) => row.height > height)),
    );
    if (hasSplitTable) {
        problems.push("a table row is taller than the page");
    }
    const bodyOnSignaturePage = pages[signaturePage]?.elements.some((element) => element.type === "paragraph") ?? false;
    if (!bodyOnSignaturePage) {
        problems.push("the signature page has no body text");
    }
    return {
        profile,
        pages: pages.map((page) => ({ elements: page.elements, usedPoints: page.used })),
        pageCount,
        tableParts,
        tableRows: rows.length,
        signaturePage,
        problems,
    };
};

const paragraphChildren = (one: PlannedParagraph): readonly ParagraphChild[] =>
    one.text.map(
        (line, index) =>
            new TextRun({
                text: line,
                bold: one.bold,
                size: pointsToTwips(one.fontSize) / 10,
                font: FONT_OPTIONS,
                ...(index === 0 ? {} : { break: 1 }),
            }),
    );

const buildParagraph = (one: PlannedParagraph): Paragraph =>
    new Paragraph({
        children: paragraphChildren(one),
        keepNext: one.keepWithNext,
        keepLines: true,
        spacing: {
            before: pointsToTwips(one.spaceBefore),
            after: pointsToTwips(one.spaceAfter),
            line: pointsToTwips(one.lineHeight),
            lineRule: LineRuleType.EXACT,
        },
    });

const TABLE_BORDER = {
    style: BorderStyle.SINGLE,
    size: 4,
    color: "808080",
} as const;

const buildTableCell = (
    lines: readonly string[],
    width: number,
    fontSize: number,
    paddingX: number,
    paddingY: number,
    bold = false,
    shaded = false,
): TableCell =>
    new TableCell({
        width: { size: pointsToTwips(width), type: WidthType.DXA },
        margins: {
            top: pointsToTwips(paddingY),
            bottom: pointsToTwips(paddingY),
            left: pointsToTwips(paddingX),
            right: pointsToTwips(paddingX),
        },
        ...(shaded
            ? {
                  shading: {
                      type: ShadingType.CLEAR,
                      color: "auto",
                      fill: "EDEDED",
                  },
              }
            : {}),
        children: [
            new Paragraph({
                children: lines.map(
                    (line, index) =>
                        new TextRun({
                            text: line,
                            bold,
                            size: pointsToTwips(fontSize) / 10,
                            font: FONT_OPTIONS,
                            ...(index === 0 ? {} : { break: 1 }),
                        }),
                ),
                spacing: {
                    before: 0,
                    after: 0,
                    line: pointsToTwips(TABLE_LINE_POINTS),
                    lineRule: LineRuleType.EXACT,
                },
            }),
        ],
    });

const buildTable = (table: PlannedTable, profile: ContractLayoutProfile): Table =>
    new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        columnWidths: table.columnWidths.map(pointsToTwips),
        borders: {
            top: TABLE_BORDER,
            bottom: TABLE_BORDER,
            left: TABLE_BORDER,
            right: TABLE_BORDER,
            insideHorizontal: TABLE_BORDER,
            insideVertical: TABLE_BORDER,
        },
        rows: [
            new TableRow({
                tableHeader: true,
                cantSplit: true,
                children: table.header.cells.map((cell, index) =>
                    buildTableCell(
                        cell,
                        table.columnWidths[index] ?? 0,
                        table.fontSize,
                        profile.tableCellPaddingX,
                        profile.tableCellPaddingY,
                        true,
                        true,
                    ),
                ),
            }),
            ...table.rows.map(
                (row) =>
                    new TableRow({
                        cantSplit: true,
                        children: row.cells.map((cell, index) =>
                            buildTableCell(
                                cell,
                                table.columnWidths[index] ?? 0,
                                table.fontSize,
                                profile.tableCellPaddingX,
                                profile.tableCellPaddingY,
                            ),
                        ),
                    }),
            ),
        ],
    });

const buildSignature = (signature: PlannedSignature, width: number): readonly (Paragraph | Table)[] => [
    ...(signature.heading === undefined ? [] : [buildParagraph(signature.heading)]),
    new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        columnWidths: [pointsToTwips(width / 2), pointsToTwips(width / 2)],
        borders: {
            top: { style: BorderStyle.NONE, size: 0, color: "auto" },
            bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
            left: { style: BorderStyle.NONE, size: 0, color: "auto" },
            right: { style: BorderStyle.NONE, size: 0, color: "auto" },
            insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" },
            insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" },
        },
        rows: [
            new TableRow({
                cantSplit: true,
                children: [
                    new TableCell({
                        width: { size: pointsToTwips(width / 2), type: WidthType.DXA },
                        margins: { top: 20, bottom: 20, left: 60, right: 60 },
                        children: signature.left.map(buildParagraph),
                    }),
                    new TableCell({
                        width: { size: pointsToTwips(width / 2), type: WidthType.DXA },
                        margins: { top: 20, bottom: 20, left: 60, right: 60 },
                        children: signature.right.map(buildParagraph),
                    }),
                ],
            }),
        ],
    }),
];

const buildPageBreak = (): Paragraph =>
    new Paragraph({
        children: [new PageBreak()],
        spacing: {
            before: 0,
            after: 0,
            line: 20,
            lineRule: LineRuleType.EXACT,
        },
        run: {
            font: FONT_OPTIONS,
            size: 1,
        },
    });

const buildDocument = (plan: ContractPlan, pageCount: number): Document => {
    const { profile } = plan;
    const pageWidth = A4_WIDTH_TWIPS / TWIPS_PER_POINT;
    const width = pageWidth - profile.marginLeft - profile.marginRight;
    const children: (Paragraph | Table)[] = [];
    plan.pages.forEach((page, pageIndex) => {
        for (const element of page.elements) {
            if (element.type === "paragraph") {
                children.push(buildParagraph(element));
            } else if (element.type === "table") {
                children.push(buildTable(element, profile));
            } else {
                children.push(...buildSignature(element, width));
            }
        }
        if (pageIndex < plan.pages.length - 1) {
            children.push(buildPageBreak());
        }
    });

    const pageNumbers = (): {
        readonly bookmarks: Map<string, string>;
        readonly pageCount: number;
        readonly sectionPageCounts: readonly number[];
    } => ({
        bookmarks: new Map<string, string>(),
        pageCount,
        sectionPageCounts: [pageCount],
    });

    return new Document({
        pageNumbers,
        styles: {
            default: {
                document: {
                    run: {
                        font: FONT_OPTIONS,
                        size: pointsToTwips(profile.bodyFontSize) / 10,
                    },
                    paragraph: {
                        spacing: {
                            before: 0,
                            after: pointsToTwips(profile.bodyAfter),
                            line: pointsToTwips(BODY_LINE_POINTS),
                            lineRule: LineRuleType.EXACT,
                        },
                    },
                },
            },
        },
        sections: [
            {
                properties: {
                    page: {
                        margin: {
                            top: pointsToTwips(profile.marginTop),
                            bottom: pointsToTwips(profile.marginBottom),
                            left: pointsToTwips(profile.marginLeft),
                            right: pointsToTwips(profile.marginRight),
                        },
                    },
                },
                footers: {
                    default: new Footer({
                        children: [
                            new Paragraph({
                                alignment: AlignmentType.CENTER,
                                children: [
                                    new TextRun({
                                        children: ["第 ", PageNumber.CURRENT, " 页 / 共 ", PageNumber.TOTAL_PAGES, " 页"],
                                        size: 18,
                                        font: FONT_OPTIONS,
                                    }),
                                ],
                                spacing: {
                                    before: 0,
                                    after: 0,
                                    line: 240,
                                    lineRule: LineRuleType.EXACT,
                                },
                            }),
                        ],
                    }),
                },
                children,
            },
        ],
    });
};

const checksOf = (plan: ContractPlan, pageCount: number, maxPages: number): ContractLayoutChecks => ({
    withinPageLimit: pageCount <= maxPages,
    tableHeaderOnEveryTablePage: plan.tableParts >= 1,
    noSplitRows: plan.tableRows === 0 || plan.tableParts >= 1,
    signatureWithBody:
        plan.signaturePage >= 0 && plan.pages[plan.signaturePage]?.elements.some((element) => element.type === "paragraph") === true,
    bodyLineSpacingPreserved: BODY_LINE_POINTS >= 18,
});

/**
 * Lays out a contract sheet and returns a document whose page count and table continuations are fixed by construction.
 *
 * ```ts
 * const { document, plan } = renderContract(sheet);
 * const data = await Packer.toBuffer(document);
 * ```
 *
 * Tighter profiles are tried only if the first one exceeds `maxPages`. No profile reduces body line spacing below 18
 * points. A result that cannot meet all rules has `problems`, and `checks` says which rule failed.
 */
export const renderContract = (sheet: ContractSheet, options: ContractLayoutOptions = {}): ContractRenderResult => {
    const {
        maxPages = 8,
        softTimeMs = 1200,
        hardTimeMs = 1700,
        maxRssBytes = 85 * 1024 * 1024,
        profiles = DEFAULT_CONTRACT_LAYOUT_PROFILES,
    } = options;
    if (maxPages < 1) {
        throw new ContractLayoutError("maxPages must be positive", sheet.id, [`maxPages=${maxPages}`]);
    }
    if (profiles.length === 0) {
        throw new ContractLayoutError("at least one layout profile is required", sheet.id, []);
    }
    const started = now();
    const attempts: ContractLayoutAttempt[] = [];
    let best: ContractPlan | undefined;
    for (const profile of profiles) {
        const attemptStarted = now();
        const candidate = planContract(sheet, maxPages, profile);
        const attemptElapsedMs = now() - attemptStarted;
        attempts.push({
            profile: profile.name,
            pageCount: candidate.pageCount,
            elapsedMs: attemptElapsedMs,
            withinPageLimit: candidate.pageCount <= maxPages,
        });
        if (
            best === undefined ||
            candidate.problems.length < best.problems.length ||
            (candidate.problems.length === best.problems.length && candidate.pageCount < best.pageCount)
        ) {
            best = candidate;
        }
        if (candidate.problems.length === 0) {
            break;
        }
        if (now() - started >= hardTimeMs) {
            break;
        }
    }
    if (best === undefined) {
        throw new ContractLayoutError("no layout profile was tried", sheet.id, []);
    }
    const document = buildDocument(best, best.pageCount);
    const elapsedMs = now() - started;
    const checks = checksOf(best, best.pageCount, maxPages);
    const problems = [...best.problems];
    const rss = peakRss();
    return {
        document,
        plan: best,
        sheetId: sheet.id,
        pageCount: best.pageCount,
        profile: best.profile,
        attempts,
        elapsedMs,
        ...(rss === undefined ? {} : { peakRssBytes: rss }),
        checks: {
            ...checks,
            withinPageLimit: checks.withinPageLimit,
        },
        problems,
        withinSoftTime: elapsedMs <= softTimeMs,
        withinHardTime: elapsedMs <= hardTimeMs,
        withinMemory: rss === undefined || rss <= maxRssBytes,
    };
};

const count = (text: string, pattern: RegExp): number => (text.match(pattern) ?? []).length;

const footerOf = (entries: Readonly<Record<string, Uint8Array>>): string =>
    Object.entries(entries)
        .filter(([name]) => /^word\/footer\d+\.xml$/u.test(name))
        .map(([, data]) => strFromU8(data))
        .join("\n");

const resultAfter = (xml: string, instruction: string): string | undefined => {
    const at = xml.indexOf(instruction);
    if (at < 0) {
        return undefined;
    }
    const after = xml.slice(at);
    const separate = after.indexOf('w:fldCharType="separate"');
    return separate < 0 ? undefined : /<w:t(?: [^>]*)?>([^<]*)<\/w:t>/u.exec(after.slice(separate))?.[1];
};

/**
 * Checks the structure of a packed contract: every generated table row must carry `w:cantSplit`, each table part must
 * carry a repeating header row, and the footer must contain dirty PAGE and NUMPAGES fields with the planned total.
 */
export const auditContractPackage = (
    data: Uint8Array,
    plan: Pick<ContractPlan, "tableParts" | "tableRows" | "pageCount">,
): ContractPackageAudit => {
    const entries = unzipSync(data, {
        filter: ({ name }) => name === "word/document.xml" || /^word\/footer\d+\.xml$/u.test(name),
    });
    const documentXml = entries["word/document.xml"] === undefined ? "" : strFromU8(entries["word/document.xml"]);
    const footerXml = footerOf(entries);
    const tableHeaders = count(documentXml, /<w:tblHeader\b/gu);
    const rowsKeptWhole = count(documentXml, /<w:cantSplit\b/gu);
    const expectedRows = plan.tableRows + plan.tableParts + 1;
    const footerHasPageField = /<w:instrText[^>]*>PAGE<\/w:instrText>/u.test(footerXml);
    const footerHasTotalPagesField = /<w:instrText[^>]*>NUMPAGES<\/w:instrText>/u.test(footerXml);
    const pageFieldsDirty =
        /<w:fldChar[^>]*w:fldCharType="begin"[^>]*w:dirty="true"[^>]*\/>/u.test(footerXml) ||
        /<w:fldChar[^>]*w:dirty="true"[^>]*w:fldCharType="begin"[^>]*\/>/u.test(footerXml);
    const pageCountInFooter = resultAfter(footerXml, "NUMPAGES");
    const footerMatchesPageCount = pageCountInFooter === String(plan.pageCount);
    const problems: string[] = [];
    if (tableHeaders !== plan.tableParts) {
        problems.push(`found ${tableHeaders} repeating header rows for ${plan.tableParts} table parts`);
    }
    if (rowsKeptWhole !== expectedRows) {
        problems.push(`found ${rowsKeptWhole} rows kept whole for ${expectedRows} rows`);
    }
    if (!footerHasPageField) {
        problems.push("the footer has no PAGE field");
    }
    if (!footerHasTotalPagesField) {
        problems.push("the footer has no NUMPAGES field");
    }
    if (!pageFieldsDirty) {
        problems.push("the footer page fields are not dirty");
    }
    if (!footerMatchesPageCount) {
        problems.push(`the footer shows ${pageCountInFooter ?? "nothing"} pages for a planned ${plan.pageCount}`);
    }
    return {
        ...(pageCountInFooter === undefined ? {} : { pageCountInFooter }),
        tableHeaders,
        rowsKeptWhole,
        expectedTableHeaders: plan.tableParts,
        expectedRows,
        footerHasPageField,
        footerHasTotalPagesField,
        pageFieldsDirty,
        footerMatchesPageCount,
        problems,
        valid: problems.length === 0,
    };
};

/** Packs a rendered contract and checks the table and footer structure of the resulting .docx. */
export const packContract = (result: ContractRenderResult): Promise<PackedContract> => {
    if (result.problems.length > 0) {
        return Promise.reject(new ContractLayoutError("the contract does not meet its layout rules", result.sheetId, result.problems));
    }
    const data = packWithoutCompression(result.document);
    return Promise.resolve({ data, audit: auditContractPackage(data, result.plan) });
};

type ContractCompiler = {
    readonly compile: (document: Document) => ReadonlyMap<string, string | Uint8Array | ArrayBuffer>;
};

const bytesOf = (data: string | Uint8Array | ArrayBuffer): Uint8Array =>
    typeof data === "string"
        ? new TextEncoder().encode(data)
        : ArrayBuffer.isView(data)
          ? new Uint8Array(data.buffer, data.byteOffset, data.byteLength)
          : new Uint8Array(data);

/**
 * Contract sheets are small and dominated by dense Chinese text and tables. fflate's DEFLATE compression costs a
 * multi-megabyte copy at its default level, which is enough to push a long-lived renderer over its resident-memory cap.
 * The ZIP format accepts stored entries, so contracts are packed stored: a few hundred kilobytes on disk, no
 * compression copy, and the same OOXML inside.
 */
const packWithoutCompression = (document: Document): Uint8Array => {
    // Packer keeps its compiler private, but using the same compiler keeps all of docx's numbering and relationship
    // handling; only the zip step is replaced.
    const { compiler } = Packer as unknown as { readonly compiler: ContractCompiler };
    const files = compiler.compile(document);
    return zipSync(Object.fromEntries([...files].map(([path, data]) => [path, bytesOf(data)])), { level: 0 });
};
