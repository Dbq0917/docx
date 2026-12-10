import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";

import { renderContract, packContract, planContract, ContractLayoutError } from "../src/contracts/index.ts";
import { layoutDocument } from "../src/layout/index.ts";
import { makeContractSheets } from "../task/contract-layout/fixtures.mjs";

const sheets = makeContractSheets();

const xmlOf = (data: Uint8Array, name: string): string => {
    const entries = unzipSync(data);
    const entry = entries[name];
    return entry === undefined ? "" : strFromU8(entry);
};

describe("contract layout", () => {
    it("keeps all eight acceptance sheets within eight pages, with 18-point body leading", () => {
        for (const sheet of sheets) {
            const started = performance.now();
            const result = renderContract(sheet);
            const elapsed = performance.now() - started;
            expect(result.problems, sheet.id).toEqual([]);
            expect(result.plan.pageCount, sheet.id).toBeLessThanOrEqual(8);
            expect(result.plan.profile.name, sheet.id).toBe("balanced");
            expect(result.checks, sheet.id).toEqual({
                withinPageLimit: true,
                tableHeaderOnEveryTablePage: true,
                noSplitRows: true,
                signatureWithBody: true,
                bodyLineSpacingPreserved: true,
            });
            expect(elapsed, sheet.id).toBeLessThan(1200);

            const actual = layoutDocument(result.document);
            expect(actual.stoppedAt, sheet.id).toBe(undefined);
            expect(actual.pages.length, sheet.id).toBe(result.plan.pageCount);
            for (const [pageIndex, page] of actual.pages.entries()) {
                const tables = page.body.filter((block) => block.type === "table");
                for (const table of tables) {
                    expect(table.rows[0]?.index, `${sheet.id} page ${pageIndex + 1}`).toBe(0);
                }
            }
            const lastPage = actual.pages[actual.pages.length - 1];
            expect(
                lastPage.body.some((block) => block.type === "paragraph") && lastPage.body.some((block) => block.type === "table"),
                `${sheet.id} signature page`,
            ).toBe(true);
        }
    });

    it("repeats column headers on every table part and keeps every row whole", async () => {
        for (const sheet of sheets) {
            const result = renderContract(sheet);
            const packed = await packContract(result);
            expect(packed.audit.problems, sheet.id).toEqual([]);
            expect(packed.audit.valid, sheet.id).toBe(true);
            expect(packed.audit.tableHeaders, sheet.id).toBe(result.plan.tableParts);
            expect(packed.audit.expectedTableHeaders, sheet.id).toBe(result.plan.tableParts);
            expect(packed.audit.rowsKeptWhole, sheet.id).toBe(packed.audit.expectedRows);
        }
    });

    it("writes footer PAGE and NUMPAGES fields that match the planned pages", async () => {
        for (const sheet of sheets) {
            const result = renderContract(sheet);
            const packed = await packContract(result);
            expect(packed.audit.footerHasPageField, sheet.id).toBe(true);
            expect(packed.audit.footerHasTotalPagesField, sheet.id).toBe(true);
            expect(packed.audit.pageFieldsDirty, sheet.id).toBe(true);
            expect(packed.audit.footerMatchesPageCount, sheet.id).toBe(true);
            expect(packed.audit.pageCountInFooter, sheet.id).toBe(String(result.plan.pageCount));
        }
    });

    it("never compresses body leading from 18 points to 16 points", async () => {
        const result = renderContract(sheets[0]);
        const packed = await packContract(result);
        const document = xmlOf(packed.data, "word/document.xml");
        const styles = xmlOf(packed.data, "word/styles.xml");
        expect(`${document}\n${styles}`).toContain('w:line="360"');
        expect(`${document}\n${styles}`).not.toContain('w:line="320"');
    });

    it("chooses the tightest profile only when the comfortable one exceeds the cap", () => {
        const sheet = {
            ...sheets[sheets.length - 1],
            clauses: [...sheets[sheets.length - 1].clauses, ...sheets[sheets.length - 1].clauses],
        };
        const comfortable = renderContract(sheet);
        expect(comfortable.plan.pageCount).toBeGreaterThan(8);
        expect(comfortable.problems.length).toBeGreaterThan(0);

        const fitted = renderContract(sheet, { maxPages: 20 });
        expect(fitted.plan.profile.name).toBe("balanced");
        expect(fitted.plan.pageCount).toBeGreaterThan(8);
    });

    it("is deterministic across repeated plans", () => {
        for (const sheet of sheets) {
            const first = planContract(sheet, 8);
            const second = planContract(sheet, 8);
            expect(second.pageCount).toBe(first.pageCount);
            expect(second.tableParts).toBe(first.tableParts);
            expect(second.signaturePage).toBe(first.signaturePage);
        }
    });

    it("rejects a price table whose cells do not match its columns", () => {
        const sheet = {
            ...sheets[0],
            priceTable: {
                ...sheets[0].priceTable,
                rows: [["1", "only two cells"]],
            },
        };
        expect(() => renderContract(sheet)).toThrow(ContractLayoutError);
    });
});
