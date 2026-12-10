/* global console, performance, process */
import { spawnSync } from "node:child_process";
import { mkdirSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

const SELF = fileURLToPath(import.meta.url);
const SHEET_ARGUMENT = "--sheet";

const peakRss = () => process.resourceUsage().maxRSS * 1024;

const runOne = async (index) => {
    const { makeContractSheets } = await import("./fixtures.mjs");
    const { renderContract, packContract } = await import("../../dist/contracts.mjs");
    const sheet = makeContractSheets()[index];
    const started = performance.now();
    const rendered = renderContract(sheet);
    const renderMs = performance.now() - started;
    const packStarted = performance.now();
    const packed = await packContract(rendered);
    const packMs = performance.now() - packStarted;
    return {
        id: sheet.id,
        title: sheet.title,
        pageCount: rendered.plan.pageCount,
        profile: rendered.plan.profile.name,
        renderMs,
        packMs,
        totalMs: renderMs + packMs,
        peakRssBytes: peakRss(),
        withinSoftTime: renderMs + packMs <= 1200,
        withinHardTime: renderMs + packMs <= 1700,
        withinMemory: peakRss() <= 85 * 1024 * 1024,
        problems: rendered.problems,
        audit: packed.audit,
    };
};

if (process.argv[2] === SHEET_ARGUMENT) {
    const result = await runOne(Number(process.argv[3]));
    process.stdout.write(`${JSON.stringify(result)}\n`);
    process.exit(result.problems.length === 0 && result.audit.valid ? 0 : 1);
}

const sheets = 8;
const results = [];
for (let index = 0; index < sheets; index++) {
    const child = spawnSync(process.execPath, [SELF, SHEET_ARGUMENT, String(index)], {
        encoding: "utf8",
        maxBuffer: 10 * 1024 * 1024,
    });
    if (child.status !== 0) {
        process.stderr.write(child.stderr);
        process.stderr.write(child.stdout);
        process.exit(child.status ?? 1);
    }
    results.push(JSON.parse(child.stdout.trim()));
}

const summary = {
    generatedAt: new Date().toISOString(),
    sheetCount: results.length,
    allWithinEightPages: results.every((entry) => entry.pageCount <= 8),
    allTableAuditsValid: results.every((entry) => entry.audit.valid),
    allWithinSoftTime: results.every((entry) => entry.withinSoftTime),
    allWithinHardTime: results.every((entry) => entry.withinHardTime),
    allWithinMemory: results.every((entry) => entry.withinMemory),
    maxRenderMs: Math.max(...results.map((entry) => entry.totalMs)),
    maxPeakRssBytes: Math.max(...results.map((entry) => entry.peakRssBytes)),
    minPageCount: Math.min(...results.map((entry) => entry.pageCount)),
    maxPageCount: Math.max(...results.map((entry) => entry.pageCount)),
    results,
};

mkdirSync("artifacts", { recursive: true });
writeFileSync("artifacts/contract-layout-benchmark.json", `${JSON.stringify(summary, null, 2)}\n`);

console.log(
    JSON.stringify(
        {
            sheets: summary.sheetCount,
            pages: `${summary.minPageCount}-${summary.maxPageCount}`,
            maxRenderMs: Math.round(summary.maxRenderMs * 10) / 10,
            maxPeakRssMb: Math.round((summary.maxPeakRssBytes / 1024 / 1024) * 10) / 10,
            allWithinEightPages: summary.allWithinEightPages,
            allTableAuditsValid: summary.allTableAuditsValid,
            allWithinSoftTime: summary.allWithinSoftTime,
            allWithinHardTime: summary.allWithinHardTime,
            allWithinMemory: summary.allWithinMemory,
        },
        null,
        2,
    ),
);

if (!summary.allWithinEightPages || !summary.allTableAuditsValid || !summary.allWithinHardTime || !summary.allWithinMemory) {
    process.exit(1);
}
