# Contract Layout

`docx/contracts` lays out contract sheets whose pagination is part of their legal format. It is a separate, deterministic
layout path from `docx/layout`: the contract planner writes its own page boundaries and table continuations, so the
result does not depend on a second full-document pagination pass.

```ts
import { renderContract, packContract } from "docx/contracts";

const result = renderContract({
    id: "purchase-2026-001",
    title: "设备采购合同",
    contractNumber: "HT-2026-001",
    parties: [
        { label: "甲方", value: "某某科技有限公司" },
        { label: "乙方", value: "某某设备制造有限公司" },
    ],
    clauses: [
        {
            heading: "第1条 合同标的",
            paragraphs: ["双方就设备采购、交付、验收和付款等事项达成如下约定。"],
        },
    ],
    priceTable: {
        caption: "附件一：合同价目表",
        columns: ["序号", "名称", "数量", "单价", "金额"],
        rows: [["1", "工业控制模块", "2", "118.00", "236.00"]],
    },
    signature: {
        left: ["甲方（盖章）：", "日期：    年   月   日"],
        right: ["乙方（盖章）：", "日期：    年   月   日"],
    },
});

const { data, audit } = await packContract(result);
if (!audit.valid) {
    throw new Error(audit.problems.join("\n"));
}
```

The layout rules are hard rules:

- the sheet is kept within `maxPages`, 8 by default
- every page of the price table starts with its column headers
- every table row is kept whole and never split between pages
- the signature block is kept on a page that also carries body text
- the footer uses `PAGE` and `NUMPAGES` fields, and the archived total is the planned page count
- body and signature leading stays at 18 points

When the comfortable profile does not fit, the planner first reduces margins, paragraph spacing and table padding. Only
then does it reduce font size. It never compresses body leading to 16 points. If all profiles still exceed the cap, the
result reports the problem instead of silently producing a non-compliant contract.

`packContract` packs these small, text-heavy documents as stored ZIP entries. That avoids DEFLATE's extra memory copy
while keeping the OOXML content unchanged. The structural audit checks the repeating header rows, every `w:cantSplit`,
the dirty `PAGE`/`NUMPAGES` fields and the cached total.

The acceptance suite and benchmark live in `test/contract-layout.spec.ts` and
`task/contract-layout/bench.mjs`:

```sh
npm run test:contracts
npm run bench:contracts
```
