import { defineConfig } from "vitest/config";

const root = import.meta.dirname;

export default defineConfig({
    resolve: {
        tsconfigPaths: true,
        alias: [
            { find: /^@util\//u, replacement: `${root}/src/util/` },
            { find: /^@export\//u, replacement: `${root}/src/export/` },
            { find: /^@file\//u, replacement: `${root}/src/file/` },
            { find: /^@shared$/u, replacement: `${root}/src/shared` },
            { find: /^tests\//u, replacement: `${root}/src/tests/` },
            { find: /^docx\/layout$/u, replacement: `${root}/src/layout/index.ts` },
            { find: /^docx$/u, replacement: `${root}/src/index.ts` },
        ],
    },
    test: {
        environment: "node",
        include: ["test/contract-layout.spec.ts"],
        coverage: { enabled: false },
    },
});
