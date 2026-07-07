import officeAddins from "eslint-plugin-office-addins";
import tsParser from "@typescript-eslint/parser";
import globals from "globals";

// office-addin-lint (v3) resolves the project config by the exact name
// `eslint.config.mjs`; any other filename is ignored and its bundled config —
// which declares no browser globals — is used instead, producing spurious
// `no-undef` errors on Office/URL/fetch. Keep this file named exactly this.
export default [
  ...officeAddins.configs.react,
  {
    plugins: {
      "office-addins": officeAddins,
    },
    languageOptions: {
      parser: tsParser,
      globals: {
        ...globals.browser,
        Office: "readonly",
        Excel: "readonly",
        Word: "readonly",
        PowerPoint: "readonly",
        OfficeExtension: "readonly",
      },
    },
    rules: {
      "no-unused-vars": "off",
      "@typescript-eslint/no-unused-vars": [
        "error",
        { argsIgnorePattern: "^_", varsIgnorePattern: "^_" },
      ],
    },
  },
  {
    // office-addin-lint's `check` command targets src/**/* by default, so
    // tests/** isn't linted today regardless of this ignore. Make that
    // explicit (matching the old eslint.config.js behavior) rather than
    // leaving it implicit: a direct `eslint` invocation against tests/**
    // would otherwise apply the office-addins React/TS rules to Vitest
    // spec files, which were never written against them.
    ignores: ["dist/**", "node_modules/**", "tests/**"],
  },
];
