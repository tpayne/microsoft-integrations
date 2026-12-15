import eslintJs from "@eslint/js";
import officeAddins from "eslint-plugin-office-addins";
import globals from "globals";

export default [
  {
    files: ["src/**/*.js"],
    plugins: {
      "office-addins": officeAddins,
    },
    rules: {
      ...eslintJs.configs.recommended.rules,
      ...officeAddins.configs.recommended.rules,
      "no-unused-vars": [
        "warn",
        {
          vars: "all",
          args: "after-used",
          ignoreRestSiblings: true,
          caughtErrors: "all",
          caughtErrorsIgnorePattern: "^_",
        },
      ],
    },
    languageOptions: {
      ecmaVersion: "latest",
      sourceType: "script",
      globals: {
        ...globals.browser,
        Office: "readonly",
        OfficeRuntime: "readonly",
        Word: "readonly",
        Excel: "readonly",
        PowerPoint: "readonly",
        module: "readonly",
      },
    },
  },
  {
    files: ["scripts/**/*.mjs", "test/**/*.mjs"],
    rules: {
      ...eslintJs.configs.recommended.rules,
      "no-unused-vars": [
        "warn",
        {
          vars: "all",
          args: "after-used",
          ignoreRestSiblings: true,
          caughtErrors: "all",
          caughtErrorsIgnorePattern: "^_",
        },
      ],
    },
    languageOptions: {
      ecmaVersion: "latest",
      sourceType: "module",
      globals: {
        ...globals.node,
      },
    },
  },
];
