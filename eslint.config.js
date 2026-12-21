const js = require("@eslint/js");
const tseslint = require("typescript-eslint");

module.exports = tseslint.config(
    {
        ignores: ["bdd/**", "dist/**", "examples/**", "ExamplesData/**", "node_modules/**", "reports/**", "scripts/**", "TestData/**", "npm-cache/**", "**/*.js"],
    },
    js.configs.recommended,
    ...tseslint.configs.recommended,
    {
        files: ["**/*.ts"],
        languageOptions: {
            ecmaVersion: "latest",
            sourceType: "module",
        },
        rules: {
            "no-prototype-builtins": "off",
            "no-useless-catch": "off",
            "prefer-const": "off",
            "no-var": "off",
            "@typescript-eslint/no-namespace": "off",
            "@typescript-eslint/no-explicit-any": "off",
            "@typescript-eslint/no-unused-vars": "off",
            "@typescript-eslint/no-require-imports": "off",
            "@typescript-eslint/no-inferrable-types": "off",
            "@typescript-eslint/no-array-constructor": "off",
            "@typescript-eslint/no-empty-function": "off",
            // Chai assertions such as expect(value).to.be.true are expressions by design.
            "@typescript-eslint/no-unused-expressions": "off",
            // Added to eslint:recommended in ESLint 10; existing code predates them.
            "no-useless-assignment": "off",
            "preserve-caught-error": "off",
        },
    },
);
