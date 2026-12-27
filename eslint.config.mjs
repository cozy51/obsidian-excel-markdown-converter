import obsidianmd from "eslint-plugin-obsidianmd";
import tseslint from "typescript-eslint";

export default tseslint.config(
	{ ignores: ["main.js", "scripts/*.mjs", "node_modules/", "tests/vendor/"] },
	...obsidianmd.configs.recommended,
	{
		files: ["**/*.ts"],
		languageOptions: { parserOptions: { projectService: true, tsconfigRootDir: import.meta.dirname } },
		// 宣言的な設定APIは1.13以降だけのため、minAppVersionでも動く display() を使う
		rules: { "obsidianmd/settings-tab/prefer-setting-definitions": "off" },
	},
);
