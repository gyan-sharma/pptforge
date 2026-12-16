import eslint from '@eslint/js'
import stylistic from '@stylistic/eslint-plugin'
import globals from 'globals'
import tseslint from 'typescript-eslint'

export default tseslint.config(
	{ ignores: ['dist', '_site', 'types/*.d.mts', 'types/*.d.cts'] },
	eslint.configs.recommended,
	...tseslint.configs.recommended,
	{
		plugins: { '@stylistic': stylistic },
		rules: {
			'@stylistic/comma-dangle': ['error', 'only-multiline'],
			'@stylistic/indent': ['error', 'tab', { SwitchCase: 1 }],
			'@stylistic/quotes': ['error', 'single', { avoidEscape: true }],
			'@stylistic/semi': ['error', 'never'],
			'no-lone-blocks': 'off',
		},
	},
	{ files: ['**/*.mjs'], languageOptions: { globals: globals.node } },
	{ files: ['**/*.cts'], rules: { '@typescript-eslint/no-require-imports': 'off' } },
	// The public type definitions mirror the API, including its loosely typed parts
	{
		files: ['types/index.d.ts'],
		rules: {
			'@stylistic/indent': 'off',
			'@typescript-eslint/no-duplicate-enum-values': 'off',
			'@typescript-eslint/no-explicit-any': 'off',
			'@typescript-eslint/no-unused-vars': 'off',
		},
	},
)
