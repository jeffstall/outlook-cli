// ESLint flat config — outlook-cli
//
// WHY safety-only rules: This codebase is heavily commented and has established
// formatting conventions. Style/formatting rules (Prettier, etc.) risk massive
// churn on existing code. These rules catch ONLY correctness and security issues.
//
// WHY flat config: ESLint 9+ uses flat config by default. The .eslintrc format
// is deprecated and will be removed in ESLint 10.

import js from '@eslint/js';

export default [
    // Base: ESLint recommended rules (correctness only)
    js.configs.recommended,

    {
        // WHY only src/node/ and test/: The C# code, bridge, and scripts are not
        // JavaScript. Limiting scope prevents false positives on generated files.
        files: ['src/node/**/*.js', 'test/**/*.js', 'bin/**/*.js', 'scripts/**/*.js'],

        languageOptions: {
            ecmaVersion: 2024,
            sourceType: 'module',

            // WHY these globals: Node.js built-ins used across the codebase.
            // Browser globals are NOT included — this is a CLI tool.
            globals: {
                console: 'readonly',
                process: 'readonly',
                setTimeout: 'readonly',
                clearTimeout: 'readonly',
                setInterval: 'readonly',
                clearInterval: 'readonly',
                URL: 'readonly',
                URLSearchParams: 'readonly',
                Buffer: 'readonly',
                fetch: 'readonly',
                AbortController: 'readonly',
                AbortSignal: 'readonly',
                TextEncoder: 'readonly',
                TextDecoder: 'readonly',
                crypto: 'readonly',
                structuredClone: 'readonly',
                btoa: 'readonly',
                atob: 'readonly',
                performance: 'readonly',
                global: 'readonly',
                __dirname: 'readonly',
                __filename: 'readonly',
                DOMException: 'readonly',
            },
        },

        rules: {
            // === Security footguns ===
            // WHY: eval() and friends are the #1 injection vector in Node.js.
            // There is zero legitimate use for eval in a CLI tool.
            'no-eval': 'error',
            'no-implied-eval': 'error',
            'no-new-func': 'error',

            // === Correctness ===
            // WHY: Debugger statements left in production code cause hangs.
            'no-debugger': 'error',

            // WHY warn not error: Some intentional unused vars exist (e.g., _err
            // in catch blocks, destructured-but-unused fields). Warn catches
            // accidental leftovers without blocking commits during development.
            'no-unused-vars': ['warn', {
                argsIgnorePattern: '^_',
                varsIgnorePattern: '^_',
                caughtErrorsIgnorePattern: '^_',
            }],

            // WHY: Catches typos and missing imports. With ESM, undeclared
            // variables are always bugs (no implicit globals like CommonJS).
            'no-undef': 'error',

            // WHY: Constant conditions are almost always bugs (copy-paste errors,
            // incomplete refactoring). The rare intentional `while(true)` can use
            // a disable comment.
            'no-constant-condition': 'warn',

            // WHY: Assignment in conditions is a classic bug source (= vs ==).
            'no-cond-assign': 'error',

            // WHY: Unreachable code after return/throw is dead code that confuses
            // readers and may indicate incomplete refactoring.
            'no-unreachable': 'error',

            // WHY: Duplicate case labels are always bugs.
            'no-duplicate-case': 'error',

            // WHY: Duplicate keys in object literals silently overwrite — always
            // a copy-paste bug.
            'no-dupe-keys': 'error',

            // WHY: `with` statement creates ambiguous scoping — banned in strict
            // mode but ESLint catches it before runtime.
            'no-with': 'error',

            // WHY off: Many catch blocks intentionally ignore errors (graceful
            // degradation pattern used throughout — e.g., crypto failures, file
            // I/O errors). Empty catch is a deliberate design choice here.
            'no-empty': 'off',

            // WHY off: Not all re-thrown errors need cause chains. The codebase
            // uses simple rethrow patterns that don't benefit from error chaining.
            'preserve-caught-error': 'off',

            // WHY off: Some regex patterns use escaped hyphens for clarity even
            // when technically unnecessary.
            'no-useless-escape': 'warn',

            // WHY off: Some test fixtures contain non-standard whitespace
            // intentionally (Unicode email testing).
            'no-irregular-whitespace': 'warn',
        },
    },

    {
        // WHY separate config for tests: Test files use vitest globals (describe,
        // it, expect, vi, beforeEach, afterEach) that would trigger no-undef in
        // the main config.
        files: ['test/**/*.js'],

        languageOptions: {
            globals: {
                describe: 'readonly',
                it: 'readonly',
                expect: 'readonly',
                vi: 'readonly',
                beforeEach: 'readonly',
                afterEach: 'readonly',
                beforeAll: 'readonly',
                afterAll: 'readonly',
                test: 'readonly',
            },
        },
    },

    {
        // WHY: Ignore non-JS directories, generated files, and published binaries.
        ignores: [
            'node_modules/',
            'publish/',
            'publish-bridge/',
            'dist/',
            'test-results/',
            'coverage/',
            'src/dotnet/',
            'src/bridge/',
            'src/common/',
        ],
    },
];
