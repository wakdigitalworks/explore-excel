import nextCoreWebVitals from 'eslint-config-next/core-web-vitals';
import nextTypeScript from 'eslint-config-next/typescript';

/**
 * ESLint flat config.
 *
 * Next.js 16 removed the `next lint` command and `next build` no longer runs
 * linting, so ESLint is invoked directly: `npm run lint`.
 *
 * eslint-config-next 16 ships native flat config — each entry point exports a
 * Linter.Config[] — so the presets are spread in directly. The FlatCompat
 * wrapper the upgrade codemod generates is for older releases and fails here
 * with a circular-structure error while validating the legacy schema.
 */
const config = [
  {
    // Generated or vendored; nothing here is hand-written.
    ignores: [
      '.next/**',
      '.open-next/**',
      '.wrangler/**',
      'node_modules/**',
      'public/**',
      'lib/content-data.generated.ts',
    ],
  },

  ...nextCoreWebVitals,
  ...nextTypeScript,

  {
    // The template generators and their verification scripts are plain Node
    // CommonJS, run outside the bundler.
    files: ['scripts/**/*.js', 'scripts/**/*.mjs'],
    rules: {
      '@typescript-eslint/no-require-imports': 'off',
      'no-undef': 'off',
    },
  },

  {
    // react-hooks 7 added set-state-in-effect, which fires on these two.
    //
    // Both read a query string once on mount on a statically prerendered page.
    // That cannot be done during render — there is no window on the server, and
    // a lazy useState initializer would hydrate to a different value — and
    // useSearchParams would force the page behind a Suspense boundary and end
    // its static prerendering. The effect runs once, so the cascading-render
    // cost the rule guards against does not apply. Downgraded here rather than
    // restructured, and kept as an error everywhere else.
    files: ['components/LibraryBrowser.tsx', 'components/UnsubscribeForm.tsx'],
    rules: {
      'react-hooks/set-state-in-effect': 'warn',
    },
  },
];

export default config;
