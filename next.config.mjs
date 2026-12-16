/**
 * Security headers for every response the worker renders. Static files under
 * /public are served by Cloudflare's asset layer without passing through Next,
 * so public/_headers carries the same set for those.
 *
 * The Content-Security-Policy is report-only for now: the browser logs what it
 * would have blocked without blocking it. Once the console stays quiet (and
 * AdSense, if added, is listed), rename the key to Content-Security-Policy.
 */
const securityHeaders = [
  { key: 'Strict-Transport-Security', value: 'max-age=31536000; includeSubDomains' },
  { key: 'X-Content-Type-Options', value: 'nosniff' },
  { key: 'X-Frame-Options', value: 'SAMEORIGIN' },
  { key: 'Referrer-Policy', value: 'strict-origin-when-cross-origin' },
  { key: 'Permissions-Policy', value: 'camera=(), microphone=(), geolocation=(), payment=(), usb=()' },
  {
    key: 'Content-Security-Policy-Report-Only',
    value: [
      "default-src 'self'",
      "script-src 'self' 'unsafe-inline' https://static.cloudflareinsights.com",
      "style-src 'self' 'unsafe-inline' https://fonts.googleapis.com",
      "font-src 'self' https://fonts.gstatic.com",
      "img-src 'self' data: https:",
      "connect-src 'self' https://cloudflareinsights.com",
      "frame-ancestors 'self'",
      "base-uri 'self'",
      "form-action 'self'",
    ].join('; '),
  },
];

/** @type {import('next').NextConfig} */
const nextConfig = {
  reactStrictMode: true,
  poweredByHeader: false,
  trailingSlash: true,

  async headers() {
    return [{ source: '/:path*', headers: securityHeaders }];
  },

  async redirects() {
    return [
      // The www to non-www redirect lives in middleware.ts, not here — a
      // redirects() rule cannot rewrite the host alone without mangling the
      // root path and the trailing slash. See the comment in that file.

      // The template slug moved to the American spelling, which is also the
      // term US readers search for. Permanent, so any link or index entry
      // pointing at the old URL passes its value to the new one.
      {
        source: '/templates/loan-amortisation',
        destination: '/templates/loan-amortization',
        permanent: true,
      },
    ];
  },
};

export default nextConfig;
