// Bundled at release time into installer/vendor/msal-browser.js (no CDN). @azure/msal-browser 5.32.0:
//   npm i -D @azure/msal-browser@5.32.0 esbuild
//   npx esbuild installer/src/msal-entry.js --bundle --format=esm --minify --outfile=installer/vendor/msal-browser.js
//   npx esbuild installer/src/redirect-entry.js --bundle --format=esm --minify --outfile=installer/vendor/redirect-bridge.js
export { PublicClientApplication } from "@azure/msal-browser";
