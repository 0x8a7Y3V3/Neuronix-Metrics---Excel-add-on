// Validates the build configuration. Kept free of file access so tests can use it.

const HEADER_NAME = /^[A-Za-z0-9-]+$/;
const SCHEME = /^[A-Za-z0-9_-]*$/;
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/** Parses an https origin; throws with a message naming the key. */
function httpsOrigin(value, key) {
  if (typeof value !== "string") throw new Error(`"${key}" is required.`);
  let url;
  try {
    url = new URL(value);
  } catch {
    throw new Error(`"${key}" is not a valid URL.`);
  }
  if (url.protocol !== "https:") throw new Error(`"${key}" must use https.`);
  if (url.username || url.password) throw new Error(`"${key}" must not contain credentials.`);
  if ((url.pathname !== "/" && url.pathname !== "") || url.search || url.hash) {
    throw new Error(`"${key}" must be an origin only (no path, query or fragment).`);
  }
  return url.origin;
}

/**
 * @param {unknown} raw parsed JSON from the config file
 * @returns {{apiOrigin: string, apiBasePath: string, authHeader: string, authScheme: string,
 *   addinHost: string, addinId: string, supportUrl: string, holdingsAnalysis: boolean}}
 */
export function normalizeConfig(raw) {
  if (raw === null || typeof raw !== "object" || Array.isArray(raw)) {
    throw new Error("The config must be a JSON object.");
  }
  const c = /** @type {Record<string, unknown>} */ (raw);

  const apiOrigin = httpsOrigin(c.apiOrigin, "apiOrigin");
  const addinHost = httpsOrigin(c.addinHost, "addinHost");

  const apiBasePath = c.apiBasePath === undefined ? "/api/v1" : c.apiBasePath;
  if (
    typeof apiBasePath !== "string" ||
    !apiBasePath.startsWith("/") ||
    apiBasePath.endsWith("/") ||
    /[\s?#]/.test(apiBasePath)
  ) {
    throw new Error('"apiBasePath" must start with "/", have no trailing "/" and no query.');
  }

  const authHeader = c.authHeader === undefined ? "Authorization" : c.authHeader;
  if (typeof authHeader !== "string" || !HEADER_NAME.test(authHeader)) {
    throw new Error('"authHeader" must be a plain header name.');
  }

  const authScheme = c.authScheme === undefined ? "Bearer" : c.authScheme;
  if (typeof authScheme !== "string" || !SCHEME.test(authScheme)) {
    throw new Error('"authScheme" must be a single word, or an empty string for a bare key.');
  }

  if (typeof c.addinId !== "string" || !GUID.test(c.addinId)) {
    throw new Error('"addinId" must be a GUID, for example one made with crypto.randomUUID().');
  }

  const supportUrl = c.supportUrl === undefined ? addinHost : c.supportUrl;
  if (typeof supportUrl !== "string" || !supportUrl.startsWith("https://")) {
    throw new Error('"supportUrl" must be an https URL.');
  }

  const holdingsAnalysis = c.holdingsAnalysis === undefined ? false : c.holdingsAnalysis;
  if (typeof holdingsAnalysis !== "boolean") throw new Error('"holdingsAnalysis" must be true or false.');

  return {
    apiOrigin,
    apiBasePath,
    authHeader,
    authScheme,
    addinHost,
    addinId: c.addinId.toLowerCase(),
    supportUrl,
    holdingsAnalysis,
  };
}

/** The part of the config that is compiled into the task pane. Never holds a key. */
export function runtimeConfig(config) {
  return {
    apiOrigin: config.apiOrigin,
    apiBasePath: config.apiBasePath,
    authHeader: config.authHeader,
    authScheme: config.authScheme,
    holdingsAnalysis: config.holdingsAnalysis,
  };
}

const XML_ESCAPES = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&apos;" };
const escapeXml = (s) => String(s).replace(/[&<>"']/g, (ch) => XML_ESCAPES[ch]);

/**
 * Fills the manifest template. Throws if a placeholder is left over, so a
 * renamed placeholder can never ship as literal text.
 */
export function renderManifest(template, config, { version, displayName }) {
  if (!/^\d+\.\d+\.\d+\.\d+$/.test(version)) {
    throw new Error("The manifest version must have four parts, for example 0.1.0.0.");
  }
  const values = {
    __ADDIN_ID__: config.addinId,
    __ADDIN_HOST__: config.addinHost,
    __SUPPORT_URL__: config.supportUrl,
    __VERSION__: version,
    __DISPLAY_NAME__: displayName,
  };
  // Comments in the template mention placeholders in general; drop them first.
  let out = template.replace(/<!--[\s\S]*?-->\s*/g, "");
  for (const [key, value] of Object.entries(values)) out = out.replaceAll(key, escapeXml(value));
  const left = out.match(/__[A-Z_]+__/);
  if (left) throw new Error(`The manifest template has an unknown placeholder ${left[0]}.`);
  return out;
}
