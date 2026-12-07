/**
 * The console sends the browser where the server's OAuth start response says. A response is data: this refuses anything that is not an https URL on a
 * Microsoft host without userinfo, so a compromised or confused response cannot send the operator elsewhere.
 */
const VENDOR_HOSTS = ["microsoftonline.com", "microsoftonline.us", "microsoftonline.cn"] as const;

export function isVendorAuthorizeUrl(raw: unknown): raw is string {
  if (typeof raw !== "string" || raw.length === 0 || raw.length > 4096) return false;
  let u: URL;
  try {
    u = new URL(raw);
  } catch {
    return false;
  }
  if (u.protocol !== "https:" || u.username !== "" || u.password !== "" || u.port !== "") return false;
  const host = u.hostname.toLowerCase();
  return VENDOR_HOSTS.some((h) => host === h || host.endsWith(`.${h}`));
}
