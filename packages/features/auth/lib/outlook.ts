import process from "node:process";
export const OUTLOOK_CLIENT_ID = process.env.MS_GRAPH_CLIENT_ID;
export const OUTLOOK_CLIENT_SECRET = process.env.MS_GRAPH_CLIENT_SECRET;
const WEALTH_NAVIGATOR_TENANT_ID = "f1a52f59-393f-43d3-813f-fa1197512059";
export const getOutlookTenantId = () => {
  const configuredTenantId = process.env.MS_GRAPH_TENANT_ID;
  return configuredTenantId && /^[a-zA-Z0-9.-]+$/.test(configuredTenantId)
    ? configuredTenantId
    : WEALTH_NAVIGATOR_TENANT_ID;
};
export const OUTLOOK_TENANT_ID = getOutlookTenantId();
export const OUTLOOK_LOGIN_ENABLED = process.env.OUTLOOK_LOGIN_ENABLED === "true";
export const IS_OUTLOOK_LOGIN_ENABLED = !!(
  OUTLOOK_CLIENT_ID &&
  OUTLOOK_CLIENT_SECRET &&
  process.env.OUTLOOK_LOGIN_ENABLED === "true"
);

const TENANT_GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
export const EXTERNAL_MICROSOFT_TENANT_KEY = "lia_ms_tenant_id";

export type ExternalMicrosoftHost = { mailbox: string; tenantId: string };

/**
 * Hosts outside our Microsoft tenant (another firm's advisors) cannot use our single-tenant app or
 * login. Each one is pinned to its exact mailbox and tenant in MS_GRAPH_EXTERNAL_HOSTS
 * ("mailbox=tenant-guid,...") and connects through the separate external app, so a consent from any
 * other account or tenant is refused and nothing in the internal flows changes.
 */
export const getExternalMicrosoftHost = (email: string | null | undefined): ExternalMicrosoftHost | null => {
  const raw = process.env.MS_GRAPH_EXTERNAL_HOSTS?.trim();
  if (!raw) return null;
  const hosts = raw
    .split(",")
    .map((entry) => entry.trim())
    .filter(Boolean)
    .map((entry) => {
      const [mailbox = "", tenantId = "", ...rest] = entry.split("=").map((part) => part.trim());
      if (!/^[^@\s]+@[^@\s]+$/.test(mailbox) || !TENANT_GUID.test(tenantId) || rest.length > 0) {
        throw new Error("MS_GRAPH_EXTERNAL_HOSTS entries must be mailbox=tenant-guid");
      }
      return { mailbox: mailbox.toLowerCase(), tenantId: tenantId.toLowerCase() };
    });
  const wanted = email?.trim().toLowerCase();
  return hosts.find((host) => host.mailbox === wanted) ?? null;
};

export const getExternalMicrosoftApp = () => {
  const client_id = process.env.MS_GRAPH_EXTERNAL_CLIENT_ID?.trim();
  const client_secret = process.env.MS_GRAPH_EXTERNAL_CLIENT_SECRET?.trim();
  if (!client_id || !client_secret) {
    throw new Error(
      "External Microsoft hosts need MS_GRAPH_EXTERNAL_CLIENT_ID and MS_GRAPH_EXTERNAL_CLIENT_SECRET"
    );
  }
  return { client_id, client_secret };
};

/** A refresh token from the external app only works at its own tenant's endpoint with the same client. */
export const getExternalMicrosoftTokenTenant = (key: unknown): string | null => {
  if (!key || typeof key !== "object" || Array.isArray(key)) return null;
  const tenantId = (key as Record<string, unknown>)[EXTERNAL_MICROSOFT_TENANT_KEY];
  if (tenantId === undefined) return null;
  if (typeof tenantId !== "string" || !TENANT_GUID.test(tenantId)) {
    throw new Error("Microsoft credential carries an invalid external tenant");
  }
  return tenantId;
};
