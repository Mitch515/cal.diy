// @vitest-environment node
import { MICROSOFT_CALENDAR_AND_TEAMS_SCOPES, WEBAPP_URL } from "@calcom/lib/constants";
import type { NextApiRequest, NextApiResponse } from "next";
import { NextRequest } from "next/server";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

const mocks = vi.hoisted(() => ({
  getAppKeysFromSlug: vi.fn(),
  ensureMicrosoftTeamsConnection: vi.fn(),
  prisma: {
    verificationToken: { findUnique: vi.fn(), delete: vi.fn() },
    user: { findUnique: vi.fn() },
    credential: { create: vi.fn(), delete: vi.fn() },
    selectedCalendar: { create: vi.fn() },
  },
}));

vi.mock("@calcom/prisma", () => ({ default: mocks.prisma }));
vi.mock("@calcom/app-store/_utils/getAppKeysFromSlug", () => ({ default: mocks.getAppKeysFromSlug }));
vi.mock("@calcom/app-store/office365calendar/lib/ensureMicrosoftTeamsConnection", () => ({
  ensureMicrosoftTeamsConnection: mocks.ensureMicrosoftTeamsConnection,
}));

import callback from "@calcom/app-store/office365calendar/api/callback";
import { getExternalMicrosoftHost } from "@calcom/features/auth/lib/outlook";
import { GET, resolveConnectTarget } from "./host-session/route";

const PARTNER_TENANT = "11111111-2222-3333-4444-555555555555";
const OTHER_TENANT = "99999999-8888-7777-6666-555555555555";
const INTERNAL_TENANT = "f1a52f59-393f-43d3-813f-fa1197512059";
const MAILBOX = "advisor@partner-firm.example";
const SESSION_SECRET = "session-secret";
const RETURN_TO = new URL("/lia/connected", WEBAPP_URL).toString();

const idToken = (claims: Record<string, unknown>) =>
  `e30.${Buffer.from(JSON.stringify(claims)).toString("base64url")}.sig`;

function stubMicrosoft({ tid, mail }: { tid: string; mail: string }) {
  const fetchMock = vi.fn(async (url: string) => {
    if (url.endsWith("/oauth2/v2.0/token")) {
      return Response.json({
        access_token: "access-token",
        refresh_token: "refresh-token",
        expires_in: 3600,
        id_token: idToken({ tid, aud: "external-client-id" }),
      });
    }
    if (url === "https://graph.microsoft.com/v1.0/me") return Response.json({ mail });
    return Response.json({ value: [{ id: "calendar-1", isDefaultCalendar: true }] });
  });
  vi.stubGlobal("fetch", fetchMock);
  return fetchMock;
}

async function consentRequest({ signed = true }: { signed?: boolean } = {}) {
  mocks.prisma.verificationToken.delete.mockResolvedValue({ id: 9 });
  mocks.prisma.verificationToken.findUnique.mockResolvedValue({
    id: 9,
    identifier: "lia-host-session:31",
    expires: new Date(Date.now() + 60000),
  });
  mocks.prisma.user.findUnique.mockResolvedValue({ id: 31, email: MAILBOX });
  const res = await GET(new NextRequest("https://cal.example/api/lia/host-session?token=one-time"));
  const state = new URL(res.headers.get("location") ?? "").searchParams.get("state") ?? "";
  expect(res.cookies.getAll().map((c) => c.name)).toEqual([state]);
  const cookie = res.cookies.get(state);
  expect(cookie?.path).toBe("/api/integrations/office365calendar/callback");
  return {
    query: { code: "auth-code", state },
    cookies: { [state]: signed ? cookie?.value : "invalid" },
    session: null,
  } as unknown as NextApiRequest;
}

function captureResponse() {
  const res = { setHeader: vi.fn(), redirect: vi.fn(), status: vi.fn(), json: vi.fn() };
  res.status.mockReturnValue(res);
  res.json.mockReturnValue(res);
  return res;
}

describe("External advisor Outlook onboarding", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.stubEnv("NEXTAUTH_SECRET", SESSION_SECRET);
    vi.stubEnv("MS_GRAPH_TENANT_ID", INTERNAL_TENANT);
    vi.stubEnv("MS_GRAPH_EXTERNAL_CLIENT_ID", "external-client-id");
    vi.stubEnv("MS_GRAPH_EXTERNAL_CLIENT_SECRET", "external-client-secret");
    vi.stubEnv("MS_GRAPH_EXTERNAL_HOSTS", `${MAILBOX.toUpperCase()}=${PARTNER_TENANT}`);
    mocks.getAppKeysFromSlug.mockResolvedValue({ client_id: "internal-client-id" });
    mocks.prisma.credential.create.mockResolvedValue({ id: 70 });
    mocks.prisma.selectedCalendar.create.mockResolvedValue({});
    mocks.ensureMicrosoftTeamsConnection.mockResolvedValue({ id: 71 });
  });

  afterEach(() => {
    vi.unstubAllEnvs();
    vi.unstubAllGlobals();
  });

  it("sends a pinned external host to their own tenant with the external app", async () => {
    const url = new URL(await resolveConnectTarget(31, MAILBOX, SESSION_SECRET, mocks.getAppKeysFromSlug));

    expect(url.pathname).toBe(`/${PARTNER_TENANT}/oauth2/v2.0/authorize`);
    expect(url.searchParams.get("client_id")).toBe("external-client-id");
    expect(url.searchParams.get("scope")?.split(" ")).toEqual([
      "openid",
      ...MICROSOFT_CALENDAR_AND_TEAMS_SCOPES,
    ]);
    expect(url.searchParams.get("login_hint")).toBe(MAILBOX);
    expect(mocks.getAppKeysFromSlug).not.toHaveBeenCalled();
  });

  it("keeps internal hosts on the internal app and tenant", async () => {
    const url = new URL(
      await resolveConnectTarget(
        26,
        "alexandre@getwealthnavigator.com",
        SESSION_SECRET,
        mocks.getAppKeysFromSlug
      )
    );

    expect(url.pathname).toBe(`/${INTERNAL_TENANT}/oauth2/v2.0/authorize`);
    expect(url.searchParams.get("client_id")).toBe("internal-client-id");
    expect(url.searchParams.get("scope")?.split(" ")).toEqual(MICROSOFT_CALENDAR_AND_TEAMS_SCOPES);
  });

  it("refuses a malformed external host list instead of guessing a tenant", () => {
    vi.stubEnv("MS_GRAPH_EXTERNAL_HOSTS", `${MAILBOX}=partner-firm.example`);

    expect(() => getExternalMicrosoftHost(MAILBOX)).toThrow(/mailbox=tenant-guid/);
  });

  it("saves calendar and Teams bound to the tenant when the pinned mailbox consents", async () => {
    const fetchMock = stubMicrosoft({ tid: PARTNER_TENANT, mail: MAILBOX });
    const res = captureResponse();

    await callback(await consentRequest(), res as unknown as NextApiResponse);

    const [tokenUrl, tokenInit] = fetchMock.mock.calls[0] as unknown as [string, RequestInit];
    expect(tokenUrl).toBe(`https://login.microsoftonline.com/${PARTNER_TENANT}/oauth2/v2.0/token`);
    expect(String(tokenInit.body)).toContain("client_id=external-client-id");
    expect(String(tokenInit.body)).toContain("client_secret=external-client-secret");
    const savedKey = mocks.prisma.credential.create.mock.calls[0][0].data.key;
    expect(savedKey).toMatchObject({ email: MAILBOX, lia_ms_tenant_id: PARTNER_TENANT });
    expect(savedKey).not.toHaveProperty("id_token");
    expect(mocks.ensureMicrosoftTeamsConnection).toHaveBeenCalledWith({ userId: 31, key: savedKey });
    expect(res.redirect).toHaveBeenCalledWith(RETURN_TO);
  });

  it.each([
    [
      "a different mailbox in the same tenant",
      { tid: PARTNER_TENANT, mail: "assistant@partner-firm.example" },
    ],
    ["the pinned mailbox name in another tenant", { tid: OTHER_TENANT, mail: MAILBOX }],
  ])("refuses consent from %s and saves nothing", async (_case, identity) => {
    stubMicrosoft(identity);
    const res = captureResponse();

    await callback(await consentRequest(), res as unknown as NextApiResponse);

    expect(mocks.prisma.credential.create).not.toHaveBeenCalled();
    expect(mocks.ensureMicrosoftTeamsConnection).not.toHaveBeenCalled();
    expect(res.redirect).toHaveBeenCalledWith(`${RETURN_TO}?error=microsoft_account_mismatch`);
  });

  it("stops before saving if the firm refuses calendar access", async () => {
    const fetchMock = stubMicrosoft({ tid: PARTNER_TENANT, mail: MAILBOX });
    const request = fetchMock.getMockImplementation()!;
    fetchMock.mockImplementation((url) =>
      url.includes("/me/calendars") ? Promise.resolve(new Response(null, { status: 403 })) : request(url)
    );
    const res = captureResponse();
    await callback(await consentRequest(), res as unknown as NextApiResponse);
    expect(res.redirect).toHaveBeenCalledWith(RETURN_TO + "?error=consent");
    expect(mocks.prisma.credential.create).not.toHaveBeenCalled();
  });

  it("never reports success when Microsoft consent is declined", async () => {
    const req = await consentRequest();
    delete req.query.code;
    req.query.error = "access_denied";
    const res = captureResponse();
    await callback(req, res as unknown as NextApiResponse);
    expect(res.redirect).toHaveBeenCalledWith(RETURN_TO + "?error=consent");
    expect(mocks.prisma.credential.create).not.toHaveBeenCalled();
  });

  it("refuses an external consent whose state was not signed for this host", async () => {
    const fetchMock = stubMicrosoft({ tid: PARTNER_TENANT, mail: MAILBOX });
    const res = captureResponse();

    await callback(await consentRequest({ signed: false }), res as unknown as NextApiResponse);

    expect(res.status).toHaveBeenCalledWith(403);
    expect(fetchMock).not.toHaveBeenCalled();
    expect(mocks.prisma.credential.create).not.toHaveBeenCalled();
  });
});
