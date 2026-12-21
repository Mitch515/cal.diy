import process from "node:process";
import {
  EXTERNAL_MICROSOFT_TENANT_KEY,
  getExternalMicrosoftApp,
  getExternalMicrosoftHost,
} from "@calcom/features/auth/lib/outlook";
import { renewSelectedCalendarCredentialId } from "@calcom/lib/connectedCalendar";
import { MICROSOFT_CALENDAR_AND_TEAMS_SCOPES, WEBAPP_URL, WEBAPP_URL_FOR_OAUTH } from "@calcom/lib/constants";
import { handleErrorsJson } from "@calcom/lib/errors";
import { getSafeRedirectUrl } from "@calcom/lib/getSafeRedirectUrl";
import logger from "@calcom/lib/logger";
import prisma from "@calcom/prisma";
import { Prisma } from "@calcom/prisma/client";
import type { Calendar as OfficeCalendar } from "@microsoft/microsoft-graph-types-beta";
import type { NextApiRequest, NextApiResponse } from "next";
import { decode } from "next-auth/jwt";
import getAppKeysFromSlug from "../../_utils/getAppKeysFromSlug";
import getInstalledAppPath from "../../_utils/getInstalledAppPath";
import { decodeOAuthState } from "../../_utils/oauth/decodeOAuthState";
import { ensureMicrosoftTeamsConnection } from "../lib/ensureMicrosoftTeamsConnection";

/**
 * The id_token comes straight from Microsoft's token endpoint over TLS, so its claims can be read
 * without a signature check (OpenID Connect Core 3.1.3.7). Unreadable claims fail the binding check.
 */
function readIdTokenClaims(idToken: unknown): { tid?: unknown; aud?: unknown } | null {
  if (typeof idToken !== "string") return null;
  try {
    return JSON.parse(Buffer.from(idToken.split(".")[1] ?? "", "base64url").toString("utf8"));
  } catch {
    return null;
  }
}

export default async function handler(req: NextApiRequest, res: NextApiResponse) {
  const { code } = req.query;
  const rawState = req.query.state;
  const advisorState =
    typeof rawState === "string" && /^lia-advisor-[0-9a-f-]{36}$/.test(rawState) ? rawState : null;
  const returnTo = new URL("/lia/connected", WEBAPP_URL).toString();
  const state = advisorState ? { returnTo, onErrorReturnTo: returnTo } : decodeOAuthState(req);
  let userId = req.session?.user?.id;
  let external = null;
  if (advisorState) {
    const token = req.cookies[advisorState];
    const secret = process.env.NEXTAUTH_SECRET;
    let host;
    try {
      host = token && secret ? await decode({ secret, salt: advisorState, token }) : null;
    } catch {
      host = null;
    }
    external = getExternalMicrosoftHost(host?.email);
    if (!external || typeof host?.id !== "number") {
      res.status(403).json({ message: "This setup session expired. Open your calendar link again." });
      return;
    }
    userId = host.id;
    res.setHeader(
      "Set-Cookie",
      advisorState + "=; Max-Age=0; Path=/api/integrations/office365calendar/callback; HttpOnly; SameSite=Lax"
    );
  }
  if (typeof code !== "string") {
    if (state?.onErrorReturnTo || state?.returnTo) {
      const target =
        getSafeRedirectUrl(state.onErrorReturnTo) ?? getSafeRedirectUrl(state.returnTo) ?? WEBAPP_URL;
      res.redirect(target === returnTo ? returnTo + "?error=consent" : target);
      return;
    }
    res.status(400).json({ message: "No code returned" });
    return;
  }

  let clientId = "";
  let clientSecret = "";
  const appKeys = external ? getExternalMicrosoftApp() : await getAppKeysFromSlug("office365-calendar");
  if (typeof appKeys.client_id === "string") clientId = appKeys.client_id;
  if (typeof appKeys.client_secret === "string") clientSecret = appKeys.client_secret;
  if (!clientId) return res.status(400).json({ message: "Office 365 client_id missing." });
  if (!clientSecret) return res.status(400).json({ message: "Office 365 client_secret missing." });

  const toUrlEncoded = (payload: Record<string, string>) =>
    Object.keys(payload)
      .map((key) => `${key}=${encodeURIComponent(payload[key])}`)
      .join("&");

  const scopes = external
    ? ["openid", ...MICROSOFT_CALENDAR_AND_TEAMS_SCOPES]
    : MICROSOFT_CALENDAR_AND_TEAMS_SCOPES;
  const body = toUrlEncoded({
    client_id: clientId,
    grant_type: "authorization_code",
    code,
    scope: scopes.join(" "),
    redirect_uri: `${WEBAPP_URL_FOR_OAUTH}/api/integrations/office365calendar/callback`,
    client_secret: clientSecret,
  });

  const tokenTenant = external?.tenantId ?? "common";
  const response = await fetch(`https://login.microsoftonline.com/${tokenTenant}/oauth2/v2.0/token`, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded;charset=UTF-8",
    },
    body,
  });

  const responseBody = await response.json();

  if (external && (!response.ok || !responseBody.refresh_token || !responseBody.access_token))
    return res.redirect(returnTo + "?error=consent");
  if (!response.ok) {
    return res.redirect(`/apps/installed?error=${JSON.stringify(responseBody)}`);
  }

  const whoami = await fetch("https://graph.microsoft.com/v1.0/me", {
    headers: { Authorization: `Bearer ${responseBody.access_token}` },
  });
  if (external && !whoami.ok) return res.redirect(returnTo + "?error=consent");
  const graphUser = await whoami.json();

  // In some cases, graphUser.mail is null. Then graphUser.userPrincipalName most likely contains the email address.
  responseBody.email = graphUser.mail ?? graphUser.userPrincipalName;
  responseBody.expiry_date = Math.round(+new Date() / 1000 + responseBody.expires_in); // set expiry date in seconds
  delete responseBody.expires_in;

  if (external) {
    const claims = readIdTokenClaims(responseBody.id_token);
    const tenantMatches = typeof claims?.tid === "string" && claims.tid.toLowerCase() === external.tenantId;
    const appMatches = claims?.aud === clientId;
    const mailboxMatches = String(responseBody.email ?? "").toLowerCase() === external.mailbox;
    if (!tenantMatches || !appMatches || !mailboxMatches) {
      logger.warn("Office365 Calendar: external consent is not the pinned mailbox and tenant", {
        userId,
        tenantMatches,
        appMatches,
        mailboxMatches,
      });
      res.redirect(
        `${
          getSafeRedirectUrl(state?.onErrorReturnTo) ??
          getInstalledAppPath({ variant: "calendar", slug: "office365-calendar" })
        }?error=microsoft_account_mismatch`
      );
      return;
    }
    delete responseBody.id_token;
    responseBody[EXTERNAL_MICROSOFT_TENANT_KEY] = external.tenantId;
  }

  // Set the isDefaultCalendar as selectedCalendar
  // If a user has multiple calendars, keep on making calls until we find the default calendar
  let defaultCalendar: OfficeCalendar | undefined;
  let requestUrl = "https://graph.microsoft.com/v1.0/me/calendars?$select=id,isDefaultCalendar";
  let finishedParsingCalendars = false;

  while (!finishedParsingCalendars) {
    const calRequest = await fetch(requestUrl, {
      method: "GET",
      headers: {
        Authorization: `Bearer ${responseBody.access_token}`,
        "Content-Type": "application/json",
      },
    });

    logger.info("Office365 Calendar: Received calendar response", {
      userId,
      status: calRequest.status,
      statusText: calRequest.statusText,
      url: calRequest.url,
    });

    if (external && !calRequest.ok) return res.redirect(returnTo + "?error=consent");
    let calBody = await handleErrorsJson<{ value: OfficeCalendar[]; "@odata.nextLink"?: string }>(calRequest);

    logger.info("Office365 Calendar: handleErrorsJson completed", {
      userId,
      calendarCount: calBody.value?.length ?? 0,
    });

    if (typeof responseBody === "string") {
      calBody = JSON.parse(responseBody) as { value: OfficeCalendar[] };
    }

    const findDefaultCalendar = (calBody.value ?? []).find((calendar) => calendar.isDefaultCalendar);
    if (findDefaultCalendar) {
      defaultCalendar = findDefaultCalendar;
    }

    if (calBody["@odata.nextLink"]) {
      requestUrl = calBody["@odata.nextLink"];
    } else {
      finishedParsingCalendars = true;
    }
  }

  if (!defaultCalendar?.id) {
    const errorMessage = "no_default_calendar";
    res.redirect(
      `${getSafeRedirectUrl(state?.onErrorReturnTo) ?? getInstalledAppPath({ variant: "calendar", slug: "office365-calendar" })}?error=${errorMessage}`
    );
    return;
  }

  if (userId) {
    const credential = await prisma.credential.create({
      data: {
        type: "office365_calendar",
        key: responseBody,
        userId,
        appId: "office365-calendar",
      },
    });
    const selectedCalendarWhereUnique = {
      userId,
      integration: "office365_calendar",
      externalId: defaultCalendar.id,
    };
    // Wrapping in a try/catch to reduce chance of race conditions-
    // also this improves performance for most of the happy-paths.
    try {
      await prisma.selectedCalendar.create({
        data: {
          ...selectedCalendarWhereUnique,
          credentialId: credential.id,
        },
      });
    } catch (error) {
      let errorMessage = "something_went_wrong";
      if (error instanceof Prisma.PrismaClientKnownRequestError && error.code === "P2002") {
        // it is possible a selectedCalendar was orphaned, in this situation-
        // we want to recover by connecting the existing selectedCalendar to the new Credential.
        if (await renewSelectedCalendarCredentialId(selectedCalendarWhereUnique, credential.id)) {
          await ensureMicrosoftTeamsConnection({
            userId,
            key: responseBody,
          });
          res.redirect(
            getSafeRedirectUrl(state?.returnTo) ??
              getInstalledAppPath({ variant: "calendar", slug: "office365-calendar" })
          );
          return;
        }
        // else
        errorMessage = "account_already_linked";
      }
      await prisma.credential.delete({ where: { id: credential.id } });
      res.redirect(
        `${
          getSafeRedirectUrl(state?.onErrorReturnTo) ??
          getInstalledAppPath({ variant: "calendar", slug: "office365-calendar" })
        }?error=${errorMessage}`
      );
      return;
    }

    await ensureMicrosoftTeamsConnection({
      userId,
      key: responseBody,
    });
  }

  res.redirect(
    getSafeRedirectUrl(state?.returnTo) ??
      getInstalledAppPath({ variant: "calendar", slug: "office365-calendar" })
  );
  return;
}
