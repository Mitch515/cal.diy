// Minimal standalone page for the LIA host-onboarding flow. The Microsoft OAuth
// callback redirects here for success (returnTo) and failure (onErrorReturnTo,
// with ?error=), so the host never sees "connected" when nothing was saved.
// No app chrome, no data, no auth dependency.

export const metadata = {
  title: "Calendar setup",
  robots: { index: false, follow: false },
};

const ERROR_MESSAGES: Record<string, string> = {
  consent:
    "Microsoft didn’t grant access. If you saw an approval request, your IT team will need to approve the app. Otherwise, reopen the link and sign in with your work account.",
  microsoft_account_mismatch:
    "The Microsoft account you signed in with isn’t the one this setup link was for. Open the link again and sign in with the work address it was sent to.",
};

export default async function LiaCalendarConnectedPage({
  searchParams,
}: {
  searchParams: Promise<{ error?: string | string[] }>;
}) {
  const { error } = await searchParams;
  const errorCode = Array.isArray(error) ? error[0] : error;
  const failed = Boolean(errorCode);
  return (
    <div
      style={{
        minHeight: "100vh",
        display: "grid",
        placeItems: "center",
        padding: "32px 20px",
        background: "#f4f7f6",
        fontFamily:
          "Inter, ui-sans-serif, -apple-system, BlinkMacSystemFont, 'Segoe UI', system-ui, sans-serif",
      }}>
      <div
        style={{
          width: "100%",
          maxWidth: 420,
          background: "#ffffff",
          border: "1px solid #e3e8e6",
          borderRadius: 14,
          padding: "36px 30px",
          textAlign: "center",
          boxShadow: "0 4px 12px rgba(0, 70, 67, 0.10)",
        }}>
        <div
          style={{
            width: 52,
            height: 52,
            margin: "0 auto 18px",
            borderRadius: "50%",
            background: failed ? "#fbe4e2" : "#def0ea",
            color: failed ? "#a3332b" : "#00665f",
            display: "grid",
            placeItems: "center",
            fontSize: 26,
            fontWeight: 700,
          }}>
          {failed ? "!" : "✓"}
        </div>
        <h1 style={{ margin: "0 0 10px", fontSize: 22, color: "#004643" }}>
          {failed ? "Your calendar isn’t connected yet" : "Your calendar is connected"}
        </h1>
        <p style={{ margin: 0, fontSize: 15, lineHeight: 1.55, color: "#45555c" }}>
          {failed
            ? ((errorCode && Object.hasOwn(ERROR_MESSAGES, errorCode)
                ? ERROR_MESSAGES[errorCode]
                : undefined) ??
              "Something went wrong while connecting your calendar. Open the setup link again, or reply to the person who sent it.")
            : "You’re all set — you can close this tab. Booked discovery calls will now land directly on your calendar, and your availability is kept in sync automatically."}
        </p>
      </div>
    </div>
  );
}
