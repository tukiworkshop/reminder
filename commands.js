// Smart Alerts: warn before sending to a specific recipient.
// The address is stored as a SHA-256 hash so it isn't readable in the source.
const TARGET_HASH = "b6634bbae0b28896cbf6825daeb69782279bb2cf1ea228cf20a251a683785080";
const REMINDER_TEXT = "⚠️ REMINDER: Remove revision numbers";

Office.onReady(() => {
  // Required so the handler is registered in the runtime.
});

async function sha256Hex(text) {
  const bytes = new TextEncoder().encode(text);
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  return Array.from(new Uint8Array(digest))
    .map((b) => b.toString(16).padStart(2, "0"))
    .join("");
}

function onMessageSendHandler(event) {
  Office.context.mailbox.item.to.getAsync({ asyncContext: event }, async (result) => {
    const ev = result.asyncContext;

    // If anything goes wrong, don't block the user from sending.
    if (result.status !== Office.AsyncResultStatus.Succeeded) {
      ev.completed({ allowEvent: true });
      return;
    }

    try {
      let hasTarget = false;
      for (const r of result.value) {
        const address = (r.emailAddress || "").trim().toLowerCase();
        if ((await sha256Hex(address)) === TARGET_HASH) {
          hasTarget = true;
          break;
        }
      }

      if (hasTarget) {
        // SendMode="PromptUser" in the manifest shows "Don't Send" and "Send Anyway".
        ev.completed({ allowEvent: false, errorMessage: REMINDER_TEXT });
      } else {
        ev.completed({ allowEvent: true });
      }
    } catch (e) {
      ev.completed({ allowEvent: true });
    }
  });
}

// Must match FunctionName in the manifest.
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
