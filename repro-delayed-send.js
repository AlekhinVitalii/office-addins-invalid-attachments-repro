/**
 * Minimal repro for Outlook delayed send.
 *
 * Single handler, associated with the OnMessageSend LaunchEvent (see
 * repro-manifest-delayed-send.xml): on send, it just prepends a visible
 * banner with the current date/time into the body via
 * body.getAsync()+body.setAsync(), the same way office-classifier's
 * OutlookDocument.setHtml() does it.
 */

// Prefixes every log line with the time it was called, so the console
// shows exactly when each step ran, not just when the banner date was
// generated.
function log(message, ...rest) {
  console.log(`[repro ${new Date().toISOString()}] ${message}`, ...rest);
}

function logError(message, ...rest) {
  console.error(`[repro ${new Date().toISOString()}] ${message}`, ...rest);
}

Office.onReady(() => {
  log("Office.js ready.");
});

function getBodyHtml(item) {
  return new Promise((resolve, reject) => {
    log("Calling body.getAsync(Html)...");

    item.body.getAsync(Office.CoercionType.Html, (res) => {
      log("body.getAsync returned.", {
        status: res.status,
        error: res.error,
      });

      if (res.status === Office.AsyncResultStatus.Failed) {
        reject(res.error);
        return;
      }
      resolve(res.value);
    });
  });
}

function setDelayedSendBanner(item) {
  return new Promise((resolve, reject) => {
    getBodyHtml(item)
      .then((currentHtml) => {
        const addedAt = new Date().toISOString();
        const banner = `<div style="border:2px solid #2b6cd9;background:#e6f0ff;padding:8px 12px;margin-bottom:12px;font-family:sans-serif;">
          <strong>Delayed send label added at:</strong> ${addedAt}
        </div>`;
        const htmlToSet = banner + currentHtml;

        log(
          `Calling body.setAsync(Html), addedAt=${addedAt}, length=${htmlToSet.length}...`,
        );

        item.body.setAsync(
          htmlToSet,
          { coercionType: Office.CoercionType.Html },
          (res) => {
            log("body.setAsync returned.", {
              status: res.status,
              error: res.error,
            });

            if (res.status === Office.AsyncResultStatus.Failed) {
              reject(res.error);
              return;
            }
            resolve();
          },
        );
      })
      .catch(reject);
  });
}

async function onMessageSendHandlerDelayedSend(event) {
  log("onMessageSendHandlerDelayedSend started.");

  const item = Office.context.mailbox.item;

  try {
    await setDelayedSendBanner(item);
    log("Set delayed send banner into body.");
  } catch (error) {
    logError("Failed to set banner.", error);
  }

  log("Completing event, allowEvent=true.");
  event.completed({ allowEvent: true });
}

Office.actions.associate(
  "onMessageSendHandlerDelayedSend",
  onMessageSendHandlerDelayedSend,
);
