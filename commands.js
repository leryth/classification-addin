/* Runs when you click Send (OnMessageSend, Smart Alerts).
 * - No classification chosen  -> blocks the send and offers to open the Classify pane.
 * - Classification chosen     -> appends one footer line at the very end of the message.
 */

const LEVELS = {
  public: { line: "Classification: Public" },
  internal: { line: "Classification: Internal" },
  restricted: {
    line: "Classification: Restricted (Confidential)",
    hint: "Do not forward outside the institution without the owner's approval.",
  },
  highly: {
    line: "Classification: Highly Restricted",
    hint: "For named recipients only. Do not forward or share.",
  },
};

function footerHtml(level) {
  const text = level.hint ? `<b>${level.line}</b> | ${level.hint}` : `<b>${level.line}</b>`;
  return (
    '<div style="margin-top:12px;border-top:1px solid #999;padding-top:4px;' +
    'font-family:Calibri,Arial,sans-serif;font-size:10pt;color:#444;">' +
    text +
    "</div>"
  );
}

function onMessageSendHandler(event) {
  // Watchdog: Outlook shows a "taking longer than expected" dialog after about 5 s,
  // so we stop at 4 s and say which step was in progress.
  let step = "starting";
  let done = false;
  const finish = (options) => {
    if (done) return;
    done = true;
    clearTimeout(timer);
    event.completed(options);
  };
  const timer = setTimeout(() => {
    finish({
      allowEvent: false,
      errorMessage: "Email Classifier timed out while: " + step + ". Please try sending again.",
    });
  }, 4000);

  try {
    const item = Office.context.mailbox.item;
    step = "reading the classification";

    item.sessionData.getAsync("classification", (res) => {
      try {
        const key = res.status === Office.AsyncResultStatus.Succeeded ? res.value : null;
        const level = key ? LEVELS[key] : null;

        if (!level) {
          finish({
            allowEvent: false,
            errorMessage:
              "Please choose a classification (Public, Internal, Restricted or Highly Restricted) before sending.",
            cancelLabel: "Classify",
            commandId: "classifyButton",
          });
          return;
        }

        step = "adding the classification footer";
        item.body.appendOnSendAsync(footerHtml(level), { coercionType: Office.CoercionType.Html }, (r) => {
          if (r.status === Office.AsyncResultStatus.Succeeded) {
            finish({ allowEvent: true });
          } else {
            finish({
              allowEvent: false,
              errorMessage: "Could not add the classification line: " + (r.error && r.error.message),
            });
          }
        });
      } catch (e) {
        finish({ allowEvent: false, errorMessage: "Email Classifier error while " + step + ": " + e.message });
      }
    });
  } catch (e) {
    finish({ allowEvent: false, errorMessage: "Email Classifier error while " + step + ": " + e.message });
  }
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
