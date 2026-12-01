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
  const item = Office.context.mailbox.item;

  item.sessionData.getAsync("classification", (res) => {
    const key = res.status === Office.AsyncResultStatus.Succeeded ? res.value : null;
    const level = key ? LEVELS[key] : null;

    if (!level) {
      event.completed({
        allowEvent: false,
        errorMessage:
          "Please choose a classification (Public, Internal, Restricted or Highly Restricted) before sending.",
        cancelLabel: "Classify",
        commandId: "classifyButton",
      });
      return;
    }

    item.body.appendOnSendAsync(footerHtml(level), { coercionType: Office.CoercionType.Html }, (r) => {
      if (r.status === Office.AsyncResultStatus.Succeeded) {
        event.completed({ allowEvent: true });
      } else {
        event.completed({
          allowEvent: false,
          errorMessage: "Could not add the classification line: " + (r.error && r.error.message),
        });
      }
    });
  });
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
