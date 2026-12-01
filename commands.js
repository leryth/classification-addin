/* TEMPORARY DIAGNOSTIC: allows every send immediately, no classification logic.
 * Paste into commands.js on GitHub to test whether Outlook runs the handler at all.
 * Restore the real commands.js afterwards. */
function onMessageSendHandler(event) {
  event.completed({ allowEvent: true });
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
