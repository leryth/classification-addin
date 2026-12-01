
 · JS
/* TEMPORARY DIAGNOSTIC: always stops the send and shows a visible message.
 * If you see the message, Outlook is running the handler. If the email sends or hangs, it is not.
 * Restore the real commands.js afterwards. */
function onMessageSendHandler(event) {
  event.completed({
    allowEvent: false,
    errorMessage: "TEST: the Email Classifier handler is running.",
  });
}
 
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
