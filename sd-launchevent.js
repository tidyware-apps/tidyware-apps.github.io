// Tidyware Send Delay - test prototype
// On every send, schedule delivery a few minutes later (server-side delay).
const DELAY_MINUTES = 2;

function onMessageSendHandler(event) {
  try {
    const when = new Date(Date.now() + DELAY_MINUTES * 60 * 1000);
    Office.context.mailbox.item.delayDeliveryTime.setAsync(when, (result) => {
      // Always let the message go; if the delay failed, it is simply sent normally.
      event.completed({ allowEvent: true });
    });
  } catch (e) {
    event.completed({ allowEvent: true });
  }
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
