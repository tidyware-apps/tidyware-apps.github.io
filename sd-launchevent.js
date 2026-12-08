// Tidyware Send Delay - DIAGNOSTIC version
// Blocks the send and displays what happened, so we can see where it hangs.
const DELAY_MINUTES = 2;

function onMessageSendHandler(event) {
  let done = false;
  const finish = (msg) => {
    if (done) return;
    done = true;
    event.completed({ allowEvent: false, errorMessage: "DIAG: " + msg });
  };

  // If setAsync never answers, report it after 5 seconds.
  setTimeout(() => finish("pas de reponse de setAsync apres 5 s"), 5000);

  try {
    const item = Office.context.mailbox.item;
    if (!item.delayDeliveryTime) {
      finish("delayDeliveryTime non disponible sur ce compte");
      return;
    }
    const when = new Date(Date.now() + DELAY_MINUTES * 60 * 1000);
    item.delayDeliveryTime.setAsync(when, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        finish("OK, delai accepte");
      } else {
        finish("echec setAsync : " + (result.error && result.error.message));
      }
    });
  } catch (e) {
    finish("erreur : " + e.message);
  }
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
