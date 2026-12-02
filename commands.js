/* "To Ole": the user clicks the button on an open mail. The add-in forwards that
   mail, with its attachments, to the fixed Ole address. Forward only, never a
   reply. The result is shown as a notification on the mail. */
(function () {
  "use strict";

  var cfg = window.OLE_CONFIG;
  var SCOPES = ["Mail.Send"];
  var pcaPromise = null;

  function getPca() {
    if (!pcaPromise) {
      pcaPromise = msal.createNestablePublicClientApplication({
        auth: {
          clientId: cfg.clientId,
          authority: "https://login.microsoftonline.com/" + cfg.tenantId
        },
        cache: { cacheLocation: "localStorage" }
      });
    }
    return pcaPromise;
  }

  async function getToken() {
    var pca = await getPca();
    try {
      return (await pca.acquireTokenSilent({ scopes: SCOPES })).accessToken;
    } catch (e) {
      // First use, or the sign-in expired: Outlook shows its own sign-in.
      return (await pca.acquireTokenPopup({ scopes: SCOPES })).accessToken;
    }
  }

  function graphMessageId() {
    var mailbox = Office.context.mailbox;
    var id = mailbox.item.itemId;
    var host = mailbox.diagnostics.hostName;
    // Outlook mobile already gives the REST form of the ID.
    if (host === "OutlookIOS" || host === "OutlookAndroid") {
      return id;
    }
    return mailbox.convertToRestId(id, Office.MailboxEnums.RestVersion.v2_0);
  }

  function notify(isError, text) {
    return new Promise(function (resolve) {
      try {
        var types = Office.MailboxEnums.ItemNotificationMessageType;
        var msg = isError
          ? { type: types.ErrorMessage, message: text }
          : { type: types.InformationalMessage, message: text, icon: "Icon.16x16", persistent: false };
        Office.context.mailbox.item.notificationMessages.replaceAsync("oleStatus", msg, function () {
          resolve();
        });
      } catch (e) {
        resolve();
      }
    });
  }

  async function sendToOle(event) {
    try {
      if (!cfg || cfg.clientId.indexOf("PASTE_") === 0 || cfg.tenantId.indexOf("PASTE_") === 0) {
        throw new Error("Add-in is not configured.");
      }
      if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) {
        throw new Error("This Outlook version is too old.");
      }
      var token = await getToken();
      var url =
        "https://graph.microsoft.com/v1.0/me/messages/" +
        encodeURIComponent(graphMessageId()) +
        "/forward";
      var response = await fetch(url, {
        method: "POST",
        headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" },
        body: JSON.stringify({
          comment: "",
          toRecipients: [{ emailAddress: { address: cfg.recipient } }]
        })
      });
      if (!response.ok) {
        throw new Error("Graph " + response.status);
      }
      await notify(false, "Sent to Ole");
    } catch (e) {
      var text = "Not sent to Ole: " + (e && e.message ? e.message : e);
      await notify(true, text.substring(0, 150));
    }
    event.completed();
  }

  Office.onReady(function () {});
  Office.actions.associate("sendToOle", sendToOle);
})();
