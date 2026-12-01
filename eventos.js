// Eventos del complemento "Contraseña de envío".

// Al abrir un correo nuevo (o responder / reenviar): muestra una barra arriba
// del correo con el botón "Escribir contraseña", que abre el panel.
function onNewMessageComposeHandler(event) {
  var item = Office.context.mailbox.item;
  item.notificationMessages.addAsync("bloqueo", {
    type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
    message: "🔒 Este correo necesita contraseña para enviarse.",
    icon: "Icono.16",
    actions: [{
      actionText: "Escribir contraseña",
      actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
      commandId: "botonContrasena",
      contextData: "{}"
    }]
  }, function () {
    event.completed();
  });
}

// Al dar "Enviar": si el correo ya fue desbloqueado con la contraseña, lo deja salir.
// Si no, lo detiene y ofrece el botón "Escribir contraseña", que abre el panel.
function onMessageSendHandler(event) {
  Office.context.mailbox.item.sessionData.getAsync("desbloqueado", function (r) {
    if (r.status === Office.AsyncResultStatus.Succeeded && r.value === "si") {
      event.completed({ allowEvent: true });
    } else {
      event.completed({
        allowEvent: false,
        errorMessage: "Este correo necesita contraseña para enviarse. " +
                      "Da clic en «Escribir contraseña», desbloquéalo y vuelve a dar Enviar.",
        cancelLabel: "Escribir contraseña",
        commandId: "botonContrasena"
      });
    }
  });
}

Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
