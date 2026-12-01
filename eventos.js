// Se ejecuta cada vez que se da "Enviar".
// Si el correo ya fue desbloqueado con la contraseña (desde el panel), lo deja salir.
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

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
