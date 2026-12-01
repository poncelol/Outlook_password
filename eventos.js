// Eventos del complemento "Contraseña de envío".
// Regla: cada evento SIEMPRE termina (event.completed) aunque algo falle o tarde,
// para que Outlook nunca se quede "procesando el mensaje".

var CLAVE_LOCAL = "contrasena_envio_hasta";   // la escribe el panel al desbloquear
var ESPERA_MS = 3000;

function desbloqueoLocal() {
  try {
    var hasta = parseInt(localStorage.getItem(CLAVE_LOCAL) || "0", 10);
    return hasta > Date.now();
  } catch (e) {
    return false;
  }
}

function olvidarDesbloqueo() {
  try { localStorage.removeItem(CLAVE_LOCAL); } catch (e) { }
}

// Al abrir un correo nuevo (o responder / reenviar): barra con el botón "Escribir contraseña".
function onNewMessageComposeHandler(event) {
  var listo = false;
  function fin() { if (!listo) { listo = true; event.completed(); } }
  setTimeout(fin, ESPERA_MS);
  try {
    Office.context.mailbox.item.notificationMessages.addAsync("bloqueo", {
      type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
      message: "🔒 Este correo necesita contraseña para enviarse.",
      icon: "Icono.16",
      actions: [{
        actionText: "Escribir contraseña",
        actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
        commandId: "botonContrasena",
        contextData: "{}"
      }]
    }, fin);
  } catch (e) {
    fin();
  }
}

// Al dar "Enviar": deja salir el correo solo si fue desbloqueado con la contraseña.
function onMessageSendHandler(event) {
  var listo = false;

  function decidir(desbloqueado) {
    if (listo) return;
    listo = true;
    if (desbloqueado) {
      olvidarDesbloqueo();               // un desbloqueo = un envío
      event.completed({ allowEvent: true });
      return;
    }
    var msg = "Este correo necesita contraseña para enviarse. " +
              "Da clic en «Escribir contraseña», desbloquéalo y vuelve a dar Enviar.";
    try {
      event.completed({ allowEvent: false, errorMessage: msg,
                        cancelLabel: "Escribir contraseña", commandId: "botonContrasena" });
    } catch (e) {
      event.completed({ allowEvent: false,
                        errorMessage: msg.replace("Da clic en «Escribir contraseña»",
                                                  "Abre el botón «Contraseña» de la cinta") });
    }
  }

  setTimeout(function () { decidir(desbloqueoLocal()); }, ESPERA_MS);
  try {
    Office.context.mailbox.item.sessionData.getAsync("desbloqueado", function (r) {
      var porCorreo = r && r.status === Office.AsyncResultStatus.Succeeded && r.value === "si";
      decidir(porCorreo || desbloqueoLocal());
    });
  } catch (e) {
    decidir(desbloqueoLocal());
  }
}

Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
