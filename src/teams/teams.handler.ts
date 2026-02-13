import { ActivityHandler, TurnContext } from 'botbuilder';
import { WhatsappService } from '../whatsapp/whatsapp.service';

export class TeamsActivityHandler extends ActivityHandler {
  constructor(private whatsappService: WhatsappService) {
    super();

    // Escuchar mensajes
    this.onMessage(async (context, next) => {
      const threadId = context.activity.conversation.id;

      // Limpiar el texto (Teams suele meter <at>BotName</at>)
      const cleanText = TurnContext.removeRecipientMention(context.activity);

      console.log(
        `📩 Mensaje recibido de Teams en hilo ${threadId}: ${cleanText}`,
      );

      // Lógica inversa: Encontrar usuario de WA por ThreadID y responder
      // Necesitarás exponer un método en WhatsappService para esto
      await this.whatsappService.sendMessageToWhatsappByThreadId(
        threadId,
        cleanText.trim(),
      );

      await next();
    });
  }
}
