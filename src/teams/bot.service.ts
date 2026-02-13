import { Injectable, OnModuleInit } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import {
  CloudAdapter,
  ConfigurationServiceClientCredentialFactory,
  createBotFrameworkAuthenticationFromConfiguration,
  TurnContext,
  ConversationParameters,
  Activity,
  ActivityTypes,
  ConversationReference,
} from 'botbuilder';

@Injectable()
export class BotService implements OnModuleInit {
  public adapter: CloudAdapter;

  constructor(private configService: ConfigService) {}

  onModuleInit() {
    // 1. Configuración de credenciales
    const credentialsFactory = new ConfigurationServiceClientCredentialFactory({
      MicrosoftAppId: this.configService.get<string>('microsoftAppId'),
      MicrosoftAppPassword: this.configService.get<string>(
        'microsoftAppPassword',
      ),
      MicrosoftAppType: this.configService.get<string>('microsoftAppType'),
      MicrosoftAppTenantId: this.configService.get<string>(
        'microsoftAppTenantId',
      ),
    });

    // 2. Crear autenticación
    const botFrameworkAuthentication =
      createBotFrameworkAuthenticationFromConfiguration(
        null,
        credentialsFactory,
      );

    // 3. Inicializar el Adapter (El conductor)
    this.adapter = new CloudAdapter(botFrameworkAuthentication);

    // Manejo de errores global del bot
    this.adapter.onTurnError = async (context, error) => {
      console.error(`\n [onTurnError] unhandled error: ${error}`);
      await context.sendTraceActivity(
        'OnTurnError Trace',
        `${error}`,
        'https://www.botframework.com/schemas/error',
        'TurnError',
      );
    };
  }

  /**
   * Crea una NUEVA conversación (hilo) en un Canal de Teams
   */
  async createNewThread(text: string, attachmentUrl?: string): Promise<string> {
    const appId = this.configService.get<string>('microsoftAppId');
    const channelId = this.configService.get<string>('teamsChannelId');
    const serviceUrl = this.configService.get<string>('teamsServiceUrl');

    if (!appId || !channelId || !serviceUrl) {
      throw new Error(
        'Faltan credenciales requeridas: microsoftAppId, teamsChannelId o teamsServiceUrl',
      );
    }

    // Definir la actividad (mensaje)
    let messageText = text;
    if (attachmentUrl) {
      // Lógica simple para attachment (más adelante se perfecciona)
      messageText += `\n\n[Ver Adjunto](${attachmentUrl})`;
    }

    const activity: Partial<Activity> = {
      type: ActivityTypes.Message,
      text: messageText,
    };

    // Crear ConversationParameters
    const conversationParameters: ConversationParameters = {
      isGroup: true,
      bot: {
        id: appId,
        name: 'Bot',
      },
      channelData: {
        channel: {
          id: channelId,
        },
      },
      activity: activity as Activity,
    };

    return new Promise((resolve, reject) => {
      this.adapter
        .createConversationAsync(
          appId,
          channelId,
          serviceUrl,
          '',
          conversationParameters,
          (context) => {
            const ref = TurnContext.getConversationReference(context.activity);
            if (!ref.conversation?.id) {
              reject(
                new Error('No se pudo obtener el ID de la conversación creada'),
              );
              return Promise.resolve();
            }
            const newConversationId = ref.conversation.id;
            console.log('✅ Hilo creado en Teams:', newConversationId);
            resolve(newConversationId);
            return Promise.resolve();
          },
        )
        .catch((err) => {
          console.error('Error creando hilo:', err);
          reject(err instanceof Error ? err : new Error(String(err)));
        });
    });
  }

  /**
   * Responde a un hilo existente
   */
  async replyToThread(threadId: string, text: string) {
    const appId = this.configService.get<string>('microsoftAppId');
    const serviceUrl = this.configService.get<string>('teamsServiceUrl');
    const channelId = this.configService.get<string>('teamsChannelId');

    if (!appId || !serviceUrl || !channelId) {
      throw new Error(
        'Faltan credenciales requeridas: microsoftAppId, teamsServiceUrl o teamsChannelId',
      );
    }

    // Referencia para saber dónde responder
    const conversationReference: ConversationReference = {
      conversation: {
        id: threadId,
        isGroup: true,
        conversationType: 'channel',
        name: threadId,
      },
      bot: {
        id: appId,
        name: 'Bot',
      },
      serviceUrl: serviceUrl,
      channelId: channelId,
    };

    await this.adapter.continueConversationAsync(
      appId,
      conversationReference,
      async (context) => {
        await context.sendActivity(text);
        console.log(`✅ Respuesta enviada al hilo ${threadId}`);
      },
    );
  }
}
