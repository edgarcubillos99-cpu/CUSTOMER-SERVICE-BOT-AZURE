import { Module, forwardRef } from '@nestjs/common';
import { BotService } from './bot.service';
import { TeamsController } from './teams.controller';
import { TeamsService } from './teams.service';
import { WhatsappModule } from '../whatsapp/whatsapp.module';
import { MessagesModule } from '../messages/messages.module';
import { ConfigModule } from '@nestjs/config';
import { TypeOrmModule } from '@nestjs/typeorm';
import { Conversation } from '../common/entities/conversation.entity';

@Module({
  imports: [
    forwardRef(() => WhatsappModule),
    MessagesModule,
    ConfigModule,
    // Necesario para ConversationsService
    TypeOrmModule.forFeature([Conversation]),
  ],
  providers: [BotService, TeamsService],
  controllers: [TeamsController],
  exports: [BotService, TeamsService],
})
export class TeamsModule {}
