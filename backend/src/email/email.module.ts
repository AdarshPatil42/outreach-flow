import { Module } from "@nestjs/common";
import { AuthModule } from "../auth/auth.module";
import { EmailController } from "./email.controller";
import { EmailService } from "./email.service";
import { EMAIL_PROVIDER } from "./providers/email-provider.interface";
import { GraphEmailProvider } from "./providers/graph.provider";

@Module({
  imports: [AuthModule],
  controllers: [EmailController],
  providers: [
    EmailService,
    {
      provide: EMAIL_PROVIDER,
      useClass: GraphEmailProvider,
    },
  ],
  exports: [EmailService],
})
export class EmailModule {}
