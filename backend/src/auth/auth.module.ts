import { ConfidentialClientApplication, type Configuration } from "@azure/msal-node";
import { Module } from "@nestjs/common";
import { AuthController } from "./auth.controller";
import { AuthService, MSAL_CLIENT_FACTORY } from "./auth.service";
import { AuthGuard } from "./guards/auth.guard";
import { SessionService } from "./session.service";
import { TokenCacheService } from "./token-cache.service";

@Module({
  controllers: [AuthController],
  providers: [
    TokenCacheService,
    SessionService,
    AuthGuard,
    {
      provide: MSAL_CLIENT_FACTORY,
      useValue: (config: Configuration) => new ConfidentialClientApplication(config),
    },
    AuthService,
  ],
  exports: [AuthService, AuthGuard, SessionService],
})
export class AuthModule {}
