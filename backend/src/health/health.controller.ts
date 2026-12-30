import { Controller, Get } from "@nestjs/common";
import { ConfigService } from "@nestjs/config";
import { ApiOkResponse, ApiOperation, ApiTags } from "@nestjs/swagger";
import type { AppConfig } from "../config/configuration";

@ApiTags("Health")
@Controller("health")
export class HealthController {
  constructor(private readonly configService: ConfigService) {}

  @Get()
  @ApiOperation({ summary: "Check backend service health and configuration readiness" })
  @ApiOkResponse({
    description: "Service is running",
    schema: {
      example: {
        status: "ok",
        service: "outreach-flow-backend",
        phase: 2,
        microsoftAuthConfigured: false,
        timestamp: "2026-12-30T07:00:00.000Z",
      },
    },
  })
  check() {
    const microsoft = this.configService.get<AppConfig["microsoft"]>("microsoft");
    return {
      status: "ok",
      service: "outreach-flow-backend",
      phase: 2,
      microsoftAuthConfigured: Boolean(microsoft?.isConfigured),
      timestamp: new Date().toISOString(),
    };
  }
}
