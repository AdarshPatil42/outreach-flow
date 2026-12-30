import { ConfigService } from "@nestjs/config";
import { Test } from "@nestjs/testing";
import { HealthController } from "./health.controller";

describe("HealthController", () => {
  it("returns ok status and Microsoft auth readiness", async () => {
    const moduleRef = await Test.createTestingModule({
      controllers: [HealthController],
      providers: [
        {
          provide: ConfigService,
          useValue: {
            get: () => ({ isConfigured: true }),
          },
        },
      ],
    }).compile();

    const controller = moduleRef.get(HealthController);
    const result = controller.check();

    expect(result.status).toBe("ok");
    expect(result.service).toBe("outreach-flow-backend");
    expect(result.phase).toBe(2);
    expect(result.microsoftAuthConfigured).toBe(true);
    expect(typeof result.timestamp).toBe("string");
  });
});
