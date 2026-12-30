import { INestApplication, ValidationPipe } from "@nestjs/common";
import { Test } from "@nestjs/testing";
import cookieParser from "cookie-parser";
import request from "supertest";
import { AppModule } from "../src/app.module";
import { SESSION_COOKIE_NAME } from "../src/auth/guards/auth.guard";
import { SessionService } from "../src/auth/session.service";
import { AllExceptionsFilter } from "../src/common/filters/all-exceptions.filter";

describe("OutreachFlow Backend (integration)", () => {
  let app: INestApplication;
  let sessionService: SessionService;

  beforeAll(async () => {
    const moduleRef = await Test.createTestingModule({
      imports: [AppModule],
    }).compile();

    app = moduleRef.createNestApplication();
    app.setGlobalPrefix("api");
    app.use(cookieParser());
    app.useGlobalPipes(
      new ValidationPipe({
        whitelist: true,
        forbidNonWhitelisted: true,
        transform: true,
      })
    );
    app.useGlobalFilters(new AllExceptionsFilter());
    await app.init();

    sessionService = app.get(SessionService);
  });

  afterAll(async () => {
    await app.close();
  });

  it("GET /api/health returns service status", async () => {
    const res = await request(app.getHttpServer()).get("/api/health").expect(200);
    expect(res.body.status).toBe("ok");
    expect(res.body.service).toBe("outreach-flow-backend");
  });

  it("GET /api/auth/status returns unauthenticated when no cookie is present", async () => {
    const res = await request(app.getHttpServer()).get("/api/auth/status").expect(200);
    expect(res.body.authenticated).toBe(false);
  });

  it("GET /api/auth/profile rejects unauthenticated requests with 401", async () => {
    const res = await request(app.getHttpServer()).get("/api/auth/profile").expect(401);
    expect(res.body.code).toBe("NOT_AUTHENTICATED");
  });

  it("POST /api/email/send-test rejects unauthenticated requests with 401", async () => {
    await request(app.getHttpServer())
      .post("/api/email/send-test")
      .send({ to: "a@b.com", subject: "Hi", body: "Hello" })
      .expect(401);
  });

  it("POST /api/email/send-test validates DTO fields when authenticated", async () => {
    const session = sessionService.createSession({
      userId: "test-user",
      account: {
        homeAccountId: "test-user",
        environment: "login.windows.net",
        tenantId: "tenant-1",
        username: "tester@contoso.com",
        localAccountId: "local-1",
      },
      profile: {
        id: "graph-1",
        displayName: "Tester",
        email: "tester@contoso.com",
      },
      accountMismatch: false,
    });

    const res = await request(app.getHttpServer())
      .post("/api/email/send-test")
      .set("Cookie", `${SESSION_COOKIE_NAME}=${session.sessionId}`)
      .send({ to: "not-an-email", subject: "", body: "" })
      .expect(400);

    expect(res.body.code).toBe("VALIDATION_ERROR");
    expect(Array.isArray(res.body.details)).toBe(true);
  });
});
