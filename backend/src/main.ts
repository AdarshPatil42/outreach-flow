import { Logger, ValidationPipe } from "@nestjs/common";
import { ConfigService } from "@nestjs/config";
import { NestFactory } from "@nestjs/core";
import { DocumentBuilder, SwaggerModule } from "@nestjs/swagger";
import cookieParser from "cookie-parser";
import * as fs from "fs";
import helmet from "helmet";
import * as os from "os";
import * as path from "path";
import { AppModule } from "./app.module";
import { SESSION_COOKIE_NAME } from "./auth/guards/auth.guard";
import { AllExceptionsFilter } from "./common/filters/all-exceptions.filter";
import type { AppConfig } from "./config/configuration";

function loadHttpsOptions(sslEnabled: boolean): { key: Buffer; cert: Buffer } | undefined {
  if (!sslEnabled) {
    return undefined;
  }

  const certDir = path.join(os.homedir(), ".office-addin-dev-certs");
  const certPath = path.join(certDir, "localhost.crt");
  const keyPath = path.join(certDir, "localhost.key");

  if (fs.existsSync(certPath) && fs.existsSync(keyPath)) {
    return {
      key: fs.readFileSync(keyPath),
      cert: fs.readFileSync(certPath),
    };
  }

  Logger.warn(
    "SSL_ENABLED=true, but office-addin-dev-certs were not found in ~/.office-addin-dev-certs. Falling back to HTTP for this startup.",
    "Bootstrap"
  );
  return undefined;
}

async function bootstrap(): Promise<void> {
  const sslEnabled = (process.env.SSL_ENABLED ?? "true").toLowerCase() !== "false";
  const httpsOptions = loadHttpsOptions(sslEnabled);

  const app = await NestFactory.create(AppModule, {
    ...(httpsOptions ? { httpsOptions } : {}),
  });

  const configService = app.get(ConfigService);
  const port = configService.get<AppConfig["port"]>("port") ?? 3001;
  const frontendUrl =
    configService.get<AppConfig["frontendUrl"]>("frontendUrl") ?? "https://localhost:3000";

  app.setGlobalPrefix("api");
  app.use(helmet());
  app.use(cookieParser());

  app.enableCors({
    origin: frontendUrl,
    credentials: true,
    methods: ["GET", "POST", "OPTIONS"],
    allowedHeaders: ["Content-Type", "Accept"],
  });

  app.useGlobalPipes(
    new ValidationPipe({
      whitelist: true,
      forbidNonWhitelisted: true,
      transform: true,
    })
  );

  app.useGlobalFilters(new AllExceptionsFilter());

  const swaggerConfig = new DocumentBuilder()
    .setTitle("OutreachFlow API")
    .setDescription(
      "Backend API for OutreachFlow Microsoft OAuth authentication and Microsoft Graph email sending (Phase 2)."
    )
    .setVersion("0.2.0")
    .addCookieAuth(SESSION_COOKIE_NAME)
    .build();

  const document = SwaggerModule.createDocument(app, swaggerConfig);
  SwaggerModule.setup("api/docs", app, document);

  await app.listen(port);

  const protocol = httpsOptions ? "https" : "http";
  Logger.log(`OutreachFlow backend running at ${protocol}://localhost:${port}/api`, "Bootstrap");
  Logger.log(`Swagger docs available at ${protocol}://localhost:${port}/api/docs`, "Bootstrap");
}

void bootstrap();
