import {
  ArgumentsHost,
  Catch,
  ExceptionFilter,
  HttpException,
  HttpStatus,
  Logger,
} from "@nestjs/common";
import type { Request, Response } from "express";

interface ErrorResponseBody {
  readonly statusCode: number;
  readonly code: string;
  readonly message: string;
  readonly details?: readonly string[];
  readonly path: string;
  readonly timestamp: string;
}

@Catch()
export class AllExceptionsFilter implements ExceptionFilter {
  private readonly logger = new Logger(AllExceptionsFilter.name);

  catch(exception: unknown, host: ArgumentsHost): void {
    const context = host.switchToHttp();
    const response = context.getResponse<Response>();
    const request = context.getRequest<Request>();

    let statusCode = HttpStatus.INTERNAL_SERVER_ERROR;
    let code = "INTERNAL_SERVER_ERROR";
    let message = "An unexpected server error occurred.";
    let details: readonly string[] | undefined;

    if (exception instanceof HttpException) {
      statusCode = exception.getStatus();
      const exceptionResponse = exception.getResponse();

      if (typeof exceptionResponse === "string") {
        message = exceptionResponse;
        code = HttpStatus[statusCode] ?? code;
      } else if (exceptionResponse && typeof exceptionResponse === "object") {
        const body = exceptionResponse as Record<string, unknown>;
        if (typeof body.code === "string") {
          code = body.code;
        } else if (typeof body.error === "string") {
          code = body.error.toUpperCase().replace(/\s+/g, "_");
        } else {
          code = HttpStatus[statusCode] ?? code;
        }

        if (Array.isArray(body.message)) {
          details = body.message.map((entry) => String(entry));
          message = "Request validation failed.";
          code = "VALIDATION_ERROR";
        } else if (typeof body.message === "string") {
          message = body.message;
        }
      }
    } else if (exception instanceof Error) {
      // Log only error name/message internally; never expose stack traces or tokens to clients.
      this.logger.error(`Unhandled error on ${request.method} ${request.path}: ${exception.name}`);
    } else {
      this.logger.error(`Unhandled non-error exception on ${request.method} ${request.path}`);
    }

    const payload: ErrorResponseBody = {
      statusCode,
      code,
      message,
      ...(details ? { details } : {}),
      path: request.path,
      timestamp: new Date().toISOString(),
    };

    response.status(statusCode).json(payload);
  }
}
