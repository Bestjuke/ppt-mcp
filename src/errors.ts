export type ErrorCode =
  | "FILE_NOT_FOUND"
  | "INVALID_FILE_NAME"
  | "SLIDE_NOT_FOUND"
  | "SHAPE_NOT_FOUND"
  | "LAYOUT_NOT_FOUND"
  | "ASSET_NOT_FOUND"
  | "UNSUPPORTED_OPERATION"
  | "WRITE_FAILED";

export class PptMcpError extends Error {
  readonly code: ErrorCode;
  readonly context?: Record<string, unknown>;

  constructor(
    code: ErrorCode,
    message: string,
    context?: Record<string, unknown>
  ) {
    super(message);
    this.name = "PptMcpError";
    this.code = code;
    this.context = context;
  }

  toJSON() {
    return {
      error: true,
      code: this.code,
      message: this.message,
      context: this.context,
    };
  }
}

export function formatToolError(err: unknown): string {
  if (err instanceof PptMcpError) {
    return JSON.stringify(err.toJSON(), null, 2);
  }
  if (err instanceof Error) {
    return JSON.stringify(
      { error: true, code: "WRITE_FAILED", message: err.message },
      null,
      2
    );
  }
  return JSON.stringify(
    { error: true, code: "WRITE_FAILED", message: String(err) },
    null,
    2
  );
}
