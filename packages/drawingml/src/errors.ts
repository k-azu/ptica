/**
 * An error that names its cause with a code, so that a host branches on the code and not on the message. Each package
 * throws it where an error leaves the package. @ptica/core exports the same class. An error that wraps another, such
 * as one that an extension threw, passes it as the cause.
 */
export class OperationError extends Error {
  readonly code: string;
  constructor(code: string, message: string, options?: ErrorOptions) {
    super(message, options);
    this.name = "OperationError";
    this.code = code;
  }
}
