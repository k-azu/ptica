/**
 * An error that names its cause with a code, so that a host branches on the code and not on the message. Each package
 * throws it where an error leaves the package. @ptica/core exports the same class.
 */
export class OperationError extends Error {
  readonly code: string;
  constructor(code: string, message: string) {
    super(message);
    this.name = "OperationError";
    this.code = code;
  }
}
