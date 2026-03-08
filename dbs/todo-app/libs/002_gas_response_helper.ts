class GASStatusV2 {
  type: 'OK' | 'WARNING' | 'ERROR';
  message?: string;
  timestamp: string;
  traceId?: string;
  error?: {
    name: string;
    source: string;
    message: string;
    context?: Record<string, any>;
    originalError?: string;
  };

  constructor(type: 'OK' | 'WARNING' | 'ERROR', message?: string, traceId?: string, error?: any) {
    this.type = type;
    this.timestamp = formatDateTime();
    this.traceId = traceId;

    // Set message for OK and WARNING types
    if ((type === 'OK' || type === 'WARNING') && message) {
      this.message = message;
    }

    // Embed error details in status for ERROR type
    if (type === 'ERROR' && error) {
      this.error = error;
    }
  }

  static OK(message?: string, traceId?: string): GASStatusV2 {
    return new GASStatusV2('OK', message, traceId);
  }

  static Warning(message?: string, traceId?: string): GASStatusV2 {
    return new GASStatusV2('WARNING', message, traceId);
  }

  static Error(traceId?: string, error?: any): GASStatusV2 {
    return new GASStatusV2('ERROR', undefined, traceId, error);
  }
}

class GASResponseV2 {
  status: GASStatusV2;
  result?: { [key: string]: any };

  constructor(status: GASStatusV2, result?: { [key: string]: any }) {
    this.status = status;

    // Only include result for success/warning if provided
    if ((status.type === 'OK' || status.type === 'WARNING') && result !== undefined) {
      this.result = result;
    }
  }

  static success(message?: string, result?: { [key: string]: any }, traceId?: string): GASResponseV2 {
    return new GASResponseV2(GASStatusV2.OK(message, traceId), result);
  }

  static warning(message?: string, result?: { [key: string]: any }, traceId?: string): GASResponseV2 {
    return new GASResponseV2(GASStatusV2.Warning(message, traceId), result);
  }

  static error(error: any): GASResponseV2 {
    let errorObj: any;
    let traceId: string | undefined;

    if (error && error.name === 'GASErrorV2') {
      traceId = error.traceId;
      errorObj = {
        name: error.name,
        source: error.source,
        message: error.message
      };

      // Only include context if not empty
      if (error.context && Object.keys(error.context).length > 0) {
        errorObj.context = error.context;
      }

      // Only include originalError if it exists and is not empty
      if (error.originalError && error.originalError.trim() !== '') {
        errorObj.originalError = error.originalError;
      }
    } else {
      errorObj = {
        name: 'Error',
        source: 'Unknown',
        message: error?.message || error?.toString() || 'Unknown error'
      };
    }

    return new GASResponseV2(GASStatusV2.Error(traceId, errorObj));
  }

  toString(): string {
    return JSON.stringify(this, null, 2);
  }

  getTraceId(): string | undefined {
    return this.status.traceId;
  }
}

class GASResponseBuilderV2 {
  private traceId?: string;
  private startTime?: number;
  private operationId?: string;

  constructor(traceId?: string) {
    this.traceId = traceId;
    this.startTime = new Date().getTime();
    this.operationId = Utilities.getUuid();
  }

  setTraceId(traceId: string): this {
    this.traceId = traceId;
    return this;
  }

  setOperationId(operationId: string): this {
    this.operationId = operationId;
    return this;
  }

  success(message?: string, result?: { [key: string]: any }): GASResponseV2 {
    return GASResponseV2.success(message, result, this.traceId);
  }

  warning(message?: string, result?: { [key: string]: any }): GASResponseV2 {
    return GASResponseV2.warning(message, result, this.traceId);
  }

  error(error: any): GASResponseV2 {
    // Ensure error has traceId set if it's a GASErrorV2
    if (error && error.name === 'GASErrorV2' && !error.traceId && this.traceId) {
      error.setTraceId(this.traceId);
    }
    return GASResponseV2.error(error);
  }

  criticalError(message: string): never {
    throw new Error(message);
  }
}

export { GASStatusV2, GASResponseV2, GASResponseBuilderV2 };
