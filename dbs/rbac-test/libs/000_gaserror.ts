class GASErrorV2 extends Error {
    public name: string;
    public source: string;
    public context: Record<string, any>;
    public timestamp: string;
    public traceId: string;
    public originalError: string;

    constructor(
        message: string,
        source: string,
        context: Record<string, any> = {},
        traceId?: string
    ) {
        super(message);
        this.name = 'GASErrorV2';
        this.message = message;
        this.source = source;
        this.context = context;
        this.timestamp = formatDateTime();
        this.traceId = traceId || '';
        this.originalError = '';
    }

    setTraceId(traceId: string): this {
        this.traceId = traceId;
        return this;
    }

    getTraceId(): string {
        return this.traceId;
    }

    static isGASErrorV2(error: any): boolean {
        return error && error.name === 'GASErrorV2';
    }

    static handleError(
        error: any,
        message: string,
        source: string,
        context: Record<string, any> = {},
        traceId?: string
    ): never {
        throw GASErrorV2.wrapError(error, message, source, context, traceId);
    }

    static wrapError(
        error: any,
        message: string,
        source: string,
        context: Record<string, any> = {},
        traceId?: string
    ): GASErrorV2 {
        const newError = new GASErrorV2(message, source, context, traceId);

        if (GASErrorV2.isGASErrorV2(error)) {
            newError.originalError = error.message;
            if (!traceId && error.traceId) {
                newError.traceId = error.traceId;
            }
        } else if (error) {
            newError.originalError = error.toString();
        }

        return newError;
    }

    static fromErrorGASResponseV2(response: any): GASErrorV2 {
        const parsedError = response.error;
        if (parsedError && parsedError.name === 'GASErrorV2' && parsedError.message && parsedError.source) {
            const err = new GASErrorV2(
                parsedError.message,
                parsedError.source,
                parsedError.context || {},
                parsedError.traceId
            );
            err.originalError = parsedError.originalError || '';
            return err;
        }
        throw new GASErrorV2(
            "Invalid GASErrorV2 response",
            "GASErrorV2.fromErrorGASResponseV2",
            { response }
        );
    }

    toJson(): string {
        return JSON.stringify({
            name: this.name,
            source: this.source,
            message: this.message,
            context: this.context,
            timestamp: this.timestamp,
            traceId: this.traceId,
            originalError: this.originalError
        }, null, 2);
    }
}

export default GASErrorV2;
