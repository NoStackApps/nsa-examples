class GASLoggerV2 {
    private webhookUrl: string | null;
    private verbosityLevel: number;
    private loggerId: string;
    private traceId: string;

    constructor(loggerId: string, webhookUrl: string | null = null, verbosityLevel: number = 1, traceId: string = '') {
        this.loggerId = loggerId;
        this.webhookUrl = webhookUrl;
        this.verbosityLevel = verbosityLevel;
        this.traceId = traceId;
    }

    setVerbosityLevel(level: number): void {
        this.verbosityLevel = level;
    }

    setTraceId(traceId: string): void {
        this.traceId = traceId;
    }

    getTraceId(): string {
        return this.traceId;
    }

    error(error: GASErrorV2): void {
        const originalErrorArray = error.originalError ? [error.originalError] : [];

        this.log('ERROR', error.source, error.message,
            error.context,
            originalErrorArray,
            error.traceId
        );
    }

    warn(source: string, message: string, context: any = {}, errors: any[] = [], traceId?: string): void {
        this.log('WARNING', source, message, context, errors, traceId);
    }

    info(source: string, message: string, context: any, traceId?: string): void {
        this.log('INFO', source, message, context, [], traceId);
    }

    debug(source: string, message: string, context: any = {}, errors: any[] = [], traceId?: string): void {
        this.log('DEBUG', source, message, context, errors, traceId);
    }

    private log(type: 'DEBUG' | 'INFO' | 'WARNING' | 'ERROR', source: string, message: string, context: any = {}, errors: any[] = [], traceId?: string): void {

        if (
            (this.verbosityLevel === 1 && type === 'ERROR') ||
            (this.verbosityLevel === 2 && (type === 'ERROR' || type === 'WARNING')) ||
            (this.verbosityLevel === 3 && (type === 'ERROR' || type === 'WARNING' || type === 'INFO')) ||
            (this.verbosityLevel === 4)
        ) {
            const logId = this.generateLogId();
            const timestamp = formatDateTime();
            const fullSource = `${source}`;
            const effectiveTraceId = traceId || this.traceId;

            const logEntry: any = {
                type: type,
                source: fullSource,
                message: message,
                timestamp: timestamp,
                logId: logId,
                traceId: effectiveTraceId,
                pipeline: this.loggerId,

            };
            if (context) {
                logEntry.context = context;
            }
            if (errors) {
                logEntry.errors = errors;
            }

            this.outputToConsole(type, logEntry);

            if (type === 'ERROR' && this.webhookUrl) {
                this.sendToChat(logEntry);
            }
        }
    }

    private outputToConsole(type: string, logEntry: any): void {
        switch (type) {
            case 'ERROR':
                console.error(JSON.stringify(logEntry, null, 2));
                break;
            case 'WARNING':
                console.warn(logEntry);
                break;
            case 'INFO':
                console.log(logEntry);
                break;
            case 'DEBUG':
                console.log(logEntry);
                break;
        }
    }

    private sendToChat(logEntry: { [key: string]: any }): void {
        if (!this.webhookUrl) return;

        const errorIcon = logEntry.type === 'ERROR' ? '❗ ' : '';

        const jsonCardData: CardData = {
            type: 'json',
            header: `${errorIcon}${logEntry.source}`,
            widgetSpecs: [
                {
                    header: 'Error',
                    collapsible: false,
                    data: {
                        'Pipeline': logEntry.pipeline,
                        'Message': logEntry.message,
                        'Timestamp': logEntry.timestamp,
                        'TraceId': logEntry.traceId,
                    },
                },
                {
                  header: 'Context',
                  collapsible: true,
                  data: logEntry.context || {},
                },
              {
                header: 'Error Stack',
                collapsible: true,
                data: logEntry.errors || [],
              },
              {
                header: 'Logs',
                collapsible: false,
                data: {
                    'LogId': logEntry.logId,
                    'TraceId': logEntry.traceId,
                },
              },
            ],
        };

        const card = CardFactory.createCardSpec(jsonCardData);

        const payload = {
            cardsV2: [
                {
                    cardId: 'errorCard',
                    card: card,
                },
            ],
        };

        const chatService = new GoogleChatService(this.webhookUrl);
        chatService.sendMessage(JSON.stringify(payload));
    }

    private generateLogId(): string {
        return Utilities.getUuid();
    }

    createChildLogger(traceId?: string): GASLoggerV2 {
        return new GASLoggerV2(
            this.loggerId,
            this.webhookUrl,
            this.verbosityLevel,
            traceId || this.traceId
        );
    }
}

export default GASLoggerV2;
