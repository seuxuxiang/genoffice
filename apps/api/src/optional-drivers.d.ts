/**
 * Optional drivers are imported only when the matching driver is configured,
 * and are not part of the default install. Their published types are therefore
 * declared loosely here instead of pulling the SDKs in as dependencies.
 */

declare module 'pg' {
  export interface QueryResult<R = Record<string, unknown>> {
    rows: R[]
    rowCount: number | null
  }

  export interface PoolClient {
    query<R = Record<string, unknown>>(text: string, values?: unknown[]): Promise<QueryResult<R>>
    release(): void
  }

  export class Pool {
    constructor(config: { connectionString: string })
    query<R = Record<string, unknown>>(text: string, values?: unknown[]): Promise<QueryResult<R>>
    connect(): Promise<PoolClient>
    end(): Promise<void>
  }
}

declare module '@aws-sdk/client-s3' {
  export class S3Client {
    constructor(config: Record<string, unknown>)
    send(command: unknown): Promise<unknown>
  }

  export class PutObjectCommand {
    constructor(input: Record<string, unknown>)
  }

  export class GetObjectCommand {
    constructor(input: Record<string, unknown>)
  }

  export class DeleteObjectCommand {
    constructor(input: Record<string, unknown>)
  }
}
