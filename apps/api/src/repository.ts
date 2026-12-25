import type {
  DocRole,
  DocumentListPage,
  DocumentMeta,
  DocumentVersionMeta,
  TenantId,
  UserId,
} from '@genoffice/host-contract'

export interface CreateDocumentInput {
  tenantId: TenantId
  userId: UserId
  name: string
  mime: string
  bytes: Uint8Array
}

export interface PutContentInput {
  tenantId: TenantId
  userId: UserId
  documentId: string
  bytes: Uint8Array
  /** the version the client last read; required so two writers cannot silently clobber */
  ifMatch: number
  /** content type of the new version; keeps the existing one when omitted */
  mime?: string
}

export interface StoredVersion {
  meta: DocumentVersionMeta
  blobKey: string
  name: string
  mime: string
}

export interface ListDocumentsOptions {
  limit?: number
  cursor?: string
}

export interface AuditEntry {
  actorId: string
  action: string
  targetId: string
  detail: string | null
  createdAt: string
}

/**
 * Metadata service contract. SQLite is the local adapter; Postgres is the SaaS
 * adapter. Both must keep the same tenant scoping and version invariants, which
 * is what the HTTP layer and tests rely on.
 */
export interface DocumentRepository {
  migrate(): Promise<void>
  ensurePrincipal(tenantId: TenantId, userId: UserId, role?: DocRole): Promise<void>
  roleOf(tenantId: TenantId, userId: UserId): Promise<DocRole | null>
  createDocument(input: CreateDocumentInput): Promise<{
    document: DocumentMeta
    version: DocumentVersionMeta
  }>
  listDocuments(tenantId: TenantId, options?: ListDocumentsOptions): Promise<DocumentListPage>
  getDocument(tenantId: TenantId, documentId: string): Promise<DocumentMeta | null>
  getVersion(tenantId: TenantId, documentId: string, version?: number): Promise<StoredVersion>
  listVersions(tenantId: TenantId, documentId: string): Promise<DocumentVersionMeta[]>
  putContent(input: PutContentInput): Promise<{
    document: DocumentMeta
    version: DocumentVersionMeta
  }>
  renameDocument(input: {
    tenantId: TenantId
    userId: UserId
    documentId: string
    name: string
  }): Promise<DocumentMeta>
  softDelete(input: { tenantId: TenantId; userId: UserId; documentId: string }): Promise<void>
  listAudit(tenantId: TenantId, limit?: number): Promise<AuditEntry[]>
  close(): Promise<void>
}
