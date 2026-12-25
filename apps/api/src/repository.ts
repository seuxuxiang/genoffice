import type { DocRole, DocumentMeta, DocumentVersionMeta } from '@genoffice/host-contract'

export interface CreateDocumentInput {
  tenantId: string
  userId: string
  name: string
  mime: string
  bytes: Uint8Array
}

export interface PutContentInput {
  tenantId: string
  userId: string
  documentId: string
  /** version the writer read; the write only lands when it is still the head */
  ifMatch: number
  bytes: Uint8Array
  mime?: string
}

export interface RenameInput {
  tenantId: string
  userId: string
  documentId: string
  name: string
}

export interface DocumentVersionRef {
  meta: DocumentVersionMeta
  name: string
  mime: string
  blobKey: string
}

export interface AuditEntry {
  id: string
  tenantId: string
  userId: string
  action: string
  documentId: string | null
  detail: string | null
  createdAt: string
}

export interface ListOptions {
  limit?: number
  cursor?: string | null
}

/**
 * The persistence contract. SQLite, Postgres and the in-memory store share it,
 * so every driver has the same isolation, versioning and audit semantics.
 */
export interface DocumentRepository {
  migrate(): Promise<void>
  close(): Promise<void>
  ensurePrincipal(tenantId: string, userId: string, role?: DocRole): Promise<void>
  roleOf(tenantId: string, userId: string): Promise<DocRole | null>
  createDocument(input: CreateDocumentInput): Promise<DocumentMeta>
  listDocuments(
    tenantId: string,
    options?: ListOptions,
  ): Promise<{ documents: DocumentMeta[]; nextCursor: string | null }>
  getDocument(tenantId: string, documentId: string): Promise<DocumentMeta>
  /** `version` omitted means the current head */
  getVersion(tenantId: string, documentId: string, version?: number): Promise<DocumentVersionRef>
  listVersions(tenantId: string, documentId: string): Promise<DocumentVersionMeta[]>
  putContent(input: PutContentInput): Promise<DocumentMeta>
  renameDocument(input: RenameInput): Promise<DocumentMeta>
  softDelete(input: { tenantId: string; userId: string; documentId: string }): Promise<void>
  listAudit(tenantId: string, limit?: number): Promise<AuditEntry[]>
}
