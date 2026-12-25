/** One X.509 certificate, flattened for display */
export interface CertificateInfo {
  /** Subject common name, falling back to the whole subject when no CN is present */
  commonName: string
  /** Full subject, one RDN per line ("CN=…") */
  subject: string
  issuerCommonName: string
  issuer: string
  /** Hex, upper case, no separators */
  serialNumber: string
  /** ISO 8601 */
  validFrom: string
  validTo: string
  /** SHA-256 fingerprint, "AA:BB:…" */
  fingerprint: string
  /** e.g. "RSA 2048", "EC prime256v1" */
  keyAlgorithm: string
  selfSigned: boolean
}

export type CertificateErrorCode =
  | 'cert-password'
  | 'cert-invalid'
  | 'cert-unsupported-key'
  | 'cert-no-key'
  /** The system store holds the key but will not hand it over */
  | 'cert-not-exportable'
  | 'cert-store-locked'
  | 'cert-store-tool-missing'
  /** The system store is not supported on this platform (macOS for now) */
  | 'cert-store-unsupported'

/** A signing identity found in the operating system's certificate store */
export interface SystemCertificateInfo {
  /** Opaque id for this view; pass it where a picked certificate file's id goes */
  certId: string
  label: string
  commonName: string
  issuerCommonName: string
  /** ISO 8601 */
  validTo: string
  expired: boolean
}

export type SystemStoreIssue = 'nss-tools-missing' | 'store-locked' | 'platform-unsupported'

export interface ListSystemCertificatesResult {
  certs: SystemCertificateInfo[]
  issues: SystemStoreIssue[]
}

export type InspectCertificateResult =
  | { ok: true; signer: CertificateInfo; chain: CertificateInfo[] }
  | { ok: false; error: CertificateErrorCode }

export type SignaturePosition = 'bottom-right' | 'bottom-left' | 'top-right' | 'top-left' | 'center'

export interface SignWithCertificateRequest {
  path: string
  /** Opaque id returned by pickCertificate for this view */
  certId: string
  password: string
  /** Unlocks a locked system store (NSS) when the identity has to be exported again */
  storePassword?: string
  reason?: string
  location?: string
  contactInfo?: string
  /** Makes this a certifying signature (DocMDP); only valid for a document with no signatures yet */
  certifyLevel?: 1 | 2 | 3
  /** Visible signature box; omitted = invisible signature */
  visible?: {
    pageIndex: number
    position: SignaturePosition
    /** Box size in PDF points */
    width: number
    height: number
    /** base64 PNG of the box contents, drawn by the renderer (any script or font) */
    png: string
  }
}

export type SignWithCertificateResult =
  | { ok: true; path: string }
  | { ok: false; cancelled: true }
  | {
      ok: false
      cancelled?: false
      error: CertificateErrorCode | 'pdf-encrypted' | 'sign-failed'
      message?: string
    }

/** Extract pages into a new PDF written to the GenOffice save dir and opened in a new tab */
export interface ExtractPagesRequest {
  path: string
  /** Page indices in the file as saved (the renderer flushes first, so visible positions) */
  pages: number[]
  suggestedName: string
}

export type ExtractPagesResult = { ok: true; savedPath: string } | { ok: false; error: string }

/** Insert (merge) another PDF after a page of the current file: main process shows a picker and writes back immediately */
export interface InsertPdfRequest {
  path: string
  /** Insert after this original page index; -1 means front of the document */
  afterPageIndex: number
}

export type InsertPdfResult =
  { ok: true; insertedCount: number } | { ok: true; canceled: true } | { ok: false; error: string }

/** Insert a blank page (sized like the neighboring page) and write back immediately — no dialog */
export interface InsertBlankPageRequest {
  path: string
  /** Insert after this original page index; -1 means front of the document */
  afterPageIndex: number
}

export type InsertBlankPageResult = { ok: true } | { ok: false; error: string }

/** Split the file into chunks of chunkSize pages: main shows a folder picker and writes one PDF per chunk */
export interface SplitPdfRequest {
  path: string
  chunkSize: number
  /** Base for output file names: <baseName>-1.pdf, <baseName>-2.pdf, … */
  baseName: string
}

export type SplitPdfResult =
  | { ok: true; savedDir: string; count: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

/** Merge the current file with other PDFs into a new file: main shows a multi-file picker then a save dialog */
export interface MergePdfRequest {
  path: string
  suggestedName: string
}

export type MergePdfResult =
  | { ok: true; savedPath: string; appendedCount: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

/** N-up imposition (WPS "merge pages"): every perSheet pages onto one sheet, saved as a new file */
export interface MergePagesRequest {
  path: string
  /** Pages per sheet, 2-16 */
  perSheet: number
  /** Fill order: horizontal = left→right then down, vertical = top→bottom then right */
  direction: 'horizontal' | 'vertical'
  /** Draw hairline separators on the internal cell boundaries */
  separator: boolean
  suggestedName: string
}

export type MergePagesResult =
  { ok: true; savedPath: string } | { ok: true; canceled: true } | { ok: false; error: string }

/** Replace pages with all pages of another PDF (main shows a picker), written back in place */
export interface ReplacePagesRequest {
  path: string
  /** Original page indices to replace */
  pages: number[]
}

export type ReplacePagesResult =
  | { ok: true; removed: number; inserted: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

/** The file put back as it was around a change written in place (Undo and Redo of that change) */
export interface RestoreFileRequest {
  path: string
  /** from `snapshotFile` */
  snapshot: string
}

export type SnapshotFileResult = { ok: true; snapshot: string } | { ok: false; error: string }

export type RestoreFileResult = { ok: true } | { ok: false; error: string }

/** Resize all pages to a target paper size (points), content scaled to fit; written back in place */
export interface SetPageSizeRequest {
  path: string
  width: number
  height: number
}

export type SetPageSizeResult = { ok: true } | { ok: false; error: string }

/** Split every page into a grid of pages (inverse of merge pages), written to the
 * GenOffice save dir and opened in a new tab */
export interface SplitPagesRequest {
  path: string
  perPage: 2 | 4 | 9
  suggestedName: string
}

export type SplitPagesResult = { ok: true; savedPath: string } | { ok: false; error: string }

/** Shrink the CropBox of the given pages to a fractional rect of the displayed page; in place */
export interface CropPagesRequest {
  path: string
  /** Original page indices */
  pages: number[]
  /** Fractions of the displayed page (after /Rotate), y down from the top */
  rect: { l: number; t: number; r: number; b: number }
}

export type CropPagesResult = { ok: true } | { ok: false; error: string }

/** Export pages as PNG or JPEG: renderer rasterizes the bitmaps, main process shows a dialog and writes to disk */
export interface ExportImagesRequest {
  /** base64 PNGs or JPEGs (without the data: prefix), in page order, matching format */
  images: string[]
  /** 1-based page numbers, same length as images, used for file names */
  pageNumbers: number[]
  baseName: string
  /** Image encoding; anything other than 'jpg' falls back to png */
  format: 'png' | 'jpg'
}

export type ExportImagesResult =
  | { ok: true; savedDir: string; count: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }
