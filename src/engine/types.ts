/**
 * ONLYOFFICE AVS file format identifiers used by x2t-wasm TaskQueueDataConvert XML.
 * Reference: ONLYOFFICE/core DesktopEditor/common/FileTypes.h
 */
export const AvsFileType = {
  // Word / Text
  DOCX: 65,
  DOC: 66,
  ODT: 67,
  RTF: 68,
  TXT: 69,
  DOCY_BIN: 8193, // ONLYOFFICE internal Word binary format

  // Excel / Spreadsheet
  XLSX: 257,
  XLS: 258,
  ODS: 259,
  CSV: 260,
  XLSY_BIN: 8194, // ONLYOFFICE internal Cell binary format

  // PowerPoint / Presentation
  PPTX: 129,
  PPT: 130,
  ODP: 131,
  PPTY_BIN: 8195, // ONLYOFFICE internal Slide binary format

  // Cross-platform
  PDF: 513,
  PDFA: 521,
} as const;

export type AvsFileTypeValue = (typeof AvsFileType)[keyof typeof AvsFileType];

export function extensionToAvsFormat(ext: string): AvsFileTypeValue {
  switch (ext.toLowerCase()) {
    case 'docx':
      return AvsFileType.DOCX;
    case 'doc':
      return AvsFileType.DOC;
    case 'odt':
      return AvsFileType.ODT;
    case 'rtf':
      return AvsFileType.RTF;
    case 'txt':
      return AvsFileType.TXT;
    case 'xlsx':
      return AvsFileType.XLSX;
    case 'xls':
      return AvsFileType.XLS;
    case 'ods':
      return AvsFileType.ODS;
    case 'csv':
      return AvsFileType.CSV;
    case 'pptx':
      return AvsFileType.PPTX;
    case 'ppt':
      return AvsFileType.PPT;
    case 'odp':
      return AvsFileType.ODP;
    case 'pdf':
      return AvsFileType.PDF;
    default:
      return AvsFileType.DOCX;
  }
}

export function extensionToBinFormat(ext: string): AvsFileTypeValue {
  const lower = ext.toLowerCase();
  if (['xlsx', 'xls', 'ods', 'csv'].includes(lower)) return AvsFileType.XLSY_BIN;
  if (['pptx', 'ppt', 'odp'].includes(lower)) return AvsFileType.PPTY_BIN;
  return AvsFileType.DOCY_BIN;
}

export interface X2tConvertRequest {
  id: string;
  fileName: string;
  inputExt: string;
  outputExt: string;
  data: ArrayBuffer;
  media?: Record<string, ArrayBuffer>;
  direction: 'to-bin' | 'from-bin' | 'to-pdf';
}

export interface X2tConvertResponse {
  id: string;
  ok: boolean;
  data?: ArrayBuffer;
  media?: Record<string, ArrayBuffer>;
  error?: string;
}
