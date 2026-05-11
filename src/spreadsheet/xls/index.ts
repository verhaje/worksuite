// xls/ barrel export

export { isCfbFile, parseCfb } from './CfbReader';
export type { CfbContainer, CfbDirectoryEntry } from './CfbReader';

export { BIFF, iterateBiffRecords, decodeRkValue, decodeBiffString, decodeBiffShortString } from './BiffReader';
export type { BiffRecord } from './BiffReader';

export { parseXls } from './XlsParser';
export type { XlsParseResult, XlsSheet, XlsCellData } from './XlsParser';
