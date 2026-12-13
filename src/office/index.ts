export * from './types';
export { WordDocumentAdapter, TRACK_ALL, type WordRunner, type WordAdapterOptions } from './word';
export { ExcelDocumentAdapter } from './excel';
export { MockExcelDocumentAdapter } from './mockExcel';
export { parseExcelData, serializeExcelRange } from './excelData';
export { parseSlideOutline } from './pptData';
export { PowerPointDocumentAdapter } from './powerpoint';
export { MockDocumentAdapter, SAMPLE_DOCUMENT, type MockComment, type MockDocumentState, type MockRevision, type MockAdapterOptions } from './mock';
export * from './detect';
