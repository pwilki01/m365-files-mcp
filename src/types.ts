export type OfficeKind = "docx" | "xlsx" | "pdf" | "pptx" | "unknown";

export type LocalSource = {
  kind: "local";
  path: string;
};

export type GraphSource = {
  kind: "graph";
  /** Absolute OneDrive path like /Documents/report.xlsx */
  path?: string;
  driveId?: string;
  itemId?: string;
};

export type FileSource = LocalSource | GraphSource;

export type SearchHit = {
  location: string;
  text: string;
};

export type SheetInfo = {
  name: string;
  rowCount: number;
  columnCount: number;
};

export type FormulaHit = {
  sheet: string;
  cell: string;
  formula: string;
  result?: string;
};

export type DefinedNameInfo = {
  name: string;
  refersTo: string;
};
