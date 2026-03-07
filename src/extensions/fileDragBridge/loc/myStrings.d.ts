declare interface IFileDragBridgeCommandSetStrings {
  PrepareDragDrop: string;
  DialogTitle: string;
  DialogSubtitle: string;
  Close: string;
  FilesSummary: string;
  FirefoxWarning: string;
  ErrorAuth: string;
  ErrorGeneric: string;
  ColumnFileType: string;
  ColumnName: string;
  DocumentFallbackName: string;
  TooltipOctetStreamLargeFile: string;
}

declare module 'FileDragBridgeCommandSetStrings' {
  const strings: IFileDragBridgeCommandSetStrings;
  export = strings;
}
