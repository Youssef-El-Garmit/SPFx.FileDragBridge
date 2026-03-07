/**
 * Item from list view (getValueByName).
 */
export interface IFileItemInput {
  id: number;
  name: string;
  serverRelativeUrl: string;
  size?: number;
}

export type FileItemStateType = 'pending' | 'loading' | 'ready' | 'error';

export interface IFileItemState extends IFileItemInput {
  state: FileItemStateType;
  file?: File;
  /** Data URL for Chrome DownloadURL drag-to-desktop (avoids .textclipping). */
  dataUrl?: string;
  error?: string;
}

/** Dialog strings (from loc). */
export interface IDialogStrings {
  title: string;
  subtitle: string;
  close: string;
  filesSummary: string;
  firefoxWarning: string;
  errorAuth: string;
  errorGeneric: string;
  columnFileType: string;
  columnName: string;
  tooltipOctetStreamLargeFile: string;
}
