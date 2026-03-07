import * as React from 'react';
import { SPHttpClient } from '@microsoft/sp-http';
import {
  Dialog,
  DialogType,
  DefaultButton,
  MessageBar,
  MessageBarType,
  Spinner,
  SpinnerSize,
  Icon,
  DetailsList,
  DetailsListLayoutMode,
  SelectionMode,
  Selection,
  IColumn,
  IDetailsRowProps,
  DetailsRow,
  ISelection,
  TooltipHost
} from '@fluentui/react';
import { mergeStyleSets } from '@fluentui/react/lib/Styling';
import { getFileTypeIconProps } from '@fluentui/react-file-type-icons';
import { getMimeType, getMimeTypeForDataTransfer } from '../utils/mimeTypes';
import * as fileCache from '../services/fileCache';
import { supportsDataTransferFile, createDragGhost } from '../utils/dragUtils';
import type { IFileItemInput, IFileItemState, IDialogStrings } from './FileDragBridgeDialog.types';
import styles from './FileDragBridgeDialog.module.scss';

/** Max file size (bytes) to build data URL for Chrome DownloadURL drag-to-desktop. */
const MAX_DATAURL_BYTES = 10 * 1024 * 1024;
/** Max file size (bytes) for octet-stream drag; above this drag is disabled. */
const OCTET_STREAM_MAX_BYTES = 1 * 1024 * 1024;

function getFileExtension(fileName: string): string {
  return (fileName || '').split('.').pop()?.toLowerCase() || '';
}

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as string);
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(file);
  });
}

const iconStyles = mergeStyleSets({
  fileIconHeaderIcon: { padding: 0, fontSize: '16px' },
  fileIconCell: {
    textAlign: 'center',
    selectors: {
      '&:before': { content: '"."', display: 'inline-block', verticalAlign: 'middle', height: '100%', width: 0, visibility: 'hidden' }
    }
  },
  fileIconWrapper: { display: 'inline-flex', verticalAlign: 'middle' }
});

export interface IFileDragBridgeDialogProps {
  hidden: boolean;
  onDismiss: () => void;
  items: IFileItemInput[];
  spHttpClient: SPHttpClient;
  webAbsoluteUrl: string;
  strings: IDialogStrings;
}

export const FileDragBridgeDialog: React.FunctionComponent<IFileDragBridgeDialogProps> = (props) => {
  const { hidden, onDismiss, items: initialItems, spHttpClient, webAbsoluteUrl, strings } = props;
  const [fileItems, setFileItems] = React.useState<IFileItemState[]>([]);
  const [authError, setAuthError] = React.useState<string | null>(null);
  const dragGhostRef = React.useRef<HTMLDivElement | null>(null);
  const dragBlobUrlsRef = React.useRef<string[]>([]);
  const selectionRef = React.useRef<Selection | null>(null);
  const initialSelectionDoneRef = React.useRef(false);
  const dataUrlLoadingRef = React.useRef<Set<number>>(new Set());
  const [, forceUpdate] = React.useReducer((x: number) => x + 1, 0);

  const selection = React.useMemo(() => {
    const s = new Selection({
      selectionMode: SelectionMode.multiple,
      getKey: (item: { id?: number; key?: string }) => String(item?.key ?? item?.id ?? ''),
      onSelectionChanged: () => forceUpdate()
    });
    selectionRef.current = s;
    return s;
  }, []);

  const supportsFileDrag = React.useMemo(supportsDataTransferFile, []);

  const fetchOne = React.useCallback(
    async (item: IFileItemState): Promise<void> => {
      if (!item.serverRelativeUrl) {
        setFileItems((prev) => prev.map((i) => (i.id === item.id ? { ...i, state: 'error' as const, error: strings.errorGeneric } : i)));
        return;
      }
      const url = `${webAbsoluteUrl}/_api/web/getFileByServerRelativePath(decodedUrl='${encodeURIComponent(item.serverRelativeUrl)}')/$value`;
      try {
        const res = await spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/octet-stream' } });
        if (!res.ok) {
          if (res.status === 401 || res.status === 403) setAuthError(strings.errorAuth);
          throw new Error(strings.errorGeneric);
        }
        const blob = await res.blob();
        const file = new File([blob], item.name, { type: getMimeType(item.name) });
        fileCache.set(webAbsoluteUrl, item.serverRelativeUrl, file);
        setFileItems((prev) => prev.map((i) => (i.id === item.id ? { ...i, file, state: 'ready' as const } : i)));
        if (file.size <= MAX_DATAURL_BYTES) {
          readFileAsDataUrl(file).then((dataUrl) => {
            setFileItems((prev) => prev.map((i) => (i.id === item.id ? { ...i, dataUrl } : i)));
          }).catch(() => { /* ignore */ });
        }
      } catch (err) {
        const msg = err instanceof Error ? err.message : strings.errorGeneric;
        if (/unauthorized|403/i.test(msg)) setAuthError(strings.errorAuth);
        setFileItems((prev) => prev.map((i) => (i.id === item.id ? { ...i, state: 'error' as const, error: msg } : i)));
      }
    },
    [webAbsoluteUrl, spHttpClient, strings]
  );

  React.useEffect(() => {
    if (hidden) {
      initialSelectionDoneRef.current = false;
      dataUrlLoadingRef.current.clear();
      return;
    }
    setAuthError(null);
    const items: IFileItemState[] = initialItems.map((i) => {
      const cached = i.serverRelativeUrl ? fileCache.get(webAbsoluteUrl, i.serverRelativeUrl, i.name) : undefined;
      return cached ? { ...i, state: 'ready' as const, file: cached } : { ...i, state: 'loading' as const };
    });
    setFileItems(items);
    items.filter((i) => i.state === 'loading').forEach((item) => fetchOne(item).catch(() => undefined));
  }, [hidden, initialItems]); // eslint-disable-line react-hooks/exhaustive-deps

  // Compute data URL for cached (or just-ready) items so drag-to-desktop can use DownloadURL.
  React.useEffect(() => {
    if (hidden) return;
    fileItems.forEach((i) => {
      if (i.state !== 'ready' || !i.file || i.dataUrl || i.file.size > MAX_DATAURL_BYTES || dataUrlLoadingRef.current.has(i.id)) return;
      dataUrlLoadingRef.current.add(i.id);
      const itemId = i.id;
      readFileAsDataUrl(i.file).then((dataUrl) => {
        setFileItems((prev) => prev.map((it) => (it.id === itemId ? { ...it, dataUrl } : it)));
      }).catch(() => { /* ignore */ }).then(() => {
        dataUrlLoadingRef.current.delete(itemId);
      });
    });
  }, [hidden, fileItems]);

  React.useEffect(() => {
    if (hidden || !fileItems.length || !selectionRef.current) return;
    const itemsWithKey = fileItems.map((i) => ({ ...i, key: String(i.id) }));
    selectionRef.current.setItems(itemsWithKey, true);
    if (!initialSelectionDoneRef.current) {
      selectionRef.current.setAllSelected(true);
      initialSelectionDoneRef.current = true;
    }
    fileItems.forEach((i) => {
      if (i.state === 'ready' && i.file && i.file.size > OCTET_STREAM_MAX_BYTES) {
        selectionRef.current?.setKeySelected(String(i.id), false, false);
      }
    });
  }, [hidden, fileItems]);

  const listItems = React.useMemo(() => fileItems.map((i) => ({ ...i, key: String(i.id) })), [fileItems]);
  const listSetKey = React.useMemo(() => fileItems.map((i) => i.id).sort().join(','), [fileItems]);

  const columns = React.useMemo<IColumn[]>(
    () => [
      {
        key: 'fileType',
        name: strings.columnFileType,
        className: iconStyles.fileIconCell,
        iconClassName: iconStyles.fileIconHeaderIcon,
        iconName: 'Page',
        isIconOnly: true,
        minWidth: 16,
        maxWidth: 16,
        onRender: (item: IFileItemState) => {
          if (item.state === 'loading') {
            return (
              <span className={styles.fileIconLoader}><Spinner size={SpinnerSize.small} /></span>
            );
          }
          const isTooLarge = !!(item.file && item.file.size > OCTET_STREAM_MAX_BYTES);
          if (isTooLarge) {
            return (
              <span className={iconStyles.fileIconWrapper}>
                <TooltipHost content={strings.tooltipOctetStreamLargeFile}>
                  <Icon iconName="StatusErrorFull" className={styles.octetLargeFileErrorIcon} />
                </TooltipHost>
              </span>
            );
          }
          return (
            <span className={iconStyles.fileIconWrapper}>
              <Icon {...getFileTypeIconProps({ extension: getFileExtension(item.name), size: 16 })} />
            </span>
          );
        }
      },
      { key: 'name', name: strings.columnName, fieldName: 'name', minWidth: 200 }
    ],
    [strings.columnFileType, strings.columnName, strings.tooltipOctetStreamLargeFile]
  );

  const handleDragStart = React.useCallback(
    (e: React.DragEvent<HTMLDivElement>, item: IFileItemState, itemIndex: number) => {
      if (!supportsFileDrag) return;
      const selected = selection.getSelection() as IFileItemState[];
      if (selected.some((i) => i.state === 'loading' || i.state === 'pending')) {
        e.preventDefault();
        return;
      }
      const toDrag = selection.isIndexSelected(itemIndex) && selected.length > 0
        ? selected.filter((i) => i.state === 'ready' && i.file && i.file.size <= OCTET_STREAM_MAX_BYTES)
        : item.state === 'ready' && item.file && item.file.size <= OCTET_STREAM_MAX_BYTES ? [item] : [];
      if (toDrag.length === 0) {
        e.preventDefault();
        return;
      }
      e.dataTransfer.effectAllowed = 'copyMove';
      dragBlobUrlsRef.current = [];
      const first = toDrag[0];
      const mime = first ? getMimeTypeForDataTransfer(first.name) : '';
      let downloadUrl: string | undefined;
      if (first?.dataUrl) {
        downloadUrl = first.dataUrl;
      } else if (first?.file) {
        const blob = new Blob([first.file], { type: getMimeTypeForDataTransfer(first.name) });
        downloadUrl = URL.createObjectURL(blob);
        dragBlobUrlsRef.current.push(downloadUrl);
      }
      if (first && downloadUrl) {
        try {
          e.dataTransfer.setData('DownloadURL', `${mime}:${first.name}:${downloadUrl}`);
        } catch { /* ignore */ }
      }
      toDrag.forEach((i) => {
        if (!i.file) return;
        const transferMime = getMimeTypeForDataTransfer(i.name);
        const fileToAdd = transferMime === i.file.type ? i.file : new File([i.file], i.file.name, { type: transferMime });
        e.dataTransfer.items.add(fileToAdd);
      });
      const ghost = createDragGhost(toDrag.map((i) => ({ name: i.name })), strings.filesSummary, styles.dragGhost);
      dragGhostRef.current = ghost;
      try {
        e.dataTransfer.setDragImage(ghost, 8, 12);
      } catch { /* ignore */ }
    },
    [selection, supportsFileDrag, strings.filesSummary]
  );

  const handleDragEnd = React.useCallback(() => {
    dragBlobUrlsRef.current.forEach((url) => {
      try { URL.revokeObjectURL(url); } catch { /* ignore */ }
    });
    dragBlobUrlsRef.current = [];
    if (dragGhostRef.current?.parentNode) {
      dragGhostRef.current.parentNode.removeChild(dragGhostRef.current);
      dragGhostRef.current = null;
    }
  }, []);

  const onRenderRow = React.useCallback(
    (rowProps: IDetailsRowProps) => {
      const item = rowProps.item as IFileItemState;
      const itemIndex = rowProps.itemIndex ?? -1;
      const isReady = !!(item.state === 'ready' && item.file);
      const tooLarge = !!(item.file && item.file.size > OCTET_STREAM_MAX_BYTES);
      const selected = selection.getSelection() as IFileItemState[];
      const hasLoading = selected.some((i) => i.state === 'loading' || i.state === 'pending');
      const canDrag = isReady && !hasLoading && !tooLarge;
      const cursorClass = canDrag ? styles.rowDragAllowed : hasLoading && isReady ? styles.rowDragBlocked : undefined;
      return (
        <div className={cursorClass} draggable={canDrag} onDragStart={(e) => handleDragStart(e, item, itemIndex)} onDragEnd={handleDragEnd}>
          <DetailsRow {...rowProps} />
        </div>
      );
    },
    [handleDragStart, handleDragEnd, selection]
  );

  if (hidden) return null;

  return (
    <Dialog
      hidden={false}
      onDismiss={onDismiss}
      dialogContentProps={{ type: DialogType.normal, title: strings.title, subText: strings.subtitle, showCloseButton: true }}
      modalProps={{ isBlocking: false, containerClassName: styles.dialogContainer }}
      minWidth={440}
      maxWidth={560}
    >
      <div className={styles.body}>
        {!supportsFileDrag && <MessageBar messageBarType={MessageBarType.warning}>{strings.firefoxWarning}</MessageBar>}
        {authError && <MessageBar messageBarType={MessageBarType.error}>{authError}</MessageBar>}
        <DetailsList
          setKey={listSetKey}
          items={listItems}
          columns={columns}
          selection={selection as ISelection}
          layoutMode={DetailsListLayoutMode.justified}
          compact
          onRenderRow={onRenderRow}
        />
        <div className={styles.footer}>
          <span className={styles.summary}>{strings.filesSummary.replace('{0}', String(fileItems.length))}</span>
          <DefaultButton text={strings.close} onClick={onDismiss} primary />
        </div>
      </div>
    </Dialog>
  );
};
