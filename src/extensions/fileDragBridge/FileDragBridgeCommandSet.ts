import { override } from '@microsoft/decorators';
import { Log } from '@microsoft/sp-core-library';
import { SPHttpClient } from '@microsoft/sp-http';
import {
  BaseListViewCommandSet,
  type Command,
  type IListViewCommandSetExecuteEventParameters,
  type IListViewCommandSetListViewUpdatedParameters,
  type ListViewStateChangedEventArgs
} from '@microsoft/sp-listview-extensibility';
import * as React from 'react';
import * as ReactDom from 'react-dom';
import { FileDragBridgeDialog } from './components/FileDragBridgeDialog';
import type { IFileDragBridgeDialogProps } from './components/FileDragBridgeDialog';
import type { IDialogStrings } from './components/FileDragBridgeDialog.types';
import { createDialogHost } from './createDialogHost';
import { initializeFileTypeIcons } from '@fluentui/react-file-type-icons';

import * as loc from 'FileDragBridgeCommandSetStrings';

initializeFileTypeIcons();

const LOG_SOURCE = 'FileDragBridgeCommandSet';

const getDialogStrings = (): IDialogStrings => ({
  title: loc.DialogTitle,
  subtitle: loc.DialogSubtitle,
  close: loc.Close,
  filesSummary: loc.FilesSummary,
  firefoxWarning: loc.FirefoxWarning,
  errorAuth: loc.ErrorAuth,
  errorGeneric: loc.ErrorGeneric,
  columnFileType: loc.ColumnFileType,
  columnName: loc.ColumnName
});

export default class FileDragBridgeCommandSet extends BaseListViewCommandSet<Record<string, unknown>> {

  @override
  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized FileDragBridgeCommandSet');
    this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);
    this._updateCommandVisibility();
    return Promise.resolve();
  }

  private _updateCommandVisibility(): void {
    const cmd: Command = this.tryGetCommand('PREPARE_DRAG_DROP');
    if (!cmd) return;
    cmd.title = loc.PrepareDragDrop;
    const selectedRows = this.context.listView.selectedRows;
    const selectedCount = selectedRows?.length ?? 0;
    cmd.visible = selectedCount >= 1;
    this.raiseOnChange();
  }

  private _onListViewStateChanged = (_args: ListViewStateChangedEventArgs): void => {
    this._updateCommandVisibility();
  };

  @override
  public onListViewUpdated(event: IListViewCommandSetListViewUpdatedParameters): void {
    const cmd: Command = this.tryGetCommand('PREPARE_DRAG_DROP');
    if (!cmd) return;
    const selectedCount = event.selectedRows?.length ?? 0;
    cmd.visible = selectedCount >= 1;
    this.raiseOnChange();
  }

  @override
  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    if (event.itemId !== 'PREPARE_DRAG_DROP') return;
    const rows = this.context.listView.selectedRows;
    if (!rows || rows.length === 0) return;

    const items = rows.map(row => {
      const fileRef = row.getValueByName('FileRef') as string | undefined;
      const fileLeafRef = row.getValueByName('FileLeafRef') as string | undefined;
      const id = row.getValueByName('ID') as number | undefined;
      const size = row.getValueByName('File_x0020_Size') ?? row.getValueByName('File/Length') as number | undefined;
      return {
        id: id ?? 0,
        name: (fileLeafRef as string) || loc.DocumentFallbackName,
        serverRelativeUrl: fileRef || '',
        size: typeof size === 'number' ? size : undefined
      };
    }).filter(i => i.serverRelativeUrl);

    if (items.length === 0) return;

    const host = createDialogHost();
    const spHttpClient = this.context.serviceScope.consume(SPHttpClient.serviceKey);
    const webAbsoluteUrl = this.context.pageContext.web.absoluteUrl;
    const props: IFileDragBridgeDialogProps = {
      hidden: false,
      onDismiss: () => {
        ReactDom.unmountComponentAtNode(host);
        if (host.parentNode) host.parentNode.removeChild(host);
      },
      items,
      spHttpClient,
      webAbsoluteUrl,
      strings: getDialogStrings()
    };
    ReactDom.render(React.createElement(FileDragBridgeDialog, props), host);
  }

}
