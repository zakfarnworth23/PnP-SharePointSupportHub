import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import { SidePanel } from '../../common/components/SidePanel';
import { SupportHubService } from '../../common/services/SupportHubService';

export interface ISupportHubPanelProperties {
  /** Site that holds the Support Hub lists. */
  siteUrl?: string;
}

const CONTAINER_ID: string = 'support-hub-panel';

/** Adds the Support Hub tab and side panel to modern SharePoint pages. */
export default class SupportHubPanelApplicationCustomizer
  extends BaseApplicationCustomizer<ISupportHubPanelProperties> {

  private _root: Root | undefined;
  private _container: HTMLElement | undefined;

  public onInit(): Promise<void> {
    // The extension can be registered both tenant-wide and on a site; show it once.
    if (document.getElementById(CONTAINER_ID)) {
      return Promise.resolve();
    }

    const { user } = this.context.pageContext;
    this._container = document.createElement('div');
    this._container.id = CONTAINER_ID;
    document.body.appendChild(this._container);

    this._root = createRoot(this._container);
    this._root.render(React.createElement(SidePanel, {
      service: new SupportHubService(this.context, this.properties.siteUrl),
      userName: user.displayName,
      userEmail: user.email,
      version: this.manifest.version
    }));
    return Promise.resolve();
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._container?.remove();
  }
}
