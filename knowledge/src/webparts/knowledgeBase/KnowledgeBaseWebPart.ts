import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { Portal } from '../../common/knowledge/Portal';
import { KnowledgeAdminService } from '../../common/services/KnowledgeAdminService';
import { signInAddress } from '../../common/services/SupportHubService';

export interface IKnowledgeBaseWebPartProps {
  siteUrl: string;
}

/** The full-page portal. */
export default class KnowledgeBaseWebPart extends BaseClientSideWebPart<IKnowledgeBaseWebPartProps> {
  private _root: Root | undefined;
  private _service: KnowledgeAdminService | undefined;

  public render(): void {
    const { user } = this.context.pageContext;
    this._service = this._service || new KnowledgeAdminService(this.context, this.properties.siteUrl);
    this._root = this._root || createRoot(this.domElement);
    this._root.render(React.createElement(Portal, {
      service: this._service,
      hub: this._service.hub,
      userName: user.displayName,
      userEmail: user.email || signInAddress(user.loginName),
      version: this.manifest.version
    }));
  }

  protected onDispose(): void {
    this._root?.unmount();
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
