import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { ArticleFooter } from '../../common/knowledge/ArticleFooter';
import { KnowledgeAdminService } from '../../common/services/KnowledgeAdminService';
import { signInAddress } from '../../common/services/SupportHubService';

export interface IArticleFooterWebPartProps {
  siteUrl: string;
}

/** Goes at the bottom of every article. The templates have it already. */
export default class ArticleFooterWebPart extends BaseClientSideWebPart<IArticleFooterWebPartProps> {
  private _root: Root | undefined;
  private _service: KnowledgeAdminService | undefined;

  public render(): void {
    const { user, web, listItem } = this.context.pageContext;
    this._service = this._service || new KnowledgeAdminService(this.context, this.properties.siteUrl);
    this._root = this._root || createRoot(this.domElement);
    this._root.render(React.createElement(ArticleFooter, {
      service: this._service,
      hub: this._service.hub,
      userEmail: user.email || signInAddress(user.loginName),
      siteUrl: web.absoluteUrl,
      pageId: listItem?.id || 0,
      editing: this.displayMode === DisplayMode.Edit
    }));
  }

  protected onDispose(): void {
    this._root?.unmount();
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
