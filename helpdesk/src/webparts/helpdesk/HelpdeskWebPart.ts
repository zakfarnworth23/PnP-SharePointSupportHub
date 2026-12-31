import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import { Helpdesk } from '../../common/helpdesk/Helpdesk';
import { signInAddress } from '../../common/services/SupportHubService';
import { StatusService } from '../../common/services/StatusService';
import { HelpdeskService } from '../../common/services/HelpdeskService';

export interface IHelpdeskWebPartProps {
  siteUrl: string;
}

/** The full-page app where the teams manage requests. */
export default class HelpdeskWebPart extends BaseClientSideWebPart<IHelpdeskWebPartProps> {
  private _root: Root | undefined;
  private _service: HelpdeskService | undefined;
  private _status: StatusService | undefined;

  public render(): void {
    const { user } = this.context.pageContext;
    this._service = this._service || new HelpdeskService(this.context, this.properties.siteUrl);
    this._status = this._status || new StatusService(this.context, this.properties.siteUrl);
    this._root = this._root || createRoot(this.domElement);
    this._root.render(React.createElement(Helpdesk, {
      service: this._service,
      status: this._status,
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
