import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { type IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'SupportHubWebPartStrings';
import { SupportHub, type ISupportHubProps } from '../../common/components/SupportHub';
import { TeamsPage } from '../../common/components/TeamsPage';
import { SupportHubService } from '../../common/services/SupportHubService';

export interface ISupportHubWebPartProps {
  siteUrl: string;
}

/** Side panel in Teams; the same buttons shown inline when placed on a SharePoint page. */
export default class SupportHubWebPart extends BaseClientSideWebPart<ISupportHubWebPartProps> {
  private _root: Root | undefined;
  private _service: SupportHubService | undefined;

  public render(): void {
    const { user } = this.context.pageContext;
    this._service = this._service || new SupportHubService(this.context, this.properties.siteUrl);
    const props: ISupportHubProps = {
      service: this._service,
      userName: user.displayName,
      userEmail: user.email,
      version: this.manifest.version
    };

    this._root = this._root || createRoot(this.domElement);
    this._root.render(React.createElement(this.context.sdks.microsoftTeams ? TeamsPage : SupportHub, props));
  }

  protected onPropertyPaneFieldChanged(): void {
    this._service = undefined;
  }

  protected onDispose(): void {
    this._root?.unmount();
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected get disableReactivePropertyChanges(): boolean {
    return true;
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        groups: [{
          groupFields: [
            PropertyPaneTextField('siteUrl', {
              label: strings.SiteUrlLabel,
              description: strings.SiteUrlDescription
            })
          ]
        }]
      }]
    };
  }
}
