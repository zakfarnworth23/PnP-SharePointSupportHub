import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import {
  PropertyPaneChoiceGroup, PropertyPaneDropdown, PropertyPaneTextField, PropertyPaneToggle, type IPropertyPaneConfiguration, type IPropertyPaneDropdownOption, type IPropertyPaneField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SupportCard } from '../../common/cards/SupportCard';
import type { CardKind, CardSize } from '../../common/services/cards';
import { getCardServices, type ICardServices } from '../../common/services/cardServices';
import { signInAddress } from '../../common/services/SupportHubService';

export interface ISupportCardWebPartProps {
  card: CardKind;
  size: CardSize;
  heading: string;
  article: string;
  showTimes: boolean;
  siteUrl: string;
}

const CARDS: { key: CardKind; text: string }[] = [
  { key: 'requests', text: 'My requests' }, { key: 'status', text: 'Service status' }, { key: 'article', text: 'Help article' }, { key: 'popular', text: 'Popular help articles' },
  { key: 'it', text: 'IT Support' }, { key: 'siteTeam', text: 'Site Team' }, { key: 'helpdesk', text: 'Helpdesk (only staff see it)' }
];

/** One card for a page on the intranet. */
export default class SupportCardWebPart extends BaseClientSideWebPart<ISupportCardWebPartProps> {
  private _root: Root | undefined;
  private _articles: IPropertyPaneDropdownOption[] | undefined;

  public render(): void {
    const { user } = this.context.pageContext;
    const { card, size, heading, article, showTimes } = this.properties;
    this._root = this._root || createRoot(this.domElement);
    this._root.render(React.createElement(SupportCard, {
      services: this._services(),
      userEmail: user.email || signInAddress(user.loginName),
      card: card || 'requests',
      size: size || 'normal',
      heading: (heading || '').trim(),
      article: article || 'popular',
      showTimes: showTimes !== false,
      editing: this.displayMode === DisplayMode.Edit
    }));
  }

  protected onDispose(): void {
    this._root?.unmount();
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected async onPropertyPaneConfigurationStart(): Promise<void> {
    if (this._articles) {
      return;
    }
    const options: IPropertyPaneDropdownOption[] = [{ key: 'popular', text: 'The most popular' }, { key: 'newest', text: 'The newest' }];
    try {
      const { hub, getKnowledge } = this._services();
      await hub.getSettings(true).catch(() => undefined);
      const knowledge = getKnowledge();
      for (const area of await knowledge.getAreas()) {
        const articles = (await knowledge.getArticles(area)).filter(a => a.published).sort((a, b) => a.title.localeCompare(b.title));
        articles.forEach(a => options.push({ key: `${area.key}|${a.id}`, text: `${a.title} (${area.name}${area.internal ? ', only some people can see it' : ''})` }));
      }
    } catch {
      // The first two still work once the Knowledge Base does.
    }
    this._articles = options;
    this.context.propertyPane.refresh();
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const { card } = this.properties;
    const fields: IPropertyPaneField<unknown>[] = [PropertyPaneDropdown('card', { label: 'Card', options: CARDS })];
    if (card === 'article') {
      fields.push(PropertyPaneDropdown('article', { label: 'Show', options: this._articles || [{ key: this.properties.article, text: 'Loading…' }], disabled: !this._articles }));
    }
    if (card === 'it' || card === 'siteTeam') {
      fields.push(PropertyPaneToggle('showTimes', { label: 'Show how soon they usually answer', onText: 'Yes', offText: 'No' }));
    }
    if (card === 'article' || card === 'popular' || card === 'it' || card === 'siteTeam') {
      fields.push(PropertyPaneTextField('heading', { label: 'Heading', description: 'Leave it empty for the usual one', maxLength: 80 }));
    }
    fields.push(PropertyPaneChoiceGroup('size', { label: 'Size', options: [
      { key: 'small', text: 'Small, for a narrow column' }, { key: 'normal', text: 'Normal' }, { key: 'wide', text: card === 'article' ? 'Wide, with a picture' : 'Wide' }
    ] }));
    return { pages: [{ header: { description: 'The colour comes from Support Hub.' }, groups: [{ groupFields: fields }] }] };
  }

  private _services(): ICardServices {
    return getCardServices(this.context, this.properties.siteUrl || '/sites/SupportHub');
  }
}
