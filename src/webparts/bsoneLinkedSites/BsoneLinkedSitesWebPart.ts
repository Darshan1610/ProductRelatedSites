import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';
import BsoneLinkedSites from './components/BsoneLinkedSites';

export default class BsoneLinkedSitesWebPart extends BaseClientSideWebPart<{}> {

  private currentSiteTitle: string = '';

  // CENTRAL LIST SITE
  private readonly workspaceSiteUrl =
    'https://t6x18.sharepoint.com/sites/Darshan';

  public render(): void {
  }

  protected async onInit(): Promise<void> {
    this.currentSiteTitle = this.context.pageContext.web.title;
    await this.loadLinkedSites();
  }

  private async loadLinkedSites(): Promise<void> {

    const escapedTitle = this.currentSiteTitle.replace(/'/g, "''");

    const product = await this.getProductBySiteTitle(escapedTitle);

    if (!product) {
      this.renderComponent([]);
      return;
    }

    const sites = await this.getSitesByProduct(product);
    this.renderComponent(sites);
  }

 // Get Product from CENTRAL list
  
  private async getProductBySiteTitle(siteTitle: string): Promise<string | null> {

    const url =
      `${this.workspaceSiteUrl}` +
      `/_api/web/lists/getbytitle('Workspaces')/items` +
      `?$select=Title,bsoneSiteTitle,Products` +
      `&$filter=bsoneSiteTitle eq '${siteTitle}'`;

    const response = await this.context.spHttpClient.get(
      url,
      SPHttpClient.configurations.v1
    );

    const data = await response.json();
    return data.value?.length ? data.value[0].Products : null;
  }

// Get Related Sites from CENTRAL list
 
  private async getSitesByProduct(product: string): Promise<any[]> {

    const url =
      `${this.workspaceSiteUrl}` +
      `/_api/web/lists/getbytitle('Workspaces')/items` +
      `?$select=Id,bsoneSiteTitle,bsoneSiteUrl,Products`;

    const response = await this.context.spHttpClient.get(
      url,
      SPHttpClient.configurations.v1
    );

    const data = await response.json();

    return (data.value || []).filter(
      (item: any) =>
        item.Products === product &&
        item.bsoneSiteTitle !== this.currentSiteTitle
    );
  }

  private renderComponent(sites: any[]): void {

    const element = React.createElement(BsoneLinkedSites, { sites });
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}
