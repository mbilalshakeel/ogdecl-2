import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

require('./assets/style.css'); // ✅ Import CSS

export interface IJuiceSectionWebPartProps {}

export interface IJuiceSectionItem {
  JuiceType: string;
  JuiceFlavours: string;
}

export default class JuiceSectionWebPart extends BaseClientSideWebPart<IJuiceSectionWebPartProps> {
  public render(): void {
    this._getJuiceSectionItems().then(items => {
      let html: string = `
        <div class="container">
          <div class="text-content">
            <div class="title">JUICE STATION</div>`;

      items.forEach(item => {
        html += `
          <div class="menu-item">
            <div class="category">${item.JuiceType}</div>
            <div class="items">${item.JuiceFlavours}</div>
          </div>`;
      });

      html += `
          </div>
          <div class="image-content">
            <img src="${require('./assets/juice1.png')}" alt="Juice Station">
          </div>
        </div>`;

      this.domElement.innerHTML = html;
    });
  }

  private _getJuiceSectionItems(): Promise<IJuiceSectionItem[]> {
    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('JuiceSection')/items?$select=JuiceType,JuiceFlavours`;

    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => data.value as IJuiceSectionItem[]);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
