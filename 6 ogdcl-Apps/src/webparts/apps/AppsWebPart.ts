import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import styles from './AppsWebPart.module.scss';

export interface IAppsWebPartProps {
  description: string;
}

export interface IIconItem {
  Title: string;
  IconImage: string;
  IconLnk: { Url: string; Description: string };
}

export default class AppsWebPart extends BaseClientSideWebPart<IAppsWebPartProps> {

  public render(): void {
    this.domElement.innerHTML = `
      
    <div class="${styles.appsheading}"><h1>Apps</h1>
         
         <br>
        <div class="${styles.appsContainer}" id="icon-container"> </div>
        
        
        

      </div>
      `;
    this._renderIcons();
  }

  private _renderIcons(): void {
    const listUrl: string = this.context.pageContext.web.absoluteUrl + "/_api/web/lists/getbytitle('ApplicationList')/items";
    
    this.context.spHttpClient.get(listUrl, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        return response.json();
      })
      .then((data: { value: IIconItem[] }) => {
        const iconContainer: HTMLElement = this.domElement.querySelector('#icon-container')!;
        data.value.forEach((item: IIconItem) => {
          iconContainer.innerHTML += `
        
            <div class="${styles.appsIconItem}">
              <a href="${item.IconLnk.Url}" target="_blank" class="${styles.appsTextlink}">
                <img src="${item.IconImage}" alt="${item.Title}" class="${styles.appsIconImage}" />
                <span class="${styles.appsIcontext}">${item.Title}</span>
              </a>
            </div>`;
        });
        //<a href="https://ogdclcloud.sharepoint.com/SitePages/Home.aspx" target="_blank" class="${styles.appsLinkseemore}">
        // Add the "See more" icon
        iconContainer.innerHTML += `
          <div class="${styles.appsSeemore}">
             
            <div  class="${styles.appsLinkseemore}"> 
          
            <span class="${styles.appsSeemoretext}">MoreApps</span>
            </div>
            
          </div>`;
      });
  }
  

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: this.properties.description },
          groups: [
            {
              groupFields: [
                PropertyPaneTextField('description', { label: 'Description' })
              ]
            }
          ]
        }
      ]
    };
  }
}
