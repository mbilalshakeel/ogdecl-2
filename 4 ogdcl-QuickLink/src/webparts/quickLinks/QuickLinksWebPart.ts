import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import styles from './QuickLinksWebPart.module.scss';

export interface IQuickLinksWebPartProps {
  description: string;
}

export interface IIconItem {
  Title: string;
  IconImage: string;
  IconLnk0: string;
  
}

export default class QuickLinksWebPart extends BaseClientSideWebPart<IQuickLinksWebPartProps> {

  public render(): void {
    this.domElement.innerHTML = `
      <div class="${styles.quickAppsWebPart}">
        <div class="${styles.quickContainer}" id="icon-container"></div>
      </div>`;
    this._renderIcons();
  }
private _renderIcons(): void {
  const listUrl: string = this.context.pageContext.web.absoluteUrl + "/_api/web/lists/getbytitle('QuickLinkList')/items?$orderby=ID asc";
  const disabledTitles = ['House Rent', 'MeetingRoom', 'Claim', 'Reimbursement'];

  this.context.spHttpClient.get(listUrl, SPHttpClient.configurations.v1)
    .then((response: SPHttpClientResponse) => response.json())
    .then((data: { value: IIconItem[] }) => {
      const iconContainer: HTMLElement = this.domElement.querySelector('#icon-container')!;
      
      // Separate enabled and disabled icons
      const enabledItems = data.value.filter(item => !disabledTitles.includes(item.Title.trim()));
      const disabledItems = data.value.filter(item => disabledTitles.includes(item.Title.trim()));

      const sortedItems = [...enabledItems, ...disabledItems]; // ON first, OFF later

      sortedItems.forEach((item: IIconItem) => {
        const isDisabled = disabledTitles.includes(item.Title.trim());
        const disabledClass = isDisabled ? 'disabled-link' : '';
        const linkContent = `
          <img src="${item.IconImage}" alt="${item.Title}" class="${styles.quickIconImage}" />
          <span>${item.Title}</span>
        `;

        if (item.IconLnk0 && item.IconLnk0 !== '#') {
          iconContainer.innerHTML += `
            <div class="${styles.quickIconItem} ${disabledClass}">
              <a href="${item.IconLnk0}" class="${styles.quickTextlink}">
                ${linkContent}
              </a>
            </div>`;
        } else {
          iconContainer.innerHTML += `
            <div class="${styles.quickIconItem} ${disabledClass}">
              <div class="${styles.quickTextlink}">
                ${linkContent}
              </div>
            </div>`;
        }
      });
    });
}

//ye wo code ha jab hmn sary icon ko onkrna ha ho ga or un ka color blue ho ga 
  // private _renderIcons(): void {
  //   const listUrl: string = this.context.pageContext.web.absoluteUrl + "/_api/web/lists/getbytitle('QuickLinkList')/items";
 
  //   this.context.spHttpClient.get(listUrl, SPHttpClient.configurations.v1)
  //     .then((response: SPHttpClientResponse) => {
  //       return response.json();
  //     })
  //     .then((data: { value: IIconItem[] }) => {
  //       console.log("API data", data);
  //       const iconContainer: HTMLElement = this.domElement.querySelector('#icon-container')!;
  //       data.value.forEach((item: IIconItem) => {
  //         if (item.IconLnk0 && item.IconLnk0 !== '#') {
  //           iconContainer.innerHTML += `
  //             <div class="${styles.quickIconItem}">
  //               <a href="${item.IconLnk0}" class="${styles.quickTextlink}">
  //                 <img src="${item.IconImage}" alt="${item.Title}" class="${styles.quickIconImage}" />
  //                 <span>${item.Title}</span>
  //               </a>
  //             </div>`;
  //         }
  //         else {
  //           iconContainer.innerHTML += `
  //             <div class="${styles.quickIconItem}">
  //               <div class="${styles.quickTextlink}">
  //                 <img src="${item.IconImage}" alt="${item.Title}" class="${styles.quickIconImage}"/>
  //                 <span>${item.Title}</span>
  //               </div>
  //             </div>`;
  //         }
  //       });
  //     });
  // }
  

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


