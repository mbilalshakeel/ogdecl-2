import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import './assets/style.css';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';


export interface IProductionShareWebPartProps {
  description: string;
}

export default class ProductionShareWebPart extends BaseClientSideWebPart<IProductionShareWebPartProps> {

    
  private listData: any[] = [];
 
  private getListData(): Promise<any> {
    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('productionShareList')/items`;
 
    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => data.value)  
      .catch((error: any) => {
        console.error('Error fetching list data:', error);
        return Promise.reject(error);
      });
  }
 
  public render(): void {
    this.getListData().then((listItems: any[]) => {
      this.listData = listItems;
  
      // Sort by a relevant field if needed (e.g., by date or any other field)
      this.listData.sort((a, b) => {
        return new Date(b.AlertDate).getTime() - new Date(a.AlertDate).getTime();
      });
  
      let alertHtml: string = `
        <div class="Productionshare-container">
          <div class="Productionshare-header">Production Share from Non-Operated Joint Ventures</div>
          <div class="Productionshare-content">
            <ul class="Productionshare-list">`;

      // Loop through list items and create list content
      this.listData.forEach(item => {
        alertHtml += `
          <li class="Productionshare-item">
            <span class="Productionshare-label">${item.ProductionShares}</span>
            <span class="Productionshare-value">${item.ProductionShareValue}</span>
          </li>`;
      });
  
      alertHtml += `</ul></div></div>`; // Close the list and container divs
  
      this.domElement.innerHTML = alertHtml;
  
    }).catch(error => {
      console.error('Error rendering the web part:', error);
      this.domElement.innerHTML = `<div class="Productionshare-error">Error loading data.</div>`;
    });
  }
}
