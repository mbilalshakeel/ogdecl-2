import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import './assets/style.css';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';


export interface IOgdclproductionWebPartProps {
  description: string;
}

export default class OgdclproductionWebPart extends BaseClientSideWebPart<IOgdclproductionWebPartProps> {

  
  private listData: any[] = [];
 
  private getListData(): Promise<any> {
    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('OGDCLproductionList')/items`;
 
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
        <div class="ogdclproduction-container">
          <div class="ogdclproduction-header">OGDCL Production</div>
          <div class="ogdclproduction-content">
            <ul class="ogdclproduction-list">`;

      // Loop through list items and create list content
      this.listData.forEach(item => {
        alertHtml += `
          <li class="ogdclproduction-item">
            <span class="ogdclproduction-label">${item.Productions}</span>
            <span class="ogdclproduction-value">${item.ProductionValue}</span>
          </li>`;
      });
  
      alertHtml += `</ul></div></div>`; // Close the list and container divs
  
      this.domElement.innerHTML = alertHtml;
  
    }).catch(error => {
      console.error('Error rendering the web part:', error);
      this.domElement.innerHTML = `<div class="ogdclproduction-error">Error loading data.</div>`;
    });
  }
}

