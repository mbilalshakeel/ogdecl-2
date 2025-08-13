import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css'
 
export interface IWellsDrilledWebPartProps {
  description: string;
}
export default class WellsDrilledWebPart extends BaseClientSideWebPart<IWellsDrilledWebPartProps> {

  private listData: any[] = [];
 
  private getListData(): Promise<any> {
    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('WellsDrilledList')/items`;
 
    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => data.value)  // Return all items from the list
      .catch((error: any) => {
        console.error('Error fetching list data:', error);
        return Promise.reject(error);
      });
  }
 
  public render(): void {
    this.getListData().then((listItems: any[]) => {
      this.listData = listItems;
  
      this.listData.sort((a, b) => {
        return new Date(b.AlertDate).getTime() - new Date(a.AlertDate).getTime();
      });
  
      let alertHtml: string = `<div class="wellsDrilledWP-container">`;
      alertHtml += `<h5 class="wellsDrilledWP-title">Wells Drilled</h5>`;
      alertHtml += `<ul class="wellsDrilledWP-list">`; 
  
      this.listData.forEach(item => {
        const alertText = `${item.Title}`;
        const alertDate = `${item.WellsCount}`;
        alertHtml += `
          <li class="wellsDrilledWP-item">
            <div class="wellsDrilledWP-text">${alertText}</div>
            <div class="wellsDrilledWP-date">${alertDate}</div>
            <div class="wellsDrilledWP-empty"></div>
          </li>`;
      });
  
      alertHtml += `</ul></div>`;  // Close the unordered list and container div
  
      this.domElement.innerHTML = alertHtml;
  
    }).catch(error => {
      console.error('Error rendering the web part:', error);
      this.domElement.innerHTML = `<div class="wellsDrilledWP-error">Error loading alerts.</div>`;
    });
  }
  

 
}