import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css';
export interface IMajorOilFactAndFigureWebPartProps {
  description: string;
}

export default class MajorOilFactAndFigureWebPart extends BaseClientSideWebPart<IMajorOilFactAndFigureWebPartProps> {

  private listData: any[] = [];
 
  private getListData(): Promise<any> {
    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('MajorOil&GasFieldsFact&Figure')/items`;
 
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
  
      this.listData.sort((a, b) => {
        return new Date(b.AlertDate).getTime() - new Date(a.AlertDate).getTime();
      });
  
      let alertHtml: string = `
        <div class="exploration-container">
          <div class="exploration-header">Major Oil & Gas Fields</div>
          <div class="exploration-content">
            <ul class="exploration-list">`;

      this.listData.forEach(item => {
        alertHtml += `
          <li class="exploration-item">
            <span class="exploration-label">${item.Title}</span>
          </li>`;
      });
  
      alertHtml += `</ul></div></div>`;
  
      this.domElement.innerHTML = alertHtml;
  
    }).catch(error => {
      console.error('Error rendering the web part:', error);
      this.domElement.innerHTML = `<div class="exploration-error">Error loading data.</div>`;
    });
  }
}
