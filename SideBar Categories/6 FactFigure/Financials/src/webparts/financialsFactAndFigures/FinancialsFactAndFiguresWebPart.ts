import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css'

export interface IFinancialsFactAndFiguresWebPartProps {
  description: string;
}

export default class FinancialsFactAndFiguresWebPart extends BaseClientSideWebPart<IFinancialsFactAndFiguresWebPartProps> {
  private listData: any[] = [];
 
  private getListData(): Promise<any> {
    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('FinancialFactAndFiguresList')/items`;
 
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
  
      let alertHtml: string = `<div class="financialFactAndFigures-container">`;
      alertHtml += `<h5 class="financialFactAndFigures-title">Financials</h5>`;
      alertHtml += `<ul class="financialFactAndFigures-list">`; 
  
      this.listData.forEach(item => {
        console.log(item); 
        const alertText = item.Title ? `${item.Title}` : '';  
        const FYStart = item.FY_x002d_Start ? `${item.FY_x002d_Start}` : '';  
        const FYEnd = item.FY_x002d_End ? `${item.FY_x002d_End}` : '';  
      
        alertHtml += `
          <li class="financialFactAndFigures-item">
            <div class="financialFactAndFigures-text">${alertText}</div>
            <div class="financialFactAndFigures-date">${FYStart}</div>
            <div class="financialFactAndFigures-empty">${FYEnd}</div>
          </li>`;
      });
  
      alertHtml += `</ul></div>`;
      this.domElement.innerHTML = alertHtml;
  
    }).catch(error => {
      console.error('Error rendering the web part:', error);
      this.domElement.innerHTML = `<div class="financialFactAndFigures-error">Error loading financial facts.</div>`;
    });
  }
}
