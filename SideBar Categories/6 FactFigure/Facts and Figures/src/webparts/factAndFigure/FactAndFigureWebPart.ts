import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css'
export interface IFactAndFigureWebPartProps {
  description: string;
}

export default class FactAndFigureWebPart extends BaseClientSideWebPart<IFactAndFigureWebPartProps> {
  private listData: any[] = [];
  private getListData(): Promise<any> {

    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('Fact&FiguresList')/items`;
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

    let alertHtml: string = `<div class="newsalertWP">`;
    alertHtml += `<h2 class="alertTitle">Facts and Figures</h2>`;
    alertHtml += `<ul class="alertList">`;  
    this.listData.forEach(item => {
    const alertText = `${item.Title}`;
      alertHtml += `
        <li class="alertItem">
          <span class="newstextwp">${alertText}</span>
        </li>
        `;
    });

    alertHtml += `</ul></div>`;  
    this.domElement.innerHTML = alertHtml;
    
    this.domElement.innerHTML += `<div class="activities">
    <h5 class="majorheading">Major Activities</h5>
    <p class="heading-p"> Exploration & Development of Oil & Gas Resources </p>
    </div>`;

  }).catch(error => {
    console.error('Error rendering the web part:', error);
    this.domElement.innerHTML = `<div class="newsalerttext">Error loading alerts.</div>`;
  });
}

 
}
 
