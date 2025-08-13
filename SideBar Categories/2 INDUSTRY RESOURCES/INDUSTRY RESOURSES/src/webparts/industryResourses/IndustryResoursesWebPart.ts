import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css';

export interface IIndustryResourcesWebPartProps {
  description: string;
}

export default class IndustryResourcesWebPart extends BaseClientSideWebPart<IIndustryResourcesWebPartProps> {

  private favoriteDocs: any[] = [];

  private getFavoriteDocuments(): Promise<any> {
    const docLibraryName = 'INDUSTRY RESOURCES';
    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${docLibraryName}')/items?$orderby=Created desc&$select=Title,FileRef,FileLeafRef`;

    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => data.value)
      .catch((error: any) => {
        console.error('Error fetching documents:', error);
        return Promise.reject(error);
      });
  }

  public render(): void {
    const PdfIcon: string = require('./assets/pdficon.png');
    const ExcelIcon: string = require('./assets/excel.png');
    const WordIcon: string = require('./assets/Ward.png');
    const PowerPointIcon: string = require('./assets/PowerPointIcon.png');

    this.getFavoriteDocuments().then(documents => {
      this.favoriteDocs = documents;

      let favoriteDocsHtml = '<div class="container">';
      const visibleDocs = this.favoriteDocs.slice(0, 12); 

      visibleDocs.forEach(doc => {
        const fileNameWithoutExtension = doc.FileLeafRef.split('.').slice(0, -1).join('.');
        const fileExtension = doc.FileLeafRef.split('.').pop().toLowerCase();

        let fileIcon = PdfIcon;
        if (fileExtension === 'xlsx' || fileExtension === 'xls') {
          fileIcon = ExcelIcon;
        } else if (fileExtension === 'docx' || fileExtension === 'doc') {
          fileIcon = WordIcon;
        } else if (fileExtension === 'pptx' || fileExtension === 'ppt') {
          fileIcon = PowerPointIcon;
        }

        // Limit file name to 15 characters
        const truncatedFileName = fileNameWithoutExtension.length > 15 ? fileNameWithoutExtension.substring(0, 15) + '...' : fileNameWithoutExtension;

        favoriteDocsHtml += `
          <div class="block clickable" onclick="window.open('${doc.FileRef}?web=1', '_blank')">
            <img src="${fileIcon}" alt="Document Icon" class="clickableImage">
            <p>${truncatedFileName}</p>
          </div>
        `;
      });
      favoriteDocsHtml += '</div>';

      this.domElement.innerHTML = `
        <div class="resource-section">
          <h2 class="industry-heading">INDUSTRY RESOURCES</h2>
          <p class="Industry-Petroleum-Policies"> Petroleum, Exploration & Production Policies</p>
          ${favoriteDocsHtml}
        </div>
      `;

      if (this.favoriteDocs.length > 12) {
        this.domElement.innerHTML += `<button id="seeMoreBtn" class="see-more-btn">See More</button>`;
        this.setupSeeMoreButton();
      }
    }).catch(error => {
      console.error('Error rendering the web part:', error);
      this.domElement.innerHTML = `<div>Error loading content.</div>`;
    });
  }

  private setupSeeMoreButton(): void {
    const seeMoreButton = this.domElement.querySelector('#seeMoreBtn') as HTMLButtonElement;
  
    seeMoreButton?.addEventListener('click', () => {
      window.open('https://ogdclcloud.sharepoint.com/INDUSTRY%20RESOURCES/Forms/AllItems.aspx?env=Embedded', '_blank'); // Redirect to the desired URL
    });
  }
}