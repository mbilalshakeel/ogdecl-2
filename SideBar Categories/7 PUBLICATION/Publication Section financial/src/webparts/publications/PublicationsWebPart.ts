import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css';

export interface IPublicationsWebPartProps {
  description: string;
}

export default class PublicationsWebPart extends BaseClientSideWebPart<IPublicationsWebPartProps> {

  private favoriteDocs: any[] = [];

  private getFavoriteDocuments(): Promise<any> {
    const docLibraryName = 'PUBLICATIONS FINANCIAL';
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

      let favoriteDocsHtml = '<div class="PublicationsWebPart-container">';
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

        // Limit file name to 24 characters
        const truncatedFileName = fileNameWithoutExtension.length > 24 ? fileNameWithoutExtension.substring(0, 24) + '.' : fileNameWithoutExtension;

        favoriteDocsHtml += `
        <div class="PublicationsWebPart-block PublicationsWebPart-clickable" onclick="window.open('${doc.FileRef}?web=1', '_blank')">
          <img src="${fileIcon}" alt="Document Icon" class="PublicationsWebPart-clickableImage">
          <p>${truncatedFileName}</p>
        </div>
      `;
      });
      favoriteDocsHtml += '</div>';

      this.domElement.innerHTML = `
        <div class="PublicationsWebPart-resource-section">
          <h2 class="PublicationsWebPart-industry-heading">Financial Reports</h2>
          ${favoriteDocsHtml}
        </div>
      `;

      if (this.favoriteDocs.length > 12) {
        this.domElement.innerHTML += `<button id="seeMoreBtn" class="PublicationsWebPart-see-more-btn">See More</button>`;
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
      window.open('https://ogdclcloud.sharepoint.com/PUBLICATIONS/Forms/AllItems.aspx', '_blank'); // Opens Google in a new tab
    });
  }
}