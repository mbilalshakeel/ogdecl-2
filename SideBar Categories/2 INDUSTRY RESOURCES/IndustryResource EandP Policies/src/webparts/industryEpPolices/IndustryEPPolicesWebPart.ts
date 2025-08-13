import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css';

export interface IIndustryEPPolicesWebPartProps {
  description: string;
}

export default class IndustryEPPolicesWebPart extends BaseClientSideWebPart<IIndustryEPPolicesWebPartProps> {
  private favoriteDocs: any[] = [];

  private getFavoriteDocuments(): Promise<any> {
    const docLibraryName = 'IndustryEandP Polices';
    const encodedLibraryName = encodeURIComponent(docLibraryName);
    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodedLibraryName}')/items?$orderby=Created desc&$select=Title,FileRef,FileLeafRef`;

    console.log('Fetching documents from:', url); // Debugging log

    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (response.ok) {
          return response.json();
        } else {
          console.error('API Response Error:', response.statusText);
          throw new Error(`API Error: ${response.statusText}`);
        }
      })
      .then((data: any) => {
        console.log('Fetched Data:', data.value); // Debugging log
        return data.value;
      })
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

    this.getFavoriteDocuments()
      .then(documents => {
        this.favoriteDocs = documents;

        if (!this.favoriteDocs || this.favoriteDocs.length === 0) {
          this.domElement.innerHTML = `<div class="no-docs-message">No documents found in the library.</div>`;
          return;
        }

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

          // Limit file name to 24 characters
          const truncatedFileName = fileNameWithoutExtension.length > 24 ? fileNameWithoutExtension.substring(0, 24) + '.' : fileNameWithoutExtension;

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
            <h2 class="industry-heading">Industry Resource E&P Policies</h2>
            ${favoriteDocsHtml}
          </div>
        `;

        if (this.favoriteDocs.length > 12) {
          this.domElement.innerHTML += `<button id="seeMoreBtn" class="see-more-btn">See More</button>`;
          this.setupSeeMoreButton();
        }
      })
      .catch(error => {
        console.error('Error rendering the web part:', error);
        this.domElement.innerHTML = `<div class="error-message">Error loading content. Please try again later.</div>`;
      });
  }

  private setupSeeMoreButton(): void {
    const seeMoreButton = this.domElement.querySelector('#seeMoreBtn') as HTMLButtonElement;
    seeMoreButton?.addEventListener('click', () => {
      window.open('https://ogdclcloud.sharepoint.com/IndustryEandP%20Polices/Forms/AllItems.aspx', '_blank');
    });
  }
}