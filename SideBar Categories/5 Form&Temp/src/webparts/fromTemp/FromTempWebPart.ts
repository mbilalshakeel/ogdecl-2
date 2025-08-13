import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css';

export interface IFormTempWebPartProps {
  description: string;
}

export default class FormTempWebPart extends BaseClientSideWebPart<IFormTempWebPartProps> {

  private favoriteDocs: any[] = [];

  private getFavoriteDocuments(): Promise<any> {
    const docLibraryName = 'Form&Temp';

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

    this.getFavoriteDocuments().then(documents => {
      this.favoriteDocs = documents;

      let favoriteDocsHtml = '<div class="formtemp-container">'; // Updated class name
      const visibleDocs = this.favoriteDocs.slice(0, 12); // Show first 12 docs by default

      visibleDocs.forEach(doc => {
        const fileNameWithoutExtension = doc.FileLeafRef.split('.').slice(0, -1).join('.');
        favoriteDocsHtml += `
          <div class="formtemp-block clickable" onclick="window.open('${doc.FileRef}', '_blank')"> <!-- Updated class name -->
            <img src="${PdfIcon}" alt="Document Icon" class="clickableImage">
            <p>${fileNameWithoutExtension}</p>
          </div>
        `;
      });
      favoriteDocsHtml += '</div>';

      this.domElement.innerHTML = `
        <div class="formtemp-resource-section"> <!-- Updated class name -->
        <h2 class="formtemp-industry-heading">FORM AND TEMPLATES</h2> <!-- Updated class name -->
          ${favoriteDocsHtml}
        </div>
      `;

      // Add "See More" button if there are more documents
      if (this.favoriteDocs.length > 12) {
        this.domElement.innerHTML += `<button id="seeMoreBtn" class="formtemp-see-more-btn">See More</button>`; // Updated class name
        this.setupSeeMoreButton();
      }
    }).catch(error => {
      console.error('Error rendering the web part:', error);
      this.domElement.innerHTML = `<div>Error loading content.</div>`;
    });
  }

  private setupSeeMoreButton(): void {
    const PdfIcon: string = require('./assets/pdficon.png');

    const seeMoreButton = this.domElement.querySelector('#seeMoreBtn') as HTMLButtonElement;
    let expanded = false; // Flag to track if data is expanded

    seeMoreButton?.addEventListener('click', () => {
      const container = this.domElement.querySelector('.formtemp-container')!; // Updated class name
      const currentCount = container.querySelectorAll('.formtemp-block').length; // Updated class name

      if (!expanded) {
        const nextDocs = this.favoriteDocs.slice(currentCount, this.favoriteDocs.length); // Load all remaining docs

        nextDocs.forEach(doc => {
          const fileNameWithoutExtension = doc.FileLeafRef.split('.').slice(0, -1).join('.');
          container.innerHTML += `
            <div class="formtemp-block clickable" onclick="window.open('${doc.FileRef}', '_blank')"> <!-- Updated class name -->
              <img src="${PdfIcon}" alt="Document Icon" class="clickableImage">
              <p>${fileNameWithoutExtension}</p>
            </div>
          `;
        });

        seeMoreButton.textContent = 'See Less'; // Change button text to 'See Less'
        expanded = true;
      } else {
        const visibleDocs = this.favoriteDocs.slice(0, 12); // Display only the first 12 docs

        container.innerHTML = ''; // Clear the container
        visibleDocs.forEach(doc => {
          const fileNameWithoutExtension = doc.FileLeafRef.split('.').slice(0, -1).join('.');
          container.innerHTML += `
            <div class="formtemp-block clickable" onclick="window.open('${doc.FileRef}', '_blank')"> <!-- Updated class name -->
              <img src="${PdfIcon}" alt="Document Icon" class="clickableImage">
              <p>${fileNameWithoutExtension}</p>
            </div>
          `;
        });

        seeMoreButton.textContent = 'See More'; // Change button text to 'See More'
        expanded = false;
      }
    });
  }
}
