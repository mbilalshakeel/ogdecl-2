import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import styles from './ManagementAndReportWebPart.module.scss';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface ITaskFavWebPartProps {
  description: string;
}

export default class ManagementAndReportWebPart extends BaseClientSideWebPart<ITaskFavWebPartProps> {
  private listData: any[] = [];
  private favoriteDocs: any[] = [];

  // Helper function to get the short name (first two segments of the full name)
  private getShortName(fullName: string): string {
    if (!fullName) return 'N/A';
    const parts = fullName.split('/');
    // Use only the first two parts (trim to remove extra spaces)
    return parts.slice(0, 1).join(' ').trim();
  }

  private async getListData(): Promise<any[]> {
    const listName = 'TaskManagementMonitoring';
    const siteUrl = this.context.pageContext.web.absoluteUrl;
    const currentUserEmail = this.context.pageContext.user.email;
    const filterQuery = `$filter=AssignTo/EMail eq '${currentUserEmail}' or Author/EMail eq '${currentUserEmail}'&$orderby=Created desc&$top=3&$select=Title,Status0,DueDate,Author/Title,AssignTo/Title,AssignTo/EMail,Author/EMail&$expand=Author,AssignTo`;
    console.log('REST API URL:', `${siteUrl}/_api/web/lists/getbytitle('${listName}')/items?${filterQuery}`);
    console.log('Current User Email:', currentUserEmail);

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        `${siteUrl}/_api/web/lists/getbytitle('${listName}')/items?${filterQuery}`,
        SPHttpClient.configurations.v1
      );

      if (response.ok) {
        const data = await response.json();
        console.log('List Data:', data.value);
        return data.value;
      } else {
        console.error('Error fetching list data:', response.statusText);
        return [];
      }
    } catch (error) {
      console.error('Error:', error);
      return [];
    }
  }

  private async getFavoriteDocuments(): Promise<any[]> {
    const libraries = ['PUBLICATIONS FINANCIAL', 'PUBLICATION TALASH', 'PUBLICATION CSRREPORT', 'PublicationHSEQ'];
    let allDocuments: any[] = [];

    for (const library of libraries) {
      const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${library}')/items?$orderby=Created desc&$top=4&$select=Title,FileRef,FileLeafRef,FileDirRef,Created`;
      try {
        const response: SPHttpClientResponse = await this.context.spHttpClient.get(
          url,
          SPHttpClient.configurations.v1
        );
        if (response.ok) {
          const data = await response.json();
          allDocuments = allDocuments.concat(data.value);
        } else {
          console.error(`Error fetching documents from ${library}:`, response.statusText);
        }
      } catch (error) {
        console.error(`Error fetching documents from ${library}:`, error);
      }
    }

    // Sort all documents by creation date and get the latest 4
    allDocuments.sort((a, b) => new Date(b.Created).getTime() - new Date(a.Created).getTime());
    return allDocuments.slice(0, 4);
  }

  private truncateText(text: string, maxLength: number): string {
    return text.length > maxLength ? `${text.substring(0, maxLength)}...` : text;
  }

  public render(): void {
    Promise.all([this.getListData(), this.getFavoriteDocuments()])
      .then(([listItems, documents]) => {
        this.listData = listItems;
        this.favoriteDocs = documents;

        let tasksHtml = '';
        if (this.listData.length > 0) {
          this.listData.forEach((item) => {
            tasksHtml += `
<tr>
  <td>${this.truncateText(item.Title || 'N/A', 25)}</td>
  <td>${this.truncateText(item.Status0 || 'N/A', 15)}</td>
  <td>${item.DueDate ? new Date(item.DueDate).toLocaleDateString() : 'N/A'}</td>
  
  <td>
    ${this.getShortName(item.AssignTo?.Title)}
  </td>
</tr>
`;
          });
        } else {
          tasksHtml = `
            <tr>
              <td colspan="4">No tasks available for you.</td>
            </tr>`;
        }

        let favoriteDocsHtml = '';
        if (this.favoriteDocs.length > 0) {
          this.favoriteDocs.forEach((doc) => {
            favoriteDocsHtml += `
              <li>
                <a href="${doc.FileRef}" target="_blank">
                  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="currentColor" width="22" height="22">
                    <path d="M14 2H6c-1.1 0-2 .9-2 2v16c0 1.1.9 2 2 2h12c1.1 0 2-.9 2-2V8l-6-6zm2 14h-8v-2h8v2zm0-4h-8v-2h8v2zm-3-5V3.5L18.5 9H13z"/>
                  </svg>
                  ${this.truncateText(doc.FileLeafRef, 20)}
                </a>
              </li>`;
          });
        } else {
          favoriteDocsHtml = '<li>No favorite documents available.</li>';
        }

        this.domElement.innerHTML = `
          <div class="${styles.TFContainer}">
            <div class="${styles.TFInProcessTask}">
              <h2>Task Management</h2>
              <table>
                <thead>
                  <tr>
                    <th>Description</th>
                    <th>Status</th>
                    <th>DueDate</th>
                    <th>Assigned To</th>
                  </tr>
                </thead>
                <tbody>
                  ${tasksHtml}
                </tbody>
              </table>
              <td colspan="3" class="${styles.MRAddButtonCell}">
                <a href="https://ogdclcloud.sharepoint.com/SitePages/TaskManagementPage.aspx">
                  <button class="${styles.MRAddTaskButton}" id="MRaddTaskButton">Add Task</button>
                </a>
              </td>
              <div class="${styles.MRSeeAlls}">
                <a href="https://ogdclcloud.sharepoint.com/SitePages/TaskManagementDetailsPage.aspx">See all ></a>
              </div>
            </div>
            <div class="${styles.MRFavoriteEmployeeDoc}">
              <h2>Report</h2>
              <ul>
                ${favoriteDocsHtml}
              </ul>
              <div class="${styles.MRSeeAll}">
                <a href="https://ogdclcloud.sharepoint.com/SitePages/PublicationsPage.aspx">See all ></a>
              </div>
            </div>
          </div>`;

        // Add functionality for "Add Task" button
        document.getElementById('MRaddTaskButton')?.addEventListener('click', () => {
          window.location.href = 'https://ogdclcloud.sharepoint.com/SitePages/TaskManagementPage.aspx';
        });

      })
      .catch((error) => {
        console.error('Error rendering the web part:', error);
        this.domElement.innerHTML = `<div class="${styles.TFContainer}">Error loading content.</div>`;
      });
  }
}





