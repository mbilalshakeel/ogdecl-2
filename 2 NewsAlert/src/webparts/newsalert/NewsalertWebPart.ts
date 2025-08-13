import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import styles from './NewsalertWebPart.module.scss';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface INewsalertWebPartProps {
  description: string;
}

export default class NewsalertWebPart extends BaseClientSideWebPart<INewsalertWebPartProps> {

  private listData: any[] = [];

  // Function to fetch all list data from the NewsAlertList
  private getListData(): Promise<any> {
    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('NewsAlertList')/items`;

    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => data.value) // Return all items from the list
      .catch((error: any) => {
        console.error('Error fetching list data:', error);
        return Promise.reject(error);
      });
  }

  // Check if the current date is within the start and end date range
  private isDateWithinRange(startDate: string, endDate: string): boolean {
    const currentDate = new Date();
    const start = new Date(startDate);
    const end = new Date(endDate);

    // Check if current date is within the range (inclusive)
    return currentDate >= start && currentDate <= end;
  }

  // Render the alerts
  public render(): void {
    this.getListData().then((listItems: any[]) => {
      this.listData = listItems;

      // Filter items for the current date range
      const validAlerts = this.listData.filter(item =>
        this.isDateWithinRange(item.StartDate, item.EndDate)
      );

      if (validAlerts.length > 0) {
        // Create duplicate spans for seamless scrolling
        const scrollingAlerts = validAlerts
          .map(alert => `<span class="${styles.NAsingleAlert}">${alert.Title}</span>`)
          .join('');

        const marqueeContent = `${scrollingAlerts}${scrollingAlerts}`; // Duplicate alerts for looping

        this.domElement.innerHTML = `
          <div class="${styles.NAnewsalertWP}">
            <div class="${styles.NAalertContent}">
              <span class="${styles.NAnewsiconwp}">⚠</span>
              <span class="${styles.NAnewstextwp}">News Alerts |</span>
              <div class="${styles.NAnewsalertMarquee}">
                <div class="${styles.NAmarqueeContent}">${marqueeContent}</div>
              </div>
            </div>
          </div>
        `;
      } else {
        // Display message if no alerts in range
        this.domElement.innerHTML = `<div class="${styles.NAnewsalerttext}">No current alerts available.</div>`;
      }
    }).catch(error => {
      console.error('Error rendering the web part:', error);
      this.domElement.innerHTML = `<div class="${styles.NAnewsalerttext}">Error loading alerts.</div>`;
    });
  }
}