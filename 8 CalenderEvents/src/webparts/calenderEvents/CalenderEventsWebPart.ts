import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import styles from './CalenderEventsWebPart.module.scss';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface ICalenderEventsWebPartProps {
  description: string;
}

export default class CalenderEventsWebPart extends BaseClientSideWebPart<ICalenderEventsWebPartProps> {

  private listData: any[] = [];

  // Fetch the list data from SharePoint
  private getListData(): Promise<any> {
    const url: string = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('OGDCLEventsList')/items`;

    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => data.value)
      .catch((error: any) => {
        console.error('Error fetching list data:', error);
        return Promise.reject(error);
      });
  }

  // Format the date to YYYY-MM-DD
  private formatDate(date: Date): string {
    return date.toISOString().split('T')[0]; // Format as YYYY-MM-DD
  }

  // Filter events by the provided date
  private filterEventsByDate(targetDate: Date): any[] {
    const formattedTargetDate = this.formatDate(targetDate);
    return this.listData.filter(item => {
      const itemDate = new Date(item.EventDate); // Replace `EventDate` with your actual date column name
      return this.formatDate(itemDate) === formattedTargetDate;
    });
  }

  // Truncate event details to a specified letter limit and add ellipsis if necessary
  private getEventDisplay(events: any[]): string {
    if (events.length === 0) return 'No upcoming events';
    
    const eventDetails = events[0].EventDetails; // Assuming EventDetails is the text we want to display
    const letterLimit = 20; // Limit to 50 letters, you can change this to any other number

    // Truncate text to the letter limit and add ellipsis if it exceeds the limit
    const truncatedText = eventDetails.length > letterLimit
      ? eventDetails.substring(0, letterLimit) + '...' 
      : eventDetails;

    const additionalEventsCount = events.length > 1 ? `+${events.length - 1}` : '';

    // Wrap the truncated text in an anchor tag with the href pointing to your calendar page
    const eventLink = "https://ogdclcloud.sharepoint.com/SitePages/OgdclEventsPage.aspx";

    return `<a href="${eventLink}" target="_blank" class="${styles.CEeventLink}">${truncatedText} <span class="${styles.CEeventCount}">${additionalEventsCount}</span></a>`;
  }

  public render(): void {
    this.getListData().then((listItems: any) => {
        this.listData = listItems;
        console.log('Fetched List Data:', this.listData);

        const currentDate = new Date();
        const tomorrowDate = new Date();
        tomorrowDate.setDate(currentDate.getDate() + 1);
        const dayAfterTomorrowDate = new Date();
        dayAfterTomorrowDate.setDate(currentDate.getDate() + 2);

        const todayEvent = this.getEventDisplay(this.filterEventsByDate(currentDate));
        const tomorrowEvent = this.getEventDisplay(this.filterEventsByDate(tomorrowDate));
        const dayAfterTomorrowEvent = this.getEventDisplay(this.filterEventsByDate(dayAfterTomorrowDate));

        console.log('Today\'s Event:', todayEvent);
        console.log('Tomorrow\'s Event:', tomorrowEvent);
        console.log('Day After Tomorrow\'s Event:', dayAfterTomorrowEvent);

        this.domElement.innerHTML = `
        <div class="${styles.CEcalendarevents}">
          <h2>OGDCL Events</h2>
          <div class="${styles.CEevent}">
            <div class="${styles.CEeventdate}">
              <span>Today</span>
            </div>
            <div class="${styles.CEeventdetails}">
              <span>${todayEvent}</span>
            </div>
          </div>
          <div class="${styles.CEevent}">
            <div class="${styles.CEeventdate}">
              <span>Tomorrow</span>
            </div>
            <div class="${styles.CEeventdetails}">
              <span>${tomorrowEvent}</span>
            </div>
          </div>
          <div class="${styles.CEevent}">
            <div class="${styles.CEeventdate}">
              <span>Day After Tomorrow</span>
            </div>
            <div class="${styles.CEeventdetails}">
              <span>${dayAfterTomorrowEvent}</span>
            </div>
          </div>
          <div class="${styles.CEseeall}">
            <a href="https://ogdclcloud.sharepoint.com/SitePages/OgdclEventsPage.aspx">See all &rsaquo;</a>
          </div>
        </div>`;
    }).catch((error: any) => {
        this.domElement.innerHTML = `<div class="${styles['CEerror-message']}">There was an error fetching events. Please try again later.</div>`;
    });
  }
}
