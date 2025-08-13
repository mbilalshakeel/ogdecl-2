import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3 } from '@microsoft/sp-http';

import type { IReadonlyTheme } from '@microsoft/sp-component-base';
import './assets/style.css';

export interface ICalenderWebpartWebPartProps {
  description: string;
}

export default class CalenderWebpartWebPart extends BaseClientSideWebPart<ICalenderWebpartWebPartProps> {
  private currentMonth: number;
  private currentYear: number;

  public render(): void {
    this.currentMonth = new Date().getMonth();
    this.currentYear = new Date().getFullYear();

    this.renderCalendar(this.currentMonth, this.currentYear);
    this.loadUserEvents();
  }

  private renderCalendar(month: number, year: number): void {
    this.domElement.innerHTML = `
      <div class="calendar-container">
        <h1 class="event-title">Personal Calendar</h1>
        <div class="calendar-header">
          <button class="prev-btn">&lt;</button>
          <h2>${this.getMonthName(month)} ${year}</h2>
          <button class="next-btn">&gt;</button>
        </div>
        <table class="calendar">
          <thead>
            <tr>
              <th>Sun</th><th>Mon</th><th>Tue</th>
              <th>Wed</th><th>Thu</th><th>Fri</th><th>Sat</th>
            </tr>
          </thead>
          <tbody id="calendar-body"></tbody>
        </table>
      </div>
    `;

    this.loadCalendar(month, year);

    this.domElement.querySelector('.prev-btn')?.addEventListener('click', () => this.changeMonth(-1));
    this.domElement.querySelector('.next-btn')?.addEventListener('click', () => this.changeMonth(1));
  }

  private loadCalendar(month: number, year: number): void {
    const firstDay = new Date(year, month, 1).getDay();
    const daysInMonth = new Date(year, month + 1, 0).getDate();

    let calendarBody = '';
    let date = 1;

    for (let i = 0; i < 6; i++) {
      let row = '<tr>';
      for (let j = 0; j < 7; j++) {
        if (i === 0 && j < firstDay) {
          row += '<td></td>';
        } else if (date > daysInMonth) {
          break;
        } else {
          const isToday = date === new Date().getDate() && month === new Date().getMonth() && year === new Date().getFullYear();
          const cellClass = isToday ? 'calendar-date today' : 'calendar-date';
          row += `<td><a href="#" class="${cellClass}" data-date="${year}-${month + 1}-${date}">${date}</a></td>`;
          date++;
        }
      }
      row += '</tr>';
      calendarBody += row;
    }

    this.domElement.querySelector('#calendar-body')!.innerHTML = calendarBody;

    const dateElements = this.domElement.querySelectorAll('.calendar-date');
    dateElements.forEach(element => {
      element.addEventListener('click', (event) => {
        event.preventDefault();
        const redirectUrl = `https://ogdclcloud.sharepoint.com/Lists/PersonalCalender/calendar.aspx`;
        window.location.href = redirectUrl;
      });
    });
  }

  // ✅ Updated Method: Graph API se events fetch + SharePoint list me save
  private loadUserEvents(): void {
    this.context.msGraphClientFactory.getClient("3")
      .then((client: MSGraphClientV3) => {
        client.api('/me/events').get()
          .then(res => {
            const events = res.value;
  
            events.forEach((event: any) => {
              const listItemUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('PersonalCalender')/items`;
  
              // Save event to SharePoint list
              fetch(listItemUrl, {
                method: 'POST',
                headers: {
                  'Accept': 'application/json;odata=verbose',
                  'Content-type': 'application/json;odata=verbose',
                  'odata-version': '',
                  'X-RequestDigest': (document.getElementById('__REQUESTDIGEST') as HTMLInputElement)?.value
                },
                body: JSON.stringify({
                  __metadata: { type: 'SP.Data.PersonalCalenderListItem' },
                  Title: event.subject,
                  EventDate: event.start?.dateTime,
                  EndDate: event.end?.dateTime
                })
              })
                .then(() => {
                  console.log('Event saved to SharePoint.');
                })
                .catch((error: any) => {
                  console.error('Error saving event to SharePoint:', error);
                });
            });
  
            // Optional: Create a test event in Outlook Calendar (not for each event)
            const newEvent = {
              subject: 'Test Outlook Event',
              start: { dateTime: new Date().toISOString(), timeZone: 'UTC' },
              end: { dateTime: new Date(new Date().getTime() + 60 * 60000).toISOString(), timeZone: 'UTC' }
            };
  
            client.api('/me/events').post(newEvent)
              .then(() => {
                console.log('New test event created in Outlook.');
              })
              .catch((error: any) => {
                console.error('Error creating event in Outlook:', error);
              });
  
            this.displayEvents(events.map((event: any) => ({
              Title: event.subject,
              EventDate: event.start?.dateTime
            })));
          })
          .catch((error: any) => {
            console.error('Error fetching events from Outlook:', error);
          });
      })
      .catch((error: any) => {
        console.error('Error getting MSGraphClient:', error);
      });
  }
  
  private displayEvents(events: any[]): void {
    const calendarBody = this.domElement.querySelector('#calendar-body');
    if (!calendarBody) return;

    events.forEach(event => {
      const eventDate = event.EventDate ? new Date(event.EventDate) : new Date();

     
      const dateElement = this.domElement.querySelector(
        `[data-date="${eventDate.getFullYear()}-${eventDate.getMonth() + 1}-${eventDate.getDate()}"]`
      );

      if (dateElement) {
        dateElement.classList.add('has-event');
        dateElement.innerHTML += `<span class="event-marker" title="${event.Title}">•</span>`;
      }
    });
  }

  private changeMonth(change: number): void {
    this.currentMonth += change;

    if (this.currentMonth < 0) {
      this.currentMonth = 11;
      this.currentYear--;
    } else if (this.currentMonth > 11) {
      this.currentMonth = 0;
      this.currentYear++;
    }

    this.renderCalendar(this.currentMonth, this.currentYear);
    this.loadUserEvents();
  }

  private getMonthName(monthIndex: number): string {
    const monthNames = [
      "January", "February", "March", "April", "May", "June",
      "July", "August", "September", "October", "November", "December"
    ];
    return monthNames[monthIndex];
  }

  protected onInit(): Promise<void> {
    return Promise.resolve();
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: []
    };
  }
}
