import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { __makeTemplateObject } from 'tslib';

export interface IEmployeeWebPartProps {
  userName: string;
}

export default class EmployeeWebPart extends BaseClientSideWebPart<IEmployeeWebPartProps> {

  public render(): void {
    this.domElement.innerHTML = `
      <div id="employeeProfileCard" class="employeeProfileCard"></div>
    `;

    this.loadUserProfile();
  }
  private loadUserProfile(): void {
    const userName = this.properties.userName;
  

    if (!userName) {
      return;
    }
  
    const endpoint = `/_api/web/siteusers?$filter=Title eq '${userName}'`;
    
    fetch(endpoint, {
      headers: {
        'Accept': 'application/json;odata=verbose'
      }
    })
    .then(response => {
      console.log('Fetch response:', response); // Add this line
      return response.json();
    })
    .then(data => {
      console.log('Fetched data:', data); // Add this line
      const employeeProfileCard = document.getElementById('employeeProfileCard');
      if (employeeProfileCard) {
        if (data.d.results.length > 0) {
          const user = data.d.results[0];
          const profileHtml = `
            <div class="profileCard">
              <img src="https://outlook.office365.com/owa/service.svc/s/GetPersonaPhoto?email=${user.Email}&size=HR64x64" alt="${user.Title}" class="profileImage" />
              <h3 class="profileName">${user.Title}</h3>
              <p class="profileEmail">${user.Email}</p>
            </div>
          `;
          employeeProfileCard.innerHTML = profileHtml;
        } else {
          employeeProfileCard.innerHTML = '<p>User not found</p>';
        }
      }
    })
    .catch(error => {
      console.error('Error fetching user profile:', error);
      const employeeProfileCard = document.getElementById('employeeProfileCard');
      if (employeeProfileCard) {
        employeeProfileCard.innerHTML = '<p>Error fetching user profile</p>';
      }
    });
  }
  

  protected getPropertyPaneConfiguration() {
    return {
      pages: [
        {
          header: {
            description: "Employee Profile Card Settings"
          },
          groups: [
            {
              groupName: "User Details",
              groupFields: [
                PropertyPaneTextField('userName', {
                  label: "User Name"
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
