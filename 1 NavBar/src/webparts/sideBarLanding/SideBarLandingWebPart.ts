import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css';

export interface IDiscoveryWebPartProps {
    description: string;
}

export interface IListItem {
    Title: string;
    IconLink: string;
    IconImage: string;
}

export default class SideBarLandingWebPart extends BaseClientSideWebPart<IDiscoveryWebPartProps> {
    private renderDataContainerId: string = 'SideBarLandingPage';

    public async render(): Promise<void> {
        const LogoPath: string = require('./assets/Logo.png');
        const SearchIcon: string = require('./assets/search.png');

        try {
            const user = await this._getCurrentUser();
            const userIconUrl = this._generateUserIcon(user.FirstName, user.LastName);

            this.domElement.innerHTML = `
                <div class="nav-sidebar">
                <a href="https://ogdclcloud.sharepoint.com">

                    <div class="nav-logo">
                        <img src="${LogoPath}" alt="Logo">
                    </div>
                    </a>
                    <div class="nav-search-box">
                        <form>
                            <img src="${SearchIcon}" class="nav-icon-bg" alt="icon">
                            <input type="text" placeholder="Search...">
                        </form>
                    </div>
                    <div class="nav-menu">
                        <div id="${this.renderDataContainerId}" class="nav-discovery-slider-menu"></div>
                    </div>
                    <div class="nav-user-info">
                        <img src="${userIconUrl}" class="nav-user-icon" alt="User Icon">
                        <span class="nav-user-name">${user.FirstName} ${user.LastName}</span>
                    </div>
                </div>
            `;

            await this._renderData();
        } catch (error) {
            console.error('Error rendering data:', error);
        }
    }

    private async _renderData(): Promise<void> {
        try {
            const listItems: IListItem[] = await this._getListItems('SideNavList');
            const dataElement: HTMLElement | null = this.domElement.querySelector(`#${this.renderDataContainerId}`);

            if (dataElement !== null) {
                const renderedHtml = this._renderItems(listItems);
                dataElement.innerHTML = renderedHtml;
            } else {
                console.error(`Element with ID ${this.renderDataContainerId} not found.`);
            }
        } catch (error) {
            console.error('Error fetching data: ', error);
        }
    }

    private async _getListItems(listTitle: string): Promise<IListItem[]> {
        const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${listTitle}')/items?$select=Title,IconLink,IconImage`;
        const response: SPHttpClientResponse = await this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1);

        if (response.ok) {
            const data = await response.json();
            return data.value as IListItem[];
        } else {
            throw new Error(`Error fetching list items: ${response.statusText}`);
        }
    }

    private _renderItems(items: IListItem[]): string {
        let html = '';
        const imageBaseUrl = `${this.context.pageContext.web.absoluteUrl}/SiteAssets/`;

        items.forEach((item) => {
            const imageUrl = `${imageBaseUrl}${item.IconImage}`;
            html += `
                <div class="nav-discovery-slider-item">
                    <div class="nav-discovery-slider-box">
                        <a href="${item.IconLink}" class="nav-discovery-slider-link">
                            <img src="${imageUrl}" alt="Icon" class="nav-discovery-slider-icon">
                            <h2 class="nav-discovery-slider-title">${item.Title}</h2>
                        </a>
                    </div>
                </div>
            `;
        });

        return html;
    }

    private async _getCurrentUser(): Promise<{ FirstName: string; LastName: string }> {
        const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/SP.UserProfiles.PeopleManager/GetMyProperties`;
        const response: SPHttpClientResponse = await this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1);

        if (response.ok) {
            const data = await response.json();
            const fullName = data.DisplayName.split(' ');
            return {
                FirstName: fullName[0],
                LastName: fullName[fullName.length - 1]
            };
        } else {
            throw new Error(`Error fetching user profile: ${response.statusText}`);
        }
    }

    private _generateUserIcon(firstName: string, lastName: string): string {
        const initials = `${firstName.charAt(0)}${lastName.charAt(0)}`.toUpperCase();
        const backgroundColor = '0494DD'; 
        const textColor = 'ffffff'; 
    
        return `https://dummyimage.com/40x40/${backgroundColor}/${textColor}&text=${initials}`; 
    }
    
}
