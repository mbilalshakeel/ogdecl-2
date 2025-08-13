import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css';

export interface ICafefinalWebPartProps {}

export default class CafefinalWebPart extends BaseClientSideWebPart<ICafefinalWebPartProps> {
  private menuData: any[] = [];

  public async render(): Promise<void> {
    await this.fetchMenuData();
    console.log("Fetched Menu Data:", this.menuData); // Debugging
  
    this.domElement.innerHTML = `
      <div class="menuContainer">
  <div class="menuLeft">
    <h2>PRICING</h2>
    <p>OFFICER: 315</p>
    <p>STAFF: 200</p>
  </div>
  <div class="menuCenter">
  <div class="ogdclWeeklyMenuContainer">
    <h3>OGDCL</h3>
    <h1>WEEKLY MENU</h1>
  </div>
</div>
  <div class="menuRight">
    <h2>CONTACT NO</h2>
    <p>EXT NO: 3008 (OFFICERS CAFE), EXT NO: 2387 (BI CAFE) </p>
    <p>EXT NO: 3074 (CANTEEN STAFF), EXT NO: 3075 (FAST FOOD)</p>
    <p>EXT NO: 489 (I-9 CANTEEN), EXT NO: 5125 (F-8)</p>
    
  </div>
</div>
      <div class="menus">
        <div class="topMenus">
          ${this.renderMenuSection('DAILY MENU', 'DailyMenu', 'dailyMenu', require('./assets/cafe1.jpg'))}
          ${this.renderMenuSection('FAST FOOD MENU', 'FastFoodMenu', 'fastFoodMenu', require('./assets/cafe2.jpg'))}
          ${this.renderMenuSection('HEALTHY MENU', 'HealthyMenu', 'healthyMenu', require('./assets/cafe3.jpg'))}
        </div>
      </div>
      <div class="pizzaMenuContainer">
        <div class="pizzaImageContainer">
          <img src="${require('./assets/cafe4.jpg')}" class="pizzaImage" alt="Pizza Menu Image" />
        </div>
        <div class="pizzaMenuContent">
          <h2>PIZZA MENU</h2>
          ${this.menuData.map(dayMenu => `
            <div class="menuItem">
              <p>${dayMenu.PizzaMenuu || "No data available"}</p>
              <a href="#">${dayMenu.Days}</a>
            </div>
          `).join('')}
        </div>
      </div>
    `;
  }
  

  private async fetchMenuData(): Promise<void> {
    const response: SPHttpClientResponse = await this.context.spHttpClient.get(
      `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getByTitle('CafeteriaSection')/items`,
      SPHttpClient.configurations.v1
    );
    const data = await response.json();
    this.menuData = data.value;
  }

  private renderMenuSection(title: string, menuType: string, className: string, imagePath: string): string {
    return `
      <div class="menuSection ${className}">
        <img src="${imagePath}" class="menuImage" alt="${title} Image" />
        <h2>${title}</h2>
        ${this.menuData.map(dayMenu => `
          <div class="menuItem">
            <h3>${dayMenu.Days}</h3>
            <ul>
              <li>${dayMenu[menuType] || "No data available"}</li>
            </ul>
          </div>
        `).join('')}
      </div>
    `;
  }
}