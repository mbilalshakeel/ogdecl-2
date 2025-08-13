import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/Style.css';

export interface IPosterWebPartProps {
  description: string;
}

export interface ISliderItem {
  Title: string;
  Description: string;
  ImagePath: string;
  StartDate: string;
  EndDate: string;
}

export default class PosterWebPart extends BaseClientSideWebPart<IPosterWebPartProps> {

  private renderDataContainerId: string = 'DiscoverySliderData';
  private intervalId: number | undefined;

  public render(): void {
    const CityIcon: string = require('./assets/City.png');
    const ClockIcon: string = require('./assets/Clock.png');
    const WeatherTodayIcon: string = require('./assets/Today.png');
    const WeatherTomorrowIcon: string = require('./assets/Tomorrow.png');
    this.domElement.innerHTML = `
      <div class="Poster-sidebar">
        <div class="date-time-container">
          <div class="date-time-content">
            <img src="${CityIcon}" class="icon" alt="City Icon">
            <div class="flex">
              <div id="current-city"></div>
              <span id="current-city-2">Pakistan</span>
            </div>
            <img src="${ClockIcon}" class="icon" alt="Clock Icon">
            <div class="flex">
              <div id="current-time"></div>
              <div id="current-date"></div>
            </div>
          </div>
        </div>

        <div class="weather-container">
          <div class="weather-item">
            <img src="${WeatherTodayIcon}" class="weather-icon" alt="Today Icon">
            <div class="weather-text">Today 34°C / 28°C</div>
          </div>
          <div class="weather-item">
            <img src="${WeatherTomorrowIcon}" class="weather-icon" alt="Tomorrow Icon">
            <div class="weather-text">Tomorrow 24°C / 20°C</div>
          </div>
        </div>

        <div class="menu">
          <div id="${this.renderDataContainerId}" class="discovery-slider-menu"></div>
        </div>
      </div>
    `;

    this._renderSlider();
    this._updateDateTime();
  }

  private async _renderSlider(): Promise<void> {
    try {
      const sliderItems: ISliderItem[] = await this._getSliderItems('PosterList');
      console.log('Fetched Slider Items:', sliderItems);

      const dataElement: HTMLElement | null = this.domElement.querySelector(`#${this.renderDataContainerId}`);

      if (dataElement !== null) {
        const renderedHtml = this._renderSliderItems(sliderItems);
        console.log('Rendered HTML:', renderedHtml);
        dataElement.innerHTML = renderedHtml;
        this._initializeSlider(sliderItems);
      } else {
        console.error(`Element with ID ${this.renderDataContainerId} not found.`);
      }
    } catch (error) {
      console.error('Error fetching slider data: ', error);
    }
  }

  private async _getSliderItems(listTitle: string): Promise<ISliderItem[]> {
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${listTitle}')/items?$select=Title,Description,ImagePath,StartDate,EndDate`;

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1);
      if (response.ok) {
        const data = await response.json();
        console.log('Fetched slider items:', data.value); // Debugging line
        return data.value as ISliderItem[];
      } else {
        throw new Error(`Error fetching slider items: ${response.statusText}`);
      }
    } catch (error) {
      console.error('Error fetching slider items:', error);
      throw error;
    }
  }

  private _renderSliderItems(items: ISliderItem[]): string {
    let html = `<div class="Poster-slider-wrapper">`;
    const currentDate = new Date();

    const filteredItems = items.filter(item => {
      const startDate = new Date(item.StartDate);
      const endDate = new Date(item.EndDate);
      return currentDate >= startDate && currentDate <= endDate;
    });

    filteredItems.forEach((item) => {
      const imageUrl = item.ImagePath;
      html += `
      <a href="#" style="text-decoration: none;">
          <div class="Poster-slider-item image-slide">
              <div class="Poster-slider-content">
                  <img src="${imageUrl}" alt="${item.Title}">
              </div>
              <div class="Poster-slider-text">
                  <h2>${item.Title}</h2>
                  <p>${item.Description}</p>
              </div>
          </div>
      </a>
      `;
    });

    html += `</div>`;
    return html;
  }

  private _initializeSlider(items: ISliderItem[]): void {
    let slideIndex = 0;
    showSlides();

    function showSlides() {
      let i: number;
      let slides = document.getElementsByClassName("Poster-slider-item") as HTMLCollectionOf<HTMLElement>;

      for (i = 0; i < slides.length; i++) {
        slides[i].style.display = "none";
      }

      slideIndex++;
      if (slideIndex > slides.length) { slideIndex = 1; }

      slides[slideIndex - 1].style.display = "block";

      setTimeout(showSlides, 6000); // Change slide every 6 seconds
    }
  }

  private _updateDateTime(): void {
    const cityElement: HTMLElement | null = this.domElement.querySelector('#current-city');
    const timeElement: HTMLElement | null = this.domElement.querySelector('#current-time');
    const dateElement: HTMLElement | null = this.domElement.querySelector('#current-date');
  
    if (cityElement && timeElement && dateElement) {
      const updateDateTime = () => {
        const now = new Date();
        const timeOptions: Intl.DateTimeFormatOptions = {
          hour: 'numeric',
          minute: 'numeric',
          hour12: true // Corrected line
        };
        const dateOptions: Intl.DateTimeFormatOptions = {
          month: 'short',
          day: 'numeric',
          year: 'numeric'
        };
  
        timeElement.textContent = now.toLocaleTimeString('en-US', timeOptions);
        dateElement.textContent = now.toLocaleDateString('en-US', dateOptions);
      };
  
      updateDateTime();
      setInterval(updateDateTime, 1000);
  
      this._updateCity();
    }
  }

  private _updateCity(): void {
    const cityElement: HTMLElement | null = this.domElement.querySelector('#current-city');

    if (cityElement) {
      const apiUrl = 'https://ipinfo.io/json';

      fetch(apiUrl)
        .then(response => {
          if (!response.ok) {
            throw new Error(`HTTP error! status: ${response.status}`);
          }
          return response.json();
        })
        .then(data => {
          const cityName = data.city;
          cityElement.textContent = cityName;
        })
        .catch(error => {
          console.error('Error fetching city:', error);
          cityElement.textContent = `Error: ${error.message}`;
        });
    }
  }

  public dispose(): void {
    if (this.intervalId !== undefined) {
      clearInterval(this.intervalId);
    }
    super.dispose();
  }
}