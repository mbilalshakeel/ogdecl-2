import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './assets/style.css';

export interface IMedicalpartWebPartProps {}

export default class MedicalpartWebPart extends BaseClientSideWebPart<IMedicalpartWebPartProps> {
  private medicalData: any[] = [];
  private cities: string[] = [];

  private async fetchMedicalData(): Promise<any[]> {
  let allItems: any[] = [];
  let nextUrl: string | null = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('MedicalServices')/items?$top=5000`;

  try {
    while (nextUrl) {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(nextUrl, SPHttpClient.configurations.v1);
      const data = await response.json();
      allItems = allItems.concat(data.value);
      nextUrl = data['@odata.nextLink'] || null;
    }

    console.log(`Total fetched: ${allItems.length}`);
    return allItems;
  } catch (error) {
    console.error('Fetch Error:', error);
    return [];
  }
}

//   private async fetchCities(): Promise<string[]> {
//   try {
//     const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('MedicalServices')/items?$select=Cities`;
//     const response: SPHttpClientResponse = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
//     const data = await response.json();

//     if (!data.value) return [];

//     const cities: string[] = [];

//     data.value.forEach((item: { Cities: string }) => {
//       if (item.Cities) {
//         item.Cities.split(',').forEach((city: string) => {
//           const cleanedCity = city.trim();
//           if (cleanedCity && !cities.includes(cleanedCity)) {
//             cities.push(cleanedCity);
//           }
//         });
//       }
//     });

//     return cities.sort((a, b) => a.localeCompare(b));
//   } catch (error) {
//     console.error('Error fetching cities:', error);
//     return [];
//   }
// }

// private async fetchCities(): Promise<string[]> {
//   try {
//     const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('MedicalServices')/items?$select=Cities`;
//     const response: SPHttpClientResponse = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
//     const data = await response.json();

//     console.log('Raw city data:', data.value); // <-- Log raw data

//     if (!data.value) return [];

//     const citySet = new Set<string>();

//     data.value.forEach((item: { Cities: string }) => {
//       if (item.Cities) {
//         item.Cities.split(',').forEach((city: string) => {
//           const cleanedCity = city.trim();
//           if (cleanedCity) {
//             citySet.add(cleanedCity);
//           }
//         });
//       }
//     });

//     const cities = Array.from(citySet).sort((a, b) => a.localeCompare(b));
//     console.log('Extracted cities:', cities); // <-- Log processed cities

//     return cities;
//   } catch (error) {
//     console.error('Error fetching cities:', error);
//     return [];
//   }
// }



  private renderResults(searchTerm: string = '', city: string = 'Islamabad', category: string = 'AllItems'): string {
    let filteredData = this.medicalData;

    if (searchTerm) {
      const lowerSearchTerm = searchTerm.toLowerCase().trim();
      filteredData = filteredData.filter(item =>
        Object.values(item).some(value =>
          typeof value === 'string' && value.toLowerCase().includes(lowerSearchTerm)
        )
      );
    } else if (city) {
      filteredData = filteredData.filter(item =>
        item.Cities?.toLowerCase().trim().startsWith(city.toLowerCase())
      );
    }

    if (category && category !== 'AllItems') {
      filteredData = filteredData.filter(item => item[category + 'Name']);
    }

    if (filteredData.length === 0) {
      return `<p class="mediNoResults">No results found.</p>`;
    }

    return `
      <div class="mediResultsContainer">
        ${filteredData.map(item => {
          let categoryData = '';

          if (category === 'Hospital' || category === 'AllItems') {
            if (item.HospitalName) {
              categoryData += `
                <div class="mediCard">
                  <div class="mediCardHeader">${item.HospitalName}</div>
                  <div class="mediCardBody">
                    <p><strong>Category:</strong> Hospital</p>
                    <p><strong>Address:</strong> ${item.HospitalAddress || 'N/A'}</p>
                    <p><strong>Contact:</strong> ${item.HospitalContact || 'N/A'}</p>
                  </div>
                </div>`;
            }
          }

          if (category === 'Labs' || category === 'AllItems') {
            if (item.LabsName) {
              categoryData += `
                <div class="mediCard">
                  <div class="mediCardHeader">${item.LabsName}</div>
                  <div class="mediCardBody">
                    <p><strong>Category:</strong> Labs</p>
                    <p><strong>Address:</strong> ${item.LabsAddress || 'N/A'}</p>
                    <p><strong>Contact:</strong> ${item.LabsContact || 'N/A'}</p>
                  </div>
                </div>`;
            }
          }

          if (category === 'Specialists' || category === 'AllItems') {
            if (item.SpecialistsName) {
              categoryData += `
                <div class="mediCard">
                  <div class="mediCardHeader">${item.SpecialistsName}</div>
                  <div class="mediCardBody">
                    <p><strong>Category:</strong> Specialist</p>
                    <p><strong>Address:</strong> ${item.SpecialistsAddress || 'N/A'}</p>
                    <p><strong>Contact:</strong> ${item.SpecialistsContact || 'N/A'}</p>
                  </div>
                </div>`;
            }
          }

          if (category === 'MedicalStore' || category === 'AllItems') {
            if (item.MedicalStoreName) {
              categoryData += `
                <div class="mediCard">
                  <div class="mediCardHeader">${item.MedicalStoreName}</div>
                  <div class="mediCardBody">
                    <p><strong>Category:</strong> Medical Store</p>
                    <p><strong>Address:</strong> ${item.MedicalStoreAddress || 'N/A'}</p>
                    <p><strong>Contact:</strong> ${item.MedicalStoreContact || 'N/A'}</p>
                  </div>
                </div>`;
            }
          }

          return categoryData;
        }).join('')}
      </div>`;
  }

  private extractUniqueCities(data: any[]): string[] {
  const citySet = new Set<string>();
  data.forEach(item => {
    if (item.Cities) {
      item.Cities.split(',').forEach((city: string) => {
        const cleanedCity = city.trim();
        if (cleanedCity) citySet.add(cleanedCity);
      });
    }
  });
  return Array.from(citySet).sort((a, b) => a.localeCompare(b));
}

public async render(): Promise<void> {
  this.medicalData = await this.fetchMedicalData();
  this.cities = this.extractUniqueCities(this.medicalData);

  this.domElement.innerHTML = `
  <div class="mediContainer">
    <div class="mediMedicalServicesContainer">
      <h2 class="mediMedicalTitle">Medical Services</h2>
      <label for="citySearch" class="mediSearchCityLabel">Search</label>
      <input type="text" id="citySearch" class="mediSearchCityInput" placeholder="Type to search...">
      <div class="mediDropdownContainer">
        <div>
          <h3 class="mediSelectCityTitle">Select City</h3>
          <select id="cityDropdown" class="mediStyledDropdown">
            <option value="" selected>All Cities</option>
            ${this.cities.map(city => `<option value="${city}">${city}</option>`).join('')}
          </select>
        </div>
        <div>
          <h3 class="mediSelectCategoryTitle">Select Category</h3>
          <select id="categoryDropdown" class="mediStyledDropdown">
            <option value="AllItems" selected>All Items</option>
            <option value="Hospital">Hospitals</option>
            <option value="Labs">Labs</option>
            <option value="Specialists">Specialists</option>
            <option value="MedicalStore">Medical Stores</option>
          </select>
        </div>
      </div>
      <div id="resultContainer"></div>
    </div>
  </div>`;

  const searchBox = this.domElement.querySelector<HTMLInputElement>('#citySearch');
  const resultContainer = this.domElement.querySelector<HTMLDivElement>('#resultContainer');
  const cityDropdown = this.domElement.querySelector<HTMLSelectElement>('#cityDropdown');
  const categoryDropdown = this.domElement.querySelector<HTMLSelectElement>('#categoryDropdown');

  const renderAndUpdate = () => {
    const searchTerm = searchBox!.value;
    const selectedCity = cityDropdown!.value;
    const selectedCategory = categoryDropdown!.value;
    resultContainer!.innerHTML = this.renderResults(searchTerm, selectedCity, selectedCategory);
  };

  searchBox?.addEventListener('input', renderAndUpdate);
  cityDropdown?.addEventListener('change', renderAndUpdate);
  categoryDropdown?.addEventListener('change', renderAndUpdate);

  resultContainer!.innerHTML = this.renderResults();



    
    cityDropdown?.addEventListener('change', () => {
      resultContainer!.innerHTML = this.renderResults('', cityDropdown!.value, categoryDropdown!.value);
    });

    categoryDropdown?.addEventListener('change', () => {
      resultContainer!.innerHTML = this.renderResults('', cityDropdown!.value, categoryDropdown!.value);
    });
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
