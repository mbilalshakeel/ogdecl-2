import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import styles from './CollapsibleDepartmentsWebPart.module.scss';

export interface ICollapsibleDepartmentsWebPartProps {
  description: string;
}

export default class CollapsibleDepartmentsWebPart extends BaseClientSideWebPart<ICollapsibleDepartmentsWebPartProps> {

  public render(): void {
    this.domElement.innerHTML = `
      <div class="${styles.container}">
        <h2>Overview of Directorates</h2>
        <p>At OGDCL, each directorate plays a crucial role in advancing our mission to explore, produce, and deliver energy to meet the nation’s demands. OGDCL drives operational excellence, innovation, and sustainable growth by fostering strategic collaboration across departments. Explore the overview below to understand how each directorate contributes to our shared success and commitment to powering the country's future.</p>
        <ul class="${styles.collapsibleList}">
          <li>
            <button class="${styles.collapsible}">Exploration Directorate  </button>
            <div class="${styles.content}">
            <p>Exploration is the backbone of an E&P company. This directorate explores and evaluates hydrocarbon resources using geophysical, and geological services to assess hydrocarbon potential across various basins.</p>
              <ul class="${styles.subCollapsibleList}">
                <li>
                  <button class="${styles.collapsible}">Geophysical Services Department </button>
                  <div class="${styles.content}">
                     <p>Geophysical Services focuses on acquiring, processing, and interpreting data from seismic, gravity, and magnetic surveys to map subsurface geological structures. Key activities include 2D/3D seismic data acquisition, seismic data processing, and equipment maintenance, which are essential for identifying and assessing potential hydrocarbon-bearing structures.</p>
  <table class="${styles.EWPcrewtable}">
    <thead>
        <tr>
            <th>Sr #</th>
            <th>Crew</th>
            <th>Type</th>
            <th>Contact#</th>
        </tr>
    </thead>
    <tbody>
        <tr>
            <td>1</td>
            <td>SP-1</td>
            <td>3D</td>
            <td>051-2623084</td>
        </tr>
        <tr>
            <td>2</td>
            <td>SP-2</td>
            <td>2D</td>
            <td>051-9225011</td> 
        </tr>
        <tr>
            <td>3</td>
            <td>SP-3</td>
            <td>2D</td>
            <td>051-9244024</td>
        </tr>
        <tr>
            <td>4</td>
            <td>SP-4</td>
            <td>2D</td>
            <td>051-9244343</td>
        </tr>
        <tr>
            <td>5</td>
            <td>SP-5</td>
            <td>3D</td>
            <td>051-2623122</td>
        </tr>
    </tbody>
</table>
                
                     </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Prospect Generation Department </button>
                  <div class="${styles.content}">
                     <p>The Prospect Generation Department assesses subsurface prospects for potential drilling, evaluating geological formations to identify high hydrocarbon potential. Specialized teams focus on various basins across Pakistan, conducting thorough investigations to pinpoint promising exploration sites.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Geological Services Department </button>
                  <div class="${styles.content}">
                     <p>The Geological Services Department collects essential data during drilling operations and supervises onsite activities to ensure accurate geological and drilling data for decision-making. Key sections include Geological Well Supervision, Wireline Logging, and Mudlogging, which monitor and assess reservoir characteristics to support real-time decision-making during drilling.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Exploration & Research Department</button>
                  <div class="${styles.content}">
                     <p>The Exploration & Research Department conducts geological surveys to analyze formations and features indicative of hydrocarbons, guiding further exploration. Supported by Basin Studies, the Technical Data Library, G&R Lab, Field Geology, and Shale Gas departments, this division refines exploration strategies and deepens the Company’s understanding of potential hydrocarbon resources.</p>
                  </div>
                </li>
                
              </ul>
            </div>
          </li>

          <li>
            <button class="${styles.collapsible}">Petroserv Directorate </button>
            <div class="${styles.content}">
            <p>The Petroserv Directorate is integral to OGDCL’s drilling activities, overseeing Drilling Operations, Drilling Services, and Construction & Engineering Support Services (C&ESS). This directorate ensures the safe and efficient extraction of oil and gas across Pakistan, maintaining the highest standards in drilling, workover operations, and safety across all its departments.</p>
              <ul class="${styles.subCollapsibleList}">
                <li>
                  <button class="${styles.collapsible}">Drilling Operations Department</button>
                  <div class="${styles.content}">
                     <p>The Drilling Operations Department includes Drilling Operations and Rig Maintenance sections. Drilling Operations oversees the design, planning, and execution of drilling a well with a skilled team and real-time monitoring. The department has completed complex projects, especially in northern Pakistan. The Rig Maintenance section manages drilling and workover rigs, handling daily operations, and overhauls, supported by workshops at the Kotsarang Base.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Drilling Services Department  </button>
                  <div class="${styles.content}">
                     <p>The Drilling Services Department specializes in drilling fluids, cementation, well stimulation, and logistics. The Drilling Fluids section manages water-based and oil-based fluids, with a mud laboratory ensuring compliance with industry standards. The Cementation section offers full cementing services, with equipment and facilities at Kotsarang, Tando Alam, and Islamabad. The Stimulation section provides well-intervention services using coil tubing and nitrogen units. The Logistics section oversees a fleet of 50+ vehicles from Kotsarang and Tando Alam Bases.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Construction and Engineering Support Services (C&ESS) Department </button>
                  <div class="${styles.content}">
                     <p>The Geological Services Department collects essential data during drilling operations and supervises onsite activities to ensure accurate geological and drilling data for decision-making. Key sections include Geological Well Supervision, Wireline Logging, and Mudlogging, which monitor and assess reservoir characteristics to support real-time decision-making during drilling.</p>
                  </div>
                </li>
                
              </ul>
            </div>
          </li>

          <li>
            <button class="${styles.collapsible}">Production Directorate </button>
            <div class="${styles.content}">
            <p>The Production Directorate is at the heart of OGDCL’s operations, driving efficient hydrocarbon production and ensuring seamless project execution, engineering innovation, and the development and maintenance of critical facilities. This directorate plays a pivotal role in sustaining the company’s success and powering its growth as a leading E&P company.</p>
              <ul class="${styles.subCollapsibleList}">
                <li>
                  <button class="${styles.collapsible}">Production Department </button>
                  <div class="${styles.content}">
                     <p>The Production Department aims to boost production by setting ambitious targets, applying Enhanced Oil Recovery (I/EOR) methods, and leveraging industry best practices. It enhances surveillance, engineering design, and simulation capabilities, uses advanced automation, and integrates information technology. These efforts help offset natural declines in production and optimize the integration of new wells. Managing over 50 oil and gas fields nationwide, the department maximizes hydrocarbon recovery, controls costs, maintains safety standards, and contributes to OGDCL’s profitability and sustainability.</p>
                    <h3>List of OGDCL Producing Fields :</h3>
   <table class="${styles.EWPcrewtable}">
    <thead>
        <tr>
            <th>S#</th>
            <th>Field</th>
            <th>Location (District)</th>
            <th>Province</th>
            <th>OGDCL Share (%)</th>
            <th>Oil/Gas</th>
            <th>Contact No</th>
        </tr>
    </thead>
    <tbody>
        <tr><td>1</td><td>Fimkassar Oil Field</td><td>Chakwal</td><td>Punjab</td><td>100</td><td>OIL</td><td>0334-9302071</td></tr>
        <tr><td>2</td><td>Missakeswal Oil Field</td><td>Rawalpindi</td><td>Punjab</td><td>100</td><td>OIL</td><td>0300-5550934</td></tr>
        <tr><td>3</td><td>Toot Oil Field</td><td>Attock</td><td>Punjab</td><td>100</td><td>OIL</td><td>0300-8528427</td></tr>
        <tr><td>4</td><td>Chak Naurang Oil Field</td><td>Chakwal</td><td>Punjab</td><td>OGDCL: 85, POL: 15</td><td>OIL</td><td>0302-8548102</td></tr>
        <tr><td>5</td><td>Rajian Oil Field</td><td>Chakwal</td><td>Punjab</td><td>100</td><td>OIL</td><td>0300-5550947</td></tr>
        <tr><td>6</td><td>Kal Oil Field</td><td>Chakwal</td><td>Punjab</td><td>100</td><td>OIL</td><td>0315-5717173</td></tr>
        <tr><td>7</td><td>Dakhni Gas/Condensate Field</td><td>Attock</td><td>Punjab</td><td>100</td><td>Gas Condensate</td><td>057-2621620</td></tr>
        <tr><td>8</td><td>Sadqal Gas/Condensate Field</td><td>Attock</td><td>Punjab</td><td>100</td><td>Gas Condensate</td><td>0300-5550952</td></tr>
        <tr><td>9</td><td>Bhal Syedan Gas/Condensate Field</td><td>Attock</td><td>Punjab</td><td>100</td><td>Gas Condensate</td><td>0300-5550952</td></tr>
        <tr><td>10</td><td>Dhodak Gas/Condensate Field</td><td>Dera Ghazi Khan</td><td>Punjab</td><td>100</td><td>Gas Condensate</td><td>064-2601350</td></tr>
        <tr><td>11</td><td>Soghri Gas/Condensate Field</td><td>Attock</td><td>Punjab</td><td>100</td><td>Gas Condensate</td><td>057-2621620</td></tr>
        <tr><td>12</td><td>Loti Gas Field</td><td>Dera Bugti</td><td>Balochistan</td><td>100</td><td>Gas</td><td>0835-433249</td></tr>
        <tr><td>13</td><td>Uch Gas Field</td><td>Dera Bugti</td><td>Balochistan</td><td>100</td><td>Gas</td><td>0838-510110</td></tr>
        <tr><td>14</td><td>Pirkoh Gas Field</td><td>Dera Bugti</td><td>Balochistan</td><td>100</td><td>Gas</td><td>0835-430264</td></tr>
        <tr><td>15</td><td>Chanda Oil Field</td><td>Kohat</td><td>Khyber Pukhtunkhwa</td><td>OGDCL: 72, GHPL: 17.5, Zaver: 10.5</td><td>OIL & Gas</td><td>0922-553409</td></tr>
        <tr><td>16</td><td>Mela Oil Field</td><td>Kohat</td><td>Khyber Pukhtunkhwa</td><td>OGDCL: 56.45, PPL: 26, GHPL: 17.5</td><td>OIL & Gas</td><td>0922-553409</td></tr>
        <tr><td>17</td><td>Nashpa Oil Field</td><td>Karak</td><td>Khyber Pukhtunkhwa</td><td>OGDCL: 56.45, PPL: 26, GHPL: 17.5</td><td>OIL & Gas</td><td>0992-526205</td></tr>
        <tr><td>18</td><td>Dhok/Siab Hussain Gas Condensate Field</td><td>Kohat</td><td>Khyber Pukhtunkhwa</td><td>OGDCL: 97.5, KPOGCL: 2.5</td><td>Gas Condensate</td><td>0922-529301</td></tr>
        <tr><td>19</td><td>Togh Gas Condensate Field</td><td>Kohat</td><td>Khyber Pukhtunkhwa</td><td>OGDCL: 50, MPCL: 33.3, SEL: 16.67</td><td>Gas Condensate</td><td>0992-920902</td></tr>
        <tr><td>20</td><td>Bettani Oil & Gas Field</td><td>Lakki Marwat</td><td>Khyber Pukhtunkhwa</td><td>OGDCL: 100</td><td>OIL & Gas</td><td>0969-540411</td></tr>
        <tr><td>21</td><td>Qadirpur Gas Field</td><td>Ghotki</td><td>Sindh</td><td>OGDCL: 75, PKPEL: 4.75, PKPEL-II: 4.75, PPL: 07, KUFPEC: 8.5</td><td>Gas</td><td>0723-660681</td></tr>
        <tr><td>22</td><td>Sinjhoro Oil & Gas Field</td><td>Sanghar</td><td>Sindh</td><td>OGDCL: 76, GHPL: 24</td><td>OIL & Gas</td><td>0235-846402</td></tr>
        <tr><td>23</td><td>Kunnar Gas Field</td><td>Hyderabad</td><td>Sindh</td><td>OGDCL: 100</td><td>Gas</td><td>0222-721007</td></tr>
        <tr><td>24</td><td>Pasakhi Gas Field</td><td>Hyderabad</td><td>Sindh</td><td>OGDCL: 100</td><td>Gas</td><td>0222-721007</td></tr>
        <tr><td>25</td><td>Bob Gas Field</td><td>Hyderabad</td><td>Sindh</td><td>OGDCL: 100</td><td>Gas</td><td>0222-721007</td></tr>
        <tr><td>26</td><td>Jakhro Gas Field</td><td>Hyderabad</td><td>Sindh</td><td>OGDCL: 100</td><td>Gas</td><td>0222-721007</td></tr>
        <tr><td>27</td><td>Nur Gas Field</td><td>Hyderabad</td><td>Sindh</td><td>OGDCL: 100</td><td>Gas</td><td>0222-721007</td></tr>
        <tr><td>28</td><td>Bagh Gas Field</td><td>Hyderabad</td><td>Sindh</td><td>OGDCL: 100</td><td>Gas</td><td>0222-721007</td></tr>
        <tr><td>29</td><td>Shah Gas Field</td><td>Hyderabad</td><td>Sindh</td><td>OGDCL: 100</td><td>Gas</td><td>0222-721007</td></tr>
        <tr><td>30</td><td>Gambat South Gas Field</td><td>Sanghar</td><td>Sindh</td><td>OGDCL: 56.45, PPL: 26, GHPL: 17.5</td><td>Gas Condensate</td><td>0235-846402</td></tr>
        <tr><td>31</td><td>Maru-Reti Gas Field</td><td>Ghotki</td><td>Sindh</td><td>OGDCL: 100</td><td>Gas</td><td>0723-660681</td></tr>
        <tr><td>32</td><td>Uch-II Gas Field</td><td>Dera Bugti</td><td>Balochistan</td><td>OGDCL: 100</td><td>Gas</td><td>0838-510110</td></tr>
        <tr><td>33</td><td>Dakhni West Gas Field</td><td>Attock</td><td>Punjab</td><td>OGDCL: 100</td><td>Gas Condensate</td><td>057-2621620</td></tr>
        <tr><td>34</td><td>Fazl Gas Field</td><td>Sanghar</td><td>Sindh</td><td>OGDCL: 76, GHPL: 24</td><td>Gas</td><td>0235-846402</td></tr>
        <tr><td>35</td><td>Bhambhra Gas Field</td><td>Sanghar</td><td>Sindh</td><td>OGDCL: 76, GHPL: 24</td><td>Gas</td><td>0235-846402</td></tr>
        <tr><td>36</td><td>Nim Gas Field</td><td>Sanghar</td><td>Sindh</td><td>OGDCL: 76, GHPL: 24</td><td>Gas</td><td>0235-846402</td></tr>
        <tr><td>37</td><td>Bitrism Oil & Gas Field</td><td>Sanghar</td><td>Sindh</td><td>OGDCL: 76, GHPL: 24</td><td>OIL & Gas</td><td>0235-846402</td></tr>
        <tr><td>38</td><td>Shahdadpur Gas Field</td><td>Sanghar</td><td>Sindh</td><td>OGDCL: 76, GHPL: 24</td><td>Gas</td><td>0235-846402</td></tr>
        <tr><td>39</td><td>Khewari Gas Field</td><td>Khairpur</td><td>Sindh</td><td>OGDCL: 56.45, PPL: 26, GHPL: 17.5</td><td>Gas</td><td>0243-680193</td></tr>
        <tr><td>40</td><td>Jandran Gas Field</td><td>Zhob</td><td>Balochistan</td><td>OGDCL: 100</td><td>Gas</td><td>0822-510115</td></tr>
    </tbody>
</table>
               
                     </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Petroleum Engineering and Facilities Department</button>
                  <div class="${styles.content}">
                     <p>PE&FD department has evolved from a technical procurement support role to a fully independent engineering and field development department. It includes the Production Facilities, Planning & Development, Corrosion Control & Inspections, and Telemetry & Instrumentation sections. The department handles conceptual design for new wells, Early Well Testing (EWT), Early Production Facility (EPF), and optimizes greenfield and brownfield fields and gathering systems. It manages well tie-ins, equipment procurement and maintenance, and production completions, including X-mas trees, well-completion packers, OCTG materials, and accessories. Additionally, PE&FD leads risk-based inspections, oversees corrosion control, and manages pipeline integrity, cathodic protection, and chemical treatment programs.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Process & Plants Department </button>
                  <div class="${styles.content}">
                     <p>The Process and Plants Department plays a critical role in managing and optimizing plant operations to drive production and efficiency. It oversees process engineering, plant management, maintenance, reliability, health and safety compliance. The department focuses on continuous improvement and operational excellence to ensure safe, sustainable operations. It is responsible for designing and optimizing processes to maximize productivity, reduce costs, and minimize environmental impact. The department operates 18 gas condensate processing plants across the country, which include Gas Dehydration, Gas Sweetening, Gas Compression, LPG Recovery, Crude Stabilization, and Sulphur production facilities.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Projects Department</button>
                  <div class="${styles.content}">
                     <p>The Projects Department plans and executes OGDCL’s brownfield and greenfield projects to bring on-stream the discovery field. These projects, based on certified reserves, involve a range of activities, including techno-commercial feasibility studies and the establishment of critical facilities. These facilities include wellhead systems, compression facilities, flow lines, gathering stations, gas processing and purification units, condensate/crude stabilization. This also includes LPG recovery and storage, utility systems, sales gas compression, metering systems, etc.</p>
                  </div>
                </li>
              </ul>
            </div>
          </li>


           <li>
            <button class="${styles.collapsible}">HR & Admin Directorate </button>
            <div class="${styles.content}">
            <p>The Human Resources & Administration Directorate oversees the Company's human resources, administrative, medical, and training functions to support OGDCL's operations and employee well-being. It comprises four departments. </p>
              <ul class="${styles.subCollapsibleList}">
                <li>
                  <button class="${styles.collapsible}">Human Resources (HR) Department </button>
                  <div class="${styles.content}">
                     <p>The HR Department at OGDCL plays a strategic role in securing the nation’s energy future by attracting top talent, fostering employee development, and promoting a positive, inclusive culture. Through innovative talent management, ethical practices, and a commitment to diversity, HR strengthens OGDCL's position as a leading employer in Pakistan's energy sector. Key functions include recruitment, talent development, HR technology, performance management, leave and placement management, employee relations, compliance, and workforce optimization, all of which support a thriving, high-performing environment.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Administration Department </button>
                  <div class="${styles.content}">
                     <p>The Administration Department ensures smooth operations by coordinating essential support services, such as facilities, transportation, maintenance, ect. This department plays a key role in creating a reliable workplace, enabling employees to focus on their goals and enhancing overall productivity.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Medical Services Department</button>
                  <div class="${styles.content}">
                     <p>The Medical Services Department provides comprehensive healthcare for OGDCL employees and their families, offering primary to tertiary care, including specialized treatments. The department is committed to safeguarding the health and well-being of the OGDCL team, ensuring they are physically and mentally fit to meet the Company's mission.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Oil and Gas Training Institute (OGTI) </button>
                  <div class="${styles.content}">
                     <p>OGTI offers specialized programs in exploration, drilling, production, and beyond, equipping employees with both technical expertise and leadership skills to excel in their roles and drive OGDCL’s strategic objectives. With flexible learning opportunities such as e-learning modules, professional certifications, and international training, OGTI ensures a workforce ready to meet today’s demands and tomorrow’s challenges. </p>
                  </div>
                </li>
              </ul>
            </div>
          </li>

          
           <li>
            <button class="${styles.collapsible}">Services Directorate </button>
            <div class="${styles.content}">
            <p>The Services Directorate is integral to OGDCL’s overall operational efficiency and community engagement. By managing key functions such as procurement, logistics, material management, social responsibility, and land acquisition, the directorate ensures that OGDCL’s operations are well-supported and aligned with both business goals and regulatory standards</p>
              <ul class="${styles.subCollapsibleList}">
                <li>
                  <button class="${styles.collapsible}">Supply Chain Management Department </button>
                  <div class="${styles.content}">
                     <p>The Supply Chain Management Department plays a vital role in ensuring the seamless operation of OGDCL’s facilities and exploration activities. Tasked with procuring materials and services of the right quality and at the right time, the department operates in strict compliance with PPRA rules and company procedures. Its functions are strategically divided into foreign procurement/imports, local procurement, and service acquisition, each contributing to uninterrupted operations and driving OGDCL’s growth. Through efficient supply chain management, the department supports the company’s mission and strategic objectives.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Materials Management Department (MMD)</button>
                  <div class="${styles.content}">
                     <p>The Materials Management Department ensures the uninterrupted supply of equipment, machinery, and spare parts to meet ongoing operational needs and help achieve the company's targets. The department also handles the clearing and forwarding of consignments, including equipment, machinery, and spares, using in-house resources at the C&F Base in Karachi. MMD coordinates with stakeholders such as Port and Customs authorities and the SBP to ensure timely clearance, with consignments being received at the Base Stores in Karachi and dispatched to the required locations.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Corporate Social Responsibility (CSR) </button>
                  <div class="${styles.content}">
                     <p>Corporate Social Responsibility is a core element of OGDCL’s business strategy, demonstrating its commitment to responsible practices and recognizing society as a key stakeholder. In addition to meeting legal obligations to federal, provincial, and local governments, OGDCL also allocates a portion of its profits to public welfare programs that have a positive social impact. The company's CSR initiatives focus on education, healthcare, water supply, infrastructure, environmental conservation, sports promotion, and disaster relief, reflecting its dedication to sustainable development and improving community well-being.</p>
                    <h3>OGDCL's RC offices :</h3>
  <table class="${styles.EWPcrewtable}">
    <thead>
        <tr>
            <th>Sr#</th>
            <th>RC's Office Name</th>
            <th>Location</th>
            <th>Province</th>
            <th>Contact#</th>
        </tr>
    </thead>
    <tbody>
        <tr>
            <td>1</td>
            <td>Regional Coordinator Hyderabad<br><b>Mr. Zahid Ali Mahesar</b></td>
            <td>RO Hyderabad</td>
            <td>Sindh</td>
            <td>0300-8897721</td>
        </tr>
        <tr>
            <td>2</td>
            <td>Regional Coordinator Sukkur<br><b>Syed Qamar Zaman Shah</b></td>
            <td>RO Sukkur</td>
            <td>Sindh</td>
            <td>0300-5553517</td>
        </tr>
        <tr>
            <td>3</td>
            <td>Regional Coordinator Quetta<br><b>Mr. Ikram Ullah Kasi</b></td>
            <td>RO Quetta</td>
            <td>Balochistan</td>
            <td>0336-7479999</td>
        </tr>
        <tr>
            <td>4</td>
            <td>Regional Coordinator Multan<br><b>Muhammad Tayyab</b></td>
            <td>RO Multan</td>
            <td>Punjab</td>
            <td>0300-8592426</td>
        </tr>
        <tr>
            <td>5</td>
            <td>Regional Coordinator Kohat<br><b>Mr. Shams Ul Alam</b></td>
            <td>RO Kohat</td>
            <td>KPK</td>
            <td>0332-2444824</td>
        </tr>
    </tbody>
</table>
                  
                     </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Land Management Department </button>
                  <div class="${styles.content}">
                     <p>The story of exploration and production activity begins with land. Land is acquired through direct negotiations with landowners or through the Land Acquisition Act of 1894 through the Local Government. The Land Management Department is responsible for hiring, de-hiring, and acquiring land as per the company’s requirements. The section also periodically reviews land compensation rates nationwide, executing agreements, and ensures the restoration of land before returning it to the owner.</p>
                  </div>
                </li>
              </ul>
            </div>
          </li>

          <li>
            <button class="${styles.collapsible}">Joint Ventures and Business Development (JV & BD) Directorate </button>
            <div class="${styles.content}">
            <p>The Joint Ventures and Business Development directorate is primarily entrusted with the responsibility of managing portfolio of OGDCL’s operated & non-operated Joint Ventures, liaising with the Regulator and looking for business development opportunities both locally and internationally in the core E & P sector as well as new venture opportunities by diversifying in other ventures.</p>
              <ul class="${styles.subCollapsibleList}">
                <li>
                  <button class="${styles.collapsible}">Operated Joint ventures</button>
                  
                </li>
                <li>
                  <button class="${styles.collapsible}">Non – Operated Joint ventures</button>
                  
                </li>
                <li>
                  <button class="${styles.collapsible}">Regulatory Affairs & Concessions</button>
                  
                </li>
                <li>
                  <button class="${styles.collapsible}">Business Development & International</button>
                  
                </li>
              </ul>
            </div>
          </li>

           <li>
            <button class="${styles.collapsible}">Reservoir Management Directorate </button>
            <div class="${styles.content}">
            <p>The Reservoir Management Directorate is vital to the E&P sector, focusing on optimizing field development and hydrocarbon extraction. It operates at a strategic level, overseeing multiple projects to ensure maximum recovery, cost efficiency, and minimal environmental impact while balancing technical and economic factors. </p>
              <ul class="${styles.subCollapsibleList}">
                <li>
                  <button class="${styles.collapsible}">Reservoir Management Department </button>
                  <div class="${styles.content}">
                     <p>The Reservoir Management Department (RMD) ensures efficient and sustainable hydrocarbon extraction in the E&P industry. It develops geological models, evaluates reserves, designs well tests, and monitors field performance to optimize recovery. RMD interprets data to identify hydrocarbon zones, updates simulation models, and validates reserves while conducting economic analyses. It oversees reservoir studies, collaborates with consultants, and manages well interventions to enhance production and recovery strategies.</p>
                  </div>
                </li>
                
              </ul>
            </div>
          </li>

           <li>
            <button class="${styles.collapsible}">Finance Directorate </button>
            <div class="${styles.content}">
            <p>The Finance Directorate plays a vital role in achieving the company’s strategic goals through effective financial management, regulatory compliance, and resource optimization. It provides insights to guide executive decisions in the competitive energy sector, focusing on improving financial performance, internal controls, governance, and asset utilization. The Finance Directorate also drives digital transformation by implementing advanced systems and processes to support growth initiatives. It comprises three key departments, each contributing to OGDCL’s financial and operational excellence.</p>
              <ul class="${styles.subCollapsibleList}">
                <li>
                  <button class="${styles.collapsible}">Finance & Accounts Department </button>
                  <div class="${styles.content}">
                     <p>The Finance & Accounts Department oversees accounting, finance, and treasury operations, providing advanced financial analytics and reporting to support decision-making while ensuring compliance with statutory and regulatory requirements. Its key functions include preparing financial statements in line with applicable laws and standards (IAS/IFRS), budgeting, forecasting, economic analysis, and financial planning. The department manages taxation, treasury, insurance, accounts payable and receivable, JV accounts, and coordinates internal and external audits.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Commercial Department </button>
                  <div class="${styles.content}">
                     <p>The Commercial Department manages interactions with external stakeholders, including customers and transporters, to ensure effective contract management and maximize revenue. It oversees contracts, pricing, billing, and revenue recognition, and handles marketing and sales of petroleum products, including crude oil, natural gas, condensates, NGLs, and LPG, along with related contracts. The department also provides commercial support and advice to management on a variety of issues.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Systems Department </button>
                  <div class="${styles.content}">
                     <p>The Systems Department ensures robust and secure technological infrastructure while supporting the smooth operation of the ERP system, which integrates technology into organizational processes to improve efficiency and accuracy. Its key functions include implementing and maintaining the ERP (SAP) system, automating financial processes for real-time monitoring, managing data security and integrity, and overseeing the procurement and maintenance of IT infrastructure. The department is also responsible for the OGDCL website, the Data Centre (TIA-942 Rated-3), and providing IT helpdesk service</p>
                  </div>
                </li>
                
              </ul>
            </div>
          </li>

           <li>
            <button class="${styles.collapsible}">Corporate/Legal Services Directorate</button>
            <div class="${styles.content}">
            <p>The Corporate/Legal Services Directorate at OGDCL plays a pivotal role in safeguarding the company’s interests and strengthening its reputation. This Directorate oversees the management of external relations, legal affairs, and public communications, ensuring seamless operations and alignment with the company’s strategic objectives.</p>
            <div>
    <h3>Core Functions :</h3>
    <ul>
        <li >External Relations and Regulatory Compliance :</li>
        <ul>
            <li>Acts as a liaison with government ministries, regulatory bodies, and other stakeholders.</li>
            <li>Facilitates compliance with legal and regulatory requirements.</li>
            <li>Manages confidential correspondence to uphold organizational integrity and discretion.</li>
        </ul>

        <li >Legal Affairs :</li>
        <ul>
            <li>Handles litigation, claims, and arbitration while devising robust legal strategies to protect the company’s interests.</li>
            <li>Reviews contracts, tender documents, and agreements to ensure compliance and mitigate risks.</li>
            <li>Represents OGDCL in courts and provides legal opinions to support sound decision-making.</li>
        </ul>

        <li >Public Communications and Media Relations :</li>
        <ul >
            <li>Oversees media engagement, corporate publications, press releases, and social media management to maintain a positive public image.</li>
            <li>Organizes corporate events, branding campaigns, and participation in national and international oil and gas exhibitions to enhance visibility and reputation.</li>
        </ul>

        <li >Stakeholder Communication :</li>
        <ul >
            <li>Prepares presentations, briefs, and other communication materials for high-level stakeholders to facilitate informed decision-making and effective collaboration.</li>
        </ul>
    </ul>
</div>  
            <p>By integrating these critical functions, the Corporate/Legal Services Directorate ensures OGDCL’s compliance with legal frameworks, builds strong stakeholder relationships, and enhances the company’s public image. Through proactive legal support and strategic communication, the Directorate plays a vital role in advancing OGDCL’s vision and objectives.</p>

            <ul class="${styles.subCollapsibleList}">
                <li>
                  <button class="${styles.collapsible}">Corporate Affairs Department </button>
                  <div class="${styles.content}">
                     <p>The Department serves as a critical link between OGDCL and government entities, ensuring effective coordination and safeguarding the company’s interests. It supports management by maintaining seamless communication with the Ministry of Energy (Petroleum Division) and other government departments, managing official correspondence, and ensuring timely follow-up on critical matters. The department also engages with government agencies, regulators, and industry organizations such as MAP, PPEPCA, and ICCI to align with regulatory requirements and industry best practices. Additionally, it prepares comprehensive presentations and briefs for high-level stakeholders, facilitating informed decision-making and fostering strong relationships.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">Legal Services Department</button>
                  <div class="${styles.content}">
                     <p>The Department provides comprehensive legal support to all OGDCL operations, ensuring compliance with regulatory frameworks and safeguarding the company’s interests. It manages claims, litigation, and arbitration involving the company and its joint ventures, leveraging both in-house expertise and external legal counsel. The department conducts thorough legal reviews of tender documents, contracts, and commitments, assisting Procurement in bidder and contractor communications and supporting Projects in resolving contractual issues related to EPCC contracts. It also advises on internal policies and diverse legal matters, ensuring alignment with legal and regulatory standards. By representing OGDCL in court cases, developing robust litigation strategies, and providing legal opinions for informed decision-making, the department plays a critical role in risk mitigation and reputation management within the legal landscape.</p>
                  </div>
                </li>
                <li>
                  <button class="${styles.collapsible}">External Communication Department</button>
                  <div class="${styles.content}">
                     <p>The Department manages OGDCL’s media relations and public image by overseeing interactions with print and electronic media, corporate publications, and social media platforms. It develops high-quality for publications such as Talaash, flyers, brochures, CSR documentaries, and other materials. The department strengthens media relations through timely press releases, event invitations, and effective management of advertisements for job vacancies, tenders, and brand building. It also oversees corporate sponsorships, giveaways, and OGDCL’s participation in national and international oil and gas shows to enhance branding and visibility. </p>
                  </div>
                </li>
                
              </ul>
            </div>
          </li>

        </ul>
      </div>`;

    this.attachEventListeners();
  }

  private attachEventListeners(): void {
    const collapsibles = this.domElement.querySelectorAll(`.${styles.collapsible}`);
    collapsibles.forEach(button => {
      button.addEventListener("click", function (this: HTMLButtonElement) {
        this.classList.toggle(styles.active);
        const content = this.nextElementSibling as HTMLElement;
        content.style.display = content.style.display === "block" ? "none" : "block";
      });
    });
  }

  protected onInit(): Promise<void> {
    return super.onInit();
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
