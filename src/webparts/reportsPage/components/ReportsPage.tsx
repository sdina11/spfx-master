import * as React from 'react';
import { IReportsPageProps } from './IReportsPageProps';
import { IGroupService } from '../../../interfaces/GlobalInterface';
import { ServiceScope } from '@microsoft/sp-core-library';
import { GlobalService } from '../../../services/GlobalService';
import { escape } from '@microsoft/sp-lodash-subset';
require('../../../assets/css/bootstrap.css');
import styles from './ReportsPage.module.scss';

import { sp, Item, Web } from "@pnp/sp";

export interface IState {
  uploadedFiles: Array<any>;
  items: Array<any>;
  raagItems: Array<any>;
  subCategories: Array<any>;
}
export default class ReportsPage extends React.Component<IReportsPageProps, IState> {

  private _groupServiceInstance: IGroupService;

  public constructor(props: IReportsPageProps) {
    super(props);
    this.state = {
      uploadedFiles: [],
      items: [
        {
          "name": "",
          "url": "",
          "date": ""
        }],
        "raagItems": [],
        subCategories :[]
    };
    let serviceScope: ServiceScope = this.props.serviceScope;
    this._groupServiceInstance = serviceScope.consume(GlobalService.groupServiceKey as any) as IGroupService;
    this._groupServiceInstance.getSubCategoriesForClient("100413", "SISCC_Resources").then(res => {
      this.setState({subCategories: res});
    });
  
  }
  public render(): React.ReactElement<IReportsPageProps> {
    return (
      <div className={styles.reportsPageData}>
        <div className={styles.reportsPageHeader}>
          <span className={styles.backToDashboardLink}>
            <a href="https://appdevtgs.sharepoint.com/sites/HEAR3-Dev">Back to Dashboard</a>
          </span>
          <span>Quick Downloads</span>
        </div>
        <div className={styles.reportsPageDataWrapper}>
          <div className={styles.bluecaseMgmtHeaderBorder}></div>
          <div className={styles.dataWrapper} id="tabs">
            <div className={styles.menuLeftWrapper}>
              <ul>
                <li id="tab1" className="tab1" onClick={() => this.tabClick("1")}>
                  <div className={styles.raagReportIcon} id="raagReportIcon"></div>
                  <div className={styles.tabName}>
                    RAAG Reports
                      </div>
                </li>
                <li id="tab2" onClick={() => this.tabClick("2")}>
                  <div className={styles.invoicesIcon} id="invoicesIcon"></div>
                  <div className={styles.tabName}>
                    Invoices
                        </div>
                </li>
                <li id="tab3" onClick={() => this.tabClick("3")}>
                  <div className={styles.resourcesIcon} id="resourcesIcon"></div>
                  <div className={styles.tabName}>
                    Resources
                        </div>
                </li>
                <li id="tab4" onClick={() => this.tabClick("4")}>
                  <div className={styles.benefitsIcon}></div>
                  <div className={styles.tabName}>
                    Benefit Documents
                      </div>
                </li>
                <li id="tab5" onClick={() => this.tabClick("5")}>
                  <div className={styles.reportsIcon}></div>
                  <div className={styles.tabName}>
                    Reports
                        </div>
                </li>
                <li id="tab6" onClick={() => this.tabClick("6")}>
                  <div className={styles.templatesIcon}></div>
                  <div className={styles.tabName}>
                    Templates
                        </div>
                </li>
                <li id="tab7" onClick={() => this.tabClick("7")}>
                  <div className={styles.healthMemosIcon}></div>
                  <div className={styles.tabName}>
                    SISC Health Memos
                      </div>
                </li>
                <li id="tab8" onClick={() => this.tabClick("8")}>
                  <div className={styles.healthManualIcon}></div>
                  <div className={styles.tabName}>
                    Health Benefits Manual
                      </div>
                </li>
              </ul>
            </div>
            <div className={styles.contentWrapper}>
              <div className={styles.tab1Content} id="tab1Content">
                <div className={styles.contentHeader}>
                  <div className={styles.contentHeading}>Rates at a Glance</div>
                </div>
                <div className={styles.contentInfo}>
                  <div className={styles.searchDropDown}>
                    <select>
                      <option>Last 5 Reports</option>
                      <option>Last 5 Reports</option>
                      <option>Last 5 Reports</option>
                    </select>
                  </div>
                  <ul>
                  {this.state.raagItems.map((item)=>{
                    return(
                    <li>
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>
                            {item.Description0}
                          </div>
                          <div className={styles.reportFileActions}>
                            <span>{item.Created}</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href={item.FileRef}>View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    // <li >
                    //   <div className={styles.reportDataInfo}>
                    //     <div className={styles.reportMonthName + ' ' + styles.orangeBg}>
                    //       <span>Feb</span>
                    //     </div>
                    //     <div className={styles.reportDesc}>
                    //       <div className={styles.reportFileName}>Sample RAAG Report 1</div>
                    //       <div className={styles.reportFileActions}>
                    //         <span>February 05, 2019</span>
                    //         <span className={styles.monthSeparator}></span>
                    //         <span className={styles.fileDownloadAction}>
                    //           <span className={styles.downloadIcon}></span>
                    //           <a href="">View/Download</a>
                    //         </span>
                    //       </div>
                    //     </div>
                    //   </div>
                    // </li>
                    // <li >
                    //   <div className={styles.reportDataInfo}>
                    //     <div className={styles.reportMonthName + ' ' + styles.blueBg}>
                    //       <span>Feb</span>
                    //     </div>
                    //     <div className={styles.reportDesc}>
                    //       <div className={styles.reportFileName}>Sample RAAG Report 1</div>
                    //       <div className={styles.reportFileActions}>
                    //         <span>February 05, 2019</span>
                    //         <span className={styles.monthSeparator}></span>
                    //         <span className={styles.fileDownloadAction}>
                    //           <span className={styles.downloadIcon}></span>
                    //           <a href="">View/Download</a>
                    //         </span>
                    //       </div>
                    //     </div>
                    //   </div>
                    // </li> 
                    // <li >
                    //   <div className={styles.reportDataInfo}>
                    //     <div className={styles.reportMonthName + ' ' + styles.darkBlueBg}>
                    //       <span>Feb</span>
                    //     </div>
                    //     <div className={styles.reportDesc}>
                    //       <div className={styles.reportFileName}>Sample RAAG Report 1</div>
                    //       <div className={styles.reportFileActions}>
                    //         <span>February 05, 2019</span>
                    //         <span className={styles.monthSeparator}></span>
                    //         <span className={styles.fileDownloadAction}>
                    //           <span className={styles.downloadIcon}></span>
                    //           <a href="">View/Download</a>
                    //         </span>
                    //       </div>
                    //     </div>
                    //   </div>
                    // </li>
                    // <li >
                    //   <div className={styles.reportDataInfo}>
                    //     <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                    //       <span>Feb</span>
                    //     </div>
                    //     <div className={styles.reportDesc}>
                    //       <div className={styles.reportFileName}>Sample RAAG Report 1</div>
                    //       <div className={styles.reportFileActions}>
                    //         <span>February 05, 2019</span>
                    //         <span className={styles.monthSeparator}></span>
                    //         <span className={styles.fileDownloadAction}>
                    //           <span className={styles.downloadIcon}></span>
                    //           <a href="">View/Download</a>
                    //         </span>
                    //       </div>
                    //     </div>
                    //   </div>
                    // </li>
                    );
                    })}
                  </ul>
                </div>
              </div>
              <div className={styles.tab2Content} id="tab2Content">
                <div className={styles.contentHeader}>
                  <div className={styles.contentHeading}>Invoices</div>
                </div>
                <div className={styles.contentInfo}>
                  <div className={styles.searchDropDown}>
                    <select>
                      <option>Last 5 Reports</option>
                      <option>Last 5 Reports</option>
                      <option>Last 5 Reports</option>
                    </select>
                  </div>
                  <ul>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.orangeBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.blueBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.darkBlueBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.reportMonthName + ' ' + styles.yellowBg}>
                          <span>Feb</span>
                        </div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Sample Invoice Feb</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                  </ul>
                </div>
              </div>
              <div className={styles.tab3Content} id="tab3Content">
                <div className={styles.contentHeader}>
                  <div className={styles.contentHeading}>Resources</div>
                  <div className={styles.searchDropDown}>
                    <select>
                      <option>Last 5 Reports</option>
                      <option>Last 5 Reports</option>
                      <option>Last 5 Reports</option>
                    </select>
                  </div>
                </div>
                <div className={styles.contentInfo + ' ' + styles.brochuresInfo}>
                  <div className={styles.searchReportsBox}>
                    <div className={styles.search}>
                      <input type="text" className={styles.searchTerm} placeholder="Search" />
                      <button type="submit" className={styles.searchButton}>
                      </button>
                    </div>
                  </div>
                  
                  <ul>
                    <li>
                      <div className={styles.reportDataInfo}>
                        <div className={styles.brochurePdfIcon}></div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Brochure New Sample</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.brochurePdfIcon}></div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Brochure New Sample</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.brochurePdfIcon}></div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Brochure New Sample</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                    <li >
                      <div className={styles.reportDataInfo}>
                        <div className={styles.brochurePdfIcon}></div>
                        <div className={styles.reportDesc}>
                          <div className={styles.reportFileName}>Brochure New Sample</div>
                          <div className={styles.reportFileActions}>
                            <span>February 05, 2019</span>
                            <span className={styles.monthSeparator}></span>
                            <span className={styles.fileDownloadAction}>
                              <span className={styles.downloadIcon}></span>
                              <a href="">View/Download</a>
                            </span>
                          </div>
                        </div>
                      </div>
                    </li>
                  </ul>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    );
  }


  public componentDidMount(){ 
    let web = new Web(this.props.context.pageContext.web.absoluteUrl);
    web.lists.getByTitle("RAAG").items.select('Description0', 'FileRef', 'Created' ).orderBy("Modified",false).get()
    .then(r => {
    let name=r[0].Description0;
    let url=r[0].FileRef; 
    let date=r[0].Created; 
    this.setState({
    raagItems:r
    });
    
    });
    }

    

  // public componentDidMount() {
  //   sp.web.lists.getByTitle("RAAG").items.select('Description0', 'FileRef', 'Created').orderBy("Modified", false).get().then(r => {
  //     console.log("Ragg Call Success");
  //     let name = r[0].Description0;
  //     let url = r[0].FileRef;
  //     let date = r[0].Created;
  //     this.setState({
  //       items: [{ name, url, date }]
  //     });
  //   });
  // }
  public tabClick(tabNumber: string) {
    const tabArray = ["1","2","3","4","5","6","7","8"];
    let selectedTabElement = document.getElementById("tab" + tabNumber + "Content");
    let selectedTab = document.getElementById("tab" + tabNumber);
    let nonSelectedTabsArray = tabArray.filter(a => a !== tabNumber);
    if(selectedTabElement && selectedTab){
      selectedTab.style.background = "#fff";
      selectedTabElement.style.display = "block";
    }
    for(let i = 0; i < nonSelectedTabsArray.length; i++){
      let nonSelectedTab = document.getElementById("tab" + nonSelectedTabsArray[i]);
      let nonSelectedTabElement = document.getElementById("tab" + nonSelectedTabsArray[i] + "Content");
      if(nonSelectedTab && nonSelectedTabElement){
        nonSelectedTab.style.background = "transparent";
        nonSelectedTabElement.style.display = "none";
      }
    }
  }
}
