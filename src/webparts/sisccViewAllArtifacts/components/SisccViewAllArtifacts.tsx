import * as React from 'react';
import styles from './SisccViewAllArtifacts.module.scss';
import { ISisccViewAllArtifactsProps } from './ISisccViewAllArtifactsProps';
import { escape } from '@microsoft/sp-lodash-subset';

export default class SisccViewAllArtifacts extends React.Component<ISisccViewAllArtifactsProps, {}> {
  public render(): React.ReactElement<ISisccViewAllArtifactsProps> {
    return (
      <div className={ styles.sisccViewAllArtifacts }>
        <div className={styles.reportsPageHeader}>
          <span className={styles.backToDashboardLink}>
            <a href="https://appdevtgs.sharepoint.com/sites/HEAR3-Dev">Back to Dashboard</a>
          </span>
          <span className={styles.pageName}>Quick Downloads</span>
        </div>
        <div className={styles.dataWrapper}>
          <div className={styles.blueBorder}></div>
          <div className={styles.sectionList}>
            <ul>
              <li>
                <span className={styles.raagReportIcon}></span>
                <span className={styles.sectionHeading}>RAAG Reports</span>
              </li>
              <li>
                <span className={styles.raagReportIcon}></span>
                <span className={styles.sectionHeading}>Invoices</span>
              </li>
              <li>
                <span className={styles.raagReportIcon}></span>
                <span className={styles.sectionHeading}>Resources</span>
              </li>
              <li>
                <span className={styles.raagReportIcon}></span>
                <span className={styles.sectionHeading}>Benefit Documents</span>
              </li>
              <li>
                <span className={styles.raagReportIcon}></span>
                <span className={styles.sectionHeading}>Reports</span>
              </li>
              <li>
                <span className={styles.raagReportIcon}></span>
                <span className={styles.sectionHeading}>Templates</span>
              </li>
              <li>
                <span className={styles.raagReportIcon}></span>
                <span className={styles.sectionHeading}>Memos</span>
              </li>
              <li>
                <span className={styles.raagReportIcon}></span>
                <span className={styles.sectionHeading}>client Specific Reports</span>
              </li>
            </ul>
          </div>
          <div className={styles.sectionContent}>
            <div className={styles.contentHeading}>
              <span>Rates at a Glance Reports</span>
            </div>
            <div className={styles.listFilter}>
              <div className={styles.searchBox}>
                <select>
                  <option>Last 10 Files</option>
                </select>
              </div> 
            </div> 
            <div className={styles.listInfo}>
              <ul>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                <li>
                  <div className={styles.listDataContainer}>
                    <div className={styles.monthInfo}>Feb</div>
                    <div className={styles.listData}>
                      <div className={styles.fileName}>
                        Sample Rates at a Glance Report Feb
                      </div>
                      <div className={styles.fileActions}>
                        <span className={styles.date}>Feb 05, 2019</span>
                        <span className={styles.separator}></span>
                        <a href="#" download>
                          <span className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span><span>View/Download</span>
                          </span>
                        </a>
                      </div>
                    </div>
                  </div>
                </li>
                
              </ul>
            </div>
          </div>
        </div>
      </div>
    );
  }
}
