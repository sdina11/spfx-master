import * as React from 'react';
import styles from './AdminDashboard.module.scss';
import { IAdminDashboardProps } from './IAdminDashboardProps';
require('../../../assets/css/bootstrap.css');

export default class AdminDashboard extends React.Component<IAdminDashboardProps, {}> {
  public render(): React.ReactElement<IAdminDashboardProps> {
    return (
      <div className={styles.dashboardWrapper}>
        <div className={styles.quickDownloadSection}>
          <div className={styles.dashboardHeadingBox}>
            <div className={styles.pageHeading}>
              <span>Admin Dashboard</span>
            </div>
            <div className={styles.sectionHeading}>
              <span>Manage Quick Downloads</span>
            </div>
          </div>
          <div className={styles.dashboardDownloadData}>
            <ul>
              <li>
                <a href="https://appdevtgs.sharepoint.com/:u:/s/HEAR3-Dev/EW-bL53WVMlOrVPtpLD1JbUB7SxFUhZxSLvX60ExcIfNaQ">
                  <div className={styles.downloadBox + ' ' + styles.yellowBox}>
                    <div className={styles.imageSection + ' ' + styles.yellowSection}>
                        <span className={styles.reportsImage + ' '  + styles.imgSize}></span>
                    </div>
                    <div className={styles.downloadBoxInfo}>
                      <span className={styles.downloadBoxHeading}>Rates at a Glance</span>
                      <span className={styles.downloadBoxContent}>Upload Rates at a Glance</span>
                    </div>
                  </div>
                </a>
              </li>
              <li>
                <a href="https://appdevtgs.sharepoint.com/:u:/s/HEAR3-Dev/EW-bL53WVMlOrVPtpLD1JbUB7SxFUhZxSLvX60ExcIfNaQ">
                  <div className={styles.downloadBox + ' ' + styles.blueBox}>
                    <div className={styles.imageSection + ' ' + styles.blueSection}>
                        <span className={styles.invoicesImage + ' '  + styles.imgSize}></span>
                    </div>
                    <div className={styles.downloadBoxInfo}>
                      <span className={styles.downloadBoxHeading}>Invoice</span>
                      <span className={styles.downloadBoxContent}>Upload latest Invoices</span>
                    </div>
                  </div>
                </a>
              </li>
              <li>
                <a href="https://appdevtgs.sharepoint.com/:u:/s/HEAR3-Dev/EW-bL53WVMlOrVPtpLD1JbUB7SxFUhZxSLvX60ExcIfNaQ">
                  <div className={styles.downloadBox + ' ' + styles.orangeBox}>
                    <div className={styles.imageSection + ' ' + styles.orangeSection}>
                        <span className={styles.brochureImage + ' '  + styles.imgSize}></span>
                    </div>
                    <div className={styles.downloadBoxInfo}>
                      <span className={styles.downloadBoxHeading}>Resources </span>
                      <span className={styles.downloadBoxContent}>Upload New Resources</span>
                    </div>
                  </div>
                </a>
              </li>
              <li>
                <a href="https://appdevtgs.sharepoint.com/:u:/s/HEAR3-Dev/EW-bL53WVMlOrVPtpLD1JbUB7SxFUhZxSLvX60ExcIfNaQ">
                  <div className={styles.downloadBox + ' ' + styles.lightGreenBox}>
                    <div className={styles.imageSection + ' ' + styles.lightGreenSection}>
                        <span className={styles.bookletsImage + ' '  + styles.imgSize}></span>
                    </div>
                    <div className={styles.downloadBoxInfo}>
                      <span className={styles.downloadBoxHeading}>Benefit Documents</span>
                      <span className={styles.downloadBoxContent}>Upload Benefit Documents</span>
                    </div>
                  </div>
                </a>
              </li>
              <li>
                <a href="https://appdevtgs.sharepoint.com/:u:/s/HEAR3-Dev/EW-bL53WVMlOrVPtpLD1JbUB7SxFUhZxSLvX60ExcIfNaQ">
                  <div className={styles.downloadBox + ' ' + styles.lightBlueBox}>
                    <div className={styles.imageSection + ' ' + styles.lightBlueSection}>
                        <span className={styles.benefitsImage + ' '  + styles.imgSize}></span>
                    </div>
                    <div className={styles.downloadBoxInfo}>
                      <span className={styles.downloadBoxHeading}>Reports </span>
                      <span className={styles.downloadBoxContent}>Upload New Reports</span>
                    </div>
                  </div>
                </a>
              </li>
              <li>
                <a href="https://appdevtgs.sharepoint.com/:u:/s/HEAR3-Dev/EW-bL53WVMlOrVPtpLD1JbUB7SxFUhZxSLvX60ExcIfNaQ">
                  <div className={styles.downloadBox + ' ' + styles.skyBlueBox}>
                    <div className={styles.imageSection + ' ' + styles.skyBlueSection}>
                      <span className={styles.formsImage + ' '  + styles.imgSize}></span>
                    </div>
                    <div className={styles.downloadBoxInfo}>
                      <span className={styles.downloadBoxHeading}>Forms/Template</span>
                      <span className={styles.downloadBoxContent}>Update Forms/Template</span>
                    </div>
                  </div>
                </a>
              </li>
              <li>
                <a href="https://appdevtgs.sharepoint.com/:u:/s/HEAR3-Dev/EW-bL53WVMlOrVPtpLD1JbUB7SxFUhZxSLvX60ExcIfNaQ">
                  <div className={styles.downloadBox + ' ' + styles.lightBrownBox}>
                    <div className={styles.imageSection + ' ' + styles.lightBrownSection}>
                      <span className={styles.clientReportsImage + ' '  + styles.imgSize}></span>
                    </div>
                    <div className={styles.downloadBoxInfo}>
                      <span className={styles.downloadBoxHeading}>Client Specific Report</span>
                      <span className={styles.downloadBoxContent}>Upload Report</span>
                    </div>
                  </div>
                </a>
              </li>
              <li>
                <a href="https://appdevtgs.sharepoint.com/:u:/s/HEAR3-Dev/EW-bL53WVMlOrVPtpLD1JbUB7SxFUhZxSLvX60ExcIfNaQ">
                  <div className={styles.downloadBox + ' ' + styles.lightPinkBox}>
                    <div className={styles.imageSection + ' ' + styles.lightPinkSection}>
                      <span className={styles.memosImage + ' '  + styles.imgSize}></span>
                    </div>
                    <div className={styles.downloadBoxInfo}>
                      <span className={styles.downloadBoxHeading}>Notifications</span>
                      <span className={styles.downloadBoxContent}>Upload New Notifications</span>
                    </div>
                  </div>
                </a>
              </li>
            </ul>
          </div>
        </div>
        <div className={styles.alertsNotificationSection}>
          <div className={styles.alertsSection}>
            <div className={styles.sectionHeading}>
              <span>Manage Alerts, News and Notification</span>
            </div>
            <div className={styles.alertsBoxes}>
              <ul>
                <li>
                  <div className={styles.alertBoxInfo}>
                    <span className={styles.updateAlertImg}></span>
                    <span className={styles.alertBoxContent}>Update/Post Alerts</span>
                  </div>
                </li>
                <li>
                  <div className={styles.alertBoxInfo}>
                    <span className={styles.updateNewsImg}></span>
                    <span className={styles.alertBoxContent}>Update/Post News</span>
                  </div>
                </li>
                <li>
                  <div className={styles.alertBoxInfo}>
                    <span className={styles.updateNotificationImg}></span>
                    <span className={styles.alertBoxContent}>Update/Post Notifications</span>
                  </div>
                </li>
              </ul>
            </div>
          </div>
          <div className={styles.alertsSection}>
            <div className={styles.sectionHeading}>
              <span>Manage Promotions and Videos</span>
            </div>
            <div className={styles.alertsBoxes}>
              <ul>
                <li>
                  <div className={styles.alertBoxInfo}>
                    <span className={styles.updatePromotionsImg}></span>
                    <span className={styles.alertBoxContent}>Update/Post Promotions</span>
                  </div>
                </li>
                <li>
                  <div className={styles.alertBoxInfo}>
                    <span className={styles.updateVideosImg}></span>
                    <span className={styles.alertBoxContent}>Update/Post New Videos</span>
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
