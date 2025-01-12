import * as React from 'react';
import styles from './SisccQuickDownloads.module.scss';
import { ISisccQuickDownloadsProps } from './ISisccQuickDownloadsProps';
import { escape } from '@microsoft/sp-lodash-subset';
require('../../../assets/css/bootstrap.css');

export default class SisccQuickDownloads extends React.Component<ISisccQuickDownloadsProps, {}> {
  public render(): React.ReactElement<ISisccQuickDownloadsProps> {
    return (
      <div className={ styles.downloadSection}>
        <ul className="row">
          <li className="col-2">
            <span className={styles.brochureIcon}></span>
            <span className={styles.sectionText}>Brochures</span>
          </li>
          <li className="col-2">
            <span className={styles.bookletsIcon}></span>
            <span className={styles.sectionText}>Booklets</span>
          </li>
          <li className="col-2">
            <span className={styles.benefitsIcon}></span>
            <span className={styles.sectionText}>Benefits</span>
          </li>
          <li className="col-2">
            <span className={styles.templatesIcon}></span>
            <span className={styles.sectionText}>Forms/Templates</span>
          </li>
          <li className="col-2">
            <span className={styles.memosIcon}></span>
            <span className={styles.sectionText}>Memos</span>
          </li>
          <li className="col-2">
            <span className={styles.clientReportIcon}></span>
            <span className={styles.sectionText}>Client Specific</span>
          </li>
        </ul>
      </div>
    );
  }
}
