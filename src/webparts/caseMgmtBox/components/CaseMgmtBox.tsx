import * as React from 'react';
import styles from './CaseMgmtBox.module.scss';
import { ICaseMgmtBoxProps } from './ICaseMgmtBoxProps';
import { escape } from '@microsoft/sp-lodash-subset';

export default class CaseMgmtBox extends React.Component<ICaseMgmtBoxProps, {}> {
  public render(): React.ReactElement<ICaseMgmtBoxProps> {
    return (
      <div className={styles.greenBox}>
        <div className={styles.caseMgmtIcon}></div>
        <div className={styles.greenSeparator}></div>
        <div className={styles.greenBoxContent}>
          <div className={styles.greenBoxText}>Case Management</div>
          <div className={styles.greenBoxRightLink}>
            <a href="https://appdevtgs.sharepoint.com/sites/HEAR3-Dev/SitePages/case-Mgmt-Screens.aspx">
              <span className={styles.caseMgmtRightIcon}></span>
            </a>
          </div>
        </div>
      </div>
    );
  }
}
