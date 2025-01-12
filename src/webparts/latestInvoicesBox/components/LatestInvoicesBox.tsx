import * as React from 'react';
import styles from './LatestInvoicesBox.module.scss';
import { ILatestInvoicesBoxProps } from './ILatestInvoicesBoxProps';
import { escape } from '@microsoft/sp-lodash-subset';

export default class LatestInvoicesBox extends React.Component<ILatestInvoicesBoxProps, {}> {
  public render(): React.ReactElement<ILatestInvoicesBoxProps> {
    return (
      <div className={styles.latestInvoicesBox}>
        <div className={styles.boxHeading}>
          <span>Latest Invoices</span>
        </div>
        <div className={styles.boxContent}>
          <span>Lorem Ipsum is simply dummy text of the printing and typesetting industry.</span>
        </div>
        <div className={styles.boxOptions}>
          <div className={styles.downloadbtn}>
            <button>
              <span className={styles.downloadImg}>
              </span>
              <span><a href="#">Download</a></span>
            </button>
          </div>
          <div className={styles.viewAllLink}>
            <a href="" target="_blank">View All</a>
          </div>
        </div>
      </div>
    );
  }
}
