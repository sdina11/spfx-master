import * as React from 'react';
import styles from './ViewSubscriptionBox.module.scss';
import { IViewSubscriptionBoxProps } from './IViewSubscriptionBoxProps';
import { escape } from '@microsoft/sp-lodash-subset';

export default class ViewSubscriptionBox extends React.Component<IViewSubscriptionBoxProps, {}> {
  public render(): React.ReactElement<IViewSubscriptionBoxProps> {
    return (
      <div className={styles.blueBox}>
        <div className={styles.viewSubscriptionIcon}></div>
        <div className={styles.blueSeparator}></div>
        <div className={styles.blueBoxContent}>
          <div className={styles.blueBoxText}>View Subscription</div>
          <div className={styles.blueBoxRightLink}>
            <a href="#">
              <span className={styles.viewSubsRightIcon}></span>
            </a>
          </div>
        </div>
      </div>  
    );
  }
}
