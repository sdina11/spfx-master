import * as React from 'react';
import styles from './Footer.module.scss';
import { IFooterProps } from './IFooterProps';
import { escape } from '@microsoft/sp-lodash-subset';

export default class Footer extends React.Component<IFooterProps, {}> {
  public render(): React.ReactElement<IFooterProps> {
    return (
      <div className={styles.footerWrapper}>
        <div className={styles.footerStrip}>
          <div className={styles.footerHeading}>
            <span>SISC © 2019 SISC. All rights reserved.</span>
          </div>
        </div>
      </div>
    );
  }
}
