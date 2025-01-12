import * as React from 'react';
import styles from './Alerts.module.scss';
import { IAlertsProps, } from './IAlertsProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { IGroupService, AlertsService } from '../../../interfaces/GlobalInterface';
import { ServiceScope } from '@microsoft/sp-core-library';
import { GlobalService } from '../../../services/GlobalService';
import { IAlertsState } from './IAlertsState';
import GroupChangeEventBus from '../../../events/GlobalEventBus';

export default class Alerts extends React.Component<IAlertsProps, IAlertsState> {

  private clickCount: number = 0;
  private _groupServiceInstance: IGroupService;
  private _alertServiceInstance: AlertsService;

  constructor(props: IAlertsProps) {
    super(props);
    this.state = {
      alertMessage: '',
      messages: []
    };
    let serviceScope: ServiceScope = this.props.serviceScope;
    this._groupServiceInstance = serviceScope.consume(GlobalService.groupServiceKey as any) as IGroupService;
    this._alertServiceInstance = serviceScope.consume(GlobalService.alertsServiceKey as any) as AlertsService;
    this._alertServiceInstance.getAlerts('Daily Alerts').then((data) => {
      let messages = data.map(o => o.Title);
      this.setState({
        messages: messages,
        alertMessage: messages[0]
      });
      this.clickCount = 0;
    });

    
    GroupChangeEventBus.groupChanged.on(grp => {
      console.log(grp);
    });

    
  }

  public render(): React.ReactElement<IAlertsProps> {
    return (
      <div className={styles.alertInfo}>
        <div className={styles.dailyAlertBadge}><span>Alerts</span></div>
        <div className={styles.alertMessage + ' ' + styles.marquee}>
          <span>
            <span>{this.state.alertMessage}</span>
          </span>
        </div>
        <div className={styles.alertsSliderbtns}>
          <button className={styles.buttonArrow} onClick={this.LeftButtonClick}> &lt;</button>
          <button className={styles.buttonArrow} onClick={this.RightButtonClick}>&gt;</button>
        </div>
      </div>
    );


  }

  private RightButtonClick = () => {
    if (this.clickCount < this.state.messages.length - 1) {
      this.clickCount++;
    }
    this.setState({ alertMessage: this.state.messages[this.clickCount] });
  }

  private LeftButtonClick = () => {
    if (this.clickCount !== 0) {
      this.clickCount--;
    }
    this.setState({ alertMessage: this.state.messages[this.clickCount] });
  }
}