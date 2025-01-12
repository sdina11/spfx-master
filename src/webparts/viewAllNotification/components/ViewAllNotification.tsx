import * as React from 'react';
import styles from './ViewAllNotification.module.scss';
import { IViewAllNotificationProps } from './IViewAllNotificationProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { sp, Web } from '@pnp/sp';
import { NotificationClass } from '../../notificationBox/components/NotificationClass';
import { ISPListNotificationItem } from '../../notificationBox/components/INotification';

export default class ViewAllNotification extends React.Component<IViewAllNotificationProps, any> {
  public notiList: any;
  public selectedNoti: any;


  public constructor(props: IViewAllNotificationProps, any) {
    super(props);

    this.state = {
      viewllnoti: []
    };
  }

  public render(): React.ReactElement<IViewAllNotificationProps> {
    return (
      <div>
        <div className={styles.backToDashboard}>
          <span>
            <a href="https://appdevtgs.sharepoint.com/sites/HEAR3-Dev">Back to Dashboard</a>
          </span>
        </div>
        <div className={styles.notificationHeader}>
          <div className={styles.gridContainer}>
            <div>
              <h5 style={{ margin: '0%' }}>Latest Notification</h5>
            </div>
          </div>
        </div>
        {
          this.state.viewllnoti.map((data: ISPListNotificationItem, key) => {
            return (
              <div className={styles.notification}>

                <div key={key} className={styles.notification}>
                  <h6 className={styles.header}>
                    {data.Date}
                  </h6>
                  <h5 className={styles.mainHeader}>
                    {data.Title}
                  </h5>
                  <div className={data.isSelected ? styles.expand : styles.collapse} >
                    {data.Content}
                  </div>
                  <div className={styles.btnGroup}>
                    {
                      data.isShowReadMore ?
                        <button className={styles.btnRead} onClick={((e) => this.handleReadMore(e, data))}>Read More</button>
                        :
                        null
                    }
                  </div>
                </div>
              </div>
            );
          })
        }
      </div>
    );
  }

  private handleReadMore(e, data) { 
    this.notiList.find((item) => {
      if(item.GUID == data.GUID)
      {
        item.isSelected = true;
        item.isShowReadMore = false;
      } else {
        item.isSelected = false;
        if (item.Content.length > 216) {
          item.isShowReadMore = true;
        } else {
          item.isShowReadMore = false;
        }
      }
    });
    this.setState({ viewllnoti: this.notiList, limitTo: 2 });
  }

  public componentDidMount() {
    const url: any = new URL(window.location.href);
    const notificationID = url.searchParams.get("notId");

    this.getNotificationList(notificationID);
  }

  private getNotificationList(notificationID): any {
    let web = new Web(this.props.context.pageContext.web.absoluteUrl);
    web.lists.getByTitle("Notifications").items.get().then((items: any[]) => {
      if (items) {
        this.notiList = items.filter((item) => item.Enabled == true);
        this.notiList = this.notiList.map(item => new NotificationClass(item));
        this.notiList.forEach(data => {
          data.Date = this.getFormattedDate(data.Date);
        });

        this.notiList.find((item) => {
          if (item.Content.length > 216) {
            item.isShowReadMore = true;
          } else {
            item.isShowReadMore = false;
          }
        });

        if (notificationID == null) {
          this.setState({ viewllnoti: this.notiList, limitTo: 2 });
        } else {
          this.notiList.find((item) => {
            if (item.GUID == notificationID) {
              item.isSelected = true;
              item.isShowReadMore = false;
            }
          });
          this.setState({ viewllnoti: this.notiList, limitTo: 2 });
        }
      }
    });
  }

  private getFormattedDate(date: any): string {
    var d = new Date(date);
    // var n = d.toLocaleDateString();
    var n = new Intl.DateTimeFormat('en-GB', {
      year: 'numeric',
      month: 'long',
      day: '2-digit'
    }).format(d);
    return n;
  }
}
