import * as React from 'react';
import styles from './NotificationBox.module.scss';
import { sp, Web } from "@pnp/sp";
import { INotificationBoxProps } from './INotificationBoxProps';
import { escape, keys } from '@microsoft/sp-lodash-subset';
import 'pure-react-carousel/dist/react-carousel.es.css';
import { CarouselProvider, Slider, Slide, ButtonBack, ButtonNext } from 'pure-react-carousel';
import { INotificationBoxState } from './INotificationBoxState';
import { ISPListNotificationItem } from './INotification';
import { NotificationClass } from './NotificationClass';
export default class NotificationBox extends React.Component<INotificationBoxProps, INotificationBoxState> {
  public notiList: any;
  public hasPermission: any;
  public notificationId: any;
 
  public constructor(props: INotificationBoxProps) {
    super(props);

    this.state = {
      items: [],
      expanded: false,
      hasPermission: false,
      limitTo: 2
    };

    // });
    // console.log(groupList);
    // this.groups.getToken(this.props.context, (err, res) => {
    //   if (!err) {
    //     this.groups.getGroups(res, (error, response) => {
    //       console.log(error);
    //       console.log(response);
    //     });
    //   }
    // });
  }
  public getFormattedDate(date: any): string {
    var d = new Date(date);
    // var n = d.toLocaleDateString();
    var n = new Intl.DateTimeFormat('en-GB', {
      year: 'numeric',
      month: 'long',
      day: '2-digit'
    }).format(d);
    return n;
  }

  public render(): React.ReactElement<INotificationBoxProps> {

    return (
      <div>
        <CarouselProvider
          naturalSlideWidth={100}
          naturalSlideHeight={23}
          totalSlides={this.state.items.length}
          playDirection={"forward"}
          orientation={"vertical"}
          visibleSlides={2}
        >
          <div className={styles.notificationHeader}>
            <div className={styles.gridContainer}>
              <div>
                <h5 style={{ margin: '0%' }}>Latest Notification</h5>
              </div>
              {
                this.state.hasPermission ?
                  <div>
                    <ButtonNext>></ButtonNext>
                    <ButtonBack>{'<'}</ButtonBack>
                  </div>
                  :
                  <div>
                  </div>
              }
            </div>
          </div>
          {
            this.state.hasPermission ?
              <div>
                <Slider>
                  {
                    this.state.items.map((data: ISPListNotificationItem, key) => {
                      return (
                        <div className={styles.notification}>
                          <Slide index={key}>
                            <div key={key} className={styles.notification}>
                              <h6 className={styles.header}>
                                {data.Date}
                              </h6>
                              <h5 className={styles.mainHeader}>
                                {data.Title}
                              </h5>
                              <div className={styles.discription}>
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
                          </Slide>

                        </div>
                      );
                    })
                  }
                </Slider>
                
                <div className={styles.btnViewDiv}>
                  <button onClick={((e) => this.viewMore(e))}>View more</button>
                </div>
              </div>
              :
              <div className={styles.noNotification}>
                <h6>No Notification</h6>
              </div>
          }
        </CarouselProvider>

      </div >
    );
  }

  private handleReadMore(e, data) {
    this.notificationId = data.GUID;
    //window.location.href = "https://appdevtgs.sharepoint.com/sites/HEAR3-Dev/_layouts/15/workbench.aspx?notId="+this.notificationId;
   
    window.location.href = "https://appdevtgs.sharepoint.com/sites/HEAR3-Dev/SitePages/View-all-notification.aspx?notId="+this.notificationId;
  } 
  private viewMore(e) { 
    // window.location.href  = "https://appdevtgs.sharepoint.com/sites/HEAR3-Dev/_layouts/15/workbench.aspx";

    window.location.href = "https://appdevtgs.sharepoint.com/sites/HEAR3-Dev/SitePages/View-all-notification.aspx";
  }
  public componentDidMount() {
    this.getPermission();
    this.getNotificationList();
  }


  private getPermission() {
    // let web = new Web(this.props.context.pageContext.web.absoluteUrl);
    sp.web.lists.getByTitle("Notifications").getCurrentUserEffectivePermissions().then((response) => {
      this.hasPermission = true;
      this.setState({ hasPermission: this.hasPermission });
    });
  }

  private getNotificationList(): any {
    let web = new Web(this.props.context.pageContext.web.absoluteUrl);
    web.lists.getByTitle("Notifications").items.get().then((items: any[]) => {
      if (items) {
        this.notiList = items.filter((item) => item.Enabled == true);
        this.notiList = this.notiList.map(item => new NotificationClass(item));
        this.notiList.forEach(data => {
          data.Date = this.getFormattedDate(data.Date);
        });
        this.notiList.find((item)=> {
          if(item.Content.length > 216) {
            item.isShowReadMore = true;
          } else {
            item.isShowReadMore = false;
          }
        });
        this.setState({ items: this.notiList, limitTo: 2 });
      }
    });
  }
}
