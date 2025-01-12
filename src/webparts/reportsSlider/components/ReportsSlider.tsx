import * as React from 'react';
import styles from './ReportsSlider.module.scss';
import { IReportsSliderProps } from './IReportsSliderProps';
import { CarouselProvider, Slider, Slide, ButtonBack, ButtonNext} from 'pure-react-carousel';
import { NotificationClass } from './NotificationClass';
import 'pure-react-carousel/dist/react-carousel.es.css';
import { sp } from "@pnp/sp";
import {IReports, ISPListNotificationItem} from './IReports';

export default class ReportsSlider extends React.Component<IReportsSliderProps, any> {

  public constructor(props:IReportsSliderProps, any){
    super(props);
    this.state = {
      items: [],
      benefitsDownloadFileUrl: '',
      bookletsDownloadFileUrl: '',
      brochuresDownloadFileUrl: '',
      formsDownloadFileUrl: '',
      notificationItems: []
    };
  }
  public reportsDataList: IReports[] = [];
  public notiList = [];

  // for getting the date in correct format
  public getFormattedDate(date: any): string {
    var d = new Date(date);
    var n = new Intl.DateTimeFormat('en-GB', {
    year: 'numeric',
    month: 'long',
    day: '2-digit'
    }).format(d);
    return n;
  }

  public render(): React.ReactElement<IReportsSliderProps> {
    return (
      <div className={ styles.reportsSlider }>
      <div className={styles.notificationSlider}>
        <CarouselProvider
          naturalSlideWidth={100}
          naturalSlideHeight={30}
          totalSlides={this.notiList.length}
          interval={5000}
          isPlaying={true}
          playDirection={"forward"}
          lockOnWindowScroll = {false}
          dragEnabled = {false} 
        >
          <div className={styles.notificationHeader}>
            <div className={styles.gridContainer}>
              <div className={styles.latestNotificationHeading}>
                <span>Latest Notification</span>
              </div>
              <div className={styles.sliderButtons}>
                <ButtonNext>></ButtonNext>
                <ButtonBack>{'<'}</ButtonBack>
              </div>
            </div>
          </div>
          <div className={styles.notificationSlideContent}>
              <Slider>
                {
                  this.state.notificationItems.map((data: ISPListNotificationItem, key) => {
                    return (
                      <Slide index={key}>
                        <div key={key} className={styles.notification}>
                          <div className={styles.notificationContent}>
                            <div className={styles.notificationDate}>
                              {data.Date}
                            </div>
                            <div className={styles.notificationTitle}>
                              {data.Title}
                            </div>
                            <div className={styles.notificationDesc}>
                              {data.Content}
                            </div>
                            <div className={styles.notificationSliderBtns}>
                              <button className={styles.btnRead}>Read more</button>
                              <button className={styles.btnView}>View more</button>
                            </div>
                          </div>
                        </div>
                      </Slide>
                    );
                  })
                }
              </Slider>
          </div>
        </CarouselProvider>
      </div>
        <div className={ styles.reportsSliderSection }>
          <ul>
            <li className={ styles.sliderHeading}>
              <span>Client Specific Reports</span>
            </li>
            
            <li className={styles.sliderWrapper}>
              <CarouselProvider
                naturalSlideWidth={1}
                naturalSlideHeight={0.23}
                totalSlides={this.state.items.length}
                orientation ="vertical"
                visibleSlides = {3}
                step = {3}
                className ={styles.reportsSliderStyle}
                lockOnWindowScroll = {false}
                dragEnabled = {false} 
              >
              <Slider>
                {this.state.items.map((data: { Name: ''; DownloadUrl: ''; }, index: number) =>
                  <Slide index={index} className="station" >
                    <div className={styles.reportContent}>
                      <div className={styles.fileFormatIcon}>
                      </div>
                      <div className={styles.separator}></div>
                      <div className={styles.reportFileInfo}>
                        <div className={styles.reportsDesc}>
                          {data.Name}
                        </div>
                        <div className={styles.reportActions}>
                          <div className={styles.downloadAction}>
                            <span className={styles.downloadIcon}></span>
                            <span><a href={data.DownloadUrl}>Download</a></span>
                          </div>
                          <div className={styles.viewReportAction}>
                            <span className={styles.viewReportIcon}></span>
                            <span ><a href={data.DownloadUrl} target="_blank">View Report</a></span>
                          </div>
                        </div>
                      </div>
                    </div>
                  </Slide>
                  
                )}
              </Slider>
              <ButtonBack>{'<'}</ButtonBack>
              <ButtonNext> > </ButtonNext>
            </CarouselProvider>
          </li>
        </ul>
      </div>
      <div className={ styles.downloadSection }>
          <ul>
            <li>
              <span className={ styles.downloadHeading}>Quick Downloads</span>
            </li>
            <li>
              <span className={ styles.brouchuresIcon}></span>
              <span className={ styles.downloadItem}>
                <a href={this.state.brochuresDownloadFileUrl} download>Brochures</a>
              </span>
            </li>
            <li>
              <span className={ styles.bookletsIcon}></span>
              <span className={ styles.downloadItem}>
                <a href={this.state.bookletsDownloadFileUrl} download>Booklets</a>
              </span>
            </li>
            <li>
              <span className={ styles.benefitsIcon}></span>
              <span className={ styles.downloadItem}>
                <a href={this.state.benefitsDownloadFileUrl} download>Benefits</a>
              </span>
            </li>
            <li>
              <span className={ styles.templatesIcon}></span>
              <span className={ styles.downloadItem}>
                <a href={this.state.formsDownloadFileUrl} download>Forms/Templates</a>
              </span>
            </li>
          </ul>
        </div>
    </div>
    ); 
  }
  
  public componentDidMount(){
    this.getData();
    this.getSharepointList();
  }

  private getSharepointList(): any {
    sp.web.lists.getByTitle('Notifications').items.get().then
      (
        (response) => {
          this.notiList = response.map(item => new NotificationClass(item));
          this.notiList.forEach(data => {
            data.Date = this.getFormattedDate(data.Date);
            });
          this.setState({ notificationItems: this.notiList, limitTo: 2 });
        }
      );
  }

  private getData(){
    let reportsFolder = "Shared%20Documents/reports";
    let downloadSection = "Shared%20Documents/downloadFiles";
    let reportsData= sp.web.getFolderByServerRelativeUrl(reportsFolder)
          .expand("Files").get().then(r => {
            //return r.Files;
            r.Files.forEach(item => {
              let Url =encodeURI("https://appdevtgs.sharepoint.com"+item.ServerRelativeUrl);   
              this.reportsDataList.push({Name: item.Name, DownloadUrl: Url});
          });
          return this.reportsDataList;
        });
    reportsData.then((reportsList)=>{
      this.setState({items: reportsList});
    });
    sp.web.getFolderByServerRelativeUrl(downloadSection).getItem('Benefits.docx').then((item)=>{
      item.select('FileRef').get().then(r=>{
        let Url =encodeURI("https://appdevtgs.sharepoint.com"+r.FileRef+'/Benefits.docx'); 
        this.setState({benefitsDownloadFileUrl: Url});   
      });
    });
    sp.web.getFolderByServerRelativeUrl(downloadSection).getItem('Brochures.docx').then((item)=>{
      item.select('FileRef').get().then(r=>{
        let Url =encodeURI("https://appdevtgs.sharepoint.com"+r.FileRef+'/Brochures.docx'); 
        this.setState({brochuresDownloadFileUrl: Url});    
      });
    });
    sp.web.getFolderByServerRelativeUrl(downloadSection).getItem('Booklets.docx').then((item)=>{
      item.select('FileRef').get().then(r=>{
        let Url =encodeURI("https://appdevtgs.sharepoint.com"+r.FileRef+'/Booklets.docx'); 
        this.setState({bookletsDownloadFileUrl: Url});   
      });
    });
    sp.web.getFolderByServerRelativeUrl(downloadSection).getItem('Forms.docx').then((item)=>{
      item.select('FileRef').get().then(r=>{
        let Url =encodeURI("https://appdevtgs.sharepoint.com"+r.FileRef+'/Forms.docx'); 
        this.setState({formsDownloadFileUrl: Url});   
      });
    });
    
    
  }
}
