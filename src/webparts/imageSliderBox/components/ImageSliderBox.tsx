import * as React from 'react';
require('../../../assets/css/bootstrap.css');
import styles from './ImageSliderBox.module.scss';
import { ImageSliderBoxProps } from './ImageSliderBoxProps';
import { ImageSliderCarouselState } from './ImageSliderCarouselState';
import { GlobalService } from '../../../services/GlobalService';
import { ImageSLider, GroupChange } from '../../../interfaces/GlobalInterface';
import { ServiceScope } from '@microsoft/sp-core-library';
import { GroupChangeEventBus } from '../../../events/GlobalEventBus';
import { RoleDefinitionBindings } from '@pnp/sp';
export default class ImageSliderBox extends React.Component<ImageSliderBoxProps, ImageSliderCarouselState> {
  private dataCenterServiceInstance: ImageSLider;
  private dataCenterServiceGroupInstance: GroupChange;
  public constructor(props: ImageSliderBoxProps, state: ImageSliderCarouselState) {
    super(props);
    this.state = {
      imageURLs: [],
      captions: [],
      descriptions: [],
      imageStates: [],
      currentVisibleIndex: 0
    };
    let serviceScope: ServiceScope = this.props.serviceScope;
    this.dataCenterServiceInstance = serviceScope.consume(GlobalService.serviceKey);
    this.dataCenterServiceGroupInstance = serviceScope.consume(GlobalService.eventServiceKey);
    this.dataCenterServiceInstance.getImages('Promotions').then((result: any) => {
      const imageStateVals = [];
      result.images.forEach((item, index) => {
        index == 0 ? imageStateVals.push(true) : imageStateVals.push(false);
      });
      this.setState({
        imageURLs: result.images,
        captions: result.captions,
        descriptions: result.descriptions,
        imageStates: imageStateVals
      });
      this.state.imageStates[0] = true;
    });
    // this.triggerEvent = this.triggerEvent.bind(this);
    GroupChangeEventBus.groupChanged.on((res) => {
      console.log(res);
    });
  }
  public render(): React.ReactElement<ImageSliderBoxProps> {
    return (
      // <Carousel showThumbs={true} >
      //   {this.state.imageURLs.map((imageList) => {
      //     return (<div>
      //       <img src={imageList} />
      //     </div>)
      //   })}
      // </Carousel>
      // disabled={this.state.currentVisibleIndex === (this.state.imageURLs.length - 1)} 
      // disabled={this.state.currentVisibleIndex === 0}
      <div id='test' className={styles["customCarousel"]} data-ride='carousel'>
        <div className={styles["customCarouselInner"]}>
          {this.state.imageURLs.map((imageList, index) => {
            return (<div hidden={!this.state.imageStates[index]}>
              <div className={styles["customCarouselItem"]}>
                <img src={imageList} className={styles.customCarouselItemImg} />
                <div className={styles["customCarouselCaption"]}>
                  <h5>{this.state.captions[index]}</h5>
                  <p>{this.state.descriptions[index]}</p>
                </div>
              </div>
            </div>);
          })}
        </div>
        {this.state.currentVisibleIndex === 0 ? <button className={styles["customCarouselControlPrev"] + " " + styles["disabled"]} onClick={this.prevImage} disabled={this.state.currentVisibleIndex === 0}>
          <span className={styles["customCarouselControlPrevIcon"]} ></span>
          <span className='sr-only'>Previous</span>
        </button> : <button className={styles["customCarouselControlPrev"]} onClick={this.prevImage} disabled={this.state.currentVisibleIndex === 0}>
            <span className={styles["customCarouselControlPrevIcon"]} ></span>
            <span className='sr-only'>Previous</span>
          </button>}
        {this.state.currentVisibleIndex === (this.state.imageURLs.length - 1) ? <button className={styles["customCarouselControlNext"] + " " + styles["disabled"]} onClick={this.nextImage} disabled={this.state.currentVisibleIndex === (this.state.imageURLs.length - 1)} >
          <span className={styles["customCarouselControlNextIcon"]} ></span>
          <span className='sr-only'>Next</span>
        </button> :
          <button className={styles["customCarouselControlNext"]} onClick={this.nextImage} disabled={this.state.currentVisibleIndex === (this.state.imageURLs.length - 1)} >
            <span className={styles["customCarouselControlNextIcon"]} ></span>
            <span className='sr-only'>Next</span>
          </button>}

      </div >
    );
    // return (
    //   <div className={'imageSliderBox'}>
    //     <div className={'container'}>
    //       <div className={'row'}>
    //         <div className={'col-sm-4'}>.col-sm-4</div>
    //         <div className={'col-sm-4'}>.col-sm-4</div>
    //         <div className={'col-sm-4'}>.col-sm-4</div>
    //       </div>
    //     </div>
    //   </div>
    // );
  }

  public triggerEvent = () => {
    this.dataCenterServiceGroupInstance.triggerGroupChange("10157");
  }

  // public triggerEvent() {
  //   (this.props.serviceScope.consume(GlobalService.eventServiceKey)).triggerGroupChange("10157");
  // }
  public prevImage = () => {
    const currentVisibleIndex = this.state.currentVisibleIndex;
    if (currentVisibleIndex > 0) {
      const imageStateVals = [];
      this.state.imageURLs.forEach((item, index) => {
        index == currentVisibleIndex - 1 ? imageStateVals.push(true) : imageStateVals.push(false);
      });
      this.setState({
        imageStates: imageStateVals,
        imageURLs: this.state.imageURLs,
        descriptions: this.state.descriptions,
        captions: this.state.captions,
        currentVisibleIndex: currentVisibleIndex - 1
      });
    }
  }

  public nextImage = () => {
    const currentVisibleIndex = this.state.currentVisibleIndex;
    console.log(currentVisibleIndex);
    console.log(this.state.imageURLs.length);
    if (currentVisibleIndex < this.state.imageURLs.length) {
      const imageStateVals = [];
      this.state.imageURLs.forEach((item, index) => {
        index == currentVisibleIndex + 1 ? imageStateVals.push(true) : imageStateVals.push(false);
      });
      this.setState({
        imageStates: imageStateVals,
        imageURLs: this.state.imageURLs,
        descriptions: this.state.descriptions,
        captions: this.state.captions,
        currentVisibleIndex: currentVisibleIndex + 1
      });
    }
  }
}
