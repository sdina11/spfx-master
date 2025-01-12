import * as React from 'react';
import styles from './Header.module.scss';
import { IHeaderProps } from './IHeaderProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { Button, Modal, Dropdown } from 'react-bootstrap';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IGroupService } from '../../../interfaces/GlobalInterface';
import { GlobalService } from '../../../services/GlobalService';
import { ServiceScope } from '@microsoft/sp-core-library';
import { Typeahead } from 'react-bootstrap-typeahead';
import GroupChangeEventBus from '../../../events/GlobalEventBus';

import { MSGraphClientFactory } from '@microsoft/sp-http';
import options from './data';

export default class Header extends React.Component<IHeaderProps, any> {

  private _groupServiceInstance: IGroupService;
  private _msGraphClientFactory: MSGraphClientFactory;

  public constructor(props: IHeaderProps) {
    super(props);
    let serviceScope: ServiceScope = this.props.serviceScope;
    this._groupServiceInstance = serviceScope.consume(GlobalService.groupServiceKey as any) as IGroupService;

    this.handleShow = this.handleShow.bind(this);
    this.handleClose = this.handleClose.bind(this);

    this.state = {
      show: false,
      clients: [],
      selectedClientId: null
    };
    GroupChangeEventBus.groupChanged.on(grp => {
      console.log(grp); 
    });

  }

  private handleClose() {
    this.setState({ show: false });
    GroupChangeEventBus.groupChanged(this.state.selectedClient).then();
  }

  private handleShow() {
    this.setState({ show: true });
  }

  public handleChange = (selectedOptions: any) => {
    if(selectedOptions && selectedOptions.length > 0) {
      let _selectedClient = selectedOptions[0];
      this.setState({selectedClient: _selectedClient.id});
      
    }
  }

  public render(): React.ReactElement<IHeaderProps> {
    return (
      <div className={styles.headerWrapper}>
        <div className={styles.headerStrip}>
          <div className={styles.headerHeading}>
            <span>SISC Connect | Client: Client Name</span>
          </div>
          <div className={styles.headerProfileInfo}>
            <a id="clientView" className={styles.viewLink} href="#"><span>Client View</span></a>
            <a id="adminView" className={styles.viewLink} href="#"><span>Admin View</span></a>
            <span className={styles.settingsImg}></span>
            <span className={styles.profileImg}></span>
          </div>
        </div>
        <div> 
          <Modal dialogClassName={styles.popUpModel} show={this.state.show} onHide={this.handleClose} size="lg"
            aria-labelledby="contained-modal-title-vcenter"
            centered animation>

            <Modal.Body className={styles.popUpModelBody}>
              <div className="row">
                <div className={"col-md-2 " + styles.modelDivImg}>
                  <span className={styles.districtImg}></span>
                  {/* <img src="../images/profile.svg" alt="Smiley face" height="42" width="42" /> */}
                </div>
                <div className="col-md-8">
                  <h5 className={styles.headerSelect}>Select client To Switch</h5>
                  <Typeahead
                    {...this.state}
                    id="basic-example"
                    labelKey={(option) => `${option.displayName}`}
                    onChange={this.handleChange.bind(this)}
                    options={this.state.clients}
                    selected={this.state.selected}
                    placeholder="Search Client Here"
                  />
                </div>
                <div className={"col-md-2" +styles.buttonDiv}>
                  <Button className={styles.confirmBtn} onClick={this.handleClose} variant="secondary">Confirm</Button>

                </div>
              </div>
            </Modal.Body>
          </Modal>
        </div>
      </div>

    );
  }

  public componentDidMount() {
    this._groupServiceInstance.getGroups().then((data) => {
      this.setState({ clients: data });
      console.log(data);
    });
  }
}
