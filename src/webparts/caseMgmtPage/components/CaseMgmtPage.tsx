import * as React from 'react';
import styles from './CaseMgmtPage.module.scss';
import { ICaseMgmtPageProps } from './ICaseMgmtPageProps';
import { escape } from '@microsoft/sp-lodash-subset';
require('../../../assets/css/bootstrap.css');
import { sp, Item, Web } from "@pnp/sp";
import { AttachmentFileInfo } from '@pnp/sp/src/attachmentfiles';
import { array } from 'prop-types';
import { RelatedItemManagerImpl } from '@pnp/sp/src/relateditems';
import { Thumbnails } from '@pnp/graph';

export interface IState {
  uploadedFiles: Array<any>;
  items: Array<any>;
  item: Array<any>;
  drpPriority: string;
  reqType: string;
  removalFiles: Array<any>;
  IsAdmin: Boolean;
  isDisabled: Boolean;
  assignUserID: number;
  userListID: number;
  ticketCount: number;

}
export default class CaseMgmtPage extends React.Component<ICaseMgmtPageProps, IState> {
  public myRef;
  public myPriority;
  public commentRef;

  public constructor(props: ICaseMgmtPageProps) {
    super(props);
    this.myRef = React.createRef();
    this.myPriority = React.createRef();
    this.commentRef = React.createRef();
    this.state = {
      IsAdmin: false,
      uploadedFiles: [],
      removalFiles: [],
      item: [{
        "ID": 0,
        "Status": "",
        "Priority": "",
        "Comment": "",
        "RequestType": "",
        "Created": "",
        "AttachmentFiles": []
      }],
      assignUserID: 0,
      userListID: 0,
      ticketCount: 0,

      items: [
        {
          "ID": "",
          "Status": "",
          "Priority": "",
          "Comment": "",
          "RequestType": "",
          "Created": "",
          "AttachmentFiles": []
        }
      ],
      drpPriority: "",
      reqType: "",
      isDisabled: false
    };
  }

  public render(): React.ReactElement<ICaseMgmtPageProps> {
    return (
      <div className={styles.caseMgmtData}>
        <div className={styles.caseMgmtHeader}>
          <span className={styles.backToDashboardLink}>
            <a href="https://appdevtgs.sharepoint.com/sites/HEAR3-Dev">Back to Dashboard</a>
          </span>
          <span>Case Management</span>
        </div>
        <div className={styles.caseMgmtDataWrapper}>
          <div className={styles.bluecaseMgmtHeaderBorder}></div>
          <div className={styles.caseMgmtdataContainer} id="caseMgmtdataContainer">
            <div className={styles.caseMgmtDataControlsAndButton}>
              <div className={styles.caseMgmtDataControls}>
                <div className={styles.searchOption}>
                  <div className={styles.searchCaseMgmtID}>
                    <input type="text" className={styles.searchTerm} placeholder="Search by case number" />
                    <button type="submit" className={styles.searchButton}>
                    </button>
                  </div>
                </div>
                <div className={styles.sortDataDropdown}>
                  <select>
                    <option>Sort By - Recent request</option>
                    <option>Priority</option>
                  </select>
                </div>
                <div className={styles.filterDataDropdown}>
                  <form>
                    <div className={styles.multiselect}>
                      <div onClick={this.showCheckboxes}>
                        <select>
                          <option className={styles.newFilterTxt}>New Filter</option>
                        </select>
                      </div>
                      <div id="checkboxes" className={styles.checkboxes}>
                        <label>
                          <input type="checkbox" id="one" />Priority</label>
                        <label>
                          <input type="checkbox" id="two" />Request Type</label>
                      </div>
                    </div>
                  </form>

                </div>
                <div className={styles.paginationDropdown}>
                  <select>
                    <option>1 - 10</option>
                    <option>11 - 20</option>
                    <option>21 - 30</option>
                  </select>
                </div>
              </div>
              <div className={styles.raiseRequestBtnWrapper}>
                <button className={styles.raiseRequestBtn} onClick={() => this.addNewItem()}>
                  Raise New Request
                    </button>
              </div>
            </div>
            <div className={styles.caseMgmtData}>
              <ul>
                {this.state.items.map((item, key) => {
                  return (
                    <li>
                      <div className={styles.caseMgmtTableData}>
                        <div className={styles.requestIdWarpper}>
                          <span className={styles.requestId}>{item.ID}</span>
                          <span className={item.Status == "Active" ? styles.caseMgmtTableGreenBox : styles.caseMgmtTableOrangeBox}>{item.Status == "Active" ? "New Request" : "In-Queue"}</span>
                        </div>
                        <div className={styles.caseMgmtTableDataInfo}>
                          <span className={styles.caseMgmtTableDataHeading}>Request Type</span>
                          <span className={styles.caseMgmtTableDataValue}>{item.RequestType}</span>
                        </div>
                        <div className={styles.caseMgmtTableDataInfo}>
                          <span className={styles.caseMgmtTableDataHeading}>Priority</span>
                          <span className={styles.caseMgmtTableDataValue}>{item.Priority}</span>
                        </div>
                        <div className={styles.caseMgmtTableDataInfo}>
                          <span className={styles.caseMgmtTableDataHeading}>Attachments</span>
                          <span className={styles.caseMgmtTableDataValue}>Files Attached ({item.AttachmentFiles.length})</span>
                        </div>
                        <div className={styles.caseMgmtTableDataInfo}>
                          <span className={styles.caseMgmtTableDataHeading}>Assigned Technician</span>
                          <span className={styles.caseMgmtTableDataValue}>Auto - Assign</span>
                        </div>
                        <div className={styles.caseMgmtTableDataActionOptions}>
                          <div className={styles.caseMgmtTableDataDate}>Date: {new Date(item.Created).toDateString()} -- {item.Status}</div>
                          <div className={styles.caseMgmtTableActionIcons}>
                            <span className={styles.viewTableData} onClick={() => this.viewItem(item.ID)}></span>
                            <span className={((this.state.IsAdmin == true) || (this.state.IsAdmin == false && (item.Status == "Active" || item.Status == "Sent-Back"))) ? styles.editTableData : styles.hideTableData}
                              onClick={() => { ((this.state.IsAdmin == true) || (this.state.IsAdmin == false && (item.Status == "Active" || item.Status == "Sent-Back"))) ? (this.EditItem(item.ID)) : console.log("you cant edit"); }}    ></span>
                            <span className={((this.state.IsAdmin == true) || (this.state.IsAdmin == false && (item.Status == "Active" || item.Status == "Sent-Back"))) ? styles.deleteTableData : styles.hideTableData}
                              onClick={() => this.DeleteItem(item.ID, item.AssignedToId)}></span>
                          </div>
                        </div>
                      </div>
                      <div className={styles.commentsSection}>
                        <div className={styles.commentsHeading}>Notes/Comments</div>
                        <div className={styles.commentsDesc}>
                          <span className={styles.blueCommentIcon}></span>
                          <span className={styles.commentsTxt}>{item.Comment}</span>
                        </div>
                      </div>
                    </li>
                  );
                  // <li>
                  //     <div className={styles.caseMgmtTableData}>
                  //       <div className={styles.requestIdWarpper}>
                  //         <span className={styles.requestId}>#CM00006796</span>
                  //         <span className={styles.caseMgmtTableOrangeBox}>In Queue</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Request Type</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Terminate Plans</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Priority</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Medium</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Attachments</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Files Attached (3)</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Assigned Technician</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Auto - Assign</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataActionOptions}>
                  //         <div className={styles.caseMgmtTableDataDate}>Date: 06-13-2019</div>
                  //         <div className={styles.caseMgmtTableActionIcons}>
                  //           <span className={styles.viewTableData}></span>
                  //           <span className={styles.editDisbaled}></span>
                  //           <span className={styles.deleteDisbaled}></span>
                  //         </div>
                  //       </div>
                  //     </div>
                  //     <div className={styles.commentsSection}>
                  //       <div className={styles.commentsHeading}>Notes/Comments</div>
                  //       <div className={styles.commentsDesc}>
                  //         <span className={styles.blueCommentIcon}></span>
                  //         <span className={styles.commentsTxt}>Lorem Ipsum is simply dummy text of the printing.</span>
                  //       </div>
                  //     </div>
                  // </li>
                  // <li>
                  //     <div className={styles.caseMgmtTableData}>
                  //       <div className={styles.requestIdWarpper}>
                  //         <span className={styles.requestId}>#CM00006796</span>
                  //         <span className={styles.caseMgmtTableBlueBox}>Closed</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Request Type</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Terminate Plans</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Priority</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Medium</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Attachments</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Files Attached (3)</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Assigned Technician</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Auto - Assign</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataActionOptions}>
                  //         <div className={styles.caseMgmtTableDataDate}>Date: 06-13-2019</div>
                  //         <div className={styles.caseMgmtTableActionIcons}>
                  //           <span className={styles.viewTableData}></span>
                  //           <span className={styles.editDisbaled}></span>
                  //           <span className={styles.deleteDisbaled}></span>
                  //         </div>
                  //       </div>
                  //     </div>
                  //     <div className={styles.commentsSection}>
                  //       <div className={styles.commentsHeading}>Notes/Comments</div>
                  //       <div className={styles.commentsDesc}>
                  //         <span className={styles.blueCommentIcon}></span>
                  //         <span className={styles.commentsTxt}>Lorem Ipsum is simply dummy text of the printing.</span>
                  //       </div>
                  //     </div>
                  // </li>
                  // <li>
                  //     <div className={styles.caseMgmtTableData}>
                  //       <div className={styles.requestIdWarpper}>
                  //         <span className={styles.requestId}>#CM00006796</span>
                  //         <span className={styles.caseMgmtTableRedBox}>Sent Back</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Request Type</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Terminate Plans</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Priority</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Medium</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Attachments</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Files Attached (3)</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataInfo}>
                  //         <span className={styles.caseMgmtTableDataHeading}>Assigned Technician</span>
                  //         <span className={styles.caseMgmtTableDataValue}>Auto - Assign</span>
                  //       </div>
                  //       <div className={styles.caseMgmtTableDataActionOptions}>
                  //         <div className={styles.caseMgmtTableDataDate}>Date: 06-13-2019</div>
                  //         <div className={styles.caseMgmtTableActionIcons}>
                  //           <span className={styles.viewTableData}></span>
                  //           <span className={styles.editTableData}></span>
                  //           <span className={styles.deleteDisbaled}></span>
                  //         </div>
                  //       </div>
                  //     </div>
                  //     <div className={styles.commentsSection}>
                  //       <div className={styles.commentsHeading}>Notes/Comments</div>
                  //       <div className={styles.commentsDesc}>
                  //         <span className={styles.orangeCommentIcon}></span>
                  //         <span className={styles.commentsTxt}>Lorem Ipsum is simply dummy text of the printing.</span>
                  //       </div>
                  //       <div className={styles.commentsDesc}>
                  //         <span className={styles.blueCommentIcon}></span>
                  //         <span className={styles.commentsTxt}>Lorem Ipsum is simply dummy text of the printing.</span>
                  //       </div>
                  //     </div>
                  // </li>
                })}
              </ul>
            </div>
          </div>
          <div className={styles.raiseReqControl} id="raiseReqControl">
            <div className={styles.raiseReqControlHeader}>
              Raise New Request
            </div>
            {
              this.state.item.map((listItem) => {
                return (
                  <div className={styles.raiseReqFormControlsWrapper}>
                    <div className={styles.raiseReqestFormControlSection}>
                      <form className="row">
                        <div className={"col" + ' ' + styles.raiseReqestFormControlPart1}>
                          <div className="form-row">
                            <div className="form-group col-8">
                              <label >Request Type</label>
                              <div className={styles.raiseControlSelectDropdown}>
                                <select id="drpReqType" value={this.state.reqType} onChange={(e) => { this.setState({ reqType: e.target.value }); return true; }}>
                                  <option selected={this.state.reqType ? false : true}>--Select--</option>
                                  <option >Terminate Plans</option>
                                  <option>Change DOB</option>
                                </select>
                              </div>
                            </div>
                            <div className="col">
                              <label>Current Status</label>
                              <input type="text" className="form-control" placeholder="New Request" />
                            </div>
                          </div>
                          <div className="form-row">
                            <div className="form-group col-4">
                              <label >Priority</label>
                              <div className={styles.raiseControlSelectDropdown}>
                                <select id="exampleFormControlSelect1" value={this.state.drpPriority} onChange={(e) => { this.setState({ drpPriority: e.target.value }); return true; }}>
                                  <option selected={this.state.drpPriority ? false : true}>--Select--</option>
                                  <option  >Normal</option>
                                  <option>High</option>
                                </select>
                              </div>

                            </div>
                            {/* <div className="form-group col">
                              <label>Assign Technician</label>
                              <div className={styles.raiseControlSelectDropdown}>
                                <select id="exampleFormControlSelect1">
                                  <option>Auto Assign</option>
                                </select>
                              </div>
                            </div> */}
                          </div>
                          <div className="form-group">
                            <div className={styles.fileUpload + " btn btn-primary"}>
                              <span>Choose File</span>
                              <input type="file" id="fileUploader" className={styles.upload} multiple={true} onChange={this.updateList} ref={this.myRef} />
                            </div>
                          </div>
                          <div className="row">
                            <div className="col">
                              <div className="form-group">
                                <div className={styles.formGroupLabel}>Attached Files</div>
                                <div className={styles.attachedFilesWrapper} id="selectedFiles">
                                  <ul>
                                    {this.state.uploadedFiles.map((item, key) => {
                                      return (<li>
                                        <a href={item.href}>{item.File.name}</a><input type="button" value="X" onClick={() => this.removeLine(key)}></input>
                                      </li>);
                                    })}
                                  </ul>
                                </div>
                              </div>
                            </div>
                          </div>
                        </div>
                        <div className="col">
                          <div className="form-group">
                            <label>Add Note/Comments</label>
                            <textarea defaultValue={listItem.Comment} onChange={() => { return true; }} className="form-control" id="exampleFormControlTextarea1" ref={this.commentRef} rows={3} placeholder="Add notes/comments"></textarea>
                          </div>
                        </div>
                      </form>
                    </div>
                    <div className={styles.raiseReqActionButtons + ' ' + 'text-right'}>
                      <button type="button" className={"btn btn-outline-primary" + ' ' + styles.cancelBtn} onClick={() => { this.showHideFormSection(true); }}>Cancel</button>
                      <button type="submit" disabled={this.state.isDisabled ? true : false} className="btn btn-outline-primary" onClick={() => { listItem.ID > 0 ? this.updateItem(listItem.ID) : this.Submit();}} >Submit Request</button>
                    </div>
                  </div>
                );
              })
            }
          </div>
        </div>
      </div>
    );
  }

  public componentDidMount() {
    this.LoadGrid();
    // web.lists.getByTitle("SharedDocuments").items.select("Created", "Editor/Title","File/Name","File/Length","File/ServerRelativeUrl").expand("Editor","File").get().then((response) => {
    //   console.log( response);      
    //   });

  }

  private LoadGrid() {

    let web = new Web(this.props.context.pageContext.web.absoluteUrl);
    web.lists.getByTitle("CaseManagement").items.select("ID", "Status", "AssignedToId", "Priority", "RequestType", "Comment", "Created", "AttachmentFiles").
      orderBy("Modified", false).expand("AttachmentFiles").get().then((response) => {
        console.log(response);
        this.setState({
          items: response.sort((a, b) => (a.Priority > b.Priority) ? -1 : 1)
        });
      });

    web.lists.getByTitle("UserList").items.select("ID", "UserName/Id", "UserName/Name", "UserName/EMail", "ID", "TicketCount").expand("UserName/Name",
      "UserName/EMail", "UserName/Id").top(1).orderBy("TicketCount", true).get().
      then((response) => {
        let userId = response[0].UserName.Id;
        let userlistID = response[0].ID;
        let TicketCount = response[0].TicketCount;

        this.setState({
          assignUserID: userId,
          userListID: userlistID,
          ticketCount: TicketCount

        });
        console.log("We are setting assigned to here " + this.state.assignUserID + " Ticket Count : " + this.state.ticketCount + " User List ID: " + this.state.userListID);
      });
  }

  public addNewItem = () => {
    this.setState({
      item: [{ ID: 0 }], uploadedFiles: [], drpPriority: "", isDisabled: false,
      reqType: ""
    });
    this.commentRef.current.value = "";
    this.showHideFormSection(false);
  }

  public viewItem(Id) {
    this.getItem(Id);
    this.setState({ isDisabled: true });
  }

  public EditItem = (Id) => {
    // alert("Passing ID" + Id);   
    this.getItem(Id);
  }



  public getItem(Id) {
    let uploadedData = [];

    let web = new Web(this.props.context.pageContext.web.absoluteUrl);
    web.lists.getByTitle("CaseManagement").items.getById(Id).select("ID", "Status", "Priority", "RequestType", "Comment", "Created", "AttachmentFiles").
      expand("AttachmentFiles").get().then((response) => {
        console.log(response);
        let lstItems = [];
        lstItems.push(response);
        this.setState({
          item: lstItems
        });
        this.commentRef.current.value = response.Comment;
        this.setState({
          drpPriority: response.Priority,
          reqType: response.RequestType,

        });

        if (response.AttachmentFiles.length > 0) {
          //alert('Files are here');
          response.AttachmentFiles.forEach(element => {
            uploadedData.push({ File: { name: element.FileName }, href: element.ServerRelativeUrl, "IsLocal": false });
          });
          this.setState({ uploadedFiles: uploadedData });

        }
        this.showHideFormSection(false);
      });
  }

  private DeleteItem(Id: any, userId: any) {
    console.log("Delete Items here" + Id);
    let list = sp.web.lists.getByTitle("CaseManagement");
    //list.items.getById(Id).delete().then(_ => {

    this.removeTicket(userId);
    //remove ticket count
    //window.location.reload();
    // });
  }

  private removeTicket(userId) {

    let web = new Web(this.props.context.pageContext.web.absoluteUrl);

    web.lists.getByTitle("UserList").items.select("ID", "TicketCount", "UserName/Id").expand("UserName/Id").filter("UserNameId eq '" + userId + "'").get().
      then((response) => {
        console.log("response herer" + response[0].TicketCount);

        web.lists.getByTitle("UserList").items.getById(response[0].ID).update({
          TicketCount: response[0].TicketCount - 1
        })
          .then(() => {
            alert('Deleted sucessfully');
            window.location.reload();
          });

      });

  }


  private getFields(): any {
    let FirstName = this.commentRef.current.value;
    let Description = this.commentRef.current.value;
    let prioirty = this.state.drpPriority;
    let reqType = this.state.reqType;
    let fileArray = this.state.uploadedFiles;

    if (reqType === "" || reqType === "--Select--") {
      alert("Please select proper request Type");
      return "";
    }
    else if (prioirty === "" || prioirty === "--Select--") {
      alert("Please select proper prioirty");
      return "";
    }
    else if (fileArray.length <= 0) {
      alert("Please select files");
      return "";
    }
    return { FirstName: FirstName, Description: Description, prioirty: prioirty, reqType: reqType, fileArray: fileArray };

  }

  public Submit = () => {

    let listItem = this.getFields();
    if (listItem === "") {
      return;
    }
    let web = new Web(this.props.context.pageContext.web.absoluteUrl);

    web.lists.getByTitle("CaseManagement").items.add(
      {
        "Title": listItem.FirstName,
        "Comment": listItem.Description,
        "RequestType": listItem.reqType,
        "Status": "Active",
        "AssignedToId": this.state.assignUserID,
        "Priority": listItem.prioirty

      }).then(v => {
        console.log(v);
        let id = v.data.ID;
        this.addAttachment(id);

        var spUserItem = sp.web.lists.getByTitle("UserList").items.
          getById(this.state.userListID);

        spUserItem.update(
          {
            "TicketCount": this.state.ticketCount + 1
          }
        ).then(i => {
          console.log("Ticket count updated successfully : " + i);
        }
        );

      });

  }

  private updateItem(Id) {
    let web = new Web(this.props.context.pageContext.web.absoluteUrl);
    let listItem = this.getFields();

    if (listItem === "") {
      return;
    }
    var spItem = sp.web.lists.getByTitle("CaseManagement").items.getById(Id);
    this.updateListItem(Id, listItem, spItem);
  }

  public updateListItem(Id, listItem, spItem) {
    spItem.update({
      "Title": listItem.FirstName,
      "Comment": listItem.Description,
      "RequestType": listItem.reqType,
      "Status": "Active",
      "AssignedToId": this.state.assignUserID,
      "Priority": listItem.prioirty
    }).then(i => {
      console.log(i);

      if (this.state.removalFiles.length > 0) this.alertNotify("Case has been submitted successfully");
      this.state.removalFiles.forEach(element => {
        this.updateAttachments(element, spItem, Id);
      });
    });
  }

  public alertNotify(message) {
    alert(message);
    window.location.reload();
  }

  public updateAttachments(fileName, item, Id) {
    item.attachmentFiles.getByName(fileName).delete().then(v => {

      console.log(v + "Sp Attacments deleted");
      //update attachments here
      this.addAttachment(Id).then(() =>
        console.log("Local files are updated")
      );
    });

  }


  private addAttachment(id: any) {
    let web = new Web(this.props.context.pageContext.web.absoluteUrl);
    const fileArray: AttachmentFileInfo[] = [];
    const filetoAdd = this.state.uploadedFiles;
    // Here we need to parse

    const localFiles = [];
    const spFiles = [];

    filetoAdd.forEach(item => {
      if (item.IsLocal == true) {
        localFiles.push(item.File);
      }
    });

    return Promise.all([].map.call(localFiles, (file) => {
      return new Promise((resolve, reject) => {
        var reader = new FileReader();
        reader.onloadend = () => {
          resolve({ data: reader.result, file: file });
        };
        reader.readAsArrayBuffer(file);
      });
    })).then((results) => {
      results.forEach((result: any) => {
        fileArray.push({
          "name": result.file.name,
          "content": result.data
        });
      });
      console.log(fileArray);
      var list = web.lists.getByTitle("CaseManagement").items.getById(id);
      list.attachmentFiles.addMultiple(fileArray).then(v => {
        console.log(v);
        //this.showHideFormSection(true);
        alert("Case has been submitted successfully");
        window.location.reload();
        return;
      }).catch((err) => {
        alert(err);
        return;
      });
    });
  }

  public removeLine(index: number) {

    var item = this.state.uploadedFiles[index];
    this.state.removalFiles.push(item.File.name);
    var index = this.state.uploadedFiles.indexOf(index);
    this.state.uploadedFiles.splice(index, 1);
    this.setState({ uploadedFiles: this.state.uploadedFiles, removalFiles: this.state.removalFiles });
    console.log(this.state.removalFiles);
  }


  private isFileExists(uploadedData: Array<any>, currentFile: string): any {
    let isExist = true;
    for (let i = 0; i < uploadedData.length; i++) {
      if (uploadedData[i].File.name === currentFile) {
        isExist = false;
      }
    }

    return isExist;
  }


  public updateList = () => {

    let uploadedData = this.state.uploadedFiles;
    let upFiles = this.myRef.current.files;

    for (let i = 0; i < upFiles.length; i++) {
      if (uploadedData.length > 0) {

        if (this.isFileExists(uploadedData, upFiles[i].name)) {
          uploadedData.push({ "File": upFiles[i], "IsLocal": true, href: "#" });
        }
        else {
          alert("File " + upFiles[i].name + " is already added");
        }
      }
      else {
        uploadedData.push({ "File": upFiles[i], "IsLocal": true, href: "#" });
      }
      // 
      this.setState({ uploadedFiles: uploadedData });
    }
  }

  public showCheckboxes() {
    let checkboxes = document.getElementById("checkboxes");
    if (checkboxes.style.display === "none" || checkboxes.style.display === "") {
      checkboxes.style.display = "block";
    } else {
      checkboxes.style.display = "none";
    }
  }

  public showHideFormSection(isCancelClick: boolean) {
    let raiseReqControlElement = document.getElementById("raiseReqControl");
    let caseMgmtDataElement = document.getElementById("caseMgmtdataContainer");
    if (isCancelClick === true) {
      this.addNewItem();
      caseMgmtDataElement.style.display = "block";
      raiseReqControlElement.style.display = "none";
    } else {
      caseMgmtDataElement.style.display = "none";
      raiseReqControlElement.style.display = "block";
    }
  }
}
