import * as React from 'react';
import styles from './AdminUploadReports.module.scss';
import { IAdminUploadReportsProps } from './IAdminUploadReportsProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { sp, Web, AttachmentFileInfo } from '@pnp/sp';
import "@pnp/polyfill-ie11";
require('../../../assets/css/bootstrap.css');
require('../../../assets/css/fonts.css');

export default class AdminUploadReports extends React.Component<IAdminUploadReportsProps, any> {

  constructor(props: any) {
    super(props);
    this.state = {
      fileInfo: [],
      successCount: 0,
      errorCount: 0
    };
    this.getReports.bind(this);
    this.readValidFile.bind(this);
    this.callback.bind(this);
  }
  public fileNameRegx = /(^[0-9]{8}[_]{1}(RAAG|raag)[_]{1}[0-9]+)+(.doc|.docx|.pdf|.xls|.xlsx|.png|.jpg|.txt|.csv)/;
  public start = 10;
  public web = new Web(this.props.context.pageContext.web.absoluteUrl);
  public validExtensions = ["pdf", "xls", "xlsx", "png", "jpg", "txt", "csv", "doc", "docx"];
  public validFilesInfo: AttachmentFileInfo[] = [];
  public invalidFilesInfo = [];
  public count = 0;
  public totalCount = 0;
  public render(): React.ReactElement<IAdminUploadReportsProps> {
    return (
      <div className={styles.adminDataWrapper}>
        <div className={styles.adminReportsPageHeader}>
          <span className={styles.backToDashboardLink}>
            <a href="https://appdevtgs.sharepoint.com/:u:/s/HEAR3-Dev/EfeF85SMiplFjerOiPhuIj4B3mEFrzllINkqYBIz9aCjpw">Back to Dashboard</a>
          </span>
          <span>Manage RAAG Reports</span>
        </div>
        <div className={styles.adminFilesData}>
          <div className={styles.fileUploadSection} draggable onDrop={(e) => this.drop(e)} onDragOver={(e) => e.preventDefault()} >
            <div className={styles.uploadAction}>
              <div>Drag and drop the file here to upload</div>
              <div className={styles.grayTxt}>OR</div>
              <div className={styles.fileUploadContainer}>
                <div className={styles.fileUpload + " btn btn-primary"}>
                  <span className={styles.uploadBtnTxt}>Select Files</span>
                  <input type="file" id="fileUploader" className={styles.upload} multiple={true} onChange={(e) => this.onChangeHandler(e.target.files)}
                    onClick={(event) => {
                      event.currentTarget.value = null;
                    }} />
                </div>
              </div>
              <div className={styles.grayTxt}>Max upload 10 files</div>
              <div className={styles.uploadedFileCount}>
                {
                  (this.state.successCount !== 0 || this.state.errorCount !== 0) ?
                    <div>
                      <span className={styles.successCount}>{this.state.successCount} Files Uploaded Successfully. </span>
                      <span className={styles.failedCount}>{this.state.errorCount} File Failed</span>
                    </div>
                    : null
                }
              </div>
            </div>
          </div>
          {

            this.state.fileInfo.length !== 0 ?
              <div className={styles.uploadedFilesContent}>
                <div className={styles.tableHeading}>
                  <span>Your Recent Files</span>
                </div>
                <div className={"table-responsive " + styles.adminFileTable}>
                  <table className="table">
                    <thead>
                      <tr>
                        <th scope="col">File</th>
                        <th scope="col">Uploaded by</th>
                        <th scope="col">Client</th>
                        <th scope="col">Status</th>
                      </tr>
                    </thead>
                    <tbody>
                      {this.state.fileInfo.results.map((val: any) => (

                        < tr >
                          <td>
                            <div className={styles.fileContent}>
                              <div className={styles.fileIcon}></div>
                              <div className={styles.fileInfoWrapper}>
                                <span className={styles.fileName}>{val.File.Name}</span>
                              </div>
                            </div>
                          </td>
                          <td>{val.Editor.Title}</td>
                          <td>Client Name</td>
                          <td>
                            <span className={styles.successIcon}></span>
                            <span >Successful</span>
                          </td>
                        </tr>
                      ))
                      }
                    </tbody>
                  </table>
                </div>
              </div>
              :
              null
          }
        </div>
      </div>
    );
  }

  public componentDidMount() {
    this.getReports();
  }

  public onChangeHandler = (file: any) => {
    this.resetCount();
    this.totalCount = file.length;
    for (let i = 0; i < file.length; i++) {
      this.validateRegx(file[i]);
    }

    if (this.invalidFilesInfo.length > 0) {
      this.uploadErrorInfoBulk();
    }
  }

  public drop(ev: React.DragEvent<HTMLDivElement>) {
    ev.preventDefault();
    if (ev.dataTransfer.items) {

      this.resetCount();
      for (var i = 0; i < ev.dataTransfer.items.length; i++) {
        // If dropped items aren't files, reject them
        if (ev.dataTransfer.items[i].kind === 'file') {
          this.validateFile(ev.dataTransfer.items[i].getAsFile());
        }
      }
      if (this.validFilesInfo.length > 0) {
        // this.uploadBulk();
      }
      if (this.invalidFilesInfo.length > 0) {
        this.uploadErrorInfoBulk();
      }
    }
    else {
      //  Use DataTransfer interface to access the file(s)
      for (let j = 0; j < ev.dataTransfer.files.length; j++) {
        console.log('... file[' + i + '].name = ' + ev.dataTransfer.files[i].name);
      }
    }
  }

  public uploadSingle(fileName: string, fileContent: any) {
    try {

      this.web.getFolderByServerRelativeUrl("SharedDocuments")
        .files.add(fileName, fileContent, true)
        .then(f => {
          this.setState({
            successCount: this.state.successCount + 1
          });
          this.getReports();
        }).catch((e) => {
          this.setState({
            errorCount: this.state.errorCount + 1
          });
        });
    }
    catch (ex) {
      alert("error");
    }
  }

  public uploadValidInfo() {
    let list = this.web.getFolderByServerRelativeUrl("SharedDocuments");
    let batch = this.web.createBatch();
    for (let i = 0; i < this.validFilesInfo.length; i++) {
      list.files.inBatch(batch).add(this.validFilesInfo[i].name, this.validFilesInfo[i].content, true)
        .then(f => {
          this.setState({
            successCount: this.state.successCount + 1
          });
          this.getReports();
        }).catch((e) => {
          // this.setState({
          //   errorCount: this.state.errorCount + 1
          // });
        });
    }
    batch.execute().then(d => console.log("Done")).catch((err) => {
      alert("batch error");
    });
  }

  public uploadErrorInfoBulk() {

    let list = this.web.lists.getByTitle("RAAG_Error");
    list.getListItemEntityTypeFullName().then(entityTypeFullName => {

      let batch = this.web.createBatch();
      for (let i = 0; i < this.invalidFilesInfo.length; i++) {
        list.items.inBatch(batch).add(this.invalidFilesInfo[i], entityTypeFullName).then(b => {
          console.log(b);
        }).catch((err) => {
          alert("err");
        });
      }
      batch.execute().then(d => console.log("Done")).catch((err) => {
        alert("batch error");

      });
    });
  }

  public getReports() {

    this.web.lists.getByTitle("SharedDocuments").items.top(this.start).select("Created", "Editor/Title", "File/Name", "File/Length", "File/ServerRelativeUrl")
      .expand("Editor", "File").orderBy("Created", false).getPaged().then((response) => {
        console.log(response);
        this.setState({
          fileInfo: []
        });
        this.setState({
          fileInfo: response
        });
      }).catch((err) => {
        alert("error");
      });
  }

  public validateRegx(files: any) {
    if (files != null && files != undefined) {
      this.count++;
      //check file naming convention
      if (!this.fileNameRegx.test(files.name)) {
        console.log("file name is not valid");
        this.logErrorInfo(files, "file name is not valid");

        return false;
      } else if ((files.size < 0) && (files.size > 2000000000)) {
        //checking file size upto 2GB 
        console.log("file size is exceed maximum limit");
        this.logErrorInfo(files, "file size is exceed maximum limit");
        return false;
      } else {
        this.readValidFile(files, true, () => {

          if (this.count === this.totalCount)
            if (this.validFilesInfo.length > 0) {
              this.uploadValidInfo();
            }
        });
      }
    }
  }

  public validateFile(files: any) {
    if (files != null && files != undefined) {
      const fileNameParts = files.name.split('.');
      if (fileNameParts.length === 2) {
        const fileName = fileNameParts[length - 2].split('_');
        if (fileName.length === 3) {

          //check file naming convention
          if (isNaN(fileName[fileName.length - 3]) || isNaN(fileName[fileName.length - 1]) || fileName[fileName.length - 3].length !== 8 || fileName[fileName.length - 2].toString().toLowerCase() !== 'raag') {
            console.log("file name is not valid");
            this.logErrorInfo(files, "file name is not valid")
            return false;
          } else if (this.validExtensions.indexOf(fileNameParts[fileNameParts.length - 1]) < 0) {
            // checking file extension 
            console.log("file extension is not supported");
            this.logErrorInfo(files, "file extension is not supported");
            return false;
          } else if ((files.size < 0) && (files.size > 2000000000)) {
            //checking file size upto 2GB 
            console.log("file size is exceed maximum limit");
            this.logErrorInfo(files, "file size is exceed maximum limit");
            return false;
          } else {
            //this.readValidFile(files, this.callback);
            return true;
          }
        } else {
          console.log("file is not valid");
          this.logErrorInfo(files, "file is not valid");
          return false;
        }
      } else {
        console.log("file  is not valid");
        this.logErrorInfo(files, "file is not valid");
        return false;
      }
    }
  }

  //Push the valid converted file into array
  public readValidFile(file: any, range, callback) {
    var reader = new FileReader();
    reader.onload = () => {
      this.validFilesInfo.push({
        "name": file.name,
        "content": reader.result
      });

      callback();
    };
    reader.readAsArrayBuffer(file);
  }

  //Push the invalid file info to list
  public logErrorInfo(file: any, errorInfo: string) {
    this.invalidFilesInfo.push({
      "Title": file.name,
      // "Uploaded By": '12',
      "Status": 'Failed',
      "Error": errorInfo
    });
  }

  public resetCount() {
    this.setState({
      successCount: 0,
      errorCount: 0
    });
    this.validFilesInfo = [];
    this.invalidFilesInfo = [];
  }

  public callback() {
    alert("hi");
  }
}
