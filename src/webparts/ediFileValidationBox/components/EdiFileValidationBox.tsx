import * as React from 'react';
import styles from './EdiFileValidationBox.module.scss';
import { IEdiFileValidationBoxProps } from './IEdiFileValidationBoxProps';
import { saveAs } from 'file-saver';
export default class EdiFileValidationBox extends React.Component<IEdiFileValidationBoxProps, any> {

  constructor(props: any) {
    super(props);
    this.state = {
      show: true,
      text: null,
      response: null,
      file: null,
      showReports: false,
      reports: null,
      historyId: 1,
      historyInfo: null,
      errorInfo: null,
    };
    this.onChangeHandler = this.onChangeHandler.bind(this);
  }

  // on success push edi file to FTP location

  public render(): React.ReactElement<IEdiFileValidationBoxProps> {

    return (
      <div>
        {this.state.show ?
          <div>
            <div className={styles.orangeBox}>
              <div className={styles.ediFileIcon}></div>
              <div className={styles.orangeSeparator}></div>
              <div className={styles.orangeBoxText}>
                <a href="#" onClick={this.toggle.bind(this)}>EDI File Validation, Reports & Summary</a>
                <span>
                  {/* <a href="#" onClick={this.toggle.bind(this)}>Click here</a> to Manage EDI File */}
                </span>
              </div>
            </div>
          </div>

          :
          !this.state.showReports && this.state.errorInfo === null ?
            <div>
              <input type="file" name="file" onChange={e => this.onChangeHandler(e.target.files[0])} />
              <button onClick={this.callAppLogic.bind(this)}>Upload</button>
              <button style={{ float: "right" }} onClick={this.toggle.bind(this)}>Back</button>
              <div>
                <h5 className={styles.history_header
                }>Upload history</h5>
                <select value={this.state.historyId} onChange={this.getHistory.bind(this)}>
                  <option value="7">Last 7 days</option>
                  <option value="15">Last 15 days</option>
                  <option value="30">Last 30 days</option>
                  <option value="90">Last 90 days</option>
                </select>
                {
                  <div className={styles.table_info}>
                    <table>
                      <thead>
                        <tr>
                          <th className={styles.file_header}>File</th>
                          <th className={styles.status_header}>Status</th>
                          <th>Total</th>
                          <th>Added</th>
                          <th>Updated</th>
                          <th>Errors</th>
                        </tr>
                      </thead>
                      <tbody>
                        {
                          this.state.historyInfo != null ? this.state.historyInfo.map((val: any) => (

                            <tr>
                              <td>{val.fileName}</td>
                              <td>{val.status}</td>
                              <td>{val.total}</td>
                              <td>{val.added}</td>
                              <td>{val.updated}</td>
                              <td className={styles.error} >
                                <div onClick={this.getErrorInfo.bind(this, val.recordId)}>
                                  {val.errors}
                                </div>
                                <div>
                                  <span onClick={this.downloadEdiError.bind(this, val.recordId, val.fileName)}>Download</span>
                                </div>
                              </td>
                            </tr>
                          ))
                            : null
                        }
                      </tbody>
                    </table>
                  </div>
                }
              </div>
            </div>
            :
            this.state.errorInfo !== null ?
              <div className={styles.table_info}>
                <table>
                  <thead>
                    <tr>
                      <th>Error Message</th>
                    </tr>
                  </thead>
                  <tbody>
                    {
                      this.state.errorInfo != null ? this.state.errorInfo.map((val: any) => (

                        <tr>
                          <td>{val.errorMessage}</td>
                        </tr>
                      ))
                        : null
                    }
                  </tbody>
                </table>
              </div>
              : null
        }
      </div>
    );
  }

  public getHistory(e) {
    this.setState(
      {
        historyId: e.target.value
      }
    );
  }

  public toggle() {
    this.setState({
      show: !this.state.show
    });

    this.getHistoryInfo();
  }

  public toggleReports() {
    this.setState({
      showReports: !this.state.showReports,
      show: !this.state.show
    });
  }


  public getErrorInfo(recordId) {
    fetch(
      "http://localhost:65201/api/v1/EdxStaging/error/" + recordId,
      {
        method: "GET",
        headers: {
          'Content-Type': 'application/json',
        },
      }
    )
      .then(response => response.json())
      .then(value => {
        this.setState({
          errorInfo: value
        });
      })
      .catch(e => {
        // this.setState({
        //   errorInfo: e
        // });
        console.log(e);
      });
  }

  public onChangeHandler = (file) => {

    let fileReader = new FileReader();
    fileReader.onloadend = () => {
      this.setState({
        text: fileReader.result.toString(),
        file: file
      });
    };

    fileReader.readAsText(file);
  }

  public callAppLogic() {
    const data = this.state.text;
    fetch(
      "https://prod-10.southindia.logic.azure.com:443/workflows/17f66332bd394e7bad1c2110eadf7a38/triggers/manual/paths/invoke?api-version=2016-10-01&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=kHA3uvJhzuqtSl_C6aks6EVECmjhftD3Ck1A8Ptaxpg",
      {
        method: "POST",
        headers: {
          'Content-Type': 'text/plain',
        },
        body: data
      }
    )
      .then(response => response.json())
      .then(value => {
        this.setState({
          response: value
        });
      })
      .catch(e => {
        // this.setState({
        //   response: e
        // });
        console.log(e);
      });
  }

  public getHistoryInfo() {
    fetch(
      "http://localhost:65201/api/v1/EdxStaging/history/30",
      {
        method: "GET",
        headers: {
          'Content-Type': 'application/json',
        },
      }
    )
      .then(response => response.json())
      .then(value => {
        this.setState({
          historyInfo: value
        });
      })
      .catch(e => {
        // this.setState({
        //   historyInfo: e
        // });
        console.log(e);
      });
  }

  public downloadFile(data, file) {
    var fileName = file.split(".")[0];
    file = fileName + '.csv';
    var blob = new Blob([data], { type: 'text/csv' });
    saveAs(blob, file);
  }

  public downloadEdiError(recordId, fileName) {


    fetch(
      "http://localhost:65201/api/v1/EdxStaging/downloadEdierrorscsv/" + recordId,
      {
        method: "GET",
        headers: {
          'Content-Type': 'text/csv;charset=utf-8',
        },
      }
    )
      .then(response => response.blob())
      .then(value => {
        this.downloadFile(value, fileName);
      })
      .catch(e => {
        // this.setState({
        //   historyInfo: e
        // });
        console.log(e);
      });
  }

  public moveToFtp() {
    fetch(
      "http://localhost:65201/api/v1/EdxStaging/uploadToFtp/",
      {
        method: "POST",
        // body: this.state.file
        body: btoa(this.state.file)
      }
    )
      .then(response => response.json())
      .then(value => {
        console.log("success");
      })
      .catch(e => {
        // this.setState({
        //   response: e
        // });
        console.log(e);
      });
  }
}

