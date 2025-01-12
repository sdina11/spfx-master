import * as React from 'react';
import styles from './LatestRaagReports.module.scss';
import { ILatestRaagReportsProps } from './ILatestRaagReportsProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { sp, Item, Web } from "@pnp/sp";
import { IGroupService } from '../../../interfaces/GlobalInterface';
import { ServiceScope } from '@microsoft/sp-core-library';
import { GlobalService } from '../../../services/GlobalService';


export interface IState{
  items: Array<any>;
}


export default class LatestRaagReports extends React.Component<ILatestRaagReportsProps, IState> {

  private _groupServiceInstance: IGroupService;
  public constructor(props: ILatestRaagReportsProps, state: {}){ 
	super(props);
	this.state = { 
	   items:[{
        desc:"",
        Url:""
      }] 
	}; 
	let serviceScope: ServiceScope = this.props.serviceScope;
    this._groupServiceInstance = serviceScope.consume(GlobalService.groupServiceKey as any) as IGroupService;
	this._groupServiceInstance.getGroups().then((data) => {
		console.log(data);
	});
  }
  public render(): React.ReactElement<ILatestRaagReportsProps> {

    return (			
			<div className={styles.raagReportsBox}>
			{this.state.items.map((item)=>	
	{
			return(
					<div>
						<div className={styles.boxHeading}>
						<span>Latest RAAG Reports</span>
										</div> 
						<div className={styles.boxContent}>
							<span>{item.desc}</span>
						</div>
						<div className={styles.boxOptions}>
							<div className={styles.downloadbtn}>
							<button>
								<span className={styles.downloadImg}>
								</span>
								<span><a href={item.Url} target="_blank">Download</a></span>
							</button>
							</div>
							<div className={styles.viewAllLink}>
							<a href="https://appdevtgs.sharepoint.com/sites/HEAR3-Dev/SitePages/viewAll-sections.aspx">View All</a>
							</div>
						</div>
					</div>
			);
	})}

</div>
		 );
   
  }
	
public componentDidMount(){ 
	let web = new Web(this.props.context.pageContext.web.absoluteUrl);
	web.lists.getByTitle("RAAG").items.select('Description0', 'FileRef', ).top(1).orderBy("Modified",false).get().then(r => {
		 console.log("Ragg Call Success");
      let desc=r[0].Description0;
	  let Url=r[0].FileRef;    
      this.setState({
        items:[{desc,Url}]
    });
    });

}
}
