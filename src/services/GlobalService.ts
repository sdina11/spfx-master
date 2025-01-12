import { ServiceScope, ServiceKey } from "@microsoft/sp-core-library";
import { ImageSLider, GroupChange, IGroupService, AlertsService } from '../interfaces/GlobalInterface';
import { MSGraphClient, MSGraphClientFactory } from '@microsoft/sp-http';
import { PageContext } from '@microsoft/sp-page-context';
import { sp,Web } from "@pnp/sp";
import * as pnp from '@pnp/pnpjs';
import { GroupChangeEventBus } from '../events/GlobalEventBus';
export class GlobalService implements ImageSLider, GroupChange {
    public static readonly eventServiceKey: ServiceKey<GroupChange> = ServiceKey.create<GroupChange>('event-bus:data-service', GlobalService);
    public static readonly serviceKey: ServiceKey<ImageSLider> = ServiceKey.create<ImageSLider>('carousel:data-service', GlobalService);
    public static readonly groupServiceKey: ServiceKey<IGroupService> = ServiceKey.create<IGroupService>('vrd:IListService', GlobalService);
    public static readonly alertsServiceKey: ServiceKey<AlertsService> = ServiceKey.create<AlertsService>('vrd:IListService', GlobalService);
    private _pageContext: PageContext;
    private _msGraphClientFactory: MSGraphClientFactory;
    private _baseUrl = 'https://appdevtgs.sharepoint.com/';
    private _currentWebUrl: string;
    constructor(serviceScope: ServiceScope) {
        serviceScope.whenFinished(() => {
            this._pageContext = serviceScope.consume(PageContext.serviceKey);
            this._pageContext = serviceScope.consume(PageContext.serviceKey);
            this._msGraphClientFactory = serviceScope.consume(MSGraphClientFactory.serviceKey);
            this._currentWebUrl = this._pageContext.web.absoluteUrl;
            pnp.setup({
                sp: {
                    baseUrl: this._baseUrl + this._pageContext.web.serverRelativeUrl
                }
            });
        });
    }

    public triggerGroupChange(group?: string): void {
        GroupChangeEventBus.groupChanged(group);
    }

    public getImages(listName?: string): Promise<any> {
        var images: string[] = [];
        var captions: string[] = [];
        var descriptions: string[] = [];
        return new Promise<any>((resolve: (itemId: any) => void, reject: (error: any) => void): void => {
            this.getListItems(listName)
                .then((carouselItems: any[]): void => {
                    const _currentWebUrl = this._currentWebUrl;
                    Promise.all([].map.call(carouselItems, (file) => {
                        return new Promise((submit, rejection) => {
                            const path = _currentWebUrl.split("/");
                            this.getListFileItemByID(listName, file.ID).then((result) => {
                                if (!(!result)) {
                                    submit({ data: path[0] + "//" + path[2] + result.FileRef, file: file, description: result.Description, caption: result.Caption });
                                }
                            });
                        });
                    })).then((results: any) => {
                        results.forEach(element => {
                            images.push(element.data);
                            descriptions.push(element.description);
                            captions.push(element.caption);
                        });
                        resolve({ images: images, captions: captions, descriptions: descriptions });
                    });
                });
        });
    }

    public getAlerts(listName?: string): Promise<any> {
        return new Promise<any>((resolve: (itemId: any) => void, reject: (error: any) => void): void => {
            this.getListItems(listName)
                .then((alertsItems: any[]): void => {
                    if (!(!alertsItems)) {
                        resolve(alertsItems);
                    } else {
                        resolve([]);
                    }
                });
        });
    }


    public getSubCategoriesForClient(clientId?: string, document?: string): Promise<any> {
        return new Promise<any>((resolve:(itemId:any) => void, reject:(error: any) => void): void => {
            let web = new Web(this._currentWebUrl);
            web.webs.filter(`Title eq '${encodeURIComponent(clientId)}'`).expand('Webs').get().then(w=>{
                let clientSite = w[0];
                let clientWeb = new Web(window.location.origin + clientSite.ServerRelativeUrl);
                clientWeb.folders.filter(`Name eq '${encodeURIComponent(document)}'`).expand('Folders').get().then(f=>{
                    let subCategories = f[0].Folders.filter(f => f.Name !== "Forms");
                    resolve(subCategories);
                });
            });
        });
    }

    private getListItems(listName: string): Promise<any[]> {
        return new Promise<any[]>((resolve: (itemId: any[]) => void, reject: (error: any) => void): void => {
            sp.web.lists.getByTitle(listName).items
                .getAll()
                .then((items: any[]) => {
                    if (!(!items)) {
                        if (items.length !== 0) {
                            resolve(items);
                        } else {
                            reject('');
                        }
                    } else {
                        reject(null);
                    }
                });
        });
    }

    private getListFileItemByID(listName: string, id): Promise<any> {
        return new Promise<any>((resolve: (itemId: any[]) => void, reject: (error: any) => void): void => {
            sp.web.lists.getByTitle(listName).items.getById(id).fieldValuesAsText.get().then(result => {
                if (!(!result)) {
                    resolve(result);
                } else {
                    reject(null);
                }
            });
        });
    }

    public getUserGroup(): Promise<any> {
        return new Promise<any>((resolve: (document: any) => void, reject: (error: any) => void): void => {
            if ((window as any).loadedData) {
                resolve((window as any).loadedData);
                return;
            }

            if ((window as any).loadingData) {
                window.setTimeout((): void => {
                    this.getGroups().then((res) => {
                            resolve(res);
                        });
                }, 100);
            }
            else {               
                (window as any).loadingData = true; 
                this.getUserGroups().then((res) => {
                    let loadedData;
                    loadedData = res[0];
                    (window as any).loadedData = loadedData;
                    (window as any).loadingData = false;                
                     resolve((window as any).loadedData); 
                });
                
            }
        });
    }

    public getGroups(): Promise<any> {
        return new Promise<any>((resolve: (document: any) => void, reject: (error: any) => void): void => {
            this.getUserGroups().then((res) => {
            let grp = res;
               resolve(grp);
            });
        });
    }

    private getMSGraphCLient(): Promise<any> {
        return new Promise<any>((resolve: (recentDocuments: any) => void, reject: (error: any) => void): void => {
            this._msGraphClientFactory.getClient().then((_msGraphClient: MSGraphClient) => {
                if (!(!_msGraphClient)) {
                    resolve(_msGraphClient);
                } else {
                    reject(_msGraphClient);
                }
            });
        });
    }

    private getUserGroups(): Promise<any> {
        return new Promise<any>((resolve: (recentDocuments: any) => void, reject: (error: any) => void): void => {
            this.getMSGraphCLient().then((msGraphClient) => {
                msGraphClient.api('/me/memberOf').get((error, groupObject: JSON, rawResponse?: any) => {
                    !(!groupObject['value']) ? resolve(groupObject['value']) : resolve(null);
                });
            });
        });
    }
}

