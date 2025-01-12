export interface ImageSLider {
    getImages: (listName?: string) => Promise<any>;
}

export interface GroupChange {
    triggerGroupChange: (group?: string) => void;
}

export interface IGroupService {
    getGroups: () => Promise<any>;
    getUserGroup: () => Promise<any>;
    getSubCategoriesForClient: (clientId?: string, document?: string) => Promise<any>;
}

export interface AlertsService {
    getAlerts: (listName?: string) => Promise<any>;
}