import { ITaskManagmentAbgProps } from '../../components/ITaskManagmentAbgProps';
import { spfi, SPFx } from "@pnp/sp/presets/all";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/files";
import "@pnp/sp/folders";
import "@pnp/sp/profiles";
import { ConsoleListener, Logger, LogLevel } from "@pnp/logging";

export interface ISPCRUDOPS {
  getData(listName: string, columnsToRetrieve: string, columnsToExpand: string, filters: string
    , orderby: { column: string, isAscending: boolean }, props: ITaskManagmentAbgProps): Promise<any>;
  getTopData(listName: string, columnsToRetrieve: string, columnsToExpand: string, filters: string
    , orderby: { column: string, isAscending: boolean }, top: number, props: ITaskManagmentAbgProps): Promise<any>;
  getDataAnotherSiteCollection(listName: string, columnsToRetrieve: string, columnsToExpand: string, filters: string
    , orderby: { column: string, isAscending: boolean }, props: ITaskManagmentAbgProps): Promise<any>;
  insertData(listName: string, data: any, props: ITaskManagmentAbgProps): Promise<any>;
  updateData(listName: string, itemId: number, data: any, props: ITaskManagmentAbgProps): Promise<any>;
  deleteData(listName: string, itemId: number, props: ITaskManagmentAbgProps): Promise<any>;
  getListInfo(listName: string, props: ITaskManagmentAbgProps): Promise<any>;
  getListData(listName: string, columnsToRetrieve: string, props: ITaskManagmentAbgProps): Promise<any>;
  uploadFile(folderServerRelativeUrl: string, file: File, props: ITaskManagmentAbgProps): Promise<any>;
  createFolder(libraryName: string, folderName: string, props: ITaskManagmentAbgProps): Promise<any>;
  deleteFile(fileServerRelativeUrl: string, props: ITaskManagmentAbgProps): Promise<any>;
  currentProfile(props: ITaskManagmentAbgProps): Promise<any>;
  currentUser(props: ITaskManagmentAbgProps): Promise<any>;
  currentUserGroups(props: ITaskManagmentAbgProps): Promise<any>;
  parentCurrentUserGroups(props: ITaskManagmentAbgProps): Promise<any>;
  getSiteUsers(props: ITaskManagmentAbgProps): Promise<any>;
  getFolderContent(folderServerRelativeUrl: string, props: ITaskManagmentAbgProps): Promise<any>;
  createDocumentLibrary(libraryName: string, props: ITaskManagmentAbgProps): Promise<any>;
  getAllCustomLibrary(columnsToRetrieve: string, filters: string, props: ITaskManagmentAbgProps): Promise<any>;
}

function getSp(props: ITaskManagmentAbgProps) {
  return spfi().using(SPFx(props.context));
}

// Optionally subscribe logger once (do not re-subscribe on every call)
Logger.subscribe(ConsoleListener());
Logger.activeLogLevel = LogLevel.Warning; // set default, change if you need verbose

export default async function SPCRUDOPS(): Promise<ISPCRUDOPS> {
  const getData = async (
    listName: string,
    columnsToRetrieve: string,
    columnsToExpand: string,
    filters: string,
    orderby: { column: string, isAscending: boolean },
    props: ITaskManagmentAbgProps
  ) => {
    const sp = getSp(props);
    // default top 5000 — if you want to make top configurable, add param
    const q = sp.web.lists.getByTitle(listName).items.select(columnsToRetrieve);
    const q2 = columnsToExpand ? q.expand(columnsToExpand) : q;
    const q3 = filters ? q2.filter(filters) : q2;
    const q4 = (orderby && orderby.column) ? q3.orderBy(orderby.column, orderby.isAscending) : q3;
    const items: any[] = await q4.top(5000)();
    return items;
  };

  const getTopData = async (
    listName: string,
    columnsToRetrieve: string,
    columnsToExpand: string,
    filters: string,
    orderby: { column: string, isAscending: boolean },
    top: number,
    props: ITaskManagmentAbgProps
  ) => {
    const sp = getSp(props);
    let q = sp.web.lists.getByTitle(listName).items.select(columnsToRetrieve);
    if (columnsToExpand) q = q.expand(columnsToExpand);
    if (filters) q = q.filter(filters);
    if (orderby && orderby.column) q = q.orderBy(orderby.column, orderby.isAscending);
    const items: any[] = await q.top(top)();
    return items;
  };

  const getDataAnotherSiteCollection = async (
    listName: string,
    columnsToRetrieve: string,
    columnsToExpand: string,
    filters: string,
    orderby: { column: string, isAscending: boolean },
    props: ITaskManagmentAbgProps
  ) => {
    // If you need root site or different site, build spfi with that base URL + SPFx:
    const siteUrl = `${window.location.protocol}//${window.location.host}`;
    const sp = spfi(siteUrl).using(SPFx(props.context));
    let q = sp.web.lists.getByTitle(listName).items.select(columnsToRetrieve);
    if (columnsToExpand) q = q.expand(columnsToExpand);
    if (filters) q = q.filter(filters);
    if (orderby && orderby.column) q = q.orderBy(orderby.column, orderby.isAscending);
    const items: any[] = await q.top(5000)();
    return items;
  };

  const insertData = async (listName: string, data: any, props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const result = await sp.web.lists.getByTitle(listName).items.add(data);
    return result;
  };

 const updateData = async (
    listName: string,
    itemId: number,
    data: any,
    props: ITaskManagmentAbgProps
) => {
    try {
        const sp = getSp(props);

        const result = await sp.web.lists
            .getByTitle(listName)
            .items.getById(itemId)
            .update(data);

        console.log(`Item ${itemId} updated successfully`, result);

        return result;

    } catch (error) {
        console.error(`Error updating ${listName}, Item ID: ${itemId}`, error);
        throw error;
    }
};

  const deleteData = async (listName: string, itemId: number, props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const result = await sp.web.lists.getByTitle(listName).items.getById(itemId).delete();
    return result;
  };

  const getListInfo = async (listName: string, props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const list = await sp.web.lists.getByTitle(listName)();
    return list;
  };

  const getListData = async (listName: string, columnsToRetrieve: string, props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const items = await sp.web.lists.getByTitle(listName).items.select(columnsToRetrieve).top(5000)();
    return items;
  };

  const uploadFile = async (folderServerRelativeUrl: string, file: File, props: ITaskManagmentAbgProps) => {
    Logger.activeLogLevel = LogLevel.Verbose;
    const sp = getSp(props);
    const ticks = ((new Date().getTime() * 10000) + 621355968000000000);
    const fileName = `${ticks}_${file.name}`;
    const folder = await sp.web.getFolderByServerRelativePath(folderServerRelativeUrl);
    const uploadedFile = await folder.files.addUsingPath(fileName, file, { Overwrite: true });
    return uploadedFile;
  };

  const createFolder = async (libraryName: string, folderName: string, props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const folder = await sp.web.getFolderByServerRelativePath(`/${libraryName}`).addSubFolderUsingPath(folderName);
    return folder;
  };

  const deleteFile = async (fileServerRelativeUrl: string, props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    // if you want to delete file by path:
    const file = await sp.web.getFileByServerRelativePath(fileServerRelativeUrl).delete();
    return file;
  };

  const currentProfile = async (props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const profile = await sp.profiles.myProperties();
    return profile;
  };

  const currentUser = async (props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const user = await sp.web.currentUser();
    return user;
  };

  const parentCurrentUserGroups = async (props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const groups = await sp.web.currentUser.groups();
    return groups;
  };

  const currentUserGroups = async (props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const groups = await sp.web.currentUser.groups();
    return groups;
  };

  const getSiteUsers = async (props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const users = await sp.web.siteUsers();
    return users;
  };

  const getFolderContent = async (folderServerRelativeUrl: string, props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const folder = await sp.web.getFolderByServerRelativePath(folderServerRelativeUrl);
    const files = await folder.files.select("ID,Name,ServerRelativeUrl,File_x0020_Type,Modified,ListItemAllFields/ID").expand("ListItemAllFields")();
    return files;
  };

  const createDocumentLibrary = async (libraryName: string, props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const list = await sp.web.lists.add(libraryName, "Custom Library", 101, false);
    return list;
  };

  const getAllCustomLibrary = async (columnsToRetrieve: string, filters: string, props: ITaskManagmentAbgProps) => {
    const sp = getSp(props);
    const lists = await sp.web.lists.select(columnsToRetrieve).filter(filters)();
    return lists;
  };

  return {
    getData,
    getTopData,
    getDataAnotherSiteCollection,
    insertData,
    updateData,
    deleteData,
    getListInfo,
    getListData,
    uploadFile,
    createFolder,
    deleteFile,
    currentProfile,
    currentUser,
    parentCurrentUserGroups,
    currentUserGroups,
    getSiteUsers,
    getFolderContent,
    createDocumentLibrary,
    getAllCustomLibrary
  };
}
