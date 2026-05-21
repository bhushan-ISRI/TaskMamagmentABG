import { spfi, SPFx } from "@pnp/sp/presets/all";
import { ITaskManagmentAbgProps } from "../../components/ITaskManagmentAbgProps";
import SPCRUDOPS from "../dal/spcrudops";
import FinancialYearMaster from "../interface/FinancialYearMaster";
import { IactSubType } from "../interface/IactSubType";
import { IactTypeMaster } from "../interface/Iacttype";
import StandardMaster from "../interface/ItaskStandardMaster";
import ITypeOfAction from "../interface/TypeOfAction";
import IgenericAction from "../interface/IgenericData";
import { IGenericTask } from "../interface/IgenericTaskdata";

export default function actSubTypeMaster() {

    const spcrudops = SPCRUDOPS();

    const getAllIDocumentTypes = async (
        columnsToRetrieve: string,
        columnsToExpand: string,
        filters: string,
        orderby: { column: string; isAscending: boolean },
        top: number,
        props: ITaskManagmentAbgProps
    ): Promise<IactSubType[]> => {

        const results: any[] = await (await spcrudops).getData(
            "ActionSubTypeMaster",
            columnsToRetrieve,
            columnsToExpand,   // ✅ correct order
            filters,           // ✅ correct order
            orderby,
            props
        );

        const sortedResults = results.sort((a, b) =>
            (a.ActionSubType || "").localeCompare(b.ActionSubType || "")
        );

        const map = new Map<string, boolean>();
        const uniqueCollection: IactSubType[] = [];

        for (const item of sortedResults) {
            if (!map.has(item.ActionSubType)) {
                map.set(item.ActionSubType, true);
                uniqueCollection.push({
                    Id: item.Id,
                    ActionSubType: item.ActionSubType
                });
            }
        }

        return uniqueCollection;
    };


    const getAllActionType = async (
        columnsToRetrieve: string,
        columnsToExpand: string,
        filters: string,
        orderby: { column: string; isAscending: boolean },
        top: number,
        props: ITaskManagmentAbgProps
    ): Promise<IactTypeMaster[]> => {

        const results: any[] = await (await spcrudops).getData(
            "ActionTypeMaster",
            columnsToRetrieve,
            columnsToExpand,   // ✅ correct order
            filters,           // ✅ correct order
            orderby,
            props
        );

        const sortedResults = results.sort((a, b) =>
            (a.ActionType || "").localeCompare(b.ActionType || "")
        );

        const map = new Map<string, boolean>();
        const uniqueCollection: IactTypeMaster[] = [];

        for (const item of sortedResults) {

            if (!map.has(item.ActionType)) {   // ✅ FIXED FIELD
                map.set(item.ActionType, true);
                uniqueCollection.push({
                    Id: item.Id,
                    ActionType: item.ActionType
                });
            }
        }

        return uniqueCollection;
    };

    const getTaskStandardMaster = async (
        columnsToRetrieve: string,
        columnsToExpand: string,
        filters: string,
        orderby: { column: string; isAscending: boolean },
        top: number,
        props: ITaskManagmentAbgProps
    ): Promise<StandardMaster[]> => {
        const results: any[] = await (await spcrudops).getData(
            "TaskStandardMaster",
            columnsToRetrieve,
            columnsToExpand,   // ✅ correct order
            filters,           // ✅ correct order
            orderby,
            props
        );

        const sortedResults = results.sort((a, b) =>
            (a.Standard || "").localeCompare(b.Standard || "")
        );

        const map = new Map<string, boolean>();
        const uniqueCollection: StandardMaster[] = [];

        for (const item of sortedResults) {

            if (!map.has(item.Standard)) {   // ✅ FIXED FIELD
                map.set(item.Standard, true);
                uniqueCollection.push({
                    Id: item.Id,
                    Standard: item.Standard
                });
            }
        }

        return uniqueCollection;
    }
    const getTypeofAction = async (
        columnsToRetrieve: string,
        columnsToExpand: string,
        filters: string,
        orderby: { column: string; isAscending: boolean },
        top: number,
        props: ITaskManagmentAbgProps
    ): Promise<ITypeOfAction[]> => {
        const results: any[] = await (await spcrudops).getData(
            "TypeOfActionMaster",
            columnsToRetrieve,
            columnsToExpand,   // ✅ correct order
            filters,           // ✅ correct order
            orderby,
            props
        );

        const sortedResults = results.sort((a, b) =>
            (a.TypeOfAction || "").localeCompare(b.TypeOfAction || "")
        );

        const map = new Map<string, boolean>();
        const uniqueCollection: ITypeOfAction[] = [];

        for (const item of sortedResults) {

            if (!map.has(item.TypeOfAction)) {   // ✅ FIXED FIELD
                map.set(item.TypeOfAction, true);
                uniqueCollection.push({
                    Id: item.Id,
                    TypeOfAction: item.TypeOfAction
                });
            }
        }

        return uniqueCollection;
    }
    const getFinancialYearMaster = async (
        columnsToRetrieve: string,
        columnsToExpand: string,
        filters: string,
        orderby: { column: string; isAscending: boolean },
        top: number,
        props: ITaskManagmentAbgProps
    ): Promise<FinancialYearMaster[]> => {
        const results: any[] = await (await spcrudops).getData(
            "FinancialYearMaster",
            columnsToRetrieve,
            columnsToExpand,   // ✅ correct order
            filters,           // ✅ correct order
            orderby,
            props
        );

        const sortedResults = results.sort((a, b) =>
            (a.FinancialYear || "").localeCompare(b.FinancialYear || "")
        );

        const map = new Map<string, boolean>();
        const uniqueCollection: FinancialYearMaster[] = [];

        for (const item of sortedResults) {

            if (!map.has(item.FinancialYear)) {   // ✅ FIXED FIELD
                map.set(item.FinancialYear, true);
                uniqueCollection.push({
                    Id: item.Id,
                    FinancialYear: item.FinancialYear
                });
            }
        }

        return uniqueCollection;
    }
    const getUserInfo = async (props: ITaskManagmentAbgProps) => {
        const sp = spfi().using(SPFx(props.context));

        const users = await sp.web.siteUsers();

        console.log(users);
        return users;
    }
    const getGenericActions = async (
        columnsToRetrieve: string,
        columnsToExpand: string,
        filters: string,
        orderby: { column: string; isAscending: boolean },
        top: number,
        props: ITaskManagmentAbgProps
    ): Promise<IgenericAction[]> => {
        const results: any[] = await (await spcrudops).getData(
            "GenericActions",
            columnsToRetrieve,
            columnsToExpand,   // ✅ correct order
            filters,           // ✅ correct order
            orderby,
            props
        );

        // const sortedResults = results.sort((a, b) =>
        //     (a.Id || "").localeCompare(b.Id || "")
        // );

        const map = new Map<string, boolean>();
        const uniqueCollection: IgenericAction[] = [];

        for (const item of results) {

            if (!map.has(item.Id)) {   // ✅ FIXED FIELD
                map.set(item.Id, true);
                uniqueCollection.push({
                    Id: item.Id,
                    Title: item.Title,
                    Priority: item.Priority,
                    EndDate: item.EndDate,
                    Comments: item.Comments,
                    AssignedDate: item.AssignedDate,
                    Delayed: item.Delayed,
                    AssigneeComments: item.AssigneeComments,
                    StartDate: item.StartDate,
                    PreventiveAction: item.PreventiveAction,
                    TargetDate: item.TargetDate,
                    TaskDescription: item.TaskDescription,
                    AssignedBy: item.AssignedBy,

                    // Lookup fields
                    TaskOwner: item.TaskOwner,
                    ActionOwner: item.ActionOwner,

                    ActionDescription: item.ActionDescription,
                    ActionMaster: item.ActionMaster,
                    ActionMasterStatus: item.ActionMasterStatus,
                    ActionOwnerStatus: item.ActionOwnerStatus,
                    TaskOwnerStatus: item.TaskOwnerStatus,

                    // Hyperlink fields
                    Document: item.Document,
                    CopyGenericcActionToTask: item.CopyGenericcActionToTask,
                    Action_x0020_Master_x0020_Releas: item.Action_x0020_Master_x0020_Releas,

                    // Audience Targeting
                    Target_x0020_Audiences: item.Target_x0020_Audiences,

                    // Lookup fields (custom lists)
                    ActionType: item.ActionType,
                    ActionSubType: item.ActionSubType,
                    RelatedStandard: item.RelatedStandard,
                    TypeOfAction: item.TypeOfAction,

                    // Financial year & assessment year lookup
                    FinancialYear: item.FinancialYear,
                    AssessmentYear: item.AssessmentYear,

                    ParticularsAndDetails: item.ParticularsAndDetails,
                    ActionMasterComments: item.ActionMasterComments,
                    TaskCreated: item.TaskCreated,

                    SrNo: item.SrNo,

                    ActionUnit: item.ActionUnit,
                    EstimateDate: item.EstimateDate,
                    NoOfRevision: item.NoOfRevision,
                    ReasonforRevision: item.ReasonforRevision,
                    TimelineExpectedDate: item.TimelineExpectedDate,
                    RevisedTargetDate: item.RevisedTargetDate,
                });
            }
        }

        return uniqueCollection;
    }
    const createGenericAction = async (
        item: any,
        props: ITaskManagmentAbgProps
    ) => {
        const sp = await spcrudops;
        return await sp.insertData("GenericActions", item, props);
    };
    const updateGenericAction = async (
        id: number,
        status: string,
        props: ITaskManagmentAbgProps) => {
        const sp = await spcrudops;
        return await sp.updateData("GenericActions", id, { ActionMasterStatus: status }, props);
    }
    const getGenericTasks = async (
        columnsToRetrieve: string,
        columnsToExpand: string,
        filters: string,
        orderby: { column: string; isAscending: boolean },
        top: number,
        props: ITaskManagmentAbgProps
    ): Promise<IGenericTask[]> => {
        const results: any[] = await (await spcrudops).getData(
            "GenericTasks",
            columnsToRetrieve,
            columnsToExpand,   // ✅ correct order
            filters,           // ✅ correct order
            orderby,
            props
        );

        const map = new Map<string, boolean>();
        const uniqueCollection: IGenericTask[] = [];

        for (const item of results) {

            if (!map.has(item.Id)) {   // ✅ FIXED FIELD
                map.set(item.Id, true);
                uniqueCollection.push({
                    // Basic fields
                    Id: item.Id,
                    Title: item.Title,
                    Priority: item.Priority,
                    Comments: item.Comments,
                    Created: item.Created,
                    Modified: item.Modified,

                    // Dates
                    StartDate: item.StartDate,
                    EndDate: item.EndDate,
                    AssignedDate: item.AssignedDate,
                    TargetDate: item.TargetDate,
                    EstimateDate: item.EstimateDate,
                    RevisedTargetDate: item.RevisedTargetDate,
                    TimelineExpectedDate: item.TimelineExpectedDate,

                    // Status / Flags
                    Delayed: item.Delayed,
                    TaskOwnerStatus: item.TaskOwnerStatus,
                    ActionOwnerStatus: item.ActionOwnerStatus,
                    ActionMasterStatus: item.ActionMasterStatus,
                    TaskOwnerFlag: item.TaskOwnerFlag,
                    ActionMsterFlg: item.ActionMsterFlg,
                    ActionOwnerFlg: item.ActionOwnerFlg,

                    // Action fields
                    ActionDescription: item.ActionDescription,
                    ActionID: item.ActionID,
                    ActionMaster: item.ActionMaster,
                    ActionMasterComments: item.ActionMasterComments,
                    ActionOwnerAssignedTaskMailtoTaskOwner: item["ActionOwner Assigned Task Mail to Task Owner"],
                    ActionOwnerComments: item.ActionOwnerComments,
                    ActionSubType: item.ActionSubType,
                    ActionTaken: item.ActionTaken,
                    ActionType: item.ActionType,
                    ActionUnit: item.ActionUnit,

                    // Counts
                    ActMasterStsCount: item.ActMasterStsCount,
                    ActOwnerStsCount: item.ActOwnerStsCount,

                    // Lookup users
                    TaskOwner: item.TaskOwner,
                    ActionOwner: item.ActionOwner,
                    AssignedBy: item.AssignedBy,
                    AssigneeComments: item.AssigneeComments,

                    // Document, CAPA, Emails
                    Document: item.Document,
                    EMailSent: item.EMailSent,
                    CAPA: item.CAPA,

                    // Lookup fields (custom lists)
                    RelatedStandard: item.RelatedStandard,
                    TypeOfAction: item.TypeOfAction,
                    FinancialYear: item.FinancialYear,

                    // Text fields
                    ParticularsAndDetails: item.ParticularsAndDetails,
                    PreventiveAction: item.PreventiveAction,
                    ReasonforRevision: item.ReasonforRevision,
                    TaskDescription: item.TaskDescription,

                    // Numbers
                    SrNo: item.SrNo,
                    TotalRevision: item.TotalRevision,
                    AttachmentFiles:item.AttachmentFiles
                });


            }
        }

        return uniqueCollection;
    }
     const updateGenericTask= async (
        id: number,
        status: string,
        TaskStatus:string,
        props: ITaskManagmentAbgProps) => {
        const sp = await spcrudops;
        return await sp.updateData("GenericTasks", id, { ActionMasterStatus: status,TaskOwnerStatus:TaskStatus }, props);
    }
    return {
        getAllIDocumentTypes,
        getAllActionType,
        getTaskStandardMaster,
        getTypeofAction,
        getFinancialYearMaster,
        getUserInfo,
        getGenericActions,
        createGenericAction,
        updateGenericAction,
        getGenericTasks,
        updateGenericTask
    };
}
