import FinancialYearMaster from "./FinancialYearMaster";
import { IactSubType } from "./IactSubType";
import { IactTypeMaster } from "./Iacttype";
import StandardMaster from "./ItaskStandardMaster";
import ITypeOfAction from "./TypeOfAction";

    export interface ISPUserLookup {
    Id: number;
    Title: string;
    EMail?: string;
}
export interface IHyperlinkField {
    Url: string;
    Description?: string;
}
export interface IAudienceField {
    results: string[];     // stores loginNames of users/groups
}
    export default interface IgenericAction{
        Id:number;
        Title:string;
        Priority:any;
        EndDate:string;
        Comments:any;
        AssignedDate:any;
        Delayed:any;
        AssigneeComments:any;
        StartDate:any;
        PreventiveAction:any;
        TargetDate:any;
        TaskDescription:any;
        AssignedBy:any;
        TaskOwner?:ISPUserLookup;
        ActionOwner?:ISPUserLookup;
        ActionDescription:any;
        ActionMaster?:ISPUserLookup;
        ActionMasterStatus?:any;
        ActionOwnerStatus:any;
        TaskOwnerStatus:any;
        Document?:IHyperlinkField;
        Target_x0020_Audiences?:IAudienceField;
        ActionType:IactTypeMaster;
        ActionSubType:IactSubType;
        ParticularsAndDetails:any;
        RelatedStandard:StandardMaster;
        TypeOfAction:ITypeOfAction;
        FinancialYear:FinancialYearMaster;
        CopyGenericcActionToTask?:IHyperlinkField;
        ActionMasterComments:any;
        TaskCreated:any;
        SrNo:number;
        Action_x0020_Master_x0020_Releas:IHyperlinkField;
        ActionUnit:any;
        EstimateDate:any;
        NoOfRevision:any;
        ReasonforRevision:any;
        TimelineExpectedDate:any;
        RevisedTargetDate?:any;
        AssessmentYear:FinancialYearMaster;

    }