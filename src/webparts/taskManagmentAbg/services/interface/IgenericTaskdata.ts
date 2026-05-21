export interface IGenericTask {
    Id:number;
    ActionDescription: string;
    ActionID: number;
    ActionMaster: any;
    ActionMasterComments: string;
    ActionMasterStatus: string;
    ActionMsterFlg: string;
    ActionOwner: any;
    ActionOwnerAssignedTaskMailtoTaskOwner: string;
    ActionOwnerComments: string;
    ActionOwnerFlg: string;
    ActionOwnerStatus: string;
    ActionSubType: any;
    ActionTaken: string;
    ActionType: any;
    ActionUnit: string;

    ActMasterStsCount: number;
    ActOwnerStsCount: number;

    AssignedBy: string;
    AssignedDate: string;
    AssigneeComments: string;

    CAPA: string;
    Comments: string;
    Created: string;
    Delayed: string;
    Document: any;
    EMailSent: string;
    EndDate: string;
    EstimateDate: string;
    FinancialYear: any;
    Modified: string;

    ParticularsAndDetails: string;
    PreventiveAction: string;
    Priority: string;
    ReasonforRevision: string;
    RelatedStandard: any;
    RevisedTargetDate: string;

    SrNo: number;
    StartDate: string;
    TargetDate: string;
    TaskDescription: string;
    TaskOwner: any;
    TaskOwnerFlag: string;
    TaskOwnerStatus: string;
    TimelineExpectedDate: string;

    Title: string;
    TotalRevision: number;

    TypeOfAction: any;
    AttachmentFiles:any;
}
