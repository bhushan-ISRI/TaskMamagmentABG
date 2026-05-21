import * as React from "react";
import { useEffect, useState } from "react";
import { spfi, SPFx } from "@pnp/sp";

import {
  TextField,
  Dropdown,
  IDropdownOption,
  DatePicker,
  PrimaryButton,
  DefaultButton,
  Label
} from "@fluentui/react";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import { useHistory } from "react-router-dom";

export interface ITaskEditFormProps {
  itemId: number;
  siteUrl: string;
}

export default function TaskEditForm(props: ITaskManagmentAbgProps) {
    const History = useHistory();
  //const { itemId, siteUrl } = props;
 const itemId =
        getHashParam("ItemId") ||
        getHashParam("TaskActionID");

         function getHashParam(name: string) {
        const h = window.location.hash || "";
        const m = new RegExp(name + "=([^&#/]*)").exec(h);
        return m ? decodeURIComponent(m[1]) : "";
    }
  const [loading, setLoading] = useState(true);

  //============================
  // STATES
  //============================
  const [actType, setActType] = useState("");
  const [actionSubType, setActionSubType] = useState("");
  const [particulars, setParticulars] = useState("");
  const [actionDesc, setActionDesc] = useState("");
  const [relatedStd, setRelatedStd] = useState("");
  const [typeOfAct, setTypeOfAct] = useState("");
  const [priority, setPriority] = useState("");
  const [taskDesc, setTaskDesc] = useState("");
  const [assignedBy, setAssignedBy] = useState("");
  const [targetDate, setTargetDate] = useState<Date>();
  const [timelineDate, setTimelineDate] = useState<Date>();
  const [estimateDate, setEstimateDate] = useState<Date>();
  const [revisedTargetDate, setRevisedTargetDate] = useState<Date>();
  const [reason, setReason] = useState("");

  const [status, setStatus] = useState("");
  const [capa, setCapa] = useState("");

  const [startDate, setStartDate] = useState<Date>();
  const [endDate, setEndDate] = useState<Date>();

  const [actionTaken, setActionTaken] = useState("");
  const [attachments, setAttachments] = useState<FileList | null>(null);

  const [taskOwnerStatus, setTaskOwnerStatus] = useState("");
  const [actMasterStatus, setActMasterStatus] = useState("");

  const [actOwnerCount, setActOwnerCount] = useState(0);
  const [actMasterCount, setActMasterCount] = useState(0);
const [existingAttachments, setExistingAttachments] = useState<any[]>([]);

function getSp(props: ITaskManagmentAbgProps) {
  return spfi().using(SPFx(props.context));
}
  const CAPA_OPTIONS: IDropdownOption[] = [
    { key: "Corrective Action", text: "Corrective Action" },
    { key: "Preventive Action", text: "Preventive Action" }
  ];

  const STATUS_OPTIONS: IDropdownOption[] = [
    { key: "Pending", text: "Pending" },
    { key: "Completed", text: "Completed" },
    { key: "Rework", text: "Rework" }
  ];

  //===========================================
  // LOAD ITEM DATA
  //===========================================
  const loadItem = async () => {
     const sp = getSp(props);
    try {
    //   sp.setup({ sp: { baseUrl: props.context.pageContext.web.absoluteUrl } });

      const item: any = await sp.web.lists
        .getByTitle("GenericTasks")
        .items.getById(Number(itemId))
        .expand(
          "ActionType",
          "RelatedStandard",
          "ActionSubType",
          "TypeOfAction",
          "Author",
          "AttachmentFiles"
        )
        .select("*","ActionType/ActionType","ParticularsAndDetails","RelatedStandard/Standard","TargetDate","ActionSubType/ActionSubType","ActionDescription","TypeOfAction/TypeOfAction","Priority","TaskDescription","TaskOwnerStatus", "Author/Title")();

      setActType(item.ActionType?.ActionType);
      setActionSubType(item.ActionSubType?.ActionSubType);
      setParticulars(item.ParticularsAndDetails);
      setRelatedStd(item.RelatedStandard?.Standard);
      setAssignedBy(item.Author?.Title);
      setActionDesc(item.ActionDescription);
      setTypeOfAct(item.TypeOfAction?.TypeOfAction);
      setPriority(item.Priority);
      setTaskDesc(item.TaskDescription);

      setTargetDate(item.TargetDate ? new Date(item.TargetDate) : undefined);
      setTimelineDate(item.TimelineExpectedDate ? new Date(item.TimelineExpectedDate) : undefined);
      setEstimateDate(item.EstimateDate ? new Date(item.EstimateDate) : undefined);
      setRevisedTargetDate(item.RevisedTargetDate ? new Date(item.RevisedTargetDate) : undefined);

      setTaskOwnerStatus(item.TaskOwnerStatus);
      setActMasterStatus(item.ActionMasterStatus);

      setStartDate(item.StartDate ? new Date(item.StartDate) : undefined);
      setEndDate(item.EndDate ? new Date(item.EndDate) : undefined);

      setActionTaken(item.ActionTaken);
      setActOwnerCount(item.ActOwnerStsCount || 0);
      setActMasterCount(item.ActMstrStsCount || 0);

      setStatus(item.TaskOwnerStatus);
      setCapa(item.CAPA);
setExistingAttachments(item.AttachmentFiles || []);
      setLoading(false);
    } catch (err) {
      console.error("Error loading item", err);
    }
  };

  useEffect(() => {
    loadItem();
  }, []);

  //===========================================
  // SAVE FORM
  //===========================================
  const saveForm = async () => {
    if (!status) return alert("Please select Status");
    if (!capa) return alert("Please select CAPA");
    if (!startDate) return alert("Please select Start Date");
    if (!actionTaken) return alert("Please provide Action Taken");

    if (status === "Completed" && !endDate)
      return alert("Please provide End Date");

    // Validate Start <= End
    if (endDate && startDate > endDate)
      return alert("End Date cannot be before Start Date");

    const updateBody: any = {
      ActionTaken: actionTaken,
      StartDate: startDate,
      EndDate: endDate,
      CAPA: capa,
      TaskOwnerStatus: status,
      ActionOwnerStatus: status === "Completed" ? "Assigned" : taskOwnerStatus,
    //   ActOwnerStsCount: actOwnerCount,
    //   ActMstrStsCount: actMasterCount,
      EstimateDate: estimateDate,
      RevisedTargetDate: revisedTargetDate,
      ReasonforRevision: reason
    };
     const sp = getSp(props);

    try {
      await sp.web.lists
        .getByTitle("GenericTasks")
        .items.getById(Number(itemId))
        .update(updateBody);

      // Upload attachments
      if (attachments) {
        for (let i = 0; i < attachments.length; i++) {
          await sp.web.lists
            .getByTitle("GenericTasks")
            .items.getById(Number(itemId))
            .attachmentFiles.add(attachments[i].name, attachments[i]);
        }
      }

      alert("Task updated successfully!");
       History.goBack();
    //   location.href = "/sites/TrainingManagement/TRC/ApplicationPages/ABG/TaskManagement/DataTable/TaskDashBoard.aspx";

    } catch (err) {
      console.error(err);
      alert("Error saving data");
    }
  };

  if (loading) return <div>Loading...</div>;

  //===========================================
  // JSX FORM UI
  //===========================================
  return (
  <div style={{ padding: "20px", background: "#f5f5f7" }}>

    {/* Page Title */}
    <div style={{ fontSize: "26px", fontWeight: 600, marginBottom: 20 }}>
      Edit Task
    </div>

    {/* Card 1: Basic Information */}
    <div style={{
      background: "white",
      padding: "20px",
      borderRadius: "8px",
      boxShadow: "0 2px 6px rgba(0,0,0,0.1)",
      marginBottom: 20
    }}>
      <div style={{ fontSize: "18px", fontWeight: 600, marginBottom: 15 }}>
        Basic Details
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "20px" }}>
        <Label>Action Type: <b>{actType}</b></Label>
        <Label>Action Sub Type: <b>{actionSubType}</b></Label>

        <Label>Particulars: <b>{particulars}</b></Label>
        <Label>Assigned By: <b>{assignedBy}</b></Label>

        <Label>Related Standard: <b>{relatedStd}</b></Label>
        <Label>Priority: <b>{priority}</b></Label>

        <Label>Task Description:</Label>
        <div style={{ maxHeight: "60px", overflowY: "auto", padding: 5, border: "1px solid #ddd", borderRadius: 4 }}>
          {taskDesc}
        </div>
      </div>
    </div>

    {/* Card 2: Dates */}
    <div style={{
      background: "white",
      padding: "20px",
      borderRadius: "8px",
      boxShadow: "0 2px 6px rgba(0,0,0,0.1)",
      marginBottom: 20
    }}>
      <div style={{ fontSize: "18px", fontWeight: 600, marginBottom: 15 }}>
        Dates & Timeline
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "20px" }}>
        <DatePicker
          label="Start Date *"
          value={startDate}
          onSelectDate={setStartDate}
        />

        {status === "Completed" && (
          <DatePicker
            label="End Date *"
            value={endDate}
            onSelectDate={setEndDate}
          />
        )}

        <DatePicker
          label="Estimate Date"
          value={estimateDate}
          onSelectDate={setEstimateDate}
        />

        <DatePicker
          label="Revised Target Date"
          value={revisedTargetDate}
          onSelectDate={setRevisedTargetDate}
        />

        <TextField
          label="Reason for Revision"
          multiline
          value={reason}
          onChange={(e, v) => setReason(v)}
        />
      </div>
    </div>

    {/* Card 3: Status */}
    <div style={{
      background: "white",
      padding: "20px",
      borderRadius: "8px",
      boxShadow: "0 2px 6px rgba(0,0,0,0.1)",
      marginBottom: 20
    }}>
      <div style={{ fontSize: "18px", fontWeight: 600, marginBottom: 15 }}>
        Status & Progress
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "20px" }}>
        <Dropdown
          label="Task Status *"
          selectedKey={status}
          options={[
            { key: "Pending", text: "Pending" },
            { key: "Completed", text: "Completed" },
            { key: "Rework", text: "Rework" }
          ]}
          onChange={(e, opt) => setStatus(opt.key.toString())}
        />

        <Dropdown
          label="CAPA *"
          selectedKey={capa}
          options={[
            { key: "Corrective Action", text: "Corrective Action" },
            { key: "Preventive Action", text: "Preventive Action" }
          ]}
          onChange={(e, opt) => setCapa(opt.key.toString())}
        />

        <TextField
          label="Action Taken *"
          multiline
          value={actionTaken}
          onChange={(e, v) => setActionTaken(v)}
        />
      </div>
    </div>

    {/* Card 4: Attachments */}
   <div style={{
  background: "white",
  padding: "20px",
  borderRadius: "8px",
  boxShadow: "0 2px 6px rgba(0,0,0,0.1)",
  marginBottom: 20
}}>
  <div style={{ fontSize: "18px", fontWeight: 600, marginBottom: 15 }}>
    Attachments
  </div>

  <div style={{ marginBottom: 10 }}>
    <Label>Existing Attachments:</Label>
    <ul style={{ paddingLeft: 20, color: "#0078d4" }}>
      {existingAttachments?.map((file, i) => (
        <li key={i}>
          <a href={file.ServerRelativeUrl} target="_blank">{file.FileName}</a>
        </li>
      ))}
    </ul>
  </div>

  <input
    type="file"
    multiple
    onChange={(e) => setAttachments(e.target.files)}
    style={{
      padding: "10px",
      border: "1px dashed #ccc",
      borderRadius: "6px",
      width: "100%"
    }}
  />
</div>


    {/* Footer Buttons */}
    <div style={{
      position: "sticky",
      bottom: 0,
      background: "white",
      padding: "15px 0",
      marginTop: 20,
      display: "flex",
      justifyContent: "flex-end",
      gap: "10px",
      borderTop: "1px solid #ddd"
    }}>
      <DefaultButton
        text="Cancel"
        onClick={() =>
          window.location.href = "/sites/TrainingManagement/TRC/ApplicationPages/ABG/TaskManagement/DataTable/TaskDashBoard.aspx"
        }
      />
      <PrimaryButton
        text="Save Changes"
        onClick={saveForm}
        styles={{ root: { fontWeight: 600, padding: "10px 22px" } }}
      />
    </div>
  </div>
);

}
