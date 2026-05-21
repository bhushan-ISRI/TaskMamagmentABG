import * as React from "react";
import { useState, useEffect } from "react";
import {
  PeoplePicker,
  PrincipalType,
} from "@pnp/spfx-controls-react/lib/PeoplePicker";
import {
  TextField,
  Dropdown,
  IDropdownOption,
  PrimaryButton,
  DefaultButton,
} from "@fluentui/react";

import Swal from "sweetalert2";

import type { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import "../../scss/AddAction.scss";
import { useHistory } from "react-router-dom";
import SPCRUDOPS from "../../../services/dal/spcrudops";

export default function AddAction(props: ITaskManagmentAbgProps) {
  const history = useHistory();
  const [actionTypeOptions, setActionTypeOptions] = useState<IDropdownOption[]>(
    [],
  );
  const [actionSubTypeOptions, setActionSubTypeOptions] = useState<
    IDropdownOption[]
  >([]);
  const [relatedStandardOptions, setRelatedStandardOptions] = useState<
    IDropdownOption[]
  >([]);
  const [typeOfActionOptions, setTypeOfActionOptions] = useState<
    IDropdownOption[]
  >([]);

  const [actionMasterComments, setActionMasterComments] = useState("");
  const [actionOwnerName, setActionOwnerName] = useState("");

  const [actionType, setActionType] = useState<number | undefined>();
  const [actionSubType, setActionSubType] = useState<number | undefined>();
  const [relatedStandard, setRelatedStandard] = useState<number | undefined>();
  const [typeOfAction, setTypeOfAction] = useState<number | undefined>();
  const [actionOwner, setActionOwner] = useState<number | undefined>();

  const [particulars, setParticulars] = useState("");
  const [actionDescription, setActionDescription] = useState("");

  const [loading, setLoading] = useState(false);

  useEffect(() => {
    loadLookupData();
  }, []);

  const loadLookupData = async () => {
    try {
      const spCrud = await SPCRUDOPS();

      const actionTypeData = await spCrud.getListData(
        "ActionTypeMaster",
        "Id,ActionType",
        props,
      );

      setActionTypeOptions(
        actionTypeData.map((item: any) => ({
          key: item.Id,
          text: item.ActionType,
        })),
      );

      const actionSubTypeData = await spCrud.getListData(
        "ActionSubTypeMaster",
        "Id,ActionSubType",
        props,
      );

      setActionSubTypeOptions(
        actionSubTypeData.map((item: any) => ({
          key: item.Id,
          text: item.ActionSubType,
        })),
      );

      const relatedStandardData = await spCrud.getListData(
        "TaskStandardMaster",
        "Id,Standard",
        props,
      );

      setRelatedStandardOptions(
        relatedStandardData.map((item: any) => ({
          key: item.Id,
          text: item.Standard,
        })),
      );

      const typeOfActionData = await spCrud.getListData(
        "TypeOfActionMaster",
        "Id,TypeOfAction",
        props,
      );

      setTypeOfActionOptions(
        typeOfActionData.map((item: any) => ({
          key: item.Id,
          text: item.TypeOfAction,
        })),
      );
    } catch (error) {
      console.error(error);
    }
  };

  const showError = (message: string) => {
    Swal.fire({
      icon: "warning",
      title: "Validation",
      text: message,
      confirmButtonColor: "#c62828",
    });
  };

  const handleSave = async () => {
    if (!actionType) return showError("Please select Action Type");

    if (!actionSubType) return showError("Please select Action Subtype");

    if (!particulars.trim())
      return showError("Please enter Particulars & Details");

    if (!actionDescription.trim())
      return showError("Please enter Action Description");

    if (!actionMasterComments.trim())
      return showError("Please enter Action Master Comments");

    if (!relatedStandard) return showError("Please select Related Standard");

    if (!typeOfAction) return showError("Please select Type Of Action");

    try {
      setLoading(true);

      const spCrud = await SPCRUDOPS();

      const payload = {
        ActionTypeId: actionType,
        ActionSubTypeId: actionSubType,
        RelatedStandardId: relatedStandard,
        TypeOfActionId: typeOfAction,
        ActionOwnerId: actionOwner,

        ParticularsAndDetails: particulars,
        ActionDescription: actionDescription,
        ActionMasterComments: actionMasterComments,

        ActionMasterStatus: "Not Released",
        ActionMasterId: props.context.pageContext.legacyPageContext.userId,
      };

      await spCrud.insertData("GenericActions", payload, props);

      await Swal.fire({
        icon: "success",
        title: "Success",
        text: "Action Added Successfully",
        confirmButtonColor: "#c62828",
      });

      history.push("/ActionMaster");
    } catch (error) {
      console.error(error);

      Swal.fire({
        icon: "error",
        title: "Error",
        text: "Error while saving data",
        confirmButtonColor: "#c62828",
      });
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="dashboardWrapper">
      {/* TOP HEADER (REDUCED HEIGHT) */}
      <div className="topBanner">
        <h1>Add Action</h1>
      </div>

      {/* FORM CARD */}
      <div className="formCard">
        {/* GRID FIELDS */}
        <div className="formGrid">
          <div className="fieldCard">
            <Dropdown
              label="Action Type"
              placeholder="Select Action Type"
              selectedKey={actionType}
              options={actionTypeOptions}
              onChange={(e, option) => setActionType(option?.key as number)}
            />
          </div>

          <div className="fieldCard">
            <Dropdown
              label="Action Subtype"
              placeholder="Select Action Subtype"
              selectedKey={actionSubType}
              options={actionSubTypeOptions}
              onChange={(e, option) => setActionSubType(option?.key as number)}
            />
          </div>

          <div className="fieldCard">
            <Dropdown
              label="Related Standard"
              placeholder="Select Related Standard"
              selectedKey={relatedStandard}
              options={relatedStandardOptions}
              onChange={(e, option) =>
                setRelatedStandard(option?.key as number)
              }
            />
          </div>

          <div className="fieldCard">
            <Dropdown
              label="Type Of Action"
              placeholder="Select Type Of Action"
              selectedKey={typeOfAction}
              options={typeOfActionOptions}
              onChange={(e, option) => setTypeOfAction(option?.key as number)}
            />
          </div>

          <div className="fieldCard">
            <label className="ms-Label">Action Owner</label>

            <PeoplePicker
              context={props.context as any}
              webAbsoluteUrl={
                props.currentSPContext.pageContext.web.absoluteUrl
              }
              personSelectionLimit={1}
              showtooltip={true}
              required={true}
              disabled={false}
              ensureUser={true}
              principalTypes={[PrincipalType.User]}
              onChange={(items: any[]) => {
                if (items.length > 0) {
                  setActionOwner(items[0].id);
                  setActionOwnerName(items[0].text);
                } else {
                  setActionOwner(undefined);
                  setActionOwnerName("");
                }
              }}
            />
          </div>
        </div>

        {/* TEXTAREAS */}
        <div className="twoColumnSection">
          <div className="fieldCard">
            <TextField
              label="Particulars & Details"
              multiline
              rows={6}
              value={particulars}
              onChange={(e, value) => setParticulars(value || "")}
            />
          </div>

          <div className="fieldCard">
            <TextField
              label="Action Description"
              multiline
              rows={6}
              value={actionDescription}
              onChange={(e, value) => setActionDescription(value || "")}
            />
          </div>
        </div>

        {/* FULL WIDTH */}
        <div className="fullWidthSection">
          <div className="fieldCard">
            <TextField
              label="Action Master Comments"
              multiline
              rows={5}
              value={actionMasterComments}
              onChange={(e, value) => setActionMasterComments(value || "")}
            />
          </div>
        </div>

        {/* FOOTER */}
        <div className="footerActions">
          <DefaultButton
            text="Cancel"
            onClick={() => history.push("/ActionMaster")}
          />

          <PrimaryButton
            text={loading ? "Saving..." : "Save Action"}
            disabled={loading}
            onClick={handleSave}
          />
        </div>
      </div>
    </div>
  );
}
