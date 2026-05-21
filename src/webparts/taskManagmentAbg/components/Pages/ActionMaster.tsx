import * as React from 'react';
import { ITaskManagmentAbgProps } from '../ITaskManagmentAbgProps';
import '../scss/ActionMaster.scss';
import { useHistory } from "react-router-dom";
import { NotReleasedTable } from './TabsInActionMaster/NotReleased';
import { ReleasedTable } from './TabsInActionMaster/Released';
import { RendingForValidationTable } from './TabsInActionMaster/PendingForValidation';
import { ValidatedTable } from './TabsInActionMaster/Validated';
import { ReworkTable } from './TabsInActionMaster/Rework';
// import { AddAction } from './FormPAges/AddAction';

export const ActionMasterForm = (props: ITaskManagmentAbgProps) => {
    const History = useHistory();
    const [activeTab, setActiveTab] = React.useState("NotReleased");

    const GetFileDownloadLink = () => {
        const fileUrl = "https://sharepointistech.sharepoint.com/sites/ABG_TrainingManagement/BJFCL/SiteAssets/TMExcel/ActionMasterTemplate.xlsx";
        const link = document.createElement("a");
        link.href = fileUrl;
        link.target = "_blank";
        link.download = "ActionMasterTemplate.xlsx";
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
    };

    const tabs = [
        { key: "NotReleased", label: "Not Released" },
        { key: "Released", label: "Released" },
        { key: "Pending", label: "Pending For Validation" },
        { key: "Validated", label: "Validated" },
        { key: "Rework", label: "Rework" }
    ];

    return (
        <div className="am-wrapper">

            {/* Header */}
            <div className="pageHeaderCenter">
                <h2 className="pageHeaderText">Action Master Landing Page</h2>
            </div>

            {/* Button Cards */}
            

            {/* Tabs */}
            {/* <div className="tabsHeader">
                {tabs.map((tab) => (
                    <button
                        key={tab.key}
                        className={`tabBtn ${activeTab === tab.key ? "active" : ""}`}
                        onClick={() => setActiveTab(tab.key)}
                    >
                        {tab.label}
                    </button>
                ))}
            </div> */}

            <div style={{ display : "flex", justifyContent : "space-between",alignItems : "center"}}>
                <div className="tabsHeader fancyTabs">
                    {tabs.map((tab) => (
                        <button
                            key={tab.key}
                            className={`tabBtn fancyTab ${activeTab === tab.key ? "active" : ""}`}
                            onClick={() => setActiveTab(tab.key)}
                        >
                            {tab.label}
                        </button>
                    ))}
                </div>
                <div className="buttonRow">
                    <div className="am-card" onClick={GetFileDownloadLink}>Download Template</div>
                    <div className="am-card" onClick={() => History.push("/ExcelUploadForm")}>Excel Upload</div>
                    {/* <div className="am-card">All Task View</div> */}
                    <div className="am-card" onClick={() =>History.push("/AddAction")}>Add Action</div>
                </div>
            </div>


            {/* Tab Content */}
            <div className="tabContent">
                {activeTab === "NotReleased" && (<NotReleasedTable context={props.context} />)}
                {activeTab === "Released" && (<ReleasedTable context={props.context} />)}
                {activeTab === "Pending" && (<RendingForValidationTable context={props.context} />)}
                {activeTab === "Validated" && (<ValidatedTable context={props.context} />)}
                {activeTab === "Rework" && (<ReworkTable context={props.context} />)}
            </div>
        </div>
    );
};
