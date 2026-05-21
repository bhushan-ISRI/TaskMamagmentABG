import * as React from 'react';
import { ITaskManagmentAbgProps } from '../ITaskManagmentAbgProps';
import '../scss/ActionMaster.scss';
import { useHistory } from "react-router-dom";
import { ActionOwnerDashboard } from './ActionOwnerPages/NotAssignTaskowner';
import { NotApplicableTaskOwner } from './ActionOwnerPages/NotApplicable';
import { PendingTasksReact } from './ActionOwnerPages/AssignedDashboard';
import ApprovedTasksReact from './ActionOwnerPages/ApprovedDashboard';
import RejectedTasksReact from './ActionOwnerPages/ReworkDashboard';

export const ActionOwnerForm = (props: ITaskManagmentAbgProps) => {
    const History = useHistory();
    const [activeTab, setActiveTab] = React.useState("NotAssigned");
    // 🔽 Correct function to download the file
    const GetFileDownloadLink = () => {
        const fileUrl = "/sites/ABG_TrainingManagement/BJFCL/Lists/GenericTasks/Action%20Owner.aspx";

        // Create a hidden link and trigger download
        const link = document.createElement("a");
        link.href = fileUrl;
        link.target = "_blank";
        link.download = "ActionMasterTemplate.xlsx"; // Suggested name
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
    };
    const tabs = [
        { key: "NotAssigned", label: "Not Assigned" },
        { key: "NotApplicable", label: "Not Applicable" },
        { key: "Assigned", label: "Assigned" },
        { key: "Approved", label: "Approved" },
        { key: "Rework", label: "Rework" }
    ];

    return (
        <div className="am-wrapper">
            <div className="pageHeaderCenter">
                <h2 className="pageHeaderText">Action Owner Landing Page</h2>
            </div>

            {/* Button Container */}
            <div className="buttonRow" style={{ display: 'none' }}>
                <div className="am-card" onClick={GetFileDownloadLink}>
                    Add Task
                </div>

                {/* <button className="primaryBtn" onClick={() => History.push("/ExcelUploadForm")}>
                    Excel Upload
                </button>

                <button className="primaryBtn">
                    All Task View
                </button>

                <button className="primaryBtn">
                    Add Action
                </button> */}
            </div>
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
            <div className="tabContent">
                {activeTab === "NotAssigned" && (<ActionOwnerDashboard context={props.context} />)}
                {activeTab === "NotApplicable" && (<NotApplicableTaskOwner context={props.context} />)}
                {activeTab === "Assigned" && (<PendingTasksReact context={props.context} />)}
                {activeTab === "Approved" && (<ApprovedTasksReact context={props.context} />)}
                {activeTab === "Rework" && (<RejectedTasksReact context={props.context} />)}
            </div>
        </div>
    );
};
