import * as React from 'react';
import { ITaskManagmentAbgProps } from '../ITaskManagmentAbgProps';
import '../scss/ActionMaster.scss';
import { useHistory } from "react-router-dom";
import { NotApplicableTaskOwner } from './ActionOwnerPages/NotApplicable';
import { PendingTasksReact } from './ActionOwnerPages/AssignedDashboard';
import ApprovedTasksReact from './ActionOwnerPages/ApprovedDashboard';
import RejectedTasksReact from './ActionOwnerPages/ReworkDashboard';
import PendingTasksOwner from './TaskownersDashboards/Pending';
import TaskDashboard from './TaskownersDashboards/CompleteDashboard';
import ActionOwenerApprovedDashboard from './TaskownersDashboards/ApprovedTaskDaashboard';
import RejectedTasksDashboard from './TaskownersDashboards/ReworkDashbard';
import EvidenceDashboard from './TaskownersDashboards/EvidenceDashboard';

export const TaskOwnerDashboard = (props: ITaskManagmentAbgProps) => {
    const History = useHistory();
    const [activeTab, setActiveTab] = React.useState("Pending");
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
        { key: "Pending", label: "Pending" },
        { key: "Completed", label: "Completed" },
        { key: "Approved", label: "Approved" },
        { key: "Rework", label: "Rework" },
        { key: "Evidence", label: "Evidence" },
    ];

    return (
        <>
            <div className="pageHeaderCenter">
                <h2 className="pageHeaderText">Task Owner Landing Page</h2>
            </div>

            {/* Button Container */}
            <div className="buttonRow">
                {/* <button className="primaryBtn" onClick={GetFileDownloadLink}>
                    Add Task
                </button> */}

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
                {activeTab === "Pending" && (<PendingTasksOwner context={props.context} />)}
                {activeTab === "Completed" && (<TaskDashboard context={props.context} />)}
                {activeTab === "Approved" && (<ActionOwenerApprovedDashboard context={props.context} />)}
                {activeTab === "Rework" && (<RejectedTasksDashboard context={props.context} />)}
                {activeTab === "Evidence" && (<EvidenceDashboard context={props.context} />)}
            </div>
        </>
    );
};
