import React, { useEffect, useState } from "react";
import DataTable from "react-data-table-component";
import * as XLSX from "xlsx";
import { saveAs } from "file-saver";
import "../../scss/Completetaskowner.scss";
import {useHistory}from'react-router-dom';
export default function TaskDashboard({ context }) {
    const Histrory = useHistory()
    const [items, setItems] = useState([]);
    const [filtered, setFiltered] = useState([]);
    const [filters, setFilters] = useState({});

    useEffect(() => {
        loadData();
    }, []);

    useEffect(() => {
        applyFilters();
    }, [filters, items]);

    // ----------------------------------------------
    // LOAD SHAREPOINT DATA  -------------------------
    // ----------------------------------------------
    const loadData = () => {
        const userId = context.pageContext.legacyPageContext.userId;

        const query =
            context.pageContext.web.absoluteUrl +
            "/_api/web/lists/GetByTitle('GenericTasks')/Items?" +
            "$select=ID,ActionType/ActionType,ActionSubType/ActionSubType," +
            "ActionDescription,RelatedStandard/Standard,TypeOfAction/TypeOfAction," +
            "ActionOwner/Title,ActionOwnerComments,Priority,TaskDescription," +
            "TargetDate,ActionOwnerStatus,ActionMasterStatus" +
            "&$expand=ActionType,ActionSubType,RelatedStandard,ActionOwner,TypeOfAction" +
            "&$filter=TaskOwnerStatus eq 'Completed' " +
            "and TaskOwner eq '" + userId + "'" +
            "&$top=5000";

        fetch(query, {
            headers: {
                Accept: "application/json;odata=verbose",
            },
        })
            .then((res) => res.json())
            .then((data) => {
                const formatted = data.d.results.map((d) => ({
                    ID: d.ID,
                    ActionType: d.ActionType?.ActionType || "",
                    ActionSubType: d.ActionSubType?.ActionSubType || "",
                    ActionDescription: d.ActionDescription || "",
                    RelatedStandard: d.RelatedStandard?.Standard || "",
                    TypeOfAction: d.TypeOfAction?.TypeOfAction || "",
                    ActionOwner: d.ActionOwner?.Title || "",
                    ActionOwnerComments: d.ActionOwnerComments || "",
                    Priority: d.Priority || "",
                    TaskDescription: d.TaskDescription || "",
                    TargetDate: d.TargetDate
                        ? new Date(d.TargetDate).toLocaleDateString()
                        : "",
                    ActionOwnerStatus: d.ActionOwnerStatus || "",
                    ActionMasterStatus: d.ActionMasterStatus || "",
                }));

                setItems(formatted);
                setFiltered(formatted);
            });
    };

    // ----------------------------------------------
    //  FILTER HANDLER
    // ----------------------------------------------
    const applyFilters = () => {
        let data = [...items];

        Object.entries(filters).forEach(([col, val]) => {
            if (val) {
                data = data.filter((row) => String(row[col]) === val);
            }
        });

        setFiltered(data);
    };

    const handleFilter = (col, value) => {
        setFilters({ ...filters, [col]: value });
    };

    // ----------------------------------------------
    //  EXPORT TO EXCEL
    // ----------------------------------------------
    const exportExcel = () => {
        const ws = XLSX.utils.json_to_sheet(filtered);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Tasks");
        const buf = XLSX.write(wb, { bookType: "xlsx", type: "array" });
        saveAs(new Blob([buf]), "TaskDashboard.xlsx");
    };

    // ----------------------------------------------
    //  COLUMNS FOR DATATABLE + FILTERS
    // ----------------------------------------------
    const createFilter = (col) => (
        <select
            className="filter-dropdown"
            onChange={(e) => handleFilter(col, e.target.value)}
        >
            <option value="">All</option>
            {Array.from(new Set(items.map((x) => x[col])))
                .filter((v) => v)
                .map((val, i) => (
                    <option key={i}>{val}</option>
                ))}
        </select>
    );

    const columns = [
        { name: "Action Type", selector: (r) => r.ActionType, sortable: true, grow: 2, cell: (r) => r.ActionType },
        { name: "Action Subtype", selector: (r) => r.ActionSubType, sortable: true, cell: (r) => r.ActionSubType },
        { name: "Action Description", selector: (r) => r.ActionDescription, sortable: true, grow: 3 },
        { name: "Related Standard", selector: (r) => r.RelatedStandard },
        { name: "Type of Action", selector: (r) => r.TypeOfAction },
        { name: "Action Owner", selector: (r) => r.ActionOwner },
        { name: "Action Owner Comments", selector: (r) => r.ActionOwnerComments },
        { name: "Priority", selector: (r) => r.Priority },
        { name: "Task Description", selector: (r) => r.TaskDescription },
        { name: "Target Date", selector: (r) => r.TargetDate },
        { name: "Action Owner Status", selector: (r) => r.ActionOwnerStatus },
        { name: "Action Master Status", selector: (r) => r.ActionMasterStatus },

        {
            name: "View",
            center: true,
            cell: (row) => (
              
                        // (window.location.href =
                        //     `/sites/ABG_TrainingManagement/BJFCL/ApplicationPages/ABG/TaskManagement/CustomeForms/Forms/TMViewForm.aspx?TMViewID=${row.ID}`)
                        <a onClick={() => Histrory.push(`/TMViewForm/TMViewID=${row.ID}/source=TaskOwner`)}>
                                            <img
                                                src="/sites/ABG_TrainingManagement/bjfcl/SiteAssets/Icons/View-icon1.png"
                                                width={20}
                                                height={20}
                                                alt="View"
                                            /></a>
                   
            ),
        },
    ];

    return (
        <div className="react-table-container">
            <div className="excel-btn-wrapper">
                <button className="excel-btn btn-danger" onClick={exportExcel}>
                    Export to Excel
                </button>
            </div>


            <table className="glass-table2 filter-header">
                <thead>
                    <tr>
                        {columns.map((col, i) => (
                            <th key={i}>{col.name}</th>
                        ))}
                    </tr>
                    <tr>
                        {[
                            "ActionType",
                            "ActionSubType",
                            "ActionDescription",
                            "RelatedStandard",
                            "TypeOfAction",
                            "ActionOwner",
                            "ActionOwnerComments",
                            "Priority",
                            "TaskDescription",
                            "TargetDate",
                            "ActionOwnerStatus",
                            "ActionMasterStatus",
                        ].map((col, i) => (
                            <th key={i}>{createFilter(col)}</th>
                        ))}
                        <th></th>
                    </tr>
                </thead>
            </table>

            <DataTable
                columns={columns}
                data={filtered}
                pagination
                highlightOnHover
                striped
            />
        </div>
    );
}
