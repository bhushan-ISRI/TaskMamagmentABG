import React, { useEffect, useState, useMemo } from "react";
import * as XLSX from "xlsx";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import { useHistory } from 'react-router-dom';

export default function ActionOwnerApprovedDashboard(props: ITaskManagmentAbgProps) {
    const History = useHistory();

    const [items, setItems] = useState([]);
    const [filters, setFilters] = useState({});
    const [sortConfig, setSortConfig] = useState({ key: null, direction: null });
    const [loading, setLoading] = useState(true);

    // Pagination
    const [currentPage, setCurrentPage] = useState(1);
    const [pageSize, setPageSize] = useState(10);

    useEffect(() => {
        loadData();
    }, []);

    // -------- LOAD DATA ----------
    const loadData = () => {
        const userId = props.context.pageContext.legacyPageContext.userId;

        const query =
            props.context.pageContext.web.absoluteUrl +
            "/_api/web/lists/GetByTitle('GenericTasks')/Items" +
            "?$select=ID,ParticularsAndDetails,ActionDescription,TaskDescription,Priority,TargetDate," +
            "TaskOwnerStatus,ActionOwnerStatus,ActionMasterStatus," +
            "ActionType/ActionType,ActionSubType/ActionSubType,RelatedStandard/Standard," +
            "TypeOfAction/TypeOfAction,ActionOwner/Title,TaskOwner/Title" +
            "&$expand=ActionType,ActionSubType,RelatedStandard,TaskOwner,TypeOfAction,ActionOwner" +
            "&$filter=(ActionMasterStatus eq 'Validated' and ActionOwnerStatus eq 'Approved') or (TaskOwnerStatus eq 'Completed' and ActionOwnerStatus eq 'Approved') and (TaskOwner eq '" + userId +"')&$top=5000";

        setLoading(true);

        fetch(query, {
            headers: { Accept: "application/json;odata=verbose" }
        })
            .then((res) => res.json())
            .then((data) => {
                setItems(data.d.results || []);
                setLoading(false);
            });
    };

    // -------- UTILITIES ----------
    const formatDate = (d) => {
        if (!d) return "";
        const dt = new Date(d);
        return `${dt.getDate()}/${dt.getMonth() + 1}/${dt.getFullYear()}`;
    };

    const requestSort = (key) => {
        let direction = "ascending";
        if (sortConfig.key === key && sortConfig.direction === "ascending") {
            direction = "descending";
        }
        setSortConfig({ key, direction });
    };

    const getSortValue = (item, key) => {
        switch (key) {
            case "ActionType": return item.ActionType?.ActionType;
            case "ActionSubType": return item.ActionSubType?.ActionSubType;
            case "RelatedStandard": return item.RelatedStandard?.Standard;
            case "TypeOfAction": return item.TypeOfAction?.TypeOfAction;
            case "TaskOwner": return item.TaskOwner?.Title;
            default: return item[key];
        }
    };

    // -------- FILTER + SORT DATA ----------
    const processedData = useMemo(() => {
        let data = [...items];

        // Apply Filters
        Object.keys(filters).forEach((key) => {
            if (filters[key]) {
                data = data.filter((item) => {
                    const val = getSortValue(item, key) || item[key];
                    return val === filters[key];
                });
            }
        });

        // Apply Sorting
        if (sortConfig.key) {
            data.sort((a, b) => {
                const aVal = getSortValue(a, sortConfig.key) ?? "";
                const bVal = getSortValue(b, sortConfig.key) ?? "";

                if (aVal < bVal) return sortConfig.direction === "ascending" ? -1 : 1;
                if (aVal > bVal) return sortConfig.direction === "ascending" ? 1 : -1;
                return 0;
            });
        }

        return data;
    }, [items, filters, sortConfig]);

    // -------- PAGINATION --------
    const totalPages = Math.ceil(processedData.length / pageSize);

    const paginatedData = useMemo(() => {
        const start = (currentPage - 1) * pageSize;
        return processedData.slice(start, start + pageSize);
    }, [processedData, currentPage, pageSize]);

    const changePageSize = (e) => {
        setPageSize(Number(e.target.value));
        setCurrentPage(1);
    };

    const columns = [
        { key: "ActionType", label: "Action Type" },
        { key: "ActionSubType", label: "Action Subtype" },
        { key: "ParticularsAndDetails", label: "Particulars & Details" },
        { key: "ActionDescription", label: "Action Description" },
        { key: "RelatedStandard", label: "Related Standard" },
        { key: "TypeOfAction", label: "Type Of Action" },
        { key: "TaskDescription", label: "Task Description" },
        { key: "TaskOwner", label: "Task Owner" },
        { key: "Priority", label: "Priority" },
        { key: "TargetDate", label: "Target Date" },
        { key: "TaskOwnerStatus", label: "Task Owner Status" }
    ];

    const exportToExcel = () => {
        const ws = XLSX.utils.json_to_sheet(
            processedData.map((x) => ({
                "Action Type": x.ActionType?.ActionType,
                "Action Subtype": x.ActionSubType?.ActionSubType,
                "Particulars and Details": x.ParticularsAndDetails,
                "Action Description": x.ActionDescription,
                "Task Description": x.TaskDescription,
                "Related Standard": x.RelatedStandard?.Standard,
                "Type Of Action": x.TypeOfAction?.TypeOfAction,
                "Task Owner": x.TaskOwner?.Title,
                Priority: x.Priority,
                "Target Date": formatDate(x.TargetDate),
                "Task Owner Status": x.TaskOwnerStatus
            }))
        );

        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Approved Tasks");
        XLSX.writeFile(wb, "ApprovedTasks.xlsx");
    };

    return (
        <div style={{ width: "100%" }}>

            {/* LOADING UI */}
            {loading && (
                <div style={{ padding: 20, textAlign: "center", fontSize: 18 }}>
                    <b>Loading...</b>
                    <br />
                    <span className="spinner-border text-primary"></span>
                </div>
            )}

            {!loading && (
                <>
                    {/* EXPORT + PAGE SIZE */}
                    <div style={{ display: "flex", justifyContent: "space-between", padding: 10 }}>
                        <button onClick={exportToExcel} className="btn btn-danger">
                            Export to Excel
                        </button>

                        <select className="form-control" style={{ width: 120 }} value={pageSize} onChange={changePageSize}>
                            <option value={5}>5 rows</option>
                            <option value={10}>10 rows</option>
                            <option value={20}>20 rows</option>
                            <option value={50}>50 rows</option>
                        </select>
                    </div>

                    <table className="glass-table2 table table-bordered table-hover">
                        <thead>
                            <tr>
                                {columns.map((col) => (
                                    <th key={col.key} onClick={() => requestSort(col.key)} style={{ cursor: "pointer" }}>
                                        {col.label}
                                    </th>
                                ))}
                                <th>View</th>
                            </tr>

                            {/* FILTER ROW */}
                            <tr>
                                {columns.map((col) => (
                                    <td key={col.key}>
                                        <select
                                            className="form-control"
                                            onChange={(e) => setFilters({ ...filters, [col.key]: e.target.value })}
                                        >
                                            <option value="">All</option>

                                            {/* {Array.from(
                                                new Set(
                                                    items.map((x) =>
                                                        getSortValue(x, col.key) || x[col.key]
                                                    )
                                                )
                                            )
                                                .filter((x) => x)
                                                .map((val, i) => (
                                                    <option key={i} value={val}>
                                                        {val}
                                                    </option>
                                                ))} */}
                                        </select>
                                    </td>
                                ))}
                                <td></td>
                            </tr>
                        </thead>

                        <tbody>
                            {paginatedData.map((x) => (
                                <tr key={x.ID}>
                                    <td>{x.ActionType?.ActionType ?? ""}</td>
                                    <td>{x.ActionSubType?.ActionSubType ?? ""}</td>
                                    <td>{x.ParticularsAndDetails ?? ""}</td>
                                    <td>{x.ActionDescription ?? ""}</td>
                                    <td>{x.RelatedStandard?.Standard ?? ""}</td>
                                    <td>{x.TypeOfAction?.TypeOfAction ?? ""}</td>
                                    <td>{x.TaskDescription ?? ""}</td>
                                    <td>{x.TaskOwner?.Title ?? ""}</td>
                                    <td>{x.Priority ?? ""}</td>
                                    <td>{formatDate(x.TargetDate)}</td>
                                    <td>{x.TaskOwnerStatus ?? ""}</td>

                                    <td>
                                        <a onClick={() => History.push(`/TMViewForm/TMViewID=${x.ID}`)}>
                                            <img
                                                src="/sites/ABG_TrainingManagement/bjfcl/SiteAssets/Icons/View-icon1.png"
                                                width={20}
                                                height={20}
                                                alt="View"
                                            />
                                        </a>
                                    </td>
                                </tr>
                            ))}
                        </tbody>
                    </table>

                    {/* PAGINATION CONTROLS */}
                    <div style={{ display: "flex", justifyContent: "center", alignItems: "center", marginTop: 15 }}>
                        <button
                            className="btn btn-primary"
                            disabled={currentPage === 1}
                            onClick={() => setCurrentPage(currentPage - 1)}
                        >
                            Previous
                        </button>

                        <span style={{ margin: "0 15px" }}>
                            Page <b>{currentPage}</b> of <b>{totalPages}</b>
                        </span>

                        <button
                            className="btn btn-primary"
                            disabled={currentPage === totalPages}
                            onClick={() => setCurrentPage(currentPage + 1)}
                        >
                            Next
                        </button>
                    </div>
                </>
            )}
        </div>
    );
}
