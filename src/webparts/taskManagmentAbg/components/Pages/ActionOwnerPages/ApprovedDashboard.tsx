import React, { useEffect, useMemo, useState } from "react";
import { useHistory } from "react-router-dom";
import * as XLSX from "xlsx";
import { loadStyles } from "@microsoft/load-themed-styles";
import { Icon, Dropdown, IDropdownOption, useTheme } from "@fluentui/react";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";

loadStyles(`
  @import url('https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css');
`);

const ApprovedTasksReact = (props: ITaskManagmentAbgProps) => {
    const History = useHistory();
    const theme = useTheme();

    const [items, setItems] = useState<any[]>([]);
    const [filtered, setFiltered] = useState<any[]>([]);
    const [loading, setLoading] = useState(true);

    const [expandedRow, setExpandedRow] = useState<number | null>(null);

    const [filters, setFilters] = useState({
        ActionType: "",
        ActionSubType: "",
        TaskOwner: "",
        Priority: "",
    });

    const pageSize = 10;
    const [page, setPage] = useState(1);

    const siteUrl = props.context.pageContext.web.absoluteUrl;
    const userId = props.context.pageContext.legacyPageContext?.userId;

    // Load data
    const loadData = async () => {
        setLoading(true);

        const url =
            `${siteUrl}/_api/web/lists/GetByTitle('GenericTasks')/Items?` +
            `$select=*,ID,ActionType/ActionType,ActionSubType/ActionSubType,` +
            `ParticularsAndDetails,ActionDescription,ActionTaken,TaskDescription,Priority,TargetDate,` +
            `TaskOwner/Title` +
            `&$expand=ActionType,ActionSubType,TaskOwner` +
            `&$filter=(ActionMasterStatus ne 'Rejected') and (ActionOwnerStatus eq 'Approved') and ActionOwner eq '${userId}'` +
            `&$top=5000`;

        const response = await fetch(url, {
            headers: { Accept: "application/json;odata=verbose" },
        });

        const json = await response.json();

        const formatted = json.d.results.map((d: any) => ({
            ID: d.ID,
            ActionType: d.ActionType?.ActionType || "",
            ActionSubType: d.ActionSubType?.ActionSubType || "",
            ParticularsAndDetails: d.ParticularsAndDetails || "",
            ActionDescription: d.ActionDescription || "",
            ActionTaken: d.ActionTaken || "",
            TaskDescription: d.TaskDescription || "",
            Priority: d.Priority || "",
            TargetDate: d.TargetDate,
            TaskOwner: d.TaskOwner?.Title || "",
        }));

        setItems(formatted);
        setFiltered(formatted);
        setLoading(false);
    };

    useEffect(() => { loadData() }, []);

    // Handle Filters
    useEffect(() => {
        let data = [...items];

        Object.entries(filters).forEach(([key, value]) => {
            if (value) data = data.filter((i) => i[key] === value);
        });

        setFiltered(data);
        setPage(1);
    }, [filters, items]);

    // Dropdown builder
    const getOptions = (field: string): IDropdownOption[] => {
        const unique = Array.from(new Set(items.map((i) => i[field]).filter(Boolean)));
        return [{ key: "", text: "All" }, ...unique.map((u) => ({ key: u, text: u }))];
    };

    // Pagination
    const paginated = useMemo(() => {
        const start = (page - 1) * pageSize;
        return filtered.slice(start, start + pageSize);
    }, [filtered, page]);

    // Excel Export
    const exportExcel = () => {
        const ws = XLSX.utils.json_to_sheet(items);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "ApprovedTasks");
        XLSX.writeFile(wb, "Approved_Tasks.xlsx");
    };

    const toggleExpand = (id: number) => {
        setExpandedRow((prev) => (prev === id ? null : id));
    };

    return (
        <div
            className="nr-glass-wrapper"
            style={{
                "--bg": theme.semanticColors.bodyBackground,
                "--text": theme.semanticColors.bodyText,
                "--card": theme.semanticColors.bodyStandoutBackground,
                "--border": theme.semanticColors.bodyDivider,
                "--accent": theme.palette.themePrimary,
            } as React.CSSProperties}
        >
            {/* <h2 className="text-center mb-3">Approved Tasks</h2> */}

            <div className="mb-3" style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
                <div className="nr-header mb-0">
                    <h2>Approved Tasks</h2>
                </div>
                {/* Export Button */}
                <div>
                    <button className="btn btn-danger" onClick={exportExcel}>
                        <Icon iconName="ExcelDocument" /> Export to Excel
                    </button>
                </div>
            </div>

            {/* FILTER BAR */}
            <div className="nr-filters glass mb-3">
                <Dropdown
                    label="Action Type"
                    options={getOptions("ActionType")}
                    selectedKey={filters.ActionType}
                    onChange={(e, o) =>
                        setFilters({ ...filters, ActionType: o?.key as string })
                    }
                />

                <Dropdown
                    label="Action Subtype"
                    options={getOptions("ActionSubType")}
                    selectedKey={filters.ActionSubType}
                    onChange={(e, o) =>
                        setFilters({ ...filters, ActionSubType: o?.key as string })
                    }
                />

                <Dropdown
                    label="Task Owner"
                    options={getOptions("TaskOwner")}
                    selectedKey={filters.TaskOwner}
                    onChange={(e, o) =>
                        setFilters({ ...filters, TaskOwner: o?.key as string })
                    }
                />

                <Dropdown
                    label="Priority"
                    options={getOptions("Priority")}
                    selectedKey={filters.Priority}
                    onChange={(e, o) =>
                        setFilters({ ...filters, Priority: o?.key as string })
                    }
                />
            </div>

            {/* GLASS TABLE */}
            <div className="table-glass-wrapper glass">
                {loading ? (
                    <div>Loading...</div>
                ) : (
                    <div className="table-glass-wrapper ">
                        <table className="glass-table expandable-table">
                            <thead>
                                <tr>
                                    <th></th>
                                    <th>Action Type</th>
                                    <th>Subtype</th>
                                    <th>Task Owner</th>
                                    <th>Priority</th>
                                    <th>Target Date</th>
                                    <th>View</th>
                                </tr>
                            </thead>

                            <tbody>
                                {paginated.map((row) => (
                                    <>
                                        <tr key={row.ID}>
                                            <td onClick={() => toggleExpand(row.ID)}>
                                                <Icon
                                                    iconName={expandedRow === row.ID ? "ChevronDown" : "ChevronRight"}
                                                    style={{ cursor: "pointer" }}
                                                />
                                            </td>

                                            <td onClick={() => toggleExpand(row.ID)}>{row.ActionType}</td>
                                            <td onClick={() => toggleExpand(row.ID)}>{row.ActionSubType}</td>
                                            <td onClick={() => toggleExpand(row.ID)}>{row.TaskOwner}</td>
                                            <td onClick={() => toggleExpand(row.ID)}>{row.Priority}</td>
                                            <td onClick={() => toggleExpand(row.ID)}>
                                                {row.TargetDate
                                                    ? new Date(row.TargetDate).toLocaleDateString()
                                                    : ""}
                                            </td>

                                            <td>
                                                <Icon
                                                    iconName="RedEye"
                                                    className="view-icon"
                                                    onClick={() =>
                                                        History.push(`/TMViewForm/TMViewID=${row.ID}/source=ActionOwner`)
                                                    }
                                                />
                                            </td>
                                        </tr>

                                        {expandedRow === row.ID && (
                                            <tr>
                                                <td colSpan={7}>
                                                    <div className="expand-panel">
                                                        <h3 className="expand-title">Full Details</h3>

                                                        <div className="detail-item">
                                                            <strong>Particulars & Details:</strong>
                                                            <p>{row.ParticularsAndDetails}</p>
                                                        </div>

                                                        <div className="detail-item">
                                                            <strong>Action Taken:</strong>
                                                            <p>{row.ActionTaken}</p>
                                                        </div>

                                                        <div className="detail-item">
                                                            <strong>Action Description:</strong>
                                                            <p>{row.ActionDescription}</p>
                                                        </div>

                                                        <div className="detail-item">
                                                            <strong>Task Description:</strong>
                                                            <p>{row.TaskDescription}</p>
                                                        </div>

                                                        <div className="detail-item">
                                                            <strong>Priority:</strong>
                                                            <p>{row.Priority}</p>
                                                        </div>

                                                        <div className="detail-item">
                                                            <strong>Target Date:</strong>
                                                            <p>
                                                                {row.TargetDate
                                                                    ? new Date(row.TargetDate).toLocaleDateString()
                                                                    : ""}
                                                            </p>
                                                        </div>
                                                    </div>
                                                </td>
                                            </tr>
                                        )}
                                    </>
                                ))}
                            </tbody>
                        </table>
                    </div>
                )}
            </div>

            {/* PAGINATION */}
            <div className="nr-pagination">
                <button disabled={page <= 1} onClick={() => setPage(page - 1)}>
                    Previous
                </button>

                <span>
                    Page {page} / {Math.ceil(filtered.length / pageSize)}
                </span>

                <button
                    disabled={page >= Math.ceil(filtered.length / pageSize)}
                    onClick={() => setPage(page + 1)}
                >
                    Next
                </button>
            </div>
        </div>
    );
};

export default ApprovedTasksReact;
