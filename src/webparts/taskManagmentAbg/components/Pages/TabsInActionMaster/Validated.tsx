import * as React from "react";
import { useEffect, useState, useMemo } from "react";
import {
    Dropdown,
    IDropdownOption,
    Icon,
    useTheme
} from "@fluentui/react";
import { useHistory } from "react-router-dom";

import actSubTypeMaster from "../../../services/bal/ActSubType";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";

// REUSE SAME CSS AS YOUR OTHER TABLES
import "../../scss/NotReleasedTable.scss";

export const ValidatedTable = (props: ITaskManagmentAbgProps) => {
    const theme = useTheme();
    const History = useHistory();

    const [items, setItems] = useState<any[]>([]);
    const [filteredItems, setFilteredItems] = useState<any[]>([]);
    const [expandedRow, setExpandedRow] = useState<number | null>(null);
    const [loading, setLoading] = useState(true);

    const [filters, setFilters] = useState({
        ActionType: "",
        ActionSubType: "",
        RelatedStandard: "",
        TypeOfAction: "",
        ActionOwner: "",
        TaskOwner: ""
    });

    const pageSize = 10;
    const [page, setPage] = useState(1);

    const paginated = useMemo(() => {
        const start = (page - 1) * pageSize;
        return filteredItems.slice(start, start + pageSize);
    }, [filteredItems, page]);

    // ------------------ Load Validated Data ------------------
    useEffect(() => {
            const useid = props.context.pageContext.legacyPageContext.userId;
        actSubTypeMaster()
            .getGenericActions(
                `ID,ParticularsAndDetails,ActionDescription,TaskDescription,
                TaskOwner/Title,ActionOwner/Title,
                ActionType/ActionType,ActionSubType/ActionSubType,
                RelatedStandard/Standard,TypeOfAction/TypeOfAction`,
                `ActionType,ActionSubType,RelatedStandard,TypeOfAction,TaskOwner,ActionOwner`,
                `ActionMasterStatus eq 'Validated' and ActionMaster eq ${useid} `,
                { column: "Id", isAscending: false },
                5000,
                props
            )
            .then((results) => {
                const formatted = results.map((d: any) => ({
                    ID: d.Id,
                    ActionType: d.ActionType?.ActionType || "",
                    ActionSubType: d.ActionSubType?.ActionSubType || "",
                    RelatedStandard: d.RelatedStandard?.Standard || "",
                    TypeOfAction: d.TypeOfAction?.TypeOfAction || "",
                    ActionOwner: d.ActionOwner?.Title || "",
                    TaskOwner: d.TaskOwner?.Title || "",
                    ParticularsAndDetails: d.ParticularsAndDetails || "",
                    ActionDescription: d.ActionDescription || "",
                    TaskDescription: d.TaskDescription || ""
                }));

                setItems(formatted);
                setFilteredItems(formatted);
                setLoading(false);
            });
    }, []);

    // ------------------ Filters ------------------
    useEffect(() => {
        let data = items;

        Object.entries(filters).forEach(([key, value]) => {
            if (value) data = data.filter((i) => i[key] === value);
        });

        setFilteredItems(data);
        setPage(1);
    }, [filters, items]);

    const getOptions = (field: string): IDropdownOption[] => {
        const raw = items.map((i) => i[field]).filter((v) => v);
        const unique = Array.from(new Set(raw));
        return [{ key: "", text: "All" }, ...unique.map((u) => ({ key: u, text: u }))];
    };

    // ------------------ Expand Row ------------------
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
                "--hover": theme.semanticColors.listItemBackgroundHovered
            } as React.CSSProperties}
        >
            <div className="nr-header">
                <h2>Validated Actions</h2>
            </div>

            {/* FILTER STRIP */}
            <div className="nr-filters glass">
                <Dropdown label="Action Type"
                    options={getOptions("ActionType")}
                    selectedKey={filters.ActionType}
                    onChange={(e, o) => setFilters({ ...filters, ActionType: o?.key as string })}
                />

                <Dropdown label="Action Subtype"
                    options={getOptions("ActionSubType")}
                    selectedKey={filters.ActionSubType}
                    onChange={(e, o) => setFilters({ ...filters, ActionSubType: o?.key as string })}
                />

                <Dropdown label="Related Standard"
                    options={getOptions("RelatedStandard")}
                    selectedKey={filters.RelatedStandard}
                    onChange={(e, o) => setFilters({ ...filters, RelatedStandard: o?.key as string })}
                />

                <Dropdown label="Type Of Action"
                    options={getOptions("TypeOfAction")}
                    selectedKey={filters.TypeOfAction}
                    onChange={(e, o) => setFilters({ ...filters, TypeOfAction: o?.key as string })}
                />

                <Dropdown label="Action Owner"
                    options={getOptions("ActionOwner")}
                    selectedKey={filters.ActionOwner}
                    onChange={(e, o) => setFilters({ ...filters, ActionOwner: o?.key as string })}
                />

                <Dropdown label="Task Owner"
                    options={getOptions("TaskOwner")}
                    selectedKey={filters.TaskOwner}
                    onChange={(e, o) => setFilters({ ...filters, TaskOwner: o?.key as string })}
                />
            </div>

            {/* TABLE */}
            <div className="table-glass-wrapper glass">
                {loading ? (
                    <div>Loading...</div>
                ) : (
                    <table className="glass-table">
                        <thead>
                            <tr>
                                <th></th>
                                <th>Action Type</th>
                                <th>Action Subtype</th>
                                <th>Related Standard</th>
                                <th>Type Of Action</th>
                                <th>Action Owner</th>
                                <th>Task Owner</th>
                                <th>View</th>
                            </tr>
                        </thead>

                        <tbody>
                            {paginated.map((row) => (
                                <>
                                    <tr key={row.ID}>
                                        <td>
                                            <Icon
                                                iconName={expandedRow === row.ID ? "ChevronDown" : "ChevronRight"}
                                                className="expand-icon"
                                                onClick={() => toggleExpand(row.ID)}
                                            />
                                        </td>
                                        <td>{row.ActionType}</td>
                                        <td>{row.ActionSubType}</td>
                                        <td>{row.RelatedStandard}</td>
                                        <td>{row.TypeOfAction}</td>
                                        <td>{row.ActionOwner}</td>
                                        <td>{row.TaskOwner}</td>

                                        <td>
                                            <Icon
                                                iconName="RedEye"
                                                className="view-icon"
                                                onClick={() =>
                                                    History.push(`/TMViewForm/TMViewID=${row.ID}/source=ActionMaster`)
                                                }
                                            />
                                        </td>
                                    </tr>

                                    {/* EXPANDED GLASS PANEL */}
                                    {expandedRow === row.ID && (
                                        <tr className="expand-row glass">
                                            <td colSpan={8}>
                                                <div className="expand-content">

                                                    <h4>Full Details</h4>

                                                    <p><strong>Particulars & Details:</strong><br />{row.ParticularsAndDetails}</p>
                                                    <p><strong>Action Description:</strong><br />{row.ActionDescription}</p>
                                                    <p><strong>Task Description:</strong><br />{row.TaskDescription}</p>

                                                    <p><strong>Related Standard:</strong> {row.RelatedStandard}</p>
                                                    <p><strong>Type Of Action:</strong> {row.TypeOfAction}</p>
                                                    <p><strong>Action Owner:</strong> {row.ActionOwner}</p>
                                                    <p><strong>Task Owner:</strong> {row.TaskOwner}</p>

                                                </div>
                                            </td>
                                        </tr>
                                    )}
                                </>
                            ))}
                        </tbody>
                    </table>
                )}
            </div>

            {/* PAGINATION */}
            <div className="nr-pagination">
                <button disabled={page <= 1} onClick={() => setPage(page - 1)}>
                    Previous
                </button>

                <span>
                    Page {page} / {Math.ceil(filteredItems.length / pageSize)}
                </span>

                <button
                    disabled={page >= Math.ceil(filteredItems.length / pageSize)}
                    onClick={() => setPage(page + 1)}
                >
                    Next
                </button>
            </div>
        </div>
    );
};
