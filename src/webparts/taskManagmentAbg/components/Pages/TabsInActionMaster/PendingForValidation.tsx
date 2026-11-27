import * as React from "react";
import { useEffect, useState, useMemo } from "react";
import { Dropdown, Icon, useTheme } from "@fluentui/react";
import { useHistory } from "react-router-dom";

import actSubTypeMaster from "../../../services/bal/ActSubType";
import "../../scss/NotReleasedTable.scss";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import { SPHttpClient } from "@microsoft/sp-http";

export const RendingForValidationTable = (props: ITaskManagmentAbgProps) => {
    const History = useHistory();
    const theme = useTheme();

    const [items, setItems] = useState<any[]>([]);
    const [filteredItems, setFilteredItems] = useState<any[]>([]);
    const [loading, setLoading] = useState(true);

    const [selectedIds, setSelectedIds] = useState<number[]>([]);
    const [expandedRow, setExpandedRow] = useState<number | null>(null);

    const pageSize = 10;
    const [page, setPage] = useState(1);

    const [filters, setFilters] = useState({
        ActionType: "",
        ActionSubType: "",
        RelatedStandard: "",
        TypeOfAction: "",
        ActionOwner: "",
        TaskOwner: "",
        Evidence: "",
    });

    // ---------- PAGINATION ----------
    const paginated = useMemo(() => {
        const start = (page - 1) * pageSize;
        return filteredItems.slice(start, start + pageSize);
    }, [filteredItems, page]);

    // ---------- CHECKBOX SELECTION ----------
    const toggleSelect = (id: number) => {
        setSelectedIds((prev) =>
            prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]
        );
    };

    const toggleSelectAll = () => {
        const pageIds = paginated.map((i) => i.ID);
        const allSelected = pageIds.every((id) => selectedIds.includes(id));

        if (allSelected) {
            setSelectedIds(selectedIds.filter((id) => !pageIds.includes(id)));
        } else {
            const merged = selectedIds.concat(pageIds);
            const unique = Array.from(new Set(merged)); // ES5 safe
            setSelectedIds(unique);
        }
    };

    const toggleExpand = (id: number) => {
        setExpandedRow((prev) => (prev === id ? null : id));
    };

    // ---------- LOAD DATA ----------
    const loadData = () => {
        setLoading(true);
        const useid = props.context.pageContext.legacyPageContext.userId;
        actSubTypeMaster()
            .getGenericTasks(
                `ID,ActionTaken,ParticularsAndDetails,ActionDescription,TaskDescription,
                 ActionOwner/Title,TaskOwner/Title,Attachments,
                 ActionType/ActionType,ActionSubType/ActionSubType,
                 RelatedStandard/Standard,TypeOfAction/TypeOfAction,AttachmentFiles`,
                `ActionType,ActionSubType,RelatedStandard,TypeOfAction,ActionOwner,TaskOwner,AttachmentFiles`,
                `ActionOwnerStatus eq 'Approved' and ActionMasterStatus ne'Validated' and ActionMaster eq ${useid} `,
                { column: "Id", isAscending: false },
                5000,
                props
            )
            .then((results) => {
                const formatted = results.map((d: any) => ({
                    ID: d.Id,
                    ActionType: d.ActionType?.ActionType || "",
                    ActionSubType: d.ActionSubType?.ActionSubType || "",
                    ParticularsAndDetails: d.ParticularsAndDetails || "",
                    ActionTaken: d.ActionTaken || "",
                    ActionDescription: d.ActionDescription || "",
                    TaskDescription: d.TaskDescription || "",
                    RelatedStandard: d.RelatedStandard?.Standard || "",
                    TypeOfAction: d.TypeOfAction?.TypeOfAction || "",
                    ActionOwner: d.ActionOwner?.Title || "",
                    TaskOwner: d.TaskOwner?.Title || "",
                    Evidence: d.Attachments ? "Yes" : "No",
                    HasAttachment: d.AttachmentFiles?.length > 0,
                }));

                setItems(formatted);
                setFilteredItems(formatted);
                setSelectedIds([]);
                setLoading(false);
            });
    };

    useEffect(() => loadData(), []);

    // ---------- FILTER ----------
    useEffect(() => {
        let data = items;
        Object.entries(filters).forEach(([key, value]) => {
            if (value) data = data.filter((i) => i[key] === value);
        });

        setFilteredItems(data);
        setPage(1);
    }, [filters, items]);

    const getOptions = (field: string) => {
        const raw = items.map((i) => i[field]).filter(Boolean);
        const unique = Array.from(new Set(raw));
        return [{ key: "", text: "All" }, ...unique.map((u) => ({ key: u, text: u }))];
    };

    // ---------- VALIDATE ----------
    const handleValidate = async () => {
        try {
            for (const id of selectedIds) {
                const siteUrl = props.context.pageContext.web.absoluteUrl;

                const itemUrl = `${siteUrl}/_api/web/lists/GetByTitle('GenericTasks')/items(${id})`;

                const response = await props.context.spHttpClient.post(
                    itemUrl,
                    SPHttpClient.configurations.v1,
                    {
                        headers: {
                            Accept: "application/json;odata=nometadata",
                            "Content-Type": "application/json;odata=nometadata",
                            "IF-MATCH": "*",
                            "X-HTTP-Method": "MERGE"
                        },
                        body: JSON.stringify({
                            ActionMasterStatus: "Validated"
                        })
                    }
                );

                if (!response.ok) {
                    const errorText = await response.text();

                    throw new Error(
                        `Item ${id} update failed: ${response.status} - ${errorText}`
                    );
                }

                return true;
            }

            alert("Validated Successfully");
            await loadData();

        } catch (error) {
            console.error("Validation error:", error);
            alert("Failed to validate tasks. Check console for details.");
        }
    };

    // ---------- REJECT ----------
    const handleReject = async () => {
        for (const id of selectedIds) {
            await actSubTypeMaster().updateGenericTask(id, "Rejected", "Rework", props);
        }
        alert("Rejected Successfully");
        loadData();
    };

    // ------------------------------------------------------------------
    //                           RENDER UI
    // ------------------------------------------------------------------

    return (
        <div
            className="nr-glass-wrapper"
            style={{
                "--bg": theme.semanticColors.bodyBackground,
                "--text": theme.semanticColors.bodyText,
                "--card": theme.semanticColors.bodyStandoutBackground,
                "--border": theme.semanticColors.bodyDivider,
                "--accent": theme.palette.themePrimary,
                "--hover": theme.semanticColors.listItemBackgroundHovered,
            } as React.CSSProperties}
        >


            <div className="nr-header"><h2>Pending for Validation</h2></div>

            {/* ✔ ACTION BUTTONS */}
            <div className="action-buttons">
                <button disabled={!selectedIds.length} onClick={handleValidate} className="validate-btn">
                    <Icon iconName="CheckMark" /> Validate
                </button>

                <button disabled={!selectedIds.length} onClick={handleReject} className="reject-btn">
                    <Icon iconName="Cancel" /> Reject
                </button>

                {/* <button className="quick-btn" onClick={() => History.push("/QuickEditPageDummy")}>
                    <Icon iconName="Edit" /> Quick Edit
                </button> */}
            </div>

            {/* ✔ FILTER BAR */}
            <div className="nr-filters glass">
                <Dropdown label="Action Type" options={getOptions("ActionType")}
                    selectedKey={filters.ActionType}
                    onChange={(e, o) => setFilters({ ...filters, ActionType: o?.key as string })} />

                <Dropdown label="Action Subtype" options={getOptions("ActionSubType")}
                    selectedKey={filters.ActionSubType}
                    onChange={(e, o) => setFilters({ ...filters, ActionSubType: o?.key as string })} />

                <Dropdown label="Related Standard" options={getOptions("RelatedStandard")}
                    selectedKey={filters.RelatedStandard}
                    onChange={(e, o) => setFilters({ ...filters, RelatedStandard: o?.key as string })} />

                <Dropdown label="Type Of Action" options={getOptions("TypeOfAction")}
                    selectedKey={filters.TypeOfAction}
                    onChange={(e, o) => setFilters({ ...filters, TypeOfAction: o?.key as string })} />

                <Dropdown label="Action Owner" options={getOptions("ActionOwner")}
                    selectedKey={filters.ActionOwner}
                    onChange={(e, o) => setFilters({ ...filters, ActionOwner: o?.key as string })} />

                <Dropdown label="Task Owner" options={getOptions("TaskOwner")}
                    selectedKey={filters.TaskOwner}
                    onChange={(e, o) => setFilters({ ...filters, TaskOwner: o?.key as string })} />

                <Dropdown label="Evidence" options={getOptions("Evidence")}
                    selectedKey={filters.Evidence}
                    onChange={(e, o) => setFilters({ ...filters, Evidence: o?.key as string })} />
            </div>

            {/* ✔ TABLE */}
            <div className="table-glass-wrapper glass">
                {loading ? (
                    <div>Loading...</div>
                ) : (
                    <table className="glass-table expandable-table">
                        <thead>
                            <tr>
                                <th>
                                    <input
                                        type="checkbox"
                                        checked={
                                            paginated.length > 0 &&
                                            paginated.every((i) => selectedIds.includes(i.ID))
                                        }
                                        onChange={toggleSelectAll}
                                    />
                                </th>
                                <th>Action Type</th>
                                <th>Subtype</th>
                                <th>Related Std</th>
                                <th>Type</th>
                                <th>Action Owner</th>
                                <th>Task Owner</th>
                                <th>Evidence</th>
                                <th>Actions</th>
                            </tr>
                        </thead>

                        <tbody>
                            {paginated.map((row) => (
                                <>
                                    {/* MAIN ROW */}
                                    <tr
                                        key={row.ID}
                                        className={selectedIds.includes(row.ID) ? "selected" : ""}
                                        onClick={(e) => toggleExpand(row.ID)}
                                    >
                                        <td onClick={(e) => e.stopPropagation()}>
                                            <input
                                                type="checkbox"
                                                checked={selectedIds.includes(row.ID)}
                                                onChange={() => toggleSelect(row.ID)}
                                            />
                                        </td>

                                        <td>{row.ActionType}</td>
                                        <td>{row.ActionSubType}</td>
                                        <td>{row.RelatedStandard}</td>
                                        <td>{row.TypeOfAction}</td>
                                        <td>{row.ActionOwner}</td>
                                        <td>{row.TaskOwner}</td>
                                        <td>{row.Evidence}</td>

                                        <td>
                                            <Icon
                                                iconName="RedEye"
                                                className="view-icon"
                                                onClick={(e) => {
                                                    e.stopPropagation();
                                                    History.push(`/TMViewForm/TMViewID=${row.ID}/source=ActionMaster`);
                                                }}
                                            />
                                        </td>
                                    </tr>

                                    {/* EXPANDED SECTION */}
                                    {expandedRow === row.ID && (
                                        <tr className="expand-row">
                                            <td colSpan={9}>
                                                <div className="expand-box">
                                                    <h4>Particulars & Details</h4>
                                                    <p>{row.ParticularsAndDetails}</p>

                                                    <h4>Action Taken</h4>
                                                    <p>{row.ActionTaken}</p>

                                                    <h4>Action Description</h4>
                                                    <p>{row.ActionDescription}</p>

                                                    <h4>Task Description</h4>
                                                    <p>{row.TaskDescription}</p>

                                                    {row.HasAttachment && (
                                                        <button
                                                            className="view-evidence-btn"
                                                            onClick={() =>
                                                                History.push(`/TaskManagmentViewAttachment/TaskID=${row.ID}/source=ActionMaster`)
                                                            }
                                                        >
                                                            View Evidence
                                                        </button>
                                                    )}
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
