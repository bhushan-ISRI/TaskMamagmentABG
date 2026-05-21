import React, { useEffect, useState } from "react";
import { useHistory, useLocation } from "react-router-dom";
import { PeoplePicker, PrincipalType, IPeoplePickerContext } from "@pnp/spfx-controls-react/lib/PeoplePicker";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import { spfi, SPFx } from "@pnp/sp";

const getQueryParam = (search: string, key: string) => {
    const params = new URLSearchParams(search);
    return params.get(key);
};

export default function ActionOwnereditRequestForm(props: ITaskManagmentAbgProps) {
    const History = useHistory();
    const location = useLocation();
    const siteUrl = props.context.pageContext.web.absoluteUrl;

    function getSp(props: ITaskManagmentAbgProps) {
        return spfi().using(SPFx(props.context));
    }

    function getHashParam(name: string) {
        const h = window.location.hash || "";
        const m = new RegExp(name + "=([^&#/]*)").exec(h);
        return m ? decodeURIComponent(m[1]) : "";
    }

    const itemId = getHashParam("ItemId") || getHashParam("TaskActionID");

    const [loading, setLoading] = useState(true);
    const [saving, setSaving] = useState(false);
    const [error, setError] = useState("");

    const [priority, setPriority] = useState("");
    const [taskDescription, setTaskDescription] = useState("");
    const [taskOwnerId, setTaskOwnerId] = useState<number | null>(null);
    const [taskOwnerEmail, setTaskOwnerEmail] = useState("");
    const [targetDate, setTargetDate] = useState("");
    const [actionOwnerComments, setActionOwnerComments] = useState("");

    const [original, setOriginal] = useState<any>(null);

    const peoplePickerContext: IPeoplePickerContext = {
        msGraphClientFactory: props.currentSPContext.msGraphClientFactory as any,
        spHttpClient: props.currentSPContext.spHttpClient as any,
        absoluteUrl: props.currentSPContext.pageContext.web.absoluteUrl,
    };

    /** Load item from SharePoint */
    useEffect(() => {
        if (!itemId) {
            setError("No Edit Item found in URL.");
            setLoading(false);
            return;
        }

        const loadItem = async () => {
            try {
                const webUrl = props.context.pageContext.web.absoluteUrl;

                const endpoint =
                    `${webUrl}/_api/web/lists/GetByTitle('GenericTasks')/Items?` +
                    `$select=*,ID,TaskOwner/Title,TaskOwner/EMail,` +
                    `ActionMaster/Title,ActionType/ActionType,ActionSubType/ActionSubType,` +
                    `ParticularsAndDetails,ActionDescription,RelatedStandard/Standard,TypeOfAction/TypeOfAction,` +
                    `ActionOwnerComments,Priority,TargetDate&` +
                    `$expand=TaskOwner,ActionMaster,ActionType,ActionSubType,RelatedStandard,TypeOfAction&` +
                    `$filter=ID eq '${itemId}'`;

                const resp = await fetch(endpoint, {
                    method: "GET",
                    headers: { Accept: "application/json;odata=verbose" },
                });

                if (!resp.ok) throw new Error("Failed to load item");

                const json = await resp.json();
                const item = json.d.results?.[0] || json.d;

                setOriginal(item);

                setPriority(item.Priority ?? "");
                setTaskDescription(item.TaskDescription ?? "");
                setActionOwnerComments(item.ActionOwnerComments ?? "");

                if (item.TargetDate) {
                    const iso = new Date(item.TargetDate).toISOString().slice(0, 10);
                    setTargetDate(iso);
                }

                setTaskOwnerId(item.TaskOwner?.Id ?? null);
                setTaskOwnerEmail(item.TaskOwner?.EMail ?? "");

            } catch (err: any) {
                setError(err.message);
            } finally {
                setLoading(false);
            }
        };

        loadItem();
    }, [itemId]);


    /** Save Handler */
    const onSave = async () => {
        setError("");
        setSaving(true);

        try {
            const payload: any = { ActionOwnerStatus: "Assigned" };

            if (priority !== original.Priority) payload.Priority = priority;
            if (taskDescription !== original.TaskDescription) payload.TaskDescription = taskDescription;

            if (taskOwnerId !== original?.TaskOwner?.Id) payload.TaskOwnerId = taskOwnerId;

            const origDate = original.TargetDate
                ? new Date(original.TargetDate).toISOString().slice(0, 10)
                : "";

            if (origDate !== targetDate) {
                payload.TargetDate = targetDate
                    ? new Date(targetDate + "T00:00:00Z").toISOString()
                    : null;
            }

            if (actionOwnerComments !== original.ActionOwnerComments)
                payload.ActionOwnerComments = actionOwnerComments;

            if (Object.keys(payload).length === 1) {
                alert("No changes detected.");
                setSaving(false);
                return;
            }

            const sp = getSp(props);

            await sp.web.lists
                .getByTitle("GenericTasks")
                .items.getById(Number(itemId))
                .update(payload);

            alert("Task updated successfully.");
            History.goBack();

        } catch (err: any) {
            console.error(err);
            setError(err.message);
        } finally {
            setSaving(false);
        }
    };


    /** Convert email → SharePoint user ID */
    const getUserIdFromEmail = async (email: string): Promise<number | null> => {
        if (!email) return null;

        const resp = await fetch(
            `${siteUrl}/_api/web/siteusers/getByEmail('${email}')`,
            { headers: { Accept: "application/json;odata=verbose" } }
        );

        if (!resp.ok) return null;

        const json = await resp.json();
        return json.d.Id || null;
    };


    return (
        <div style={{ maxWidth: 800, margin: "20px auto", fontFamily: "Poppins, Arial" }}>

            <button
                onClick={() => History.goBack()}
                style={{
                    padding: "8px 14px",
                    background: "#f3f4f6",
                    border: "1px solid #d1d5db",
                    borderRadius: 6,
                    cursor: "pointer",
                    marginBottom: 15,
                }}
            >
                ← Back
            </button>

            <div style={{ padding: 20, borderRadius: 8, background: "#fff", border: "1px solid #e5e7eb" }}>
                <h2>Edit Task</h2>

                {loading ? (
                    <div>Loading...</div>
                ) : error ? (
                    <div style={{ color: "red" }}>{error}</div>
                ) : (
                    <>
                        {/* NEW FIELDS — Read Only */}


                        {/* Action Master */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Action Master</label>
                            <input
                                type="text"
                                value={original?.ActionMaster?.Title || ""}
                                readOnly
                                style={{ width: "100%", padding: 8, borderRadius: 6, border: "1px solid #d1d5db", background: "#f3f4f6" }}
                            />
                        </div>

                        {/* Action Type */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Action Type</label>
                            <input
                                type="text"
                                value={original?.ActionType?.ActionType || ""}
                                readOnly
                                style={{ width: "100%", padding: 8, borderRadius: 6, border: "1px solid #d1d5db", background: "#f3f4f6" }}
                            />
                        </div>

                        {/* Action Sub Type */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Action Sub Type</label>
                            <input
                                type="text"
                                value={original?.ActionSubType?.ActionSubType || ""}
                                readOnly
                                style={{ width: "100%", padding: 8, borderRadius: 6, border: "1px solid #d1d5db", background: "#f3f4f6" }}
                            />
                        </div>

                        {/* Details */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Particulars & Details</label>
                            <textarea
                                rows={3}
                                value={original?.ParticularsAndDetails || ""}
                                readOnly
                                style={{ width: "100%", padding: 8, borderRadius: 6, border: "1px solid #d1d5db", background: "#f3f4f6" }}
                            />
                        </div>

                        {/* Description */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Action Description</label>
                            <textarea
                                rows={3}
                                value={original?.ActionDescription || ""}
                                readOnly
                                style={{ width: "100%", padding: 8, borderRadius: 6, border: "1px solid #d1d5db", background: "#f3f4f6" }}
                            />
                        </div>

                        {/* Related Standard */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Related Standard</label>
                            <input
                                type="text"
                                value={original?.RelatedStandard?.Standard || ""}
                                readOnly
                                style={{ width: "100%", padding: 8, borderRadius: 6, border: "1px solid #d1d5db", background: "#f3f4f6" }}
                            />
                        </div>

                        {/* Type of Action */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Type of Action</label>
                            <input
                                type="text"
                                value={original?.TypeOfAction?.TypeOfAction || ""}
                                readOnly
                                style={{ width: "100%", padding: 8, borderRadius: 6, border: "1px solid #d1d5db", background: "#f3f4f6" }}
                            />
                        </div>




                        {/* Priority */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Priority</label>
                            <select
                                value={priority}
                                onChange={(e) => setPriority(e.target.value)}
                                style={{ width: "100%", padding: 8, borderRadius: 6, border: "1px solid #d1d5db" }}
                            >
                                <option value="">Select Priority</option>
                                <option value="Low">Low</option>
                                <option value="Medium">Medium</option>
                                <option value="High">High</option>
                            </select>
                        </div>

                        {/* Task Description Editable */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Task Description</label>
                            <textarea
                                rows={4}
                                value={taskDescription}
                                onChange={(e) => setTaskDescription(e.target.value)}
                                style={{ width: "100%", padding: 8, borderRadius: 6, border: "1px solid #d1d5db" }}
                            />
                        </div>

                        {/* Task Owner */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Task Owner</label>
                            <PeoplePicker
                                context={peoplePickerContext}
                                personSelectionLimit={5}
                                showtooltip={true}
                                onChange={async (users: any[]) => {
                                    if (users.length > 0) {
                                        const email = users[0].secondaryText;
                                        setTaskOwnerEmail(email);

                                        const userId = await getUserIdFromEmail(email);
                                        setTaskOwnerId(userId);
                                    } else {
                                        setTaskOwnerEmail("");
                                        setTaskOwnerId(null);
                                    }
                                }}
                                principalTypes={[PrincipalType.User]}
                                resolveDelay={800}
                            />
                        </div>

                        {/* Target Date */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Target Date</label>
                            <input
                                type="date"
                                value={targetDate}
                                onChange={(e) => setTargetDate(e.target.value)}
                                style={{ padding: 8, borderRadius: 6, border: "1px solid #d1d5db" }}
                            />
                        </div>

                        {/* Comments */}
                        <div style={{ marginBottom: 14 }}>
                            <label style={{ fontWeight: 600 }}>Action Owner Comments</label>
                            <textarea
                                rows={3}
                                value={actionOwnerComments}
                                onChange={(e) => setActionOwnerComments(e.target.value)}
                                style={{ width: "100%", padding: 8, borderRadius: 6, border: "1px solid #d1d5db" }}
                            />
                        </div>

                        {/* Buttons */}
                        <div style={{ marginTop: 20, display: "flex", gap: 10 }}>
                            <button
                                onClick={() => History.goBack()}
                                style={{
                                    padding: "10px 16px",
                                    background: "#fff",
                                    border: "1px solid #d1d5db",
                                    borderRadius: 6,
                                    cursor: "pointer",
                                }}
                            >
                                Cancel
                            </button>

                            <button
                                onClick={onSave}
                                disabled={saving}
                                style={{
                                    padding: "10px 16px",
                                    background: "#2563eb",
                                    color: "#fff",
                                    border: "none",
                                    borderRadius: 6,
                                    cursor: "pointer",
                                }}
                            >
                                {saving ? "Saving..." : "Save"}
                            </button>
                        </div>
                    </>
                )}
            </div>
        </div>
    );
}
