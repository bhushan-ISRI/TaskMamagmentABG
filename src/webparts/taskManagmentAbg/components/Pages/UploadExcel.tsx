import * as React from "react";
import { ITaskManagmentAbgProps } from "../ITaskManagmentAbgProps";
import "../scss/UploadFile.scss";

import actSubTypeMaster from "../../services/bal/ActSubType";
import { IactSubType } from "../../services/interface/IactSubType";
import { IactTypeMaster } from "../../services/interface/Iacttype";
import StandardMaster from "../../services/interface/ItaskStandardMaster";
import ITypeOfAction from "../../services/interface/TypeOfAction";
import FinancialYearMaster from "../../services/interface/FinancialYearMaster";
import IgenericAction from "../../services/interface/IgenericData";
import { useHistory } from 'react-router-dom'
import * as XLSX from "xlsx";

export const ExcelUploadForm = (props: ITaskManagmentAbgProps) => {
    const History = useHistory()
    // masters
    const [actSubTypes, setActSubTypes] = React.useState<IactSubType[]>([]);
    const [actTypes, setActTypes] = React.useState<IactTypeMaster[]>([]);
    const [standards, setStandards] = React.useState<StandardMaster[]>([]);
    const [typesOfAction, setTypesOfAction] = React.useState<ITypeOfAction[]>([]);
    const [finYears, setFinYears] = React.useState<FinancialYearMaster[]>([]);
    const [genericData, setGenericData] = React.useState<IgenericAction[]>([]);
    const [users, setUsers] = React.useState<any[]>([]);

    // excel + ui
    const [file, setFile] = React.useState<File | null>(null);
    const [validRows, setValidRows] = React.useState<any[]>([]);
    const [invalidRows, setInvalidRows] = React.useState<any[]>([]);
    const [errors, setErrors] = React.useState<string[]>([]);
    const [mastersLoaded, setMastersLoaded] = React.useState(false);
    const [uploading, setUploading] = React.useState(false);
    const [uploadedCount, setUploadedCount] = React.useState(0);

    // ---------- load master data ----------
    React.useEffect(() => {
        (async () => {
            try {
                const api = actSubTypeMaster();

                const [
                    subTypes,
                    atypes,
                    stds,
                    toas,
                    fys,
                    usersResp,
                    generics
                ] = await Promise.all([
                    api.getAllIDocumentTypes("Id,ActionSubType", "", "", { column: "Id", isAscending: false }, 5000, props),
                    api.getAllActionType("Id,ActionType", "", "", { column: "Id", isAscending: false }, 5000, props),
                    api.getTaskStandardMaster("Id,Standard", "", "", { column: "Id", isAscending: false }, 5000, props),
                    api.getTypeofAction("Id,TypeOfAction", "", "", { column: "Id", isAscending: false }, 5000, props),
                    api.getFinancialYearMaster("Id,FinancialYear", "", "", { column: "Id", isAscending: false }, 5000, props),
                    api.getUserInfo(props),
                    api.getGenericActions("Id,SrNo", "", "", { column: "Id", isAscending: false }, 5000, props)
                ]);

                setActSubTypes(subTypes || []);
                setActTypes(atypes || []);
                setStandards(stds || []);
                setTypesOfAction(toas || []);
                setFinYears(fys || []);
                setUsers(usersResp || []);
                setGenericData(generics || []);

                setMastersLoaded(true);
                console.log("Master data loaded");
            } catch (err) {
                console.error("Error loading master data", err);
                setMastersLoaded(false);
            }
        })();
    }, [props]);

    // ---------- helpers: header mapping ----------
    const normalizeRow = (rawRow: any) => {
        const mapKey = (k: string) => k ? k.toString().trim().toLowerCase().replace(/[\s_]/g, "") : "";
        const normalized: any = {};

        const lookup: Record<string, string> = {
            srno: "SrNo",
            "srno.": "SrNo",
            "sr_no": "SrNo",
            "sr no": "SrNo",
            sn: "SrNo",

            financialyear: "FinancialYear",
            financial_year: "FinancialYear",
            finyear: "FinancialYear",

            actionmaster: "ActionMaster",
            action_master: "ActionMaster",

            actiontype: "ActionType",
            action_type: "ActionType",

            actionsubtype: "ActionSubType",
            action_sub_type: "ActionSubType",
            action_subtype: "ActionSubType",

            particularsanddetails: "ParticularsAndDetails",
            particulars: "ParticularsAndDetails",
            details: "ParticularsAndDetails",

            actiondescription: "ActionDescription",
            description: "ActionDescription",

            relatedstandard: "RelatedStandard",
            related_standard: "RelatedStandard",

            typeofaction: "TypeOfAction",
            type_of_action: "TypeOfAction",

            actionmastercomments: "ActionMasterComments",
            actionmastercomment: "ActionMasterComments",

            actionowner: "ActionOwner",
            action_owner: "ActionOwner",

            actionunit: "ActionUnit",
            action_unit: "ActionUnit",

            assessmentyear: "AssessmentYear",
            assessment_year: "AssessmentYear"
        };

        Object.keys(rawRow).forEach(k => {
            const lk = mapKey(k);
            const mapped = lookup[lk];
            if (mapped) normalized[mapped] = rawRow[k];
            else {
                normalized[k] = rawRow[k];
            }
        });

        return normalized;
    };

    // ---------- file input ----------
    const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const f = e.target.files?.[0] || null;
        setFile(f);
        console.log("Selected file:", f);
    };

    // ---------- read excel ----------
    const readExcel = () => {
        if (!file) {
            alert("Please select an Excel file");
            return;
        }
        if (!mastersLoaded) {
            alert("Master data still loading — wait a moment.");
            return;
        }

        const reader = new FileReader();

        reader.onload = (e) => {
            try {
                let data = e.target?.result;
                let workbook;
                if (data instanceof ArrayBuffer) {
                    workbook = XLSX.read(new Uint8Array(data), { type: "array" });
                } else {
                    workbook = XLSX.read(data as string, { type: "binary" });
                }

                if (!workbook.SheetNames.length) {
                    alert("No sheets found in Excel file");
                    return;
                }

                const sheet = workbook.Sheets[workbook.SheetNames[0]];
                const rawRows: any[] = XLSX.utils.sheet_to_json(sheet, { defval: "" });

                console.log("Raw parsed rows:", rawRows.length, rawRows.slice(0, 3));
                if (!rawRows.length) {
                    alert("Excel sheet is empty or headers mismatch");
                    return;
                }

                if (rawRows.length > 100) {
                    alert("Maximum line item can be added up to 100 numbers. Please split your file.");
                    return;
                }

                const rows = rawRows.map(r => normalizeRow(r));

                validateExcel(rows);
            } catch (err) {
                console.error("Excel Parse Error:", err);
                alert("Failed to parse Excel. See console for details.");
            }
        };

        reader.readAsArrayBuffer(file);
    };

    // ---------- validation ----------
    const validateExcel = (rows: any[]) => {
        const valid: any[] = [];
        const invalid: any[] = [];
        const errorList: string[] = [];

        const srCount: Record<string, number> = {};
        rows.forEach(r => {
            const s = (r.SrNo ?? "").toString().trim();
            if (s) srCount[s] = (srCount[s] || 0) + 1;
        });

        rows.forEach((row, index) => {
            const rowErrors: string[] = [];
            const rowNo = index + 1;

            const SrNo = (row.SrNo ?? "").toString().trim();
            const FinancialYear = (row.FinancialYear ?? "").toString().trim();
            const ActionMaster = (row.ActionMaster ?? "").toString().trim();
            const ActionType = (row.ActionType ?? "").toString().trim();
            const ActionSubType = (row.ActionSubType ?? "").toString().trim();
            const ParticularsAndDetails = (row.ParticularsAndDetails ?? "").toString().trim();
            const ActionDescription = (row.ActionDescription ?? "").toString().trim();
            const RelatedStandard = (row.RelatedStandard ?? "").toString().trim();
            const TypeOfAction = (row.TypeOfAction ?? "").toString().trim();
            const ActionOwner = (row.ActionOwner ?? "").toString().trim();
            const ActionUnit = (row.ActionUnit ?? "").toString().trim();
            const AssessmentYear = (row.AssessmentYear ?? "").toString().trim();

            // if (!SrNo) {
            //     rowErrors.push(`Row ${rowNo}: SrNo cannot be empty`);
            // } else {
            //     if (srCount[SrNo] > 1) {
            //         rowErrors.push(`Row ${rowNo}: SrNo "${SrNo}" is duplicated in uploaded file`);
            //     }
            //     const existsSP = genericData.find(g => String(g.SrNo).trim() === SrNo);
            //     if (existsSP) {
            //         rowErrors.push(`Row ${rowNo}: SrNo "${SrNo}" already exists in system`);
            //     }
            // }

            if (!FinancialYear) {
                rowErrors.push(`Row ${rowNo}: FinancialYear cannot be empty`);
            } else {
                const fy = finYears.find(f => String(f.FinancialYear).trim() === FinancialYear);
                if (!fy) rowErrors.push(`Row ${rowNo}: FinancialYear "${FinancialYear}" not found in master`);
            }

            if (!ActionMaster) {
                rowErrors.push(`Row ${rowNo}: ActionMaster cannot be empty`);
            } else {
                const userFound = users.find(u => {
                    const title = (u.Title || "").toString().toLowerCase().trim();
                    const email = ((u.Email || u.EMail) || "").toString().toLowerCase().trim();
                    const cell = ActionMaster.toLowerCase();
                    return cell && (title === cell || email === cell);
                });
                if (!userFound) rowErrors.push(`Row ${rowNo}: ActionMaster "${ActionMaster}" not found (match Title or Email)`);
            }

            if (!ActionType) {
                rowErrors.push(`Row ${rowNo}: ActionType cannot be empty`);
            } else {
                const typeFound = actTypes.find(a => (a.ActionType || "").toString().trim() === ActionType);
                if (!typeFound) rowErrors.push(`Row ${rowNo}: ActionType "${ActionType}" not found in master`);
            }

            if (!ActionSubType) {
                rowErrors.push(`Row ${rowNo}: ActionSubType cannot be empty`);
            } else {
                const subFound = actSubTypes.find(a => (a.ActionSubType || "").toString().trim() === ActionSubType);
                if (!subFound) rowErrors.push(`Row ${rowNo}: ActionSubType "${ActionSubType}" not found in master`);
            }

            if (!ParticularsAndDetails) rowErrors.push(`Row ${rowNo}: ParticularsAndDetails cannot be empty`);
            if (!ActionDescription) rowErrors.push(`Row ${rowNo}: ActionDescription cannot be empty`);

            if (!RelatedStandard) {
                rowErrors.push(`Row ${rowNo}: RelatedStandard cannot be empty`);
            } else {
                const rstd = standards.find(s => (s.Standard || "").toString().trim() === RelatedStandard);
                if (!rstd) rowErrors.push(`Row ${rowNo}: RelatedStandard "${RelatedStandard}" not found in master`);
            }

            if (!TypeOfAction) {
                rowErrors.push(`Row ${rowNo}: TypeOfAction cannot be empty`);
            } else {
                const toa = typesOfAction.find(t => (t.TypeOfAction || "").toString().trim() === TypeOfAction);
                if (!toa) rowErrors.push(`Row ${rowNo}: TypeOfAction "${TypeOfAction}" not found in master`);
            }

            if (!ActionOwner) {
                rowErrors.push(`Row ${rowNo}: ActionOwner cannot be empty`);
            } else {
                const ownerFound = users.find(u => {
                    const title = (u.Title || "").toString().toLowerCase().trim();
                    const email = ((u.Email || u.EMail) || "").toString().toLowerCase().trim();
                    const cell = ActionOwner.toLowerCase();
                    return cell && (title === cell || email === cell);
                });
                if (!ownerFound) rowErrors.push(`Row ${rowNo}: ActionOwner "${ActionOwner}" not found (match Title or Email)`);
            }

            if (!ActionUnit) rowErrors.push(`Row ${rowNo}: ActionUnit cannot be empty`);

            if (!AssessmentYear) {
                rowErrors.push(`Row ${rowNo}: AssessmentYear cannot be empty`);
            } else {
                const normalize = (val: any) => val?.toString().trim().replace(/\s+/g, "").replace(/-/g, "").toLowerCase();

                const ay = finYears.find(
                    f => normalize(f.FinancialYear) === normalize(AssessmentYear)
                );

                if (!ay) {
                    rowErrors.push(`Row ${rowNo}: AssessmentYear "${AssessmentYear}" not found in master`);
                }
            }

            if (rowErrors.length > 0) {
                invalid.push({ rowNo, row, errors: rowErrors });
                errorList.push(...rowErrors);
            } else {
                valid.push(row);
            }
        });

        setValidRows(valid);
        setInvalidRows(invalid);
        setErrors(errorList);

        console.log("Validation complete", { validCount: valid.length, invalidCount: invalid.length });
        if (errorList.length) {
            alert(`Validation finished with ${invalid.length} invalid rows. See errors panel.`);
        } else {
            alert(`Validation success — ${valid.length} rows are valid and ready to upload.`);
        }
    };

    // ---------- map row to payload ----------
    const mapExcelRowToPayload = (row: any) => {
        const fy = finYears.find(f => String(f.FinancialYear).trim() === String(row.FinancialYear).trim());
        const at = actTypes.find(f => String(f.ActionType).trim() === String(row.ActionType).trim());
        const ast = actSubTypes.find(f => String(f.ActionSubType).trim() === String(row.ActionSubType).trim());
        const st = standards.find(f => String(f.Standard).trim() === String(row.RelatedStandard).trim());
        const toa = typesOfAction.find(f => String(f.TypeOfAction).trim() === String(row.TypeOfAction).trim());

        const actMaster = users.find(u => {
            const title = (u.Title || "").toString().toLowerCase();
            const email = ((u.Email || u.EMail) || "").toString().toLowerCase();
            const cell = (row.ActionMaster || "").toString().toLowerCase();
            return cell && (title === cell || email === cell);
        });

        const actOwner = users.find(u => {
            const title = (u.Title || "").toString().toLowerCase();
            const email = ((u.Email || u.EMail) || "").toString().toLowerCase();
            const cell = (row.ActionOwner || "").toString().toLowerCase();
            return cell && (title === cell || email === cell);
        });

        const assYear = finYears.find(f => String(f.FinancialYear).trim() === String(row.AssessmentYear).trim());

        return {
            SrNo: String(row.SrNo).trim(),
            FinancialYearId: fy?.Id ?? null,
            ActionMasterId: actMaster?.Id ?? null,
            ActionTypeId: at?.Id ?? null,
            ActionSubTypeId: ast?.Id ?? null,
            ParticularsAndDetails: row.ParticularsAndDetails ?? "",
            ActionDescription: row.ActionDescription ?? "",
            RelatedStandardId: st?.Id ?? null,
            TypeOfActionId: toa?.Id ?? null,
            ActionMasterComments: row.ActionMasterComments ?? "",
            ActionOwnerId: actOwner?.Id ?? null,
            ActionUnit: row.ActionUnit ?? "",
            AssessmentYearId: assYear?.Id ?? null,
            ActionMasterStatus: "Not Released"
        };
    };

    // ---------- submit valid rows ----------
    const submitValidRows = async () => {
        if (!mastersLoaded) {
            alert("Master data not ready.");
            return;
        }
        if (validRows.length === 0) {
            alert("There are no validated rows to submit.");
            return;
        }
        if (invalidRows.length > 0) {
            if (!confirm(`There are ${invalidRows.length} invalid rows. Do you still want to upload only ${validRows.length} valid rows?`)) {
                return;
            }
        }

        setUploading(true);
        setUploadedCount(0);

        const api = actSubTypeMaster();

        try {
            for (let i = 0; i < validRows.length; i++) {
                const row = validRows[i];
                const payload = mapExcelRowToPayload(row);

                await api.createGenericAction(payload, props);

                setUploadedCount(prev => prev + 1);
            }

            alert(`Upload complete. ${uploadedCount + validRows.length} rows processed.`);
            History.push("/ActionMaster")
        } catch (err) {
            console.error("Error uploading rows", err);
            alert("Upload failed for one or more rows. Check console for details.");
        } finally {
            setUploading(false);
        }
    };

    // ---------- render ----------
    return (
        <div className="excel-wrapper">

            {/* Header */}
            <div className="excel-header">
                <h2>Import Excel</h2>
            </div>

            {/* Card Wrapper */}
            <div className="excel-card">

                {/* File Input */}
                <div className="file-input">
                    <input type="file" accept=".xls,.xlsx" onChange={handleFileChange} className="form-control" />
                </div>

                {/* Buttons */}
                <div className="excel-btn-row">
                    <button
                        className="excel-btn primary"
                        onClick={readExcel}
                        disabled={!file || !mastersLoaded || uploading}
                    >
                        Read Excel
                    </button>

                    <button
                        className="excel-btn success"
                        onClick={submitValidRows}
                        disabled={uploading || validRows.length === 0}
                    >
                        {uploading ? `Uploading... ${uploadedCount}/${validRows.length}` : "Upload Valid Rows"}
                    </button>
                    
                        <button className="back-btn" onClick={() => History.goBack()}>
                            ← Back
                        </button>
                    

                    <div style={{ alignSelf: "center", color: mastersLoaded ? "green" : "red", fontWeight: 600 }}>
                        {mastersLoaded ? "Masters Loaded" : "Loading master data..."}
                    </div>
                </div>

                {/* Error Section */}
                {errors.length > 0 && (
                    <div className="error-box">
                        <strong>Validation Errors:</strong>
                        <div>
                            {errors.slice(0, 100).map((e, i) => (
                                <div key={i}>{e}</div>
                            ))}
                            {errors.length > 100 && (
                                <div>…and {errors.length - 100} more</div>
                            )}
                        </div>
                    </div>
                )}

                {/* Valid / Invalid Summary */}
                <div className="row-summary">
                    Valid rows: {validRows.length} &nbsp;&nbsp; | &nbsp;&nbsp;
                    Invalid rows: {invalidRows.length}
                </div>

                {/* Invalid Rows */}
                {invalidRows.length > 0 && (
                    <div className="invalid-preview">
                        <h5>Invalid rows (first 20)</h5>
                        <ul>
                            {invalidRows.slice(0, 20).map((it: any, idx: number) => (
                                <li key={idx}>
                                    <strong>Row {it.rowNo}:</strong> {it.errors.join(" | ")}
                                </li>
                            ))}
                        </ul>
                    </div>
                )}

                {/* Valid Table */}
                {validRows.length > 0 && (
                    <div className="excel-table-wrapper">
                        <h4>Valid Rows (Preview)</h4>
                        <table className="table-glass">
                            <thead>
                                <tr>
                                    {Object.keys(validRows[0]).map((col, i) => (
                                        <th key={i}>{col}</th>
                                    ))}
                                </tr>
                            </thead>
                            <tbody>
                                {validRows.map((row, i) => (
                                    <tr key={i}>
                                        {Object.keys(validRows[0]).map((col, j) => (
                                            <td key={j}>{row[col]}</td>
                                        ))}
                                    </tr>
                                ))}
                            </tbody>
                        </table>
                    </div>
                )}
            </div>
        </div>
    );

};
