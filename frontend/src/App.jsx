import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FileText,
  History,
  Layers,
  Plus,
  RefreshCw,
  Search,
  Settings,
  ShieldAlert,
  Trash2,
  Upload,
} from "lucide-react";

const TABS = [
  { id: "generate", label: "Generate Payment Order", icon: FileText },
  { id: "new-entry", label: "New Entry", icon: Plus },
  { id: "entry-management", label: "Entry Management", icon: Settings },
  { id: "directory", label: "Case Directory", icon: Layers },
  { id: "history", label: "Generation History", icon: History },
];

const DEFAULT_CASE_PREFIX = "OA (IIu)/MCC/";
const CUSTOM_CASE_PREFIX = "__CUSTOM__";
const OTHER_RAILWAY = "__OTHER__";
const RAILWAY_OPTIONS = [
  "Central Railway",
  "Western Railway",
  "Eastern Railway",
  "East Central Railway",
  "East Coast Railway",
  "Northern Railway",
  "North Central Railway",
  "North Eastern Railway",
  "Northeast Frontier Railway",
  "North Western Railway",
  "Southern Railway",
  "South Central Railway",
  "South Eastern Railway",
  "South East Central Railway",
  "South Western Railway",
  "West Central Railway",
  "Metro Railway Kolkata",
  "Konkan Railway",
];

function newEntryApplicant() {
  return {
    name: "",
    account_no: "",
    bank_name: "",
    branch_name: "",
    ifsc_code: "",
    aadhar: "",
    pan: "",
    neft: "0",
    fdr: "0",
    total_compensation: "0",
    compensation_type: "FD",
    judgement_text: "",
  };
}

function emptyNewEntryDraft() {
  return {
    case_prefix: DEFAULT_CASE_PREFIX,
    custom_case_prefix: "",
    case_number: "",
    respondent_railway: "",
    other_railway: "",
    date_of_decree: "",
    decreed_amount: "0",
    interest_amount: "0",
    total_deposited: "0",
    date_of_deposit: "",
    utr_no: "",
    declared_beneficiaries: "1",
    verification_date: "",
    address: "",
    advocate: "",
    applicants: [newEntryApplicant()],
  };
}

function SeverityBadge({ severity }) {
  if (severity === "error") {
    return (
      <span className="inline-flex items-center gap-1 rounded-full bg-red-100 px-2 py-0.5 text-xs font-semibold text-red-700">
        <ShieldAlert className="h-3.5 w-3.5" /> Error
      </span>
    );
  }
  if (severity === "warning") {
    return (
      <span className="inline-flex items-center gap-1 rounded-full bg-amber-100 px-2 py-0.5 text-xs font-semibold text-amber-800">
        <AlertTriangle className="h-3.5 w-3.5" /> Warning
      </span>
    );
  }
  return (
    <span className="inline-flex items-center gap-1 rounded-full bg-sky-100 px-2 py-0.5 text-xs font-semibold text-sky-700">
      Info
    </span>
  );
}

function InputField({
  label,
  value,
  onChange,
  placeholder = "",
  className = "",
  type = "text",
  inputMode,
  maxLength,
}) {
  return (
    <label className={`block ${className}`}>
      <span className="mb-1 block text-xs font-medium text-slate-600">{label}</span>
      <input
        type={type}
        value={value ?? ""}
        onChange={(e) => onChange(e.target.value)}
        placeholder={placeholder}
        inputMode={inputMode}
        maxLength={maxLength}
        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 shadow-xs focus:border-indigo-500 focus:ring-2 focus:ring-indigo-200 focus:outline-none"
      />
    </label>
  );
}

function SelectField({ label, value, onChange, options, className = "" }) {
  return (
    <label className={`block ${className}`}>
      <span className="mb-1 block text-xs font-medium text-slate-600">{label}</span>
      <select
        value={value}
        onChange={(event) => onChange(event.target.value)}
        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 shadow-xs focus:border-indigo-500 focus:ring-2 focus:ring-indigo-200 focus:outline-none"
      >
        {options.map((option) => (
          <option key={option.value} value={option.value}>
            {option.label}
          </option>
        ))}
      </select>
    </label>
  );
}

function validateNewEntryDraft(draft) {
  if (!draft.case_number.trim()) return "Case number is required.";
  if (draft.case_prefix === CUSTOM_CASE_PREFIX && !draft.custom_case_prefix.trim()) {
    return "Enter a custom case prefix.";
  }
  if (draft.respondent_railway === OTHER_RAILWAY && !draft.other_railway.trim()) {
    return "Enter the respondent railway name.";
  }
  for (const [index, applicant] of draft.applicants.entries()) {
    const label = `Beneficiary #${index + 1}`;
    if (!applicant.name.trim()) return `${label}: applicant name is required.`;
    if (applicant.account_no.trim() && !/^\d{9,18}$/.test(applicant.account_no.trim())) {
      return `${label}: account number must contain 9 to 18 digits.`;
    }
    if (applicant.aadhar.trim() && !/^\d{12}$/.test(applicant.aadhar.replace(/[\s-]/g, ""))) {
      return `${label}: Aadhaar must contain exactly 12 digits.`;
    }
    if (applicant.pan.trim() && !/^[A-Z]{5}\d{4}[A-Z]$/i.test(applicant.pan.trim())) {
      return `${label}: PAN must be in the format ABCDE1234F.`;
    }
    if (applicant.ifsc_code.trim() && !/^[A-Z]{4}0[A-Z0-9]{6}$/i.test(applicant.ifsc_code.trim())) {
      return `${label}: IFSC must be 11 characters, e.g. SBIN0001234.`;
    }
  }
  return "";
}
export default function App() {
  const [activeTab, setActiveTab] = useState("generate");
  const [config, setConfig] = useState(null);
  const [sheets, setSheets] = useState([]);
  const [selectedSheet, setSelectedSheet] = useState("__ALL__");
  const [caseQuery, setCaseQuery] = useState("");
  const [allCases, setAllCases] = useState([]);
  const [dirSearch, setDirSearch] = useState("");
  const [dirFilterDup, setDirFilterDup] = useState(false);
  const [historyItems, setHistoryItems] = useState([]);

  const [loadedCase, setLoadedCase] = useState(null);
  const [draft, setDraft] = useState(null);
  const [validation, setValidation] = useState(null);
  const [loadingCase, setLoadingCase] = useState(false);
  const [generating, setGenerating] = useState(false);
  const [ackErrors, setAckErrors] = useState(false);
  const [showBankSettings, setShowBankSettings] = useState(false);
  const [statusMsg, setStatusMsg] = useState(null);
  const [generatedResult, setGeneratedResult] = useState(null);

  const fileInputRef = useRef(null);
  const [newEntryDraft, setNewEntryDraft] = useState(emptyNewEntryDraft);
  const [newEntryItems, setNewEntryItems] = useState([]);
  const [pendingEntryCount, setPendingEntryCount] = useState(0);
  const [loadingNewEntries, setLoadingNewEntries] = useState(false);
  const [savingNewEntry, setSavingNewEntry] = useState(false);
  const [mergingEntries, setMergingEntries] = useState(false);
  const [mergeConflicts, setMergeConflicts] = useState(null);
  const [selectedEntryIds, setSelectedEntryIds] = useState([]);
  const [entrySearch, setEntrySearch] = useState("");
  const [entryStatusFilter, setEntryStatusFilter] = useState("all");
  const [entryActivity, setEntryActivity] = useState([]);
  const [entryBackups, setEntryBackups] = useState([]);
  const [editingEntryId, setEditingEntryId] = useState(null);
  const [detailsEntryId, setDetailsEntryId] = useState(null);

  async function refreshMetadata() {
    try {
      const [cfgRes, sheetsRes] = await Promise.all([
        fetch("/api/config"),
        fetch("/api/sheets"),
      ]);
      const cfgData = await cfgRes.json();
      setConfig(cfgData);
      if (sheetsRes.ok) {
        const shData = await sheetsRes.json();
        setSheets(shData.sheets || []);
      }
    } catch (err) {
      setStatusMsg({ type: "error", text: `Failed to load config: ${err.message}` });
    }
  }

  async function loadDirectory(sheet = "Single_App") {
    try {
      const res = await fetch(`/api/cases?sheet=${encodeURIComponent(sheet)}`);
      if (res.ok) {
        const data = await res.json();
        setAllCases(data.cases || []);
      }
    } catch {
      // ignore
    }
  }

  async function loadHistory() {
    try {
      const res = await fetch("/api/history");
      if (res.ok) {
        const data = await res.json();
        setHistoryItems(data.items || []);
      }
    } catch {
      // ignore
    }
  }

  async function loadNewEntries() {
    setLoadingNewEntries(true);
    try {
      const res = await fetch("/api/new-entries");
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.detail || "Failed to load staged entries.");
      }
      setNewEntryItems(data.entries || []);
      setPendingEntryCount(data.pending_count || 0);
      setSelectedEntryIds((selected) =>
        selected.filter((entryId) =>
          (data.entries || []).some(
            (entry) => entry.entry_id === entryId && entry.status.toLowerCase() === "pending"
          )
        )
      );
    } catch (err) {
      setStatusMsg({ type: "error", text: `Could not load staged entries: ${err.message}` });
    } finally {
      setLoadingNewEntries(false);
    }
  }

  async function loadEntryManagement() {
    const [backupRes, activityRes] = await Promise.all([
      fetch("/api/new-entries/backups"),
      fetch("/api/new-entries/activity"),
    ]);
    const backupData = await backupRes.json();
    const activityData = await activityRes.json();
    if (!backupRes.ok || !activityRes.ok) {
      throw new Error(
        backupData.detail || activityData.detail || "Could not load management history."
      );
    }
    setEntryBackups(backupData.backups || []);
    setEntryActivity(activityData.events || []);
    await loadNewEntries();
  }

  useEffect(() => {
    refreshMetadata();
    loadDirectory("__ALL__");
    loadHistory();
  }, []);

  // Live validate draft whenever it changes
  useEffect(() => {
    if (!draft) {
      setValidation(null);
      return;
    }
    const timer = setTimeout(async () => {
      try {
        const res = await fetch("/api/validate", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(draft),
        });
        if (res.ok) {
          setValidation(await res.json());
        }
      } catch {
        // ignore transient errors
      }
    }, 180);
    return () => clearTimeout(timer);
  }, [draft]);

  function buildDraftFromCase(rec, cfg) {
    const bank = cfg?.bank_defaults || {};
    return {
      case_no_raw: rec.case_no_raw,
      case_prefix: rec.case_prefix,
      case_no_full: rec.case_no_full,
      source_sheet: rec.source_sheet,
      source_rows: rec.source_rows || [],
      letter_date: cfg?.today_date || "",
      intimation_date: bank.default_intimation_date || "NA",
      verification_date: rec.verification_date || "",
      respondent_railway: rec.respondent_railway || "",
      date_of_decree: rec.date_of_decree || "",
      decreed_amount: rec.decreed_amount || "0",
      interest_rate_text: "9 % interest",
      interest_amount: rec.interest_amount || "0",
      total_deposited: rec.total_deposited || "0",
      date_of_deposit: rec.date_of_deposit || "",
      utr_no: rec.utr_no || "",
      address: rec.address || "",
      advocate: rec.advocate || "",
      suitors_account_no: bank.suitors_account_no || "42831274963",
      bank_name: bank.bank_name || "State Bank of India,",
      bank_branch: bank.bank_branch || "THE International,",
      bank_address:
        bank.bank_address || "16 Maharshi Karve Road, Churchgate, Mumbai – 400 020.",
      signatory_name: bank.signatory_name || "Prakash Parmar",
      signatory_title: bank.signatory_title || "Additional Registrar",
      bench_code: bank.bench_code || "RCT BB",
      bench_city: bank.bench_city || "RCT Mumbai",
      order_sheet_date: "",
      applicants: rec.applicants || [],
      template_name: cfg?.default_template || "payment_order_template.docx",
      annexure_a: false,
      export_pdf: false,
      allow_warnings: true,
    };
  }

  async function handleFetchCase(targetCaseNo, sheetOverride = null, groupId = null) {
    const cno = (targetCaseNo ?? caseQuery).trim();
    if (!cno) return;
    setLoadingCase(true);
    setStatusMsg(null);
    setGeneratedResult(null);
    setAckErrors(false);

    const sheetParam = sheetOverride || selectedSheet || "__ALL__";
    const params = new URLSearchParams({ case_no: cno, sheet: sheetParam });
    if (groupId) params.set("group_id", groupId);

    try {
      const res = await fetch(`/api/case?${params.toString()}`);
      if (!res.ok) {
        const err = await res.json();
        setStatusMsg({ type: "error", text: err.detail || "Case not found." });
        setLoadedCase(null);
        setDraft(null);
        return;
      }
      const data = await res.json();
      setLoadedCase(data);
      setDraft(buildDraftFromCase(data, config));
      setCaseQuery(data.case_no_raw);
      setActiveTab("generate");
    } catch (err) {
      setStatusMsg({ type: "error", text: `Error fetching case: ${err.message}` });
    } finally {
      setLoadingCase(false);
    }
  }

  function updateDraftField(field, value) {
    setDraft((prev) => ({ ...prev, [field]: value }));
  }

  function handlePrefixPresetChange(newPrefix) {
    setDraft((prev) => {
      if (!prev) return prev;
      const full =
        newPrefix === "__CUSTOM__"
          ? prev.case_no_full
          : `${newPrefix}${prev.case_no_raw}`;
      return {
        ...prev,
        case_prefix: newPrefix === "__CUSTOM__" ? "" : newPrefix,
        case_no_full: full,
      };
    });
  }

  function updateApplicant(index, field, value) {
    setDraft((prev) => {
      const next = [...prev.applicants];
      next[index] = { ...next[index], [field]: value };
      return { ...prev, applicants: next };
    });
  }

  function addBlankApplicant() {
    setDraft((prev) => ({
      ...prev,
      applicants: [
        ...prev.applicants,
        {
          sr_no: prev.applicants.length + 1,
          name: "",
          account_no: "",
          bank_name: "",
          branch_name: "",
          ifsc_code: "",
          aadhar: "",
          pan: "",
          neft: "0",
          fdr: "0",
          total_compensation: "0",
          compensation_type: "FD",
          judgement_text: "",
          dd_title: "",
        },
      ],
    }));
  }

  function removeApplicant(index) {
    setDraft((prev) => {
      const filtered = prev.applicants
        .filter((_, idx) => idx !== index)
        .map((a, idx) => ({ ...a, sr_no: idx + 1 }));
      return { ...prev, applicants: filtered };
    });
  }

  function updateNewEntryField(field, value) {
    setNewEntryDraft((prev) => ({ ...prev, [field]: value }));
  }

  function updateNewEntryApplicant(index, field, value) {
    setNewEntryDraft((prev) => ({
      ...prev,
      applicants: prev.applicants.map((applicant, applicantIndex) =>
        applicantIndex === index
          ? { ...applicant, [field]: value }
          : applicant
      ),
    }));
  }

  function addNewEntryApplicant() {
    setNewEntryDraft((prev) => {
      const applicants = [...prev.applicants, newEntryApplicant()];
      return {
        ...prev,
        applicants,
        declared_beneficiaries: String(applicants.length),
      };
    });
  }

  function removeNewEntryApplicant(index) {
    setNewEntryDraft((prev) => {
      const applicants =
        prev.applicants.length > 1
          ? prev.applicants.filter((_, applicantIndex) => applicantIndex !== index)
          : prev.applicants;
      return {
        ...prev,
        applicants,
        declared_beneficiaries: String(applicants.length),
      };
    });
  }

  async function handleSaveNewEntry(e) {
    e.preventDefault();
    const validationMessage = validateNewEntryDraft(newEntryDraft);
    if (validationMessage) {
      setStatusMsg({ type: "error", text: validationMessage });
      return;
    }
    setSavingNewEntry(true);
    setStatusMsg(null);
    try {
      const selectedPrefix =
        newEntryDraft.case_prefix === CUSTOM_CASE_PREFIX
          ? newEntryDraft.custom_case_prefix.trim()
          : newEntryDraft.case_prefix;
      const prefix = selectedPrefix
        ? `${selectedPrefix.replace(/\/+$/, "")}/`
        : "";
      const respondentRailway =
        newEntryDraft.respondent_railway === OTHER_RAILWAY
          ? newEntryDraft.other_railway.trim()
          : newEntryDraft.respondent_railway;
      const payload = {
        ...newEntryDraft,
        case_no_raw: `${prefix}${newEntryDraft.case_number.trim()}`,
        respondent_railway: respondentRailway,
      };
      delete payload.case_prefix;
      delete payload.custom_case_prefix;
      delete payload.case_number;
      delete payload.other_railway;
      const isEditing = Boolean(editingEntryId);
      const res = await fetch(
        isEditing ? `/api/new-entries/${editingEntryId}` : "/api/new-entries",
        {
        method: isEditing ? "PUT" : "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
        }
      );
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.detail || "Failed to save entry.");
      }
      setNewEntryDraft(emptyNewEntryDraft());
      setEditingEntryId(null);
      setMergeConflicts(null);
      setStatusMsg({ type: "success", text: data.message });
      await loadEntryManagement();
    } catch (err) {
      setStatusMsg({ type: "error", text: `Could not save entry: ${err.message}` });
    } finally {
      setSavingNewEntry(false);
    }
  }

  async function handleMergeNewEntries(confirmExistingCases = false) {
    if (selectedEntryIds.length === 0) {
      setStatusMsg({ type: "error", text: "Select one or more pending entries to merge." });
      return;
    }
    setMergingEntries(true);
    setStatusMsg(null);
    try {
      const res = await fetch("/api/new-entries/merge", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          confirm_existing_cases: confirmExistingCases,
          entry_ids: selectedEntryIds,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.detail || "Merge failed.");
      }
      if (data.requires_confirmation) {
        setMergeConflicts(data.conflicts || []);
        setStatusMsg({
          type: "error",
          text: "Some case numbers already exist. Review the warning below before confirming.",
        });
        return;
      }
      setMergeConflicts(null);
      setSelectedEntryIds([]);
      setStatusMsg({
        type: "success",
        text: data.backup_filename
          ? `${data.message} Backup: ${data.backup_filename}`
          : data.message,
      });
      await Promise.all([
        loadEntryManagement(),
        loadDirectory("__ALL__"),
      ]);
    } catch (err) {
      setStatusMsg({ type: "error", text: `Could not merge entries: ${err.message}` });
    } finally {
      setMergingEntries(false);
    }
  }

  async function startEditingEntry(entry) {
    try {
      const res = await fetch(
        `/api/new-entries/${encodeURIComponent(entry.entry_id)}/details`
      );
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.detail || "Could not load entry details.");
      }
      const details = data.details;
      const fullCaseNo = details.case_no_raw || "";
      const presets = [...(config?.case_prefix?.presets || [])]
        .filter(Boolean)
        .sort((left, right) => right.length - left.length);
      const matchingPrefix = presets.find((prefix) => fullCaseNo.startsWith(prefix));
      let casePrefix = matchingPrefix || "";
      let caseNumber = matchingPrefix ? fullCaseNo.slice(matchingPrefix.length) : fullCaseNo;
      let customCasePrefix = "";
      if (!matchingPrefix) {
        const suffix = fullCaseNo.match(/(\d+\s*\/\s*\d+)$/);
        if (suffix) {
          caseNumber = suffix[1];
          customCasePrefix = fullCaseNo.slice(0, -suffix[1].length);
          casePrefix = CUSTOM_CASE_PREFIX;
        }
      }
      const knownRailway = RAILWAY_OPTIONS.includes(details.respondent_railway);
      setNewEntryDraft({
        ...emptyNewEntryDraft(),
        ...details,
        case_prefix: casePrefix,
        custom_case_prefix: customCasePrefix,
        case_number: caseNumber,
        respondent_railway: knownRailway
          ? details.respondent_railway
          : details.respondent_railway
            ? OTHER_RAILWAY
            : "",
        other_railway: knownRailway ? "" : details.respondent_railway || "",
        applicants: details.applicants?.length
          ? details.applicants.map((applicant) => ({ ...newEntryApplicant(), ...applicant }))
          : [newEntryApplicant()],
      });
      setEditingEntryId(entry.entry_id);
      setActiveTab("new-entry");
      setStatusMsg(null);
    } catch (err) {
      setStatusMsg({ type: "error", text: `Could not load entry for editing: ${err.message}` });
    }
  }

  async function handleEntryAction(entry, action) {
    const prompts = {
      discard: `Discard pending entry ${entry.case_no_raw}? It can be reopened later.`,
      reopen: `Reopen entry ${entry.case_no_raw} as Pending?`,
      rollback:
        `Roll back ${entry.case_no_raw} from Single_App? The app will verify the appended row(s), ` +
        "create a backup, then clear only those rows. If the rows have changed, rollback will stop.",
    };
    if (!window.confirm(prompts[action])) return;
    setStatusMsg(null);
    try {
      const res = await fetch(`/api/new-entries/${entry.entry_id}/${action}`, {
        method: "POST",
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.detail || `Could not ${action} entry.`);
      setSelectedEntryIds((selected) => selected.filter((id) => id !== entry.entry_id));
      setStatusMsg({
        type: "success",
        text: data.backup_filename
          ? `${data.message} Backup: ${data.backup_filename}`
          : data.message,
      });
      await Promise.all([loadEntryManagement(), loadDirectory("__ALL__")]);
    } catch (err) {
      setStatusMsg({ type: "error", text: `Could not ${action} entry: ${err.message}` });
    }
  }

  async function handleRestoreBackup(backup) {
    const confirmed = window.confirm(
      `Restore ${backup.filename}? This replaces the active workbook with that older backup. ` +
        "Changes made after the backup will be lost. A safety backup of the current workbook will be created first."
    );
    if (!confirmed) return;
    setStatusMsg(null);
    try {
      const res = await fetch("/api/new-entries/backups/restore", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ filename: backup.filename }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.detail || "Workbook restore failed.");
      setSelectedEntryIds([]);
      setStatusMsg({
        type: "success",
        text: `${data.message} Safety backup: ${data.safety_backup_filename}`,
      });
      await Promise.all([
        refreshMetadata(),
        loadEntryManagement(),
        loadDirectory("__ALL__"),
      ]);
    } catch (err) {
      setStatusMsg({ type: "error", text: `Could not restore workbook: ${err.message}` });
    }
  }

  async function handleGenerate() {
    if (!draft) return;
    setGenerating(true);
    setStatusMsg(null);
    setGeneratedResult(null);

    try {
      const payload = {
        ...draft,
        allow_warnings: true,
      };
      const res = await fetch("/api/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      const data = await res.json();
      if (!res.ok || !data.success) {
        setStatusMsg({
          type: "error",
          text: data.detail || data.message || "Generation failed.",
        });
        return;
      }
      setGeneratedResult(data);
      setStatusMsg({
        type: "success",
        text: `Generated ${data.docx_filename} successfully!`,
      });
      loadHistory();
    } catch (err) {
      setStatusMsg({ type: "error", text: `Generation failed: ${err.message}` });
    } finally {
      setGenerating(false);
    }
  }

  async function handleUploadExcel(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    const formData = new FormData();
    formData.append("file", file);
    try {
      const res = await fetch("/api/upload-excel", { method: "POST", body: formData });
      const data = await res.json();
      if (!res.ok) {
        setStatusMsg({ type: "error", text: data.detail || "Upload failed." });
        return;
      }
      setStatusMsg({ type: "success", text: data.message });
      await refreshMetadata();
      await loadDirectory("__ALL__");
      await loadEntryManagement();
    } catch (err) {
      setStatusMsg({ type: "error", text: `Upload error: ${err.message}` });
    } finally {
      e.target.value = "";
    }
  }

  async function handleResetExcel() {
    await fetch("/api/reset-excel", { method: "POST" });
    await refreshMetadata();
    await loadDirectory("__ALL__");
    await loadEntryManagement();
    setStatusMsg({ type: "success", text: "Switched back to workspace master Excel." });
  }

  const allIssues = validation?.issues || loadedCase?.audit_issues || [];
  const errorIssues = allIssues.filter((i) => i.severity === "error");
  const warningIssues = allIssues.filter((i) => i.severity === "warning");

  // Quick autocomplete suggestions when typing Case No.
  const suggestions = useMemo(() => {
    const q = caseQuery.trim().toLowerCase();
    if (!q) return allCases.slice(0, 8);
    return allCases
      .filter(
        (c) =>
          c.case_no_raw.toLowerCase().includes(q) ||
          c.lead_applicant.toLowerCase().includes(q)
      )
      .slice(0, 10);
  }, [caseQuery, allCases]);

  const filteredDirCases = useMemo(() => {
    const q = dirSearch.trim().toLowerCase();
    return allCases.filter((c) => {
      if (dirFilterDup && !c.has_duplicate) return false;
      if (!q) return true;
      return (
        c.case_no_raw.toLowerCase().includes(q) ||
        c.lead_applicant.toLowerCase().includes(q) ||
        c.source_sheet.toLowerCase().includes(q)
      );
    });
  }, [allCases, dirSearch, dirFilterDup]);

  const filteredEntryItems = newEntryItems.filter((entry) => {
    if (entryStatusFilter !== "all" && entry.status.toLowerCase() !== entryStatusFilter) {
      return false;
    }
    const query = entrySearch.trim().toLowerCase();
    return (
      !query ||
      entry.case_no_raw.toLowerCase().includes(query) ||
      entry.lead_applicant.toLowerCase().includes(query) ||
      entry.applicant_names?.some((name) =>
        (name || "").toLowerCase().includes(query)
      ) ||
      entry.entry_id.toLowerCase().includes(query)
    );
  });
  const visiblePendingEntryIds = filteredEntryItems
    .filter((entry) => entry.status.toLowerCase() === "pending")
    .map((entry) => entry.entry_id);
  const allVisiblePendingSelected =
    visiblePendingEntryIds.length > 0 &&
    visiblePendingEntryIds.every((entryId) => selectedEntryIds.includes(entryId));

  return (
    <div className="min-h-screen bg-slate-50">
      {/* Top Navbar */}
      <header className="border-b border-slate-200 bg-white shadow-xs">
        <div className="mx-auto flex max-w-7xl flex-wrap items-center justify-between gap-4 px-4 py-3 sm:px-6">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-indigo-900 font-bold text-white shadow-xs">
              RCT
            </div>
            <div>
              <div className="flex flex-wrap items-baseline gap-x-2 gap-y-1">
                <h1 className="text-base font-bold text-slate-900 sm:text-lg">
                  Railway Claims Tribunal — Payment Order Automation
                </h1>
                <span className="rounded-full border border-indigo-200 bg-indigo-50 px-2.5 py-1 text-xs font-semibold tracking-wide text-indigo-800 sm:text-sm">
                  Designed and developed by Ankit
                </span>
              </div>
              <p className="text-xs text-slate-500">
                Mumbai Bench • Offline Financial Document Generator &amp; Audit Engine
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs text-slate-700">
              <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
              <span className="font-medium">
                {config?.excel_filename || "Loading..."}
              </span>
            </div>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xlsm"
              onChange={handleUploadExcel}
              className="hidden"
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              <Upload className="h-3.5 w-3.5" /> Switch Excel
            </button>
            <button
              type="button"
              onClick={handleResetExcel}
              title="Reload master Excel from workspace"
              className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-50"
            >
              <RefreshCw className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>

        {/* Navigation Tabs */}
        <div className="mx-auto flex max-w-7xl gap-1 px-4 sm:px-6">
          {TABS.map((t) => {
            const Icon = t.icon;
            const active = activeTab === t.id;
            return (
              <button
                key={t.id}
                type="button"
                onClick={() => {
                  setActiveTab(t.id);
                  if (t.id === "history") loadHistory();
                  if (t.id === "new-entry") loadNewEntries();
                  if (t.id === "entry-management") {
                    loadEntryManagement().catch((err) =>
                      setStatusMsg({
                        type: "error",
                        text: `Could not load entry management: ${err.message}`,
                      })
                    );
                  }
                }}
                className={`inline-flex items-center gap-2 border-b-2 px-4 py-2.5 text-sm font-medium transition-colors ${
                  active
                    ? "border-indigo-700 text-indigo-800"
                    : "border-transparent text-slate-500 hover:text-slate-800"
                }`}
              >
                <Icon className="h-4 w-4" />
                {t.label}
              </button>
            );
          })}
        </div>
      </header>

      <main className="mx-auto max-w-7xl px-4 py-6 sm:px-6">
        {/* Global Status Toast */}
        {statusMsg && (
          <div
            className={`mb-4 flex items-center justify-between rounded-xl border px-4 py-3 text-sm ${
              statusMsg.type === "error"
                ? "border-red-200 bg-red-50 text-red-800"
                : "border-emerald-200 bg-emerald-50 text-emerald-800"
            }`}
          >
            <span>{statusMsg.text}</span>
            <button
              type="button"
              onClick={() => setStatusMsg(null)}
              className="text-xs font-semibold opacity-70 hover:opacity-100"
            >
              Dismiss
            </button>
          </div>
        )}

        {activeTab === "new-entry" && (
          <div className="space-y-6">
            <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-xs">
              <div className="mb-4 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-xs text-amber-950">
                Anyone with access to this app link can stage and merge entries. Merging
                changes the active workbook; a timestamped backup is created first.
              </div>
              <div className="mb-4 border-b border-slate-100 pb-3">
                <h2 className="text-sm font-bold text-slate-900">
                  {editingEntryId ? "Edit Pending Case Entry" : "New Case Entry"}
                </h2>
                <p className="mt-1 text-xs text-slate-500">
                  Save the case and beneficiaries to the active workbook staging sheet.
                  Use Entry Management to review, edit, merge, or roll back entries.
                </p>
              </div>

              <form className="space-y-5" onSubmit={handleSaveNewEntry}>
                <div>
                  <h3 className="mb-3 text-xs font-bold tracking-wide text-indigo-800 uppercase">
                    Case Details
                  </h3>
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
                    <SelectField
                      label="Case Prefix"
                      value={newEntryDraft.case_prefix}
                      onChange={(value) => updateNewEntryField("case_prefix", value)}
                      options={[
                        ...(
                          config?.case_prefix?.presets?.length
                            ? config.case_prefix.presets
                            : [DEFAULT_CASE_PREFIX, "OA (IIu)/", "MA/", "RA/", ""]
                        ).map((prefix) => ({
                          value: prefix,
                          label: prefix || "No prefix",
                        })),
                        { value: CUSTOM_CASE_PREFIX, label: "Custom prefix…" },
                      ]}
                    />
                    {newEntryDraft.case_prefix === CUSTOM_CASE_PREFIX && (
                      <InputField
                        label="Custom Case Prefix"
                        value={newEntryDraft.custom_case_prefix}
                        onChange={(value) =>
                          updateNewEntryField("custom_case_prefix", value)
                        }
                        placeholder="e.g. OA (IIu)/MCC/"
                      />
                    )}
                    <InputField
                      label="Case Number"
                      value={newEntryDraft.case_number}
                      onChange={(value) => updateNewEntryField("case_number", value)}
                      placeholder="e.g. 98/2020"
                    />
                    <SelectField
                      label="Respondent Railway"
                      value={newEntryDraft.respondent_railway}
                      onChange={(value) => updateNewEntryField("respondent_railway", value)}
                      options={[
                        { value: "", label: "Select railway zone" },
                        ...RAILWAY_OPTIONS.map((railway) => ({
                          value: railway,
                          label: railway,
                        })),
                        { value: OTHER_RAILWAY, label: "Other…" },
                      ]}
                    />
                    {newEntryDraft.respondent_railway === OTHER_RAILWAY && (
                      <InputField
                        label="Other Railway"
                        value={newEntryDraft.other_railway}
                        onChange={(value) => updateNewEntryField("other_railway", value)}
                        placeholder="Enter railway name"
                      />
                    )}
                    <InputField
                      label="Date of Decree"
                      value={newEntryDraft.date_of_decree}
                      onChange={(v) => updateNewEntryField("date_of_decree", v)}
                      type="date"
                    />
                    <InputField
                      label="Decreed Amount"
                      value={newEntryDraft.decreed_amount}
                      onChange={(v) => updateNewEntryField("decreed_amount", v)}
                    />
                    <InputField
                      label="Amount of Interest"
                      value={newEntryDraft.interest_amount}
                      onChange={(v) => updateNewEntryField("interest_amount", v)}
                    />
                    <InputField
                      label="Total Deposited"
                      value={newEntryDraft.total_deposited}
                      onChange={(v) => updateNewEntryField("total_deposited", v)}
                    />
                    <InputField
                      label="Date of Deposit"
                      value={newEntryDraft.date_of_deposit}
                      onChange={(v) => updateNewEntryField("date_of_deposit", v)}
                      type="date"
                    />
                    <InputField
                      label="UTR No."
                      value={newEntryDraft.utr_no}
                      onChange={(v) => updateNewEntryField("utr_no", v)}
                      placeholder="Enter UTR/reference (optional)"
                    />
                    <InputField
                      label="Total Number of Beneficiaries"
                      value={newEntryDraft.declared_beneficiaries}
                      onChange={(v) => updateNewEntryField("declared_beneficiaries", v)}
                    />
                    <InputField
                      label="Verification Date"
                      value={newEntryDraft.verification_date}
                      onChange={(v) => updateNewEntryField("verification_date", v)}
                      type="date"
                    />
                  </div>
                  <label className="mt-3 block">
                    <span className="mb-1 block text-xs font-medium text-slate-600">
                      Address
                    </span>
                    <textarea
                      rows={2}
                      value={newEntryDraft.address}
                      onChange={(e) => updateNewEntryField("address", e.target.value)}
                      className="w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm focus:border-indigo-500 focus:outline-none"
                    />
                  </label>
                  <div className="mt-3">
                    <InputField
                      label="Applicant Advocate"
                      value={newEntryDraft.advocate}
                      onChange={(v) => updateNewEntryField("advocate", v)}
                    />
                  </div>
                </div>

                <div className="space-y-3 border-t border-slate-100 pt-4">
                  <div className="flex items-center justify-between">
                    <h3 className="text-xs font-bold tracking-wide text-indigo-800 uppercase">
                      Beneficiaries ({newEntryDraft.applicants.length})
                    </h3>
                    <button
                      type="button"
                      onClick={addNewEntryApplicant}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                    >
                      <Plus className="h-3.5 w-3.5" /> Add Beneficiary
                    </button>
                  </div>

                  {newEntryDraft.applicants.map((applicant, index) => (
                    <div
                      key={index}
                      className="rounded-xl border border-slate-200 bg-slate-50 p-4"
                    >
                      <div className="mb-3 flex items-center justify-between">
                        <h4 className="text-xs font-bold text-slate-800">
                          Beneficiary #{index + 1}
                        </h4>
                        {newEntryDraft.applicants.length > 1 && (
                          <button
                            type="button"
                            onClick={() => removeNewEntryApplicant(index)}
                            className="inline-flex items-center gap-1 text-xs font-medium text-red-600 hover:text-red-800"
                          >
                            <Trash2 className="h-3.5 w-3.5" /> Remove
                          </button>
                        )}
                      </div>
                      <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
                        <InputField
                          label="Applicant Name"
                          value={applicant.name}
                          onChange={(v) => updateNewEntryApplicant(index, "name", v)}
                          className="sm:col-span-2 lg:col-span-3"
                        />
                        <InputField
                          label="Account No."
                          value={applicant.account_no}
                          onChange={(v) => updateNewEntryApplicant(index, "account_no", v)}
                          inputMode="numeric"
                          maxLength={18}
                          placeholder="9–18 digits"
                        />
                        <InputField
                          label="Bank Name"
                          value={applicant.bank_name}
                          onChange={(v) => updateNewEntryApplicant(index, "bank_name", v)}
                        />
                        <InputField
                          label="Branch Name"
                          value={applicant.branch_name}
                          onChange={(v) => updateNewEntryApplicant(index, "branch_name", v)}
                        />
                        <InputField
                          label="IFSC Code"
                          value={applicant.ifsc_code}
                          onChange={(v) => updateNewEntryApplicant(index, "ifsc_code", v)}
                          maxLength={11}
                          placeholder="e.g. SBIN0001234"
                        />
                        <InputField
                          label="Aadhaar Number"
                          value={applicant.aadhar}
                          onChange={(v) => updateNewEntryApplicant(index, "aadhar", v)}
                          inputMode="numeric"
                          maxLength={12}
                          placeholder="12 digits"
                        />
                        <InputField
                          label="PAN Card"
                          value={applicant.pan}
                          onChange={(v) => updateNewEntryApplicant(index, "pan", v)}
                          maxLength={10}
                          placeholder="ABCDE1234F"
                        />
                        <InputField
                          label="NEFT"
                          value={applicant.neft}
                          onChange={(v) => updateNewEntryApplicant(index, "neft", v)}
                        />
                        <InputField
                          label="FDR"
                          value={applicant.fdr}
                          onChange={(v) => updateNewEntryApplicant(index, "fdr", v)}
                        />
                        <InputField
                          label="Total Compensation"
                          value={applicant.total_compensation}
                          onChange={(v) =>
                            updateNewEntryApplicant(index, "total_compensation", v)
                          }
                        />
                        <InputField
                          label="Type of Compensation"
                          value={applicant.compensation_type}
                          onChange={(v) =>
                            updateNewEntryApplicant(index, "compensation_type", v)
                          }
                        />
                        <label className="block sm:col-span-2 lg:col-span-3">
                          <span className="mb-1 block text-xs font-medium text-slate-600">
                            Judgement Text
                          </span>
                          <textarea
                            rows={2}
                            value={applicant.judgement_text}
                            onChange={(e) =>
                              updateNewEntryApplicant(index, "judgement_text", e.target.value)
                            }
                            className="w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm focus:border-indigo-500 focus:outline-none"
                          />
                        </label>
                      </div>
                    </div>
                  ))}
                </div>

                <div className="flex justify-end gap-2 border-t border-slate-100 pt-4">
                  {editingEntryId && (
                    <button
                      type="button"
                      onClick={() => {
                        setEditingEntryId(null);
                        setNewEntryDraft(emptyNewEntryDraft());
                      }}
                      className="rounded-lg border border-slate-300 bg-white px-4 py-2.5 text-sm font-semibold text-slate-700 hover:bg-slate-50"
                    >
                      Cancel Edit
                    </button>
                  )}
                  <button
                    type="submit"
                    disabled={
                      savingNewEntry
                    }
                    className="inline-flex items-center gap-2 rounded-lg bg-indigo-800 px-5 py-2.5 text-sm font-semibold text-white hover:bg-indigo-900 disabled:cursor-not-allowed disabled:opacity-50"
                  >
                    {editingEntryId ? (
                      <CheckCircle2 className="h-4 w-4" />
                    ) : (
                      <Plus className="h-4 w-4" />
                    )}
                    {savingNewEntry
                      ? "Saving..."
                      : editingEntryId
                        ? "Update Pending Entry"
                        : "Save to Staging"}
                  </button>
                </div>
              </form>
            </section>

            <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-xs">
              <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-sm font-bold text-slate-900">Staged Entries</h2>
                  <p className="mt-1 text-xs text-slate-500">
                    Pending entries: {pendingEntryCount}. Manage and merge entries from the
                    Entry Management tab.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setActiveTab("entry-management");
                    loadEntryManagement().catch((err) =>
                      setStatusMsg({
                        type: "error",
                        text: `Could not load entry management: ${err.message}`,
                      })
                    );
                  }}
                  className="inline-flex items-center gap-2 rounded-lg bg-emerald-700 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-800 disabled:cursor-not-allowed disabled:opacity-50"
                >
                  <Settings className="h-4 w-4" />
                  Manage Entries
                </button>
              </div>

              {mergeConflicts && (
                <div className="mb-4 rounded-lg border border-amber-300 bg-amber-50 p-4 text-sm text-amber-950">
                  <p className="font-semibold">
                    Some case numbers already exist in Single_App. Confirm to append these
                    entries as additional rows; existing rows will not be overwritten.
                  </p>
                  <ul className="mt-2 list-inside list-disc space-y-1 text-xs">
                    {mergeConflicts.map((conflict, index) => (
                      <li key={`${conflict.entry_id}-${index}`}>
                        Case {conflict.case_no_raw} already appears in row(s){" "}
                        {conflict.existing_rows.join(", ")}.
                      </li>
                    ))}
                  </ul>
                  <div className="mt-3 flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={() => handleMergeNewEntries(true)}
                      disabled={mergingEntries}
                      className="rounded-lg bg-amber-800 px-3 py-1.5 text-xs font-semibold text-white hover:bg-amber-900 disabled:opacity-50"
                    >
                      Confirm Merge
                    </button>
                    <button
                      type="button"
                      onClick={() => setMergeConflicts(null)}
                      disabled={mergingEntries}
                      className="rounded-lg border border-amber-400 bg-white px-3 py-1.5 text-xs font-semibold text-amber-900"
                    >
                      Cancel
                    </button>
                  </div>
                </div>
              )}

              {loadingNewEntries ? (
                <p className="py-6 text-center text-sm text-slate-500">Loading staged entries...</p>
              ) : newEntryItems.length === 0 ? (
                <p className="py-6 text-center text-sm text-slate-500">
                  No entries have been staged yet.
                </p>
              ) : (
                <div className="overflow-auto rounded-lg border border-slate-200">
                  <table className="min-w-full divide-y divide-slate-200 text-left text-xs">
                    <thead className="bg-slate-50 text-slate-600">
                      <tr>
                        <th className="px-3 py-2 font-semibold">Status</th>
                        <th className="px-3 py-2 font-semibold">Case No.</th>
                        <th className="px-3 py-2 font-semibold">Lead Applicant</th>
                        <th className="px-3 py-2 font-semibold">Beneficiaries</th>
                        <th className="px-3 py-2 font-semibold">Existing Case</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {newEntryItems.map((entry) => (
                        <tr key={entry.entry_id}>
                          <td className="px-3 py-2">
                            <span
                              className={`rounded px-2 py-0.5 font-semibold ${
                                entry.status.toLowerCase() === "merged"
                                  ? "bg-emerald-100 text-emerald-800"
                                  : "bg-amber-100 text-amber-900"
                              }`}
                            >
                              {entry.status}
                            </span>
                          </td>
                          <td className="px-3 py-2 font-semibold text-slate-900">
                            {entry.case_no_raw}
                          </td>
                          <td className="px-3 py-2">{entry.lead_applicant}</td>
                          <td className="px-3 py-2">{entry.beneficiary_count}</td>
                          <td className="px-3 py-2">
                            {entry.existing_case
                              ? `Yes (row ${entry.existing_rows.join(", ")})`
                              : "No"}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </section>
          </div>
        )}

        {activeTab === "entry-management" && (
          <div className="space-y-6">
            <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-xs">
              <div className="mb-4 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-xs text-amber-950">
                Anyone with this app link can edit, discard, merge, roll back, or restore
                workbook data. A backup is created before workbook-changing actions.
                Rollback verifies the merged rows and stops if they have been edited.
              </div>
              <div className="mb-4 flex flex-wrap items-start justify-between gap-3">
                <div>
                  <h2 className="text-sm font-bold text-slate-900">Entry Management</h2>
                  <p className="mt-1 text-xs text-slate-500">
                    {pendingEntryCount} pending entry/entries. Select pending entries to merge.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() =>
                    loadEntryManagement().catch((err) =>
                      setStatusMsg({
                        type: "error",
                        text: `Could not refresh entry management: ${err.message}`,
                      })
                    )
                  }
                  className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                >
                  Refresh
                </button>
              </div>

              <div className="mb-4 grid grid-cols-1 gap-3 sm:grid-cols-3">
                <label className="block sm:col-span-2">
                  <span className="mb-1 block text-xs font-medium text-slate-600">
                    Search case, lead beneficiary, or entry ID
                  </span>
                  <input
                    value={entrySearch}
                    onChange={(event) => setEntrySearch(event.target.value)}
                    className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
                    placeholder="Search entries"
                  />
                </label>
                <label className="block">
                  <span className="mb-1 block text-xs font-medium text-slate-600">
                    Status
                  </span>
                  <select
                    value={entryStatusFilter}
                    onChange={(event) => setEntryStatusFilter(event.target.value)}
                    className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
                  >
                    <option value="all">All statuses</option>
                    <option value="pending">Pending</option>
                    <option value="merged">Merged</option>
                    <option value="discarded">Discarded</option>
                    <option value="rolled back">Rolled Back</option>
                  </select>
                </label>
              </div>

              <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                <label className="inline-flex items-center gap-2 text-xs text-slate-600">
                  <input
                    type="checkbox"
                    checked={allVisiblePendingSelected}
                    onChange={(event) =>
                      setSelectedEntryIds((current) =>
                        event.target.checked
                          ? [...new Set([...current, ...visiblePendingEntryIds])]
                          : current.filter((id) => !visiblePendingEntryIds.includes(id))
                      )
                    }
                  />
                  Select all visible pending
                </label>
                <button
                  type="button"
                  onClick={() => handleMergeNewEntries(false)}
                  disabled={mergingEntries || selectedEntryIds.length === 0}
                  className="inline-flex items-center gap-2 rounded-lg bg-emerald-700 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-800 disabled:cursor-not-allowed disabled:opacity-50"
                >
                  <RefreshCw className="h-4 w-4" />
                  {mergingEntries
                    ? "Merging..."
                    : `Merge Selected (${selectedEntryIds.length})`}
                </button>
              </div>

              {mergeConflicts && (
                <div className="mb-4 rounded-lg border border-amber-300 bg-amber-50 p-4 text-sm text-amber-950">
                  <p className="font-semibold">
                    Some selected case numbers already exist in Single_App. Confirm to append;
                    existing rows will not be overwritten.
                  </p>
                  <ul className="mt-2 list-inside list-disc space-y-1 text-xs">
                    {mergeConflicts.map((conflict, index) => (
                      <li key={`${conflict.entry_id}-${index}`}>
                        Case {conflict.case_no_raw} already appears in row(s){" "}
                        {conflict.existing_rows.join(", ")}.
                      </li>
                    ))}
                  </ul>
                  <div className="mt-3 flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={() => handleMergeNewEntries(true)}
                      disabled={mergingEntries}
                      className="rounded-lg bg-amber-800 px-3 py-1.5 text-xs font-semibold text-white hover:bg-amber-900 disabled:opacity-50"
                    >
                      Confirm Selected Merge
                    </button>
                    <button
                      type="button"
                      onClick={() => setMergeConflicts(null)}
                      disabled={mergingEntries}
                      className="rounded-lg border border-amber-400 bg-white px-3 py-1.5 text-xs font-semibold text-amber-900"
                    >
                      Cancel
                    </button>
                  </div>
                </div>
              )}

              {loadingNewEntries ? (
                <p className="py-6 text-center text-sm text-slate-500">Loading entries...</p>
              ) : filteredEntryItems.length === 0 ? (
                <p className="py-6 text-center text-sm text-slate-500">
                  No entries match these filters.
                </p>
              ) : (
                <div className="overflow-auto rounded-lg border border-slate-200">
                  <table className="min-w-full divide-y divide-slate-200 text-left text-xs">
                    <thead className="bg-slate-50 text-slate-600">
                      <tr>
                        <th className="px-3 py-2"></th>
                        <th className="px-3 py-2 font-semibold">Status</th>
                        <th className="px-3 py-2 font-semibold">Case No.</th>
                        <th className="px-3 py-2 font-semibold">Lead Beneficiary</th>
                        <th className="px-3 py-2 font-semibold">Beneficiaries</th>
                        <th className="px-3 py-2 font-semibold">Existing Case</th>
                        <th className="px-3 py-2 font-semibold">Actions</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredEntryItems.map((entry) => {
                        const status = entry.status.toLowerCase();
                        const pending = status === "pending";
                        const merged = status === "merged";
                        const canReopen = status === "discarded" || status === "rolled back";
                        return (
                          <React.Fragment key={entry.entry_id}>
                            <tr>
                              <td className="px-3 py-2">
                                <input
                                  type="checkbox"
                                  aria-label={`Select ${entry.case_no_raw}`}
                                  checked={selectedEntryIds.includes(entry.entry_id)}
                                  disabled={!pending}
                                  onChange={(event) =>
                                    setSelectedEntryIds((current) =>
                                      event.target.checked
                                        ? [...current, entry.entry_id]
                                        : current.filter((id) => id !== entry.entry_id)
                                    )
                                  }
                                />
                              </td>
                              <td className="px-3 py-2">
                                <span className="rounded bg-slate-100 px-2 py-0.5 font-semibold text-slate-800">
                                  {entry.status}
                                </span>
                              </td>
                              <td className="px-3 py-2 font-semibold text-slate-900">
                                {entry.case_no_raw}
                              </td>
                              <td className="px-3 py-2">{entry.lead_applicant}</td>
                              <td className="px-3 py-2">{entry.beneficiary_count}</td>
                              <td className="px-3 py-2">
                                {entry.existing_case
                                  ? `Yes (row ${entry.existing_rows.join(", ")})`
                                  : "No"}
                              </td>
                              <td className="px-3 py-2">
                                <div className="flex flex-wrap gap-1">
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setDetailsEntryId((id) =>
                                        id === entry.entry_id ? null : entry.entry_id
                                      )
                                    }
                                    className="rounded border border-slate-300 px-2 py-1 hover:bg-slate-50"
                                  >
                                    {detailsEntryId === entry.entry_id ? "Hide" : "Details"}
                                  </button>
                                  {pending && (
                                    <>
                                      <button
                                        type="button"
                                        onClick={() => startEditingEntry(entry)}
                                        className="rounded border border-indigo-300 px-2 py-1 text-indigo-800 hover:bg-indigo-50"
                                      >
                                        Edit
                                      </button>
                                      <button
                                        type="button"
                                        onClick={() => handleEntryAction(entry, "discard")}
                                        className="rounded border border-amber-300 px-2 py-1 text-amber-900 hover:bg-amber-50"
                                      >
                                        Discard
                                      </button>
                                    </>
                                  )}
                                  {merged && (
                                    <button
                                      type="button"
                                      onClick={() => handleEntryAction(entry, "rollback")}
                                      className="rounded border border-red-300 px-2 py-1 text-red-800 hover:bg-red-50"
                                    >
                                      Roll Back
                                    </button>
                                  )}
                                  {canReopen && (
                                    <button
                                      type="button"
                                      onClick={() => handleEntryAction(entry, "reopen")}
                                      className="rounded border border-emerald-300 px-2 py-1 text-emerald-800 hover:bg-emerald-50"
                                    >
                                      Reopen
                                    </button>
                                  )}
                                </div>
                              </td>
                            </tr>
                            {detailsEntryId === entry.entry_id && (
                              <tr className="bg-slate-50">
                                <td colSpan={7} className="px-4 py-3 text-slate-700">
                                  <div className="grid gap-2 sm:grid-cols-2">
                                    <p><strong>Entry ID:</strong> {entry.entry_id}</p>
                                    <p><strong>Created:</strong> {entry.created_at || "—"}</p>
                                    <p><strong>Modified:</strong> {entry.modified_at || "—"}</p>
                                    <p><strong>Railway:</strong> {entry.respondent_railway || "—"}</p>
                                    <p><strong>Merged:</strong> {entry.merged_at || "—"}</p>
                                    <p><strong>Rolled back:</strong> {entry.rolled_back_at || "—"}</p>
                                    <p><strong>Appended row(s):</strong> {entry.merged_rows?.join(", ") || "Not recorded"}</p>
                                    <p><strong>Merge backup:</strong> {entry.merge_backup || "Legacy merge / not recorded"}</p>
                                  </div>
                                  <div className="mt-2">
                                    <strong>Beneficiaries:</strong>{" "}
                                    {(entry.applicant_names || [])
                                      .join(", ") || "—"}
                                  </div>
                                </td>
                              </tr>
                            )}
                          </React.Fragment>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )}
            </section>

            <section className="grid gap-6 lg:grid-cols-2">
              <div className="rounded-xl border border-slate-200 bg-white p-5 shadow-xs">
                <h2 className="text-sm font-bold text-slate-900">Workbook Backups</h2>
                <p className="mt-1 text-xs text-slate-500">
                  Restore replaces the active workbook. The current workbook is backed up first.
                </p>
                {entryBackups.length === 0 ? (
                  <p className="py-5 text-sm text-slate-500">No backups found for this workbook.</p>
                ) : (
                  <ul className="mt-3 divide-y divide-slate-100">
                    {entryBackups.map((backup) => (
                      <li
                        key={backup.filename}
                        className="flex flex-wrap items-center justify-between gap-2 py-2"
                      >
                        <div className="min-w-0">
                          <p className="break-all text-xs font-medium text-slate-800">
                            {backup.filename}
                          </p>
                          <p className="text-[11px] text-slate-500">
                            {backup.created_at} · {(backup.size_bytes / 1024).toFixed(0)} KB
                          </p>
                        </div>
                        <button
                          type="button"
                          onClick={() => handleRestoreBackup(backup)}
                          className="rounded border border-red-300 px-2 py-1 text-xs font-semibold text-red-800 hover:bg-red-50"
                        >
                          Restore
                        </button>
                      </li>
                    ))}
                  </ul>
                )}
              </div>

              <div className="rounded-xl border border-slate-200 bg-white p-5 shadow-xs">
                <h2 className="text-sm font-bold text-slate-900">Entry Activity</h2>
                <p className="mt-1 text-xs text-slate-500">
                  Recent changes for the active workbook.
                </p>
                {entryActivity.length === 0 ? (
                  <p className="py-5 text-sm text-slate-500">No activity recorded yet.</p>
                ) : (
                  <div className="mt-3 max-h-80 overflow-auto">
                    <table className="min-w-full divide-y divide-slate-100 text-left text-xs">
                      <thead className="sticky top-0 bg-slate-50 text-slate-600">
                        <tr>
                          <th className="px-2 py-2">Time</th>
                          <th className="px-2 py-2">Action</th>
                          <th className="px-2 py-2">Case</th>
                          <th className="px-2 py-2">Rows</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {entryActivity.map((event, index) => (
                          <tr key={`${event.timestamp}-${event.entry_id}-${index}`}>
                            <td className="whitespace-nowrap px-2 py-2">{event.timestamp}</td>
                            <td className="px-2 py-2">{event.action}</td>
                            <td className="px-2 py-2">{event.case_no || "—"}</td>
                            <td className="px-2 py-2">{event.rows || "—"}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            </section>
          </div>
        )}

        {/* TAB 1: GENERATE */}
        {activeTab === "generate" && (
          <div className="space-y-6">
            {/* Case Search Card */}
            <section className="rounded-xl border border-slate-200 bg-white p-4 shadow-xs sm:p-5">
              <div className="grid grid-cols-1 gap-3 md:grid-cols-12 md:items-end">
                <div className="md:col-span-3">
                  <label className="mb-1 block text-xs font-medium text-slate-600">
                    Sheet Scope (Single_App Priority)
                  </label>
                  <select
                    value={selectedSheet}
                    onChange={(e) => setSelectedSheet(e.target.value)}
                    className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus:border-indigo-500 focus:outline-none"
                  >
                    <option value="__ALL__">All Sheets (Single_App first)</option>
                    {sheets.map((s) => (
                      <option key={s.name} value={s.name}>
                        {s.name} ({s.layout})
                      </option>
                    ))}
                  </select>
                </div>

                <div className="md:col-span-7">
                  <label className="mb-1 block text-xs font-medium text-slate-600">
                    Enter Case No. (e.g. 238/2021, 0194/2019, 905/2014, 118/2018)
                  </label>
                  <div className="relative">
                    <Search className="pointer-events-none absolute top-2.5 left-3 h-4 w-4 text-slate-400" />
                    <input
                      type="text"
                      list="case-suggestions"
                      value={caseQuery}
                      onChange={(e) => setCaseQuery(e.target.value)}
                      onKeyDown={(e) => e.key === "Enter" && handleFetchCase()}
                      placeholder="Type Case No. or pick from suggestions..."
                      className="w-full rounded-lg border border-slate-300 bg-white py-2 pr-3 pl-9 text-sm text-slate-900 focus:border-indigo-500 focus:ring-2 focus:ring-indigo-200 focus:outline-none"
                    />
                    <datalist id="case-suggestions">
                      {suggestions.map((s, idx) => (
                        <option
                          key={`${s.source_sheet}-${s.case_no_raw}-${idx}`}
                          value={s.case_no_raw}
                        >
                          {s.lead_applicant} ({s.source_sheet} • {s.beneficiary_count} benef.)
                        </option>
                      ))}
                    </datalist>
                  </div>
                </div>

                <div className="md:col-span-2">
                  <button
                    type="button"
                    disabled={loadingCase || !caseQuery.trim()}
                    onClick={() => handleFetchCase()}
                    className="w-full rounded-lg bg-indigo-800 px-4 py-2 text-sm font-semibold text-white shadow-xs hover:bg-indigo-900 disabled:opacity-50"
                  >
                    {loadingCase ? "Loading..." : "Load Case"}
                  </button>
                </div>
              </div>

              {loadedCase && (
                <div className="mt-3 flex flex-wrap items-center gap-3 border-t border-slate-100 pt-3 text-xs text-slate-600">
                  <span>
                    Source Sheet:{" "}
                    <strong className="text-slate-900">{loadedCase.source_sheet}</strong>
                  </span>
                  <span>•</span>
                  <span>
                    Source Row(s)/Col(s):{" "}
                    <strong className="text-slate-900">
                      {loadedCase.source_rows.join(", ")}
                    </strong>
                  </span>
                  <span>•</span>
                  <span>
                    Beneficiaries Extracted:{" "}
                    <strong className="text-slate-900">{draft?.applicants?.length || 0}</strong>
                  </span>
                </div>
              )}
            </section>

            {/* Duplicate Row Selector */}
            {loadedCase?.has_duplicate_conflict && (
              <section className="rounded-xl border-2 border-red-300 bg-red-50 p-4">
                <div className="flex items-start gap-3">
                  <ShieldAlert className="mt-0.5 h-5 w-5 shrink-0 text-red-700" />
                  <div className="flex-1">
                    <h3 className="text-sm font-bold text-red-900">
                      Duplicate Case Entries Detected in {loadedCase.source_sheet}
                    </h3>
                    <p className="mt-0.5 text-xs text-red-800">
                      This Case No. appears in multiple rows with identical applicant details.
                      Select the exact row you want to use before generating:
                    </p>
                    <div className="mt-3 flex flex-wrap gap-2">
                      {loadedCase.duplicate_groups.map((grp) => {
                        const active =
                          JSON.stringify(draft?.source_rows) ===
                          JSON.stringify(grp.source_rows);
                        return (
                          <button
                            key={grp.group_id}
                            type="button"
                            onClick={() =>
                              handleFetchCase(
                                loadedCase.case_no_raw,
                                loadedCase.source_sheet,
                                grp.group_id
                              )
                            }
                            className={`rounded-lg border px-3 py-1.5 text-xs font-semibold transition ${
                              active
                                ? "border-red-700 bg-red-700 text-white"
                                : "border-red-300 bg-white text-red-900 hover:bg-red-100"
                            }`}
                          >
                            {grp.label}
                          </button>
                        );
                      })}
                    </div>
                  </div>
                </div>
              </section>
            )}

            {/* Empty State */}
            {!draft && (
              <div className="rounded-xl border border-dashed border-slate-300 bg-white p-12 text-center">
                <FileText className="mx-auto h-10 w-10 text-slate-300" />
                <h2 className="mt-3 text-base font-semibold text-slate-800">
                  Enter a Case No. above to begin
                </h2>
                <p className="mt-1 text-sm text-slate-500">
                  Or browse all {allCases.length} loaded cases in the{" "}
                  <button
                    type="button"
                    onClick={() => setActiveTab("directory")}
                    className="font-semibold text-indigo-700 underline"
                  >
                    Case Directory
                  </button>
                  .
                </p>
              </div>
            )}

            {/* Loaded Case Audit + Editor */}
            {draft && (
              <>
                {/* Financial Audit Panel */}
                <section
                  className={`rounded-xl border p-4 ${
                    errorIssues.length > 0
                      ? "border-red-200 bg-red-50/70"
                      : warningIssues.length > 0
                      ? "border-amber-200 bg-amber-50/70"
                      : "border-emerald-200 bg-emerald-50/70"
                  }`}
                >
                  <div className="flex items-center justify-between">
                    <div className="flex items-center gap-2">
                      {errorIssues.length === 0 && warningIssues.length === 0 ? (
                        <>
                          <CheckCircle2 className="h-5 w-5 text-emerald-600" />
                          <span className="text-sm font-bold text-emerald-900">
                            All Financial &amp; KYC Checks Passed
                          </span>
                        </>
                      ) : (
                        <>
                          <AlertTriangle
                            className={`h-5 w-5 ${
                              errorIssues.length > 0 ? "text-red-600" : "text-amber-600"
                            }`}
                          />
                          <span className="text-sm font-bold text-slate-900">
                            Audit Summary: {errorIssues.length} Error(s), {warningIssues.length}{" "}
                            Warning(s)
                          </span>
                        </>
                      )}
                    </div>
                    <div className="text-xs font-medium text-slate-600">
                      Total Deposited:{" "}
                      <strong className="text-slate-900">
                        ₹{validation?.deposited_fmt || draft.total_deposited}
                      </strong>
                    </div>
                  </div>

                  {allIssues.length > 0 && (
                    <ul className="mt-3 space-y-1.5">
                      {allIssues.map((iss, idx) => (
                        <li
                          key={idx}
                          className="flex items-start gap-2 rounded-lg bg-white/80 px-3 py-2 text-xs text-slate-800 shadow-2xs"
                        >
                          <SeverityBadge severity={iss.severity} />
                          <span>{iss.message}</span>
                        </li>
                      ))}
                    </ul>
                  )}
                </section>

                <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
                  {/* Left: Case & Letter Details */}
                  <section className="space-y-4 rounded-xl border border-slate-200 bg-white p-5 shadow-xs lg:col-span-5">
                    <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                      <h2 className="text-sm font-bold text-slate-900">
                        Case &amp; Letter Metadata
                      </h2>
                      <span className="rounded bg-indigo-50 px-2 py-0.5 text-xs font-semibold text-indigo-700">
                        {draft.case_no_full}
                      </span>
                    </div>

                    {/* Prefix + Full Case No */}
                    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                      <label className="block">
                        <span className="mb-1 block text-xs font-medium text-slate-600">
                          Case Prefix (98% default)
                        </span>
                        <select
                          value={
                            (config?.case_prefix?.presets || []).includes(draft.case_prefix)
                              ? draft.case_prefix
                              : "__CUSTOM__"
                          }
                          onChange={(e) => handlePrefixPresetChange(e.target.value)}
                          className="w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm focus:border-indigo-500 focus:outline-none"
                        >
                          {(config?.case_prefix?.presets || ["OA (IIu)/MCC/", "OA (IIu)/", "MA/", ""]).map(
                            (p) => (
                              <option key={p} value={p}>
                                {p || "(No Prefix)"}
                              </option>
                            )
                          )}
                          <option value="__CUSTOM__">Custom Full Case No.</option>
                        </select>
                      </label>
                      <InputField
                        label="Full Case No. (printed in document)"
                        value={draft.case_no_full}
                        onChange={(v) => updateDraftField("case_no_full", v)}
                      />
                    </div>

                    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                      <InputField
                        label="Letter / CA Date"
                        value={draft.letter_date}
                        onChange={(v) => updateDraftField("letter_date", v)}
                      />
                      <InputField
                        label="Verification Date"
                        value={draft.verification_date}
                        onChange={(v) => updateDraftField("verification_date", v)}
                      />
                      <InputField
                        label="Intimation Date"
                        value={draft.intimation_date}
                        onChange={(v) => updateDraftField("intimation_date", v)}
                      />
                      <InputField
                        label="Order Sheet Date (optional)"
                        value={draft.order_sheet_date}
                        onChange={(v) => updateDraftField("order_sheet_date", v)}
                        placeholder="Leave blank for _______"
                      />
                    </div>

                    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                      <InputField
                        label="Respondent Railway"
                        value={draft.respondent_railway}
                        onChange={(v) => updateDraftField("respondent_railway", v)}
                      />
                      <InputField
                        label="Date of Decree"
                        value={draft.date_of_decree}
                        onChange={(v) => updateDraftField("date_of_decree", v)}
                      />
                      <InputField
                        label="Decreed Amount (₹)"
                        value={draft.decreed_amount}
                        onChange={(v) => updateDraftField("decreed_amount", v)}
                      />
                      <InputField
                        label="Interest Amount (₹)"
                        value={draft.interest_amount}
                        onChange={(v) => updateDraftField("interest_amount", v)}
                      />
                      <InputField
                        label="Total Deposited (₹)"
                        value={draft.total_deposited}
                        onChange={(v) => updateDraftField("total_deposited", v)}
                      />
                      <InputField
                        label="Date of Deposit"
                        value={draft.date_of_deposit}
                        onChange={(v) => updateDraftField("date_of_deposit", v)}
                      />
                      <InputField
                        label="UTR No."
                        value={draft.utr_no}
                        onChange={(v) => updateDraftField("utr_no", v)}
                      />
                      <InputField
                        label="Interest Rate Label"
                        value={draft.interest_rate_text}
                        onChange={(v) => updateDraftField("interest_rate_text", v)}
                      />
                    </div>

                    <label className="block">
                      <span className="mb-1 block text-xs font-medium text-slate-600">
                        Applicant Address (for C/-)
                      </span>
                      <textarea
                        rows={2}
                        value={draft.address}
                        onChange={(e) => updateDraftField("address", e.target.value)}
                        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm focus:border-indigo-500 focus:outline-none"
                      />
                    </label>

                    <InputField
                      label="Applicant Advocate (name & phone)"
                      value={draft.advocate}
                      onChange={(v) => updateDraftField("advocate", v)}
                    />

                    <label className="block">
                      <span className="mb-1 block text-xs font-medium text-slate-600">
                        Document Template (extensible via templates/*.docx)
                      </span>
                      <select
                        value={draft.template_name}
                        onChange={(e) => updateDraftField("template_name", e.target.value)}
                        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm focus:border-indigo-500 focus:outline-none"
                      >
                        {(config?.templates || ["payment_order_template.docx"]).map((tpl) => (
                          <option key={tpl} value={tpl}>
                            {tpl}
                          </option>
                        ))}
                      </select>
                    </label>

                    <label className="block">
                      <span className="mb-1 block text-xs font-medium text-slate-600">
                        Annexure A
                      </span>
                      <select
                        value={draft.annexure_a ? "yes" : "no"}
                        onChange={(e) =>
                          updateDraftField("annexure_a", e.target.value === "yes")
                        }
                        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm focus:border-indigo-500 focus:outline-none"
                      >
                        <option value="no">No</option>
                        <option value="yes">Yes</option>
                      </select>
                    </label>

                    {/* Collapsible Bank & Signatory defaults */}
                    <div className="border-t border-slate-100 pt-2">
                      <button
                        type="button"
                        onClick={() => setShowBankSettings((s) => !s)}
                        className="inline-flex items-center gap-1.5 text-xs font-semibold text-indigo-700 hover:text-indigo-900"
                      >
                        <Settings className="h-3.5 w-3.5" />
                        {showBankSettings
                          ? "Hide Bank & Signatory Settings"
                          : "Edit Bank & Signatory Settings"}
                      </button>
                      {showBankSettings && (
                        <div className="mt-3 grid grid-cols-1 gap-3 sm:grid-cols-2">
                          <InputField
                            label="Suitors Money Account No."
                            value={draft.suitors_account_no}
                            onChange={(v) => updateDraftField("suitors_account_no", v)}
                          />
                          <InputField
                            label="Signatory Name"
                            value={draft.signatory_name}
                            onChange={(v) => updateDraftField("signatory_name", v)}
                          />
                          <InputField
                            label="Signatory Title"
                            value={draft.signatory_title}
                            onChange={(v) => updateDraftField("signatory_title", v)}
                          />
                          <InputField
                            label="SBI Bank Line"
                            value={draft.bank_name}
                            onChange={(v) => updateDraftField("bank_name", v)}
                          />
                          <InputField
                            label="SBI Branch Line"
                            value={draft.bank_branch}
                            onChange={(v) => updateDraftField("bank_branch", v)}
                          />
                          <InputField
                            label="SBI Address Line"
                            value={draft.bank_address}
                            onChange={(v) => updateDraftField("bank_address", v)}
                          />
                        </div>
                      )}
                    </div>
                  </section>

                  {/* Right: Beneficiaries + Live Currency Words Preview */}
                  <section className="space-y-4 lg:col-span-7">
                    <div className="flex items-center justify-between">
                      <h2 className="text-sm font-bold text-slate-900">
                        Beneficiaries ({draft.applicants.length})
                      </h2>
                      <button
                        type="button"
                        onClick={addBlankApplicant}
                        className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                      >
                        <Plus className="h-3.5 w-3.5" /> Add Beneficiary
                      </button>
                    </div>

                    {draft.applicants.map((app, idx) => {
                      const prevApp = validation?.applicants?.[idx];
                      return (
                        <div
                          key={idx}
                          className="rounded-xl border border-slate-200 bg-white p-4 shadow-xs"
                        >
                          <div className="mb-3 flex items-center justify-between border-b border-slate-100 pb-2">
                            <span className="text-xs font-bold tracking-wide text-indigo-800 uppercase">
                              Beneficiary #{idx + 1}
                              {app.source_row ? ` (Row/Col ${app.source_row})` : ""}
                            </span>
                            {draft.applicants.length > 1 && (
                              <button
                                type="button"
                                onClick={() => removeApplicant(idx)}
                                className="inline-flex items-center gap-1 text-xs font-medium text-red-600 hover:text-red-800"
                              >
                                <Trash2 className="h-3.5 w-3.5" /> Remove
                              </button>
                            )}
                          </div>

                          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                            <InputField
                              label="Applicant Name"
                              value={app.name}
                              onChange={(v) => updateApplicant(idx, "name", v)}
                              className="sm:col-span-2"
                            />
                            <InputField
                              label="Bank Account No."
                              value={app.account_no}
                              onChange={(v) => updateApplicant(idx, "account_no", v)}
                            />
                            <InputField
                              label="IFSC Code"
                              value={app.ifsc_code}
                              onChange={(v) => updateApplicant(idx, "ifsc_code", v)}
                            />
                            <InputField
                              label="Bank Name"
                              value={app.bank_name}
                              onChange={(v) => updateApplicant(idx, "bank_name", v)}
                            />
                            <InputField
                              label="Branch Name"
                              value={app.branch_name}
                              onChange={(v) => updateApplicant(idx, "branch_name", v)}
                            />
                            <InputField
                              label="Aadhar No."
                              value={app.aadhar}
                              onChange={(v) => updateApplicant(idx, "aadhar", v)}
                            />
                            <InputField
                              label="PAN Card No."
                              value={app.pan}
                              onChange={(v) => updateApplicant(idx, "pan", v)}
                            />
                          </div>

                          {/* Amounts + Auto Indian Words */}
                          <div className="mt-3 grid grid-cols-1 gap-3 rounded-lg bg-slate-50 p-3 sm:grid-cols-3">
                            <div>
                              <InputField
                                label="NEFT (Immediate ₹)"
                                value={app.neft}
                                onChange={(v) => updateApplicant(idx, "neft", v)}
                              />
                              <p className="mt-1 text-[11px] leading-tight text-slate-600">
                                {prevApp
                                  ? `₹${prevApp.neft_fmt}/- (${prevApp.neft_words})`
                                  : ""}
                              </p>
                            </div>
                            <div>
                              <InputField
                                label="FDR / Annuity (₹)"
                                value={app.fdr}
                                onChange={(v) => updateApplicant(idx, "fdr", v)}
                              />
                              <p className="mt-1 text-[11px] leading-tight text-slate-600">
                                {prevApp
                                  ? `₹${prevApp.fdr_fmt}/- (${prevApp.fdr_words})`
                                  : ""}
                              </p>
                            </div>
                            <div>
                              <InputField
                                label="Total Payable (₹)"
                                value={app.total_compensation}
                                onChange={(v) =>
                                  updateApplicant(idx, "total_compensation", v)
                                }
                              />
                              <p className="mt-1 text-[11px] font-semibold text-slate-700">
                                {prevApp ? `₹${prevApp.total_fmt}/-` : ""}
                              </p>
                            </div>
                          </div>

                          <div className="mt-3 grid grid-cols-1 gap-3">
                            <label className="block">
                              <span className="mb-1 block text-xs font-medium text-slate-600">
                                Judgement / FD / Annuity Direction Text
                              </span>
                              <textarea
                                rows={3}
                                value={app.judgement_text}
                                onChange={(e) =>
                                  updateApplicant(idx, "judgement_text", e.target.value)
                                }
                                className="w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm focus:border-indigo-500 focus:outline-none"
                              />
                            </label>
                            <InputField
                              label="DD Prepared In Name Of (Bold Quote Line)"
                              value={app.dd_title}
                              onChange={(v) => updateApplicant(idx, "dd_title", v)}
                            />
                          </div>
                        </div>
                      );
                    })}

                    {/* Generate Bar */}
                    <div className="sticky bottom-4 rounded-xl border border-slate-200 bg-white p-4 shadow-md">
                      {errorIssues.length > 0 && (
                        <label className="mb-3 flex items-center gap-2 rounded-lg bg-red-50 px-3 py-2 text-xs font-medium text-red-800">
                          <input
                            type="checkbox"
                            checked={ackErrors}
                            onChange={(e) => setAckErrors(e.target.checked)}
                            className="h-4 w-4 rounded border-red-400 text-red-600"
                          />
                          I have reviewed the {errorIssues.length} error(s) above and still want
                          to generate the document.
                        </label>
                      )}

                      <div className="flex flex-wrap items-center justify-between gap-3">
                        <label className="flex items-center gap-2 text-xs font-medium text-slate-700">
                          <input
                            type="checkbox"
                            checked={draft.export_pdf}
                            onChange={(e) => updateDraftField("export_pdf", e.target.checked)}
                            className="h-4 w-4 rounded border-slate-300 text-indigo-700"
                          />
                          Also try exporting PDF (uses MS Word if installed)
                        </label>

                        <button
                          type="button"
                          disabled={
                            generating || (errorIssues.length > 0 && !ackErrors)
                          }
                          onClick={handleGenerate}
                          className="inline-flex items-center gap-2 rounded-lg bg-emerald-700 px-5 py-2.5 text-sm font-semibold text-white shadow-xs hover:bg-emerald-800 disabled:cursor-not-allowed disabled:opacity-50"
                        >
                          <FileText className="h-4 w-4" />
                          {generating
                            ? "Generating Document..."
                            : "Generate Official Word Document"}
                        </button>
                      </div>

                      {generatedResult?.success && (
                        <div className="mt-3 flex flex-wrap items-center gap-3 border-t border-slate-100 pt-3">
                          <a
                            href={`/api/download/${encodeURIComponent(
                              generatedResult.docx_filename
                            )}`}
                            className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-800 px-4 py-2 text-xs font-semibold text-white hover:bg-indigo-900"
                          >
                            <Download className="h-4 w-4" /> Download{" "}
                            {generatedResult.docx_filename}
                          </a>
                          {generatedResult.pdf_filename && (
                            <a
                              href={`/api/download/${encodeURIComponent(
                                generatedResult.pdf_filename
                              )}`}
                              className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-300 bg-indigo-50 px-4 py-2 text-xs font-semibold text-indigo-800 hover:bg-indigo-100"
                            >
                              <Download className="h-4 w-4" /> Download PDF
                            </a>
                          )}
                        </div>
                      )}
                    </div>
                  </section>
                </div>
              </>
            )}
          </div>
        )}

        {/* TAB 2: CASE DIRECTORY */}
        {activeTab === "directory" && (
          <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-xs">
            <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
              <div>
                <h2 className="text-base font-bold text-slate-900">
                  Case Directory ({filteredDirCases.length} cases)
                </h2>
                <p className="text-xs text-slate-500">
                  Reads dynamically from all configured &amp; auto-discovered Excel sheets.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-3">
                <label className="flex items-center gap-1.5 text-xs font-medium text-slate-700">
                  <input
                    type="checkbox"
                    checked={dirFilterDup}
                    onChange={(e) => setDirFilterDup(e.target.checked)}
                    className="h-4 w-4 rounded border-slate-300"
                  />
                  Duplicates only
                </label>
                <div className="relative">
                  <Search className="pointer-events-none absolute top-2.5 left-3 h-4 w-4 text-slate-400" />
                  <input
                    type="text"
                    value={dirSearch}
                    onChange={(e) => setDirSearch(e.target.value)}
                    placeholder="Filter by Case No. or Applicant..."
                    className="rounded-lg border border-slate-300 py-1.5 pr-3 pl-9 text-sm focus:border-indigo-500 focus:outline-none"
                  />
                </div>
              </div>
            </div>

            <div className="max-h-[65vh] overflow-auto rounded-lg border border-slate-200">
              <table className="min-w-full divide-y divide-slate-200 text-left text-xs">
                <thead className="sticky top-0 bg-slate-100 font-semibold text-slate-700">
                  <tr>
                    <th className="px-3 py-2.5">Case No.</th>
                    <th className="px-3 py-2.5">Sheet</th>
                    <th className="px-3 py-2.5">Rows/Cols</th>
                    <th className="px-3 py-2.5">Lead Applicant</th>
                    <th className="px-3 py-2.5">Beneficiaries</th>
                    <th className="px-3 py-2.5">Deposited (₹)</th>
                    <th className="px-3 py-2.5">Decree Date</th>
                    <th className="px-3 py-2.5">Action</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 bg-white">
                  {filteredDirCases.map((c, idx) => (
                    <tr
                      key={`${c.source_sheet}-${c.case_no_raw}-${idx}`}
                      className="hover:bg-slate-50"
                    >
                      <td className="px-3 py-2 font-semibold text-slate-900">
                        {c.case_no_raw}
                        {c.has_duplicate && (
                          <span className="ml-1.5 rounded bg-red-100 px-1.5 py-0.5 text-[10px] font-bold text-red-700">
                            DUP
                          </span>
                        )}
                      </td>
                      <td className="px-3 py-2 text-slate-600">{c.source_sheet}</td>
                      <td className="px-3 py-2 text-slate-600">
                        {c.source_rows.join(", ")}
                      </td>
                      <td className="px-3 py-2 text-slate-800">{c.lead_applicant}</td>
                      <td className="px-3 py-2 text-slate-700">{c.beneficiary_count}</td>
                      <td className="px-3 py-2 font-medium text-slate-800">
                        {c.total_deposited}
                      </td>
                      <td className="px-3 py-2 text-slate-600">{c.date_of_decree}</td>
                      <td className="px-3 py-2">
                        <button
                          type="button"
                          onClick={() =>
                            handleFetchCase(c.case_no_raw, c.source_sheet)
                          }
                          className="rounded bg-indigo-50 px-2.5 py-1 font-semibold text-indigo-700 hover:bg-indigo-100"
                        >
                          Open
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {/* TAB 3: HISTORY */}
        {activeTab === "history" && (
          <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-xs">
            <div className="mb-4 flex items-center justify-between">
              <h2 className="text-base font-bold text-slate-900">
                Generated Document Log
              </h2>
              <button
                type="button"
                onClick={loadHistory}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                <RefreshCw className="h-3.5 w-3.5" /> Refresh
              </button>
            </div>

            {historyItems.length === 0 ? (
              <p className="py-8 text-center text-sm text-slate-500">
                No documents generated yet.
              </p>
            ) : (
              <div className="overflow-auto rounded-lg border border-slate-200">
                <table className="min-w-full divide-y divide-slate-200 text-left text-xs">
                  <thead className="bg-slate-100 font-semibold text-slate-700">
                    <tr>
                      <th className="px-3 py-2.5">Timestamp</th>
                      <th className="px-3 py-2.5">Case No.</th>
                      <th className="px-3 py-2.5">Sheet / Rows</th>
                      <th className="px-3 py-2.5">Beneficiaries</th>
                      <th className="px-3 py-2.5">Deposited (₹)</th>
                      <th className="px-3 py-2.5">Letter Date</th>
                      <th className="px-3 py-2.5">File</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {historyItems.map((h, i) => (
                      <tr key={i} className="hover:bg-slate-50">
                        <td className="px-3 py-2 text-slate-600">{h.timestamp}</td>
                        <td className="px-3 py-2 font-semibold text-slate-900">
                          {h.case_no_full}
                        </td>
                        <td className="px-3 py-2 text-slate-600">
                          {h.source_sheet} ({h.source_rows})
                        </td>
                        <td className="px-3 py-2 text-slate-700">{h.beneficiaries}</td>
                        <td className="px-3 py-2 text-slate-800">{h.total_deposited}</td>
                        <td className="px-3 py-2 text-slate-600">{h.letter_date}</td>
                        <td className="px-3 py-2">
                          <a
                            href={`/api/download/${encodeURIComponent(h.output_file)}`}
                            className="inline-flex items-center gap-1 font-semibold text-indigo-700 hover:underline"
                          >
                            <Download className="h-3.5 w-3.5" /> {h.output_file}
                          </a>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </section>
        )}
      </main>
    </div>
  );
}
