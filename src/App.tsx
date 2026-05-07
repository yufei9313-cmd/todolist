import {
  ArrowDownAZ,
  ArrowUpAZ,
  CheckSquare,
  ClipboardList,
  ChevronDown,
  ChevronUp,
  RotateCcw,
  Edit3,
  Filter,
  Home,
  Import,
  Plus,
  Search,
  Trash2,
  X
} from "lucide-react";
import { ChangeEvent, FormEvent, useEffect, useMemo, useRef, useState } from "react";
import JSZip from "jszip";
import { loadTodoItems, saveTodoItems } from "./storage";
import type { Priority, SortDirection, SortField, TodoDraft, TodoItem } from "./types";

const emptyDraft: TodoDraft = {
  assessmentProject: "",
  priority: "P2",
  weight: 10,
  responsibility: "",
  deliveryStandard: ""
};

const priorityLabels: Record<Priority, string> = {
  P1: "P1",
  P2: "P2",
  P3: "P3"
};

const priorityScore: Record<Priority, number> = {
  P1: 3,
  P2: 2,
  P3: 1
};

type ViewMode = "home" | "completed";

const excelFieldAliases = {
  assessmentProject: ["考核项目", "项目", "任务", "事项"],
  responsibility: ["承担职责", "职责", "负责内容"],
  deliveryStandard: ["交付标准", "标准", "验收标准"],
  priority: ["优先级", "优先级别"],
  weight: ["权重", "权重百分比", "占比"]
};

function normalizeHeader(value: unknown) {
  return String(value ?? "")
    .replace(/\s/g, "")
    .replace(/　/g, "")
    .trim();
}

function formatPercent(value: number) {
  const rounded = Math.round(value * 10) / 10;
  return Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(1);
}

function normalizePriority(value: unknown): Priority {
  const text = String(value ?? "").trim();
  const normalized = text.toUpperCase();

  if (["P1", "1", "高", "HIGH", "H", "紧急", "重要"].includes(normalized)) {
    return "P1";
  }

  if (["P3", "3", "低", "LOW", "L"].includes(normalized)) {
    return "P3";
  }

  return "P2";
}

function normalizeWeight(value: unknown): number {
  if (typeof value === "number") {
    const percentValue = value > 0 && value <= 1 ? value * 100 : value;
    return Math.min(100, Math.max(0, Math.round(percentValue * 10) / 10));
  }

  const text = String(value ?? "").trim();
  const hasPercent = text.includes("%");
  const numeric = Number(text.replace("%", "").trim());

  if (!Number.isFinite(numeric)) {
    return 0;
  }

  const percentValue = !hasPercent && numeric > 0 && numeric <= 1 ? numeric * 100 : numeric;
  return Math.min(100, Math.max(0, Math.round(percentValue * 10) / 10));
}

function findColumn(headerMap: Map<string, number>, aliases: string[]) {
  for (const alias of aliases) {
    const column = headerMap.get(normalizeHeader(alias));
    if (column) {
      return column;
    }
  }

  return undefined;
}

function escapeXml(value: string) {
  const parser = new DOMParser();
  return parser.parseFromString(`<r>${value}</r>`, "application/xml").documentElement.textContent ?? "";
}

function columnLettersToNumber(letters: string) {
  return letters.split("").reduce((total, letter) => total * 26 + letter.toUpperCase().charCodeAt(0) - 64, 0);
}

type ParsedXlsxRow = Map<number, string>;

function getDirectChildText(element: Element, tagName: string) {
  for (const child of Array.from(element.children)) {
    if (child.localName === tagName) {
      return child.textContent ?? "";
    }
  }

  return "";
}

function parseSharedStrings(xml: string) {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  return Array.from(doc.getElementsByTagNameNS("*", "si")).map((item) =>
    Array.from(item.getElementsByTagNameNS("*", "t"))
      .map((textNode) => textNode.textContent ?? "")
      .join("")
      .trim()
  );
}

function parseSheetRows(xml: string, sharedStrings: string[]) {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  return Array.from(doc.getElementsByTagNameNS("*", "row")).map((rowElement) => {
    const row = new Map<number, string>();

    Array.from(rowElement.getElementsByTagNameNS("*", "c")).forEach((cell) => {
      const reference = cell.getAttribute("r") ?? "";
      const columnLetters = reference.match(/[A-Z]+/i)?.[0];
      if (!columnLetters) {
        return;
      }

      const column = columnLettersToNumber(columnLetters);
      const type = cell.getAttribute("t");
      const rawValue = getDirectChildText(cell, "v");

      if (type === "s") {
        row.set(column, sharedStrings[Number(rawValue)] ?? "");
        return;
      }

      if (type === "inlineStr") {
        row.set(
          column,
          Array.from(cell.getElementsByTagNameNS("*", "t"))
            .map((textNode) => textNode.textContent ?? "")
            .join("")
            .trim()
        );
        return;
      }

      row.set(column, escapeXml(rawValue).trim());
    });

    return row;
  });
}

function findHeaderRow(rows: ParsedXlsxRow[]) {
  const maxScanRows = Math.min(rows.length, 12);

  for (let rowIndex = 0; rowIndex < maxScanRows; rowIndex += 1) {
    const headerMap = new Map<string, number>();
    rows[rowIndex].forEach((value, column) => {
      const header = normalizeHeader(value);
      if (header) {
        headerMap.set(header, column);
      }
    });

    if (findColumn(headerMap, excelFieldAliases.assessmentProject)) {
      return { headerMap, headerRowIndex: rowIndex };
    }
  }

  return null;
}

function readMappedCell(row: ParsedXlsxRow, column: number | undefined) {
  return column ? row.get(column) ?? "" : "";
}

async function parseTodoItemsFromXlsx(file: File) {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const sharedStringsXml = await zip.file("xl/sharedStrings.xml")?.async("string");
  const sheetXml = await zip.file("xl/worksheets/sheet1.xml")?.async("string");

  if (!sheetXml) {
    throw new Error("missing-sheet");
  }

  const sharedStrings = sharedStringsXml ? parseSharedStrings(sharedStringsXml) : [];
  const rows = parseSheetRows(sheetXml, sharedStrings);
  const headerInfo = findHeaderRow(rows);

  if (!headerInfo) {
    throw new Error("missing-header");
  }

  const { headerMap, headerRowIndex } = headerInfo;
  const assessmentProjectColumn = findColumn(headerMap, excelFieldAliases.assessmentProject);
  const responsibilityColumn = findColumn(headerMap, excelFieldAliases.responsibility);
  const deliveryStandardColumn = findColumn(headerMap, excelFieldAliases.deliveryStandard);
  const priorityColumn = findColumn(headerMap, excelFieldAliases.priority);
  const weightColumn = findColumn(headerMap, excelFieldAliases.weight);
  const now = new Date().toISOString();

  return rows
    .slice(headerRowIndex + 1)
    .map((row) => {
      const assessmentProject = readMappedCell(row, assessmentProjectColumn).trim();
      if (!assessmentProject) {
        return null;
      }

      return createTodoFromDraft(
        {
          assessmentProject,
          responsibility: readMappedCell(row, responsibilityColumn),
          deliveryStandard: readMappedCell(row, deliveryStandardColumn),
          priority: normalizePriority(readMappedCell(row, priorityColumn)),
          weight: normalizeWeight(readMappedCell(row, weightColumn))
        },
        now
      );
    })
    .filter((item): item is TodoItem => Boolean(item));
}

function createTodoFromDraft(draft: TodoDraft, now = new Date().toISOString()): TodoItem {
  return {
    ...draft,
    id: crypto.randomUUID(),
    createdAt: now,
    updatedAt: now,
    completedAt: null
  };
}

export function App() {
  const [items, setItems] = useState<TodoItem[]>(() =>
    loadTodoItems().map((item) => ({
      ...item,
      priority: normalizePriority(item.priority),
      weight: normalizeWeight(item.weight),
      completedAt: item.completedAt ?? null
    }))
  );
  const [draft, setDraft] = useState<TodoDraft>(emptyDraft);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [sortField, setSortField] = useState<SortField>("priority");
  const [sortDirection, setSortDirection] = useState<SortDirection>("desc");
  const [query, setQuery] = useState("");
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");
  const [isEditorOpen, setIsEditorOpen] = useState(false);
  const [viewMode, setViewMode] = useState<ViewMode>("home");
  const [expandedItemIds, setExpandedItemIds] = useState<string[]>([]);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    saveTodoItems(items);
  }, [items]);

  const visibleItems = useMemo(() => {
    return items.filter((item) => (viewMode === "completed" ? item.completedAt : !item.completedAt));
  }, [items, viewMode]);

  const sortedItems = useMemo(() => {
    const normalizedQuery = query.trim().toLowerCase();
    const filtered = normalizedQuery
      ? visibleItems.filter((item) =>
          [item.assessmentProject, item.responsibility, item.deliveryStandard, priorityLabels[item.priority]]
            .join(" ")
            .toLowerCase()
            .includes(normalizedQuery)
        )
      : visibleItems;

    return [...filtered].sort((left, right) => {
      const leftValue = sortField === "priority" ? priorityScore[left.priority] : left.weight;
      const rightValue = sortField === "priority" ? priorityScore[right.priority] : right.weight;
      const result = leftValue - rightValue;
      return sortDirection === "asc" ? result : -result;
    });
  }, [query, sortDirection, sortField, visibleItems]);

  const activeCount = useMemo(() => items.filter((item) => !item.completedAt).length, [items]);
  const completedCount = useMemo(() => items.filter((item) => item.completedAt).length, [items]);

  function resetForm() {
    setDraft(emptyDraft);
    setEditingId(null);
    setError("");
    setIsEditorOpen(false);
  }

  function openCreateForm() {
    setDraft(emptyDraft);
    setEditingId(null);
    setError("");
    setIsEditorOpen(true);
  }

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const assessmentProject = draft.assessmentProject.trim();

    if (!assessmentProject) {
      setError("请填写考核项目。");
      return;
    }

    if (!Number.isFinite(draft.weight) || draft.weight < 0 || draft.weight > 100) {
      setError("权重必须是 0 到 100 的百分比数值。");
      return;
    }

    const now = new Date().toISOString();
    const nextDraft: TodoDraft = {
      ...draft,
      assessmentProject,
      responsibility: draft.responsibility.trim(),
      deliveryStandard: draft.deliveryStandard.trim(),
      weight: normalizeWeight(draft.weight)
    };

    if (editingId) {
      setItems((current) =>
        current.map((item) => (item.id === editingId ? { ...item, ...nextDraft, updatedAt: now } : item))
      );
    } else {
      setItems((current) => [createTodoFromDraft(nextDraft, now), ...current]);
    }

    resetForm();
  }

  function startEdit(item: TodoItem) {
    setEditingId(item.id);
    setDraft({
      assessmentProject: item.assessmentProject,
      priority: item.priority,
      weight: item.weight,
      responsibility: item.responsibility,
      deliveryStandard: item.deliveryStandard
    });
    setError("");
    setIsEditorOpen(true);
  }

  function removeItem(id: string) {
    setItems((current) => current.filter((item) => item.id !== id));
    if (editingId === id) {
      resetForm();
    }
  }

  function toggleDirection() {
    setSortDirection((current) => (current === "asc" ? "desc" : "asc"));
  }

  function toggleDetails(id: string) {
    setExpandedItemIds((current) => (current.includes(id) ? current.filter((itemId) => itemId !== id) : [...current, id]));
  }

  function completeItem(id: string) {
    const now = new Date().toISOString();
    setItems((current) =>
      current.map((item) => (item.id === id ? { ...item, completedAt: now, updatedAt: now } : item))
    );
    setViewMode("completed");
  }

  function undoCompleteItem(id: string) {
    const now = new Date().toISOString();
    setItems((current) => current.map((item) => (item.id === id ? { ...item, completedAt: null, updatedAt: now } : item)));
    setViewMode("home");
  }

  async function handleExcelImport(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) {
      return;
    }

    try {
      const importedItems = await parseTodoItemsFromXlsx(file);

      if (importedItems.length === 0) {
        setNotice("导入失败：未读取到有效数据。");
        return;
      }

      setItems((current) => [...importedItems, ...current]);
      setNotice(`导入成功：${importedItems.length} 条。`);
    } catch {
      setNotice("导入失败：请使用 .xlsx 文件。");
    } finally {
      event.target.value = "";
    }
  }

  return (
    <main className="app-shell">
      <aside className="rail" aria-label="模块导航">
        <button
          className={`rail-button ${viewMode === "home" ? "active" : ""}`}
          type="button"
          onClick={() => setViewMode("home")}
        >
          <Home size={22} aria-hidden="true" />
          <span>首页</span>
        </button>
        <button
          className={`rail-button ${viewMode === "completed" ? "active" : ""}`}
          type="button"
          onClick={() => setViewMode("completed")}
        >
          <CheckSquare size={22} aria-hidden="true" />
          <span>已完成</span>
        </button>
      </aside>

      <section className="workspace">
        <section className="toolbar">
          <div className="search-box">
            <Search size={18} aria-hidden="true" />
            <input value={query} onChange={(event) => setQuery(event.target.value)} />
          </div>

          <button className="soft-button" type="button">
            <Filter size={17} aria-hidden="true" />
            {viewMode === "home" ? `首页 (${activeCount})` : `已完成 (${completedCount})`}
          </button>

          <div className="sort-tools">
            <select value={sortField} onChange={(event) => setSortField(event.target.value as SortField)}>
              <option value="priority">按优先级</option>
              <option value="weight">按权重</option>
            </select>
            <button className="icon-button" type="button" onClick={toggleDirection}>
              {sortDirection === "asc" ? <ArrowUpAZ size={18} /> : <ArrowDownAZ size={18} />}
            </button>
          </div>

          <input
            ref={fileInputRef}
            className="file-input"
            type="file"
            accept=".xlsx"
            onChange={handleExcelImport}
          />

          <div className="toolbar-actions">
            <nav className="module-tabs compact-tabs" aria-label="待办视图">
              <button className={`tab ${viewMode === "home" ? "active" : ""}`} type="button" onClick={() => setViewMode("home")}>
                <ClipboardList size={18} aria-hidden="true" />
                首页 ({activeCount})
              </button>
              <button
                className={`tab ${viewMode === "completed" ? "active" : ""}`}
                type="button"
                onClick={() => setViewMode("completed")}
              >
                <CheckSquare size={18} aria-hidden="true" />
                已完成 ({completedCount})
              </button>
            </nav>
            <button className="primary-icon-button" type="button" onClick={openCreateForm}>
              <Plus size={20} aria-hidden="true" />
            </button>
            <button className="icon-button" type="button" onClick={() => fileInputRef.current?.click()}>
              <Import size={18} aria-hidden="true" />
            </button>
          </div>
        </section>

        {notice && (
          <div className="notice" role="status">
            {notice}
            <button type="button" onClick={() => setNotice("")}>
              <X size={15} aria-hidden="true" />
            </button>
          </div>
        )}

        <section className="card-grid" aria-label="待办事项列表">
          {sortedItems.map((item, index) => (
            <article className={`todo-card ${index === 0 ? "featured" : ""}`} key={item.id}>
              <div className="card-head">
                <h2>{item.assessmentProject}</h2>
                <span className={`priority priority-${item.priority.toLowerCase()}`}>{priorityLabels[item.priority]}</span>
              </div>

              <div className="card-meta">
                <span>权重</span>
                <strong>{formatPercent(item.weight)}%</strong>
              </div>

              <div className="progress-row compact" aria-hidden="true">
                <div className="progress-track">
                  <span style={{ width: `${item.weight}%` }} />
                </div>
              </div>

              <div className="detail-block responsibility-block">
                <span>承担职责</span>
                <p>{item.responsibility || "未填写"}</p>
              </div>

              <button className="details-toggle" type="button" onClick={() => toggleDetails(item.id)}>
                {expandedItemIds.includes(item.id) ? (
                  <>
                    收起
                    <ChevronUp size={16} aria-hidden="true" />
                  </>
                ) : (
                  <>
                    展开
                    <ChevronDown size={16} aria-hidden="true" />
                  </>
                )}
              </button>

              {expandedItemIds.includes(item.id) && (
                <div className="detail-panel">
                  <div className="detail-block">
                    <span>交付标准</span>
                    <p>{item.deliveryStandard || "未填写"}</p>
                  </div>
                </div>
              )}

              {item.completedAt && (
                <div className="completed-stamp">完成于 {new Date(item.completedAt).toLocaleString("zh-CN", { hour12: false })}</div>
              )}

              <div className="card-actions">
                {!item.completedAt && (
                  <button className="icon-button success" type="button" onClick={() => completeItem(item.id)}>
                    <CheckSquare size={17} aria-hidden="true" />
                  </button>
                )}
                {item.completedAt && (
                  <button className="icon-button" type="button" onClick={() => undoCompleteItem(item.id)}>
                    <RotateCcw size={17} aria-hidden="true" />
                  </button>
                )}
                <div className="row-actions">
                  <button className="icon-button" type="button" onClick={() => startEdit(item)}>
                    <Edit3 size={17} aria-hidden="true" />
                  </button>
                  <button className="icon-button danger" type="button" onClick={() => removeItem(item.id)}>
                    <Trash2 size={17} aria-hidden="true" />
                  </button>
                </div>
              </div>
            </article>
          ))}

          {sortedItems.length === 0 && (
            <div className="empty-state">
              <ClipboardList size={44} aria-hidden="true" />
              <h2>暂无待办项</h2>
            </div>
          )}
        </section>

        <footer className="pager">
          <span>
            显示 1 - {sortedItems.length} 条，共 {visibleItems.length} 条
          </span>
          <div>
            <button type="button">上一页</button>
            <strong>第 1 / 1 页</strong>
            <button type="button">下一页</button>
          </div>
        </footer>
      </section>

      {isEditorOpen && (
        <div className="modal-backdrop" role="presentation">
          <form className="editor-modal" onSubmit={handleSubmit}>
            <div className="modal-title">
              <div>
                <h2>{editingId ? "编辑待办项" : "新增待办项"}</h2>
              </div>
              <button className="icon-button" type="button" onClick={resetForm}>
                <X size={18} aria-hidden="true" />
              </button>
            </div>

            <label>
              <span>考核项目</span>
              <input
                value={draft.assessmentProject}
                onChange={(event) => setDraft({ ...draft, assessmentProject: event.target.value })}
              />
            </label>

            <div className="form-row">
              <label>
                <span>优先级</span>
                <select
                  value={draft.priority}
                  onChange={(event) => setDraft({ ...draft, priority: event.target.value as Priority })}
                >
                  <option value="P1">P1</option>
                  <option value="P2">P2</option>
                  <option value="P3">P3</option>
                </select>
              </label>

              <label>
                <span>权重（%）</span>
                <input
                  min="0"
                  max="100"
                  step="0.1"
                  type="number"
                  value={draft.weight}
                  onChange={(event) => setDraft({ ...draft, weight: Number(event.target.value) })}
                />
              </label>
            </div>

            <label>
              <span>承担职责</span>
              <textarea
                value={draft.responsibility}
                onChange={(event) => setDraft({ ...draft, responsibility: event.target.value })}
              />
            </label>

            <label>
              <span>交付标准</span>
              <textarea
                value={draft.deliveryStandard}
                onChange={(event) => setDraft({ ...draft, deliveryStandard: event.target.value })}
              />
            </label>

            {error && <div className="form-error">{error}</div>}

            <div className="modal-actions">
              <button className="secondary-button" type="button" onClick={resetForm}>
                取消
              </button>
              <button className="primary-button" type="submit">
                <Plus size={18} aria-hidden="true" />
                {editingId ? "保存修改" : "添加事项"}
              </button>
            </div>
          </form>
        </div>
      )}
    </main>
  );
}
