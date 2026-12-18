import {
  Badge,
  Body1,
  Button,
  Caption1,
  Card,
  Checkbox,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Dropdown,
  Field,
  makeStyles,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  Option,
  ProgressBar,
  Select,
  Textarea,
  tokens,
} from "@fluentui/react-components";
import {
  DocumentEditRegular,
  EyeOffRegular,
  OpenRegular,
  SendRegular,
} from "@fluentui/react-icons";
import { useMemo, useRef, useState } from "react";
import { analyzeBatch, type BatchResult } from "../../services/api";
import {
  conversationStatus,
  createReplyDraft,
  followUpThreads,
  groupThreads,
  listInbox,
  listSent,
  recipientRole,
  sendReply,
  setIgnored,
} from "../../services/graph";
import { myAddress, openMessage } from "../../services/office";
import {
  CATEGORIES,
  type Category,
  type ConversationStatus,
  type DigestResult,
  type DigestThread,
  type GraphMessage,
  type Priority,
  type RecipientRole,
  type Settings,
} from "../../types";
import {
  categoryLabel,
  Empty,
  ErrorBar,
  Loading,
  PriorityBadge,
  useStyles,
} from "../components/common";

const BATCH = 10;
const RANK: Record<Priority, number> = { high: 0, medium: 1, low: 2 };
const PRIORITIES: Priority[] = ["high", "medium", "low"];
/** Hidden by default. */
const NOISE: Category[] = ["newsletter_or_promo", "notification", "spam"];
const KINDS: DigestThread["kind"][] = ["inbox", "sent"];
const STATUSES: [ConversationStatus, string][] = [
  ["reply", "Reply required"],
  ["followup", "Follow-up required"],
  ["waiting", "Waiting for their response"],
  ["followup_sent", "Follow-up sent"],
  ["done", "Completed / no action"],
];
const STATUS_COLOR = {
  reply: "danger",
  followup: "warning",
  waiting: "informative",
  followup_sent: "brand",
  done: "success",
} as const;
const ROLES: [RecipientRole, string][] = [
  ["to", "To"],
  ["cc", "CC"],
  ["bcc", "BCC"],
];
const errMsg = (e: unknown) => (e instanceof Error ? e.message : String(e));
const modeOf = (t: DigestThread) => (t.kind === "sent" ? "followup" : "inbox");
const at = (m: GraphMessage) => m.sentDateTime ?? m.receivedDateTime;

// Cards flow into columns when the user widens the task pane.
const useGrid = makeStyles({
  cards: {
    display: "grid",
    gap: tokens.spacingVerticalM,
    gridTemplateColumns: "repeat(auto-fill, minmax(min(100%, 360px), 1fr))",
    alignItems: "start",
  },
  summary: {
    display: "-webkit-box",
    WebkitLineClamp: 5,
    WebkitBoxOrient: "vertical",
    overflow: "hidden",
  },
});

type Row = {
  thread: DigestThread;
  result?: BatchResult;
  draft?: "saving" | "saved" | string;
  /** "sending", "sent" or an error message. */
  sent?: string;
  ignored?: boolean;
  /** "saving" or an error message. */
  ignoreStatus?: string;
};
const ok = (r?: BatchResult): r is DigestResult => !!r && !("error" in r);
/** A reply sent from the card moves the conversation on without re-analysis. */
const statusOf = (r: Row, res: DigestResult): ConversationStatus =>
  r.sent === "sent"
    ? r.thread.kind === "sent"
      ? "followup_sent"
      : "waiting"
    : conversationStatus(r.thread, res.needsReply);
/** Who the reply goes to, for the send confirmation. */
const recipients = (t: DigestThread) =>
  (t.kind === "sent" ? t.email.to : [t.email.from]).map((a) => a.name || a.address).join(", ") ||
  "(no recipients)";

export function Digest({ settings }: { settings: Settings }) {
  const s = useStyles();
  const grid = useGrid();
  const [days, setDays] = useState(settings.digestDays);
  const [phase, setPhase] = useState<"idle" | "fetching" | "analyzing" | "done">("idle");
  const [error, setError] = useState<string>();
  const [rows, setRows] = useState<Row[]>([]);
  const [progress, setProgress] = useState(0);
  const [edits, setEdits] = useState<Record<string, string>>({});
  const [selected, setSelected] = useState<Set<string>>(new Set());
  const [confirm, setConfirm] = useState(false);
  const [sendTarget, setSendTarget] = useState<Row>();
  const [filters, setFilters] = useState({
    unread: false,
    hours: 0, // 0 = whole range
    statuses: STATUSES.map(([v]) => v).filter((v) => v !== "done") as string[],
    roles: ROLES.map(([v]) => v) as string[],
    priorities: PRIORITIES as string[],
    categories: CATEGORIES.filter((c) => !NOISE.includes(c)) as string[],
  });
  const ctrl = useRef<AbortController>();

  const patch = (id: string, p: Partial<Row>) =>
    setRows((rs) => rs.map((r) => (r.thread.conversationId === id ? { ...r, ...p } : r)));

  async function run() {
    ctrl.current?.abort();
    const ac = (ctrl.current = new AbortController());
    setError(undefined);
    setRows([]);
    setEdits({});
    setSelected(new Set());
    setProgress(0);
    setPhase("fetching");
    let threads: DigestThread[];
    try {
      const [inbox, sent] = await Promise.all([
        listInbox(days, settings.maxEmails),
        listSent(days, settings.maxEmails).catch(() => []), // reply detection and follow-ups are best-effort
      ]);
      const me = myAddress();
      threads = [...groupThreads(inbox, me, sent), ...followUpThreads(sent, inbox, me)];
    } catch (e) {
      setError(errMsg(e));
      return setPhase("idle");
    }
    setRows(threads.map((thread) => ({ thread })));
    setPhase("analyzing");

    // Each batch holds one kind only: the backend uses a different prompt for sent follow-ups.
    const chunks: DigestThread[][] = [];
    for (const kind of KINDS) {
      const list = threads.filter((t) => t.kind === kind);
      for (let i = 0; i < list.length; i += BATCH) chunks.push(list.slice(i, i + BATCH));
    }
    let done = 0;
    for (const chunk of chunks) {
      if (ac.signal.aborted) break;
      let out: BatchResult[];
      try {
        out = await analyzeBatch(
          chunk.map((t) => t.email),
          settings,
          ac.signal,
          modeOf(chunk[0])
        );
      } catch (e) {
        if (ac.signal.aborted) return;
        out = chunk.map((t) => ({ id: t.email.id, error: errMsg(e) }));
      }
      const byId = new Map(out.map((r) => [r.id, r]));
      setRows((rs) =>
        rs.map((r) =>
          byId.has(r.thread.email.id) ? { ...r, result: byId.get(r.thread.email.id) } : r
        )
      );
      setProgress((done += chunk.length));
    }
    if (ac.signal.aborted) return;
    setPhase("done");
  }

  async function retryOne(row: Row) {
    patch(row.thread.conversationId, { result: undefined });
    try {
      const [r] = await analyzeBatch([row.thread.email], settings, undefined, modeOf(row.thread));
      patch(row.thread.conversationId, { result: r });
    } catch (e) {
      patch(row.thread.conversationId, { result: { id: row.thread.email.id, error: errMsg(e) } });
    }
  }

  const replyText = (r: Row) =>
    edits[r.thread.conversationId] ?? (ok(r.result) ? r.result.replyDraft : "");

  const me = myAddress();
  const visible = useMemo(() => {
    const now = Date.now();
    return rows
      .filter((r) => {
        if (r.ignored) return true; // stays in place so Undo is reachable
        const res = ok(r.result) ? r.result : undefined;
        const m = r.thread.latest;
        if (filters.unread && m.isRead) return false;
        if (filters.hours && now - Date.parse(at(m)) > filters.hours * 3_600_000) return false;
        // Narrowing by To/CC/BCC means "mail sent to me", so the user's own sent threads drop out.
        if (
          filters.roles.length < ROLES.length &&
          (r.thread.kind === "sent" || !filters.roles.includes(recipientRole(m, me)))
        )
          return false;
        const all =
          filters.statuses.length === STATUSES.length &&
          filters.priorities.length === PRIORITIES.length &&
          filters.categories.length === CATEGORIES.length;
        if (!res) return all;
        if (!filters.statuses.includes(statusOf(r, res))) return false;
        if (!filters.priorities.includes(res.priority)) return false;
        if (!filters.categories.includes(res.category)) return false;
        return true;
      })
      .sort((a, b) => {
        const pa = ok(a.result) ? RANK[a.result.priority] : 3;
        const pb = ok(b.result) ? RANK[b.result.priority] : 3;
        return (
          pa - pb ||
          b.thread.latest.receivedDateTime.localeCompare(a.thread.latest.receivedDateTime)
        );
      });
  }, [rows, filters, me]);

  const selectedRows = rows.filter(
    (r) => selected.has(r.thread.conversationId) && !r.ignored && replyText(r).trim()
  );

  async function createDrafts() {
    setConfirm(false);
    for (const r of selectedRows) {
      const id = r.thread.conversationId;
      patch(id, { draft: "saving" });
      try {
        await createReplyDraft(
          r.thread.latest.id,
          replyText(r),
          r.thread.kind === "sent" ? r.thread.latest : undefined
        );
        patch(id, { draft: "saved" });
      } catch (e) {
        patch(id, { draft: `Failed: ${errMsg(e)}` });
      }
    }
    setSelected(new Set());
  }

  async function send(r: Row) {
    setSendTarget(undefined);
    const id = r.thread.conversationId;
    patch(id, { sent: "sending" });
    try {
      await sendReply(
        r.thread.latest.id,
        replyText(r),
        r.thread.kind === "sent" ? r.thread.latest : undefined
      );
      patch(id, { sent: "sent" });
      toggle(id, false);
    } catch (e) {
      patch(id, { sent: `Failed: ${errMsg(e)}` });
    }
  }

  async function ignore(row: Row, on: boolean) {
    const id = row.thread.conversationId;
    patch(id, { ignoreStatus: "saving" });
    try {
      await setIgnored(row.thread.latest, on);
      patch(id, { ignored: on, ignoreStatus: undefined });
      if (on) toggle(id, false);
    } catch (e) {
      patch(id, { ignoreStatus: `Failed: ${errMsg(e)}` });
    }
  }

  const toggle = (id: string, on: boolean) =>
    setSelected((sel) => {
      const n = new Set(sel);
      if (on) n.add(id);
      else n.delete(id);
      return n;
    });

  const busy = phase === "fetching" || phase === "analyzing";
  const counts: Record<string, number> = {};
  for (const r of rows)
    if (!r.ignored && ok(r.result)) {
      const st = statusOf(r, r.result);
      counts[st] = (counts[st] ?? 0) + 1;
    }

  return (
    <div className={s.stack}>
      <div className={s.row}>
        <Field label="Range">
          <Select
            value={String(days)}
            onChange={(_, d) => setDays(Number(d.value))}
            disabled={busy}
          >
            <option value="7">Last 7 days</option>
            <option value="14">Last 14 days</option>
            <option value="30">Last 30 days</option>
          </Select>
        </Field>
        <Button
          appearance="primary"
          onClick={run}
          disabled={busy}
          style={{ alignSelf: "flex-end" }}
        >
          {rows.length ? "Regenerate digest" : "Generate digest"}
        </Button>
        {busy && (
          <Button
            onClick={() => (ctrl.current?.abort(), setPhase("done"))}
            style={{ alignSelf: "flex-end" }}
          >
            Stop
          </Button>
        )}
      </div>

      {error && <ErrorBar error={error} onRetry={run} />}
      {phase === "fetching" && <Loading label="Reading your inbox…" />}
      {phase === "analyzing" && (
        <Field label={`Analyzing ${progress} / ${rows.length}`} validationState="none">
          <ProgressBar value={rows.length ? progress / rows.length : 0} />
        </Field>
      )}
      {phase === "done" && rows.length === 0 && (
        <Empty title="Nothing to review">No threads in this range that still need you.</Empty>
      )}

      {rows.length > 0 && (
        <>
          <div className={s.row}>
            <MultiSelect
              label="Statuses"
              options={STATUSES.map(([v, l]) => [v, `${l} (${counts[v] ?? 0})`])}
              value={filters.statuses}
              onChange={(statuses) => setFilters((f) => ({ ...f, statuses }))}
            />
            <Select
              aria-label="Time filter"
              value={String(filters.hours)}
              onChange={(_, d) => setFilters((f) => ({ ...f, hours: Number(d.value) }))}
            >
              <option value="0">Whole range</option>
              <option value="24">Last 24 hours</option>
              <option value="48">Last 48 hours</option>
            </Select>
            <Checkbox
              checked={filters.unread}
              onChange={(_, d) => setFilters((f) => ({ ...f, unread: !!d.checked }))}
              label="Unread only"
            />
          </div>
          <div className={s.row}>
            <MultiSelect
              label="Recipient fields"
              options={ROLES.map(([v, l]) => [v, `I'm in ${l}`])}
              value={filters.roles}
              onChange={(roles) => setFilters((f) => ({ ...f, roles }))}
            />
            <MultiSelect
              label="Priorities"
              options={PRIORITIES.map((p) => [p, p[0].toUpperCase() + p.slice(1)])}
              value={filters.priorities}
              onChange={(priorities) => setFilters((f) => ({ ...f, priorities }))}
            />
            <MultiSelect
              label="Categories"
              options={CATEGORIES.map((c) => [c, categoryLabel(c)])}
              value={filters.categories}
              onChange={(categories) => setFilters((f) => ({ ...f, categories }))}
            />
          </div>
          <Button
            icon={<DocumentEditRegular />}
            disabled={!selectedRows.length}
            onClick={() => setConfirm(true)}
          >
            Create drafts for selected ({selectedRows.length})
          </Button>
          <Caption1 className={s.muted}>
            Showing {visible.length} of {rows.length} threads
          </Caption1>
        </>
      )}

      <div className={grid.cards}>
        {visible.map((r) => (
          <DigestCard
            key={r.thread.conversationId}
            row={r}
            reply={replyText(r)}
            onReplyChange={(v) => setEdits((e) => ({ ...e, [r.thread.conversationId]: v }))}
            selected={selected.has(r.thread.conversationId)}
            onSelect={(on) => toggle(r.thread.conversationId, on)}
            onRetry={() => retryOne(r)}
            onIgnore={(on) => ignore(r, on)}
            onSend={() => setSendTarget(r)}
            pending={busy && !r.result}
          />
        ))}
      </div>

      <Dialog open={!!sendTarget} onOpenChange={(_, d) => !d.open && setSendTarget(undefined)}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Send reply</DialogTitle>
            <DialogContent>
              Send this reply to {sendTarget && recipients(sendTarget.thread)} now? It goes out
              right away and can’t be undone.
            </DialogContent>
            <DialogActions>
              <Button onClick={() => setSendTarget(undefined)}>Cancel</Button>
              <Button appearance="primary" onClick={() => sendTarget && send(sendTarget)}>
                Send
              </Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>

      <Dialog open={confirm} onOpenChange={(_, d) => setConfirm(d.open)}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Create reply drafts</DialogTitle>
            <DialogContent>
              Create {selectedRows.length} reply draft{selectedRows.length === 1 ? "" : "s"} in your
              Drafts folder? Nothing will be sent.
            </DialogContent>
            <DialogActions>
              <Button onClick={() => setConfirm(false)}>Cancel</Button>
              <Button appearance="primary" onClick={createDrafts}>
                Create drafts
              </Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>
    </div>
  );
}

function MultiSelect(props: {
  label: string;
  options: [string, string][];
  value: string[];
  onChange: (v: string[]) => void;
}) {
  const { label, options, value } = props;
  const text =
    value.length === options.length
      ? `All ${label.toLowerCase()}`
      : value.length === 0
        ? `No ${label.toLowerCase()}`
        : options
            .filter(([v]) => value.includes(v))
            .map(([, l]) => l)
            .join(", ");
  return (
    <Dropdown
      aria-label={`${label} filter`}
      multiselect
      selectedOptions={value}
      value={text}
      onOptionSelect={(_, d) => props.onChange(d.selectedOptions)}
    >
      {options.map(([v, l]) => (
        <Option key={v} value={v}>
          {l}
        </Option>
      ))}
    </Dropdown>
  );
}

function DigestCard(props: {
  row: Row;
  reply: string;
  onReplyChange: (v: string) => void;
  selected: boolean;
  onSelect: (on: boolean) => void;
  onRetry: () => void;
  onIgnore: (on: boolean) => void;
  onSend: () => void;
  pending: boolean;
}) {
  const s = useStyles();
  const grid = useGrid();
  const { thread, result, draft, sent: sendStatus, ignored, ignoreStatus } = props.row;
  const m = thread.latest;
  const res = ok(result) ? result : undefined;
  const sent = thread.kind === "sent";
  const sender = sent ? "To: " + recipients(thread) : recipients(thread);
  const status = res && statusOf(props.row, res);
  const sending = sendStatus === "sending";
  const date = new Date(at(m)).toLocaleDateString(undefined, {
    month: "short",
    day: "numeric",
  });
  const busyIgnoring = ignoreStatus === "saving";
  const ignoreError =
    ignoreStatus && !busyIgnoring ? <Caption1 role="alert">{ignoreStatus}</Caption1> : null;

  if (ignored)
    return (
      <MessageBar intent="info" aria-label={`Ignored: ${thread.email.subject}`}>
        <MessageBarBody>
          Ignored “{thread.email.subject || "(no subject)"}”. It won’t appear in the assistant
          again. {ignoreError}
        </MessageBarBody>
        <MessageBarActions>
          <Button size="small" disabled={busyIgnoring} onClick={() => props.onIgnore(false)}>
            Undo
          </Button>
        </MessageBarActions>
      </MessageBar>
    );

  return (
    <Card aria-label={`${sender}: ${thread.email.subject}`}>
      <div className={s.row}>
        <Checkbox
          aria-label="Select for bulk drafts"
          checked={props.selected}
          disabled={!props.reply || draft === "saved" || sendStatus === "sent"}
          onChange={(_, d) => props.onSelect(!!d.checked)}
        />
        <div className={s.grow}>
          <Body1 as="p" block style={{ margin: 0 }}>
            <strong>{sender}</strong>
            {!m.isRead && " ●"}
          </Body1>
          <Caption1>
            {thread.email.subject || "(no subject)"} · {date}
            {thread.messageCount > 1 ? ` · ${thread.messageCount} msgs` : ""}
          </Caption1>
        </div>
        {status && (
          <Badge appearance="filled" color={STATUS_COLOR[status]}>
            {STATUSES.find(([v]) => v === status)![1]}
          </Badge>
        )}
        {res && <PriorityBadge priority={res.priority} />}
      </div>

      {props.pending && <Loading label="Analyzing…" />}
      {result && "error" in result && (
        <ErrorBar error={`Couldn't analyze: ${result.error}`} onRetry={props.onRetry} />
      )}
      {res && (
        <>
          <Body1 className={grid.summary} title={res.summary}>
            {res.summary}
          </Body1>
          <Caption1 className={s.muted}>{categoryLabel(res.category)}</Caption1>
          <Textarea
            aria-label={sent ? "Suggested follow-up" : "Suggested reply"}
            placeholder="No reply suggested. Type one to send it."
            value={props.reply}
            onChange={(_, d) => props.onReplyChange(d.value)}
            readOnly={sending || sendStatus === "sent"}
            rows={5}
            resize="vertical"
          />
        </>
      )}

      <div className={s.row}>
        <Button size="small" icon={<OpenRegular />} onClick={() => openMessage(m.id, m.webLink)}>
          Open email
        </Button>
        {res && (
          <Button
            size="small"
            appearance="primary"
            icon={<SendRegular />}
            disabled={!props.reply.trim() || sending || sendStatus === "sent"}
            onClick={props.onSend}
          >
            {sending ? "Sending…" : "Send"}
          </Button>
        )}
        <Button
          size="small"
          appearance="subtle"
          icon={<EyeOffRegular />}
          disabled={busyIgnoring}
          onClick={() => props.onIgnore(true)}
          title="Hide this conversation from the assistant for good"
        >
          {busyIgnoring ? "Ignoring…" : "Ignore"}
        </Button>
        {ignoreError}
        {draft && (
          <Caption1 role="status">
            {draft === "saving" ? "Saving draft…" : draft === "saved" ? "Draft saved ✓" : draft}
          </Caption1>
        )}
        {sendStatus && !sending && (
          <Caption1 role={sendStatus === "sent" ? "status" : "alert"}>
            {sendStatus === "sent" ? "Sent ✓" : sendStatus}
          </Caption1>
        )}
      </div>
    </Card>
  );
}
