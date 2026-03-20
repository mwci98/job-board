"use client";

import { FormEvent, useEffect, useId, useMemo, useState } from "react";
import {
  DndContext,
  DragEndEvent,
  DragOverlay,
  DragStartEvent,
  PointerSensor,
  MouseSensor,
  TouchSensor,
  closestCorners,
  useDroppable,
  useSensor,
  useSensors,
} from "@dnd-kit/core";
import {
  SortableContext,
  rectSortingStrategy,
  useSortable,
} from "@dnd-kit/sortable";
import { CSS } from "@dnd-kit/utilities";

type JobStatus =
  | "New Work Order"
  | "Needs Booking"
  | "Booked & Scheduled"
  | "In Progress"
  | "Completed"
  | "Invoiced";

type Job = {
  id: string;
  clientName: string;
  workOrderNumber: string;
  description: string;
  tags: string[];
  value: number;
  date: string;
  status: JobStatus;
  image?: string;
};

type JobForm = {
  clientName: string;
  workOrderNumber: string;
  description: string;
  tags: string;
  value: string;
  date: string;
  image: string;
};

type EmailAddress = {
  name?: string;
  address?: string;
};

type InboxEmail = {
  id: string;
  subject?: string;
  bodyPreview?: string;
  hasAttachments?: boolean;
  receivedDateTime?: string;
  from?: {
    emailAddress?: EmailAddress;
  };
};

type EmailAttachment = {
  id: string;
  name?: string;
  contentType?: string;
  contentBytes?: string;
};

type EmailDetailData = {
  message?: {
    id?: string;
    subject?: string;
    bodyPreview?: string;
    receivedDateTime?: string;
    internetMessageId?: string;
    from?: {
      emailAddress?: EmailAddress;
    };
    body?: {
      contentType?: string;
      content?: string;
    };
  };
  attachments?: EmailAttachment[];
};

const columns: JobStatus[] = [
  "New Work Order",
  "Needs Booking",
  "Booked & Scheduled",
  "In Progress",
  "Completed",
  "Invoiced",
];

const initialJobs: Job[] = [
  {
    id: "1",
    clientName: "Ryan Broom",
    workOrderNumber: "#W062398-161411",
    description: "Exterior wall painting and patch repair",
    tags: ["Exterior", "Urgent"],
    value: 4200,
    date: "2026-03-19",
    status: "New Work Order",
    image:
      "https://images.unsplash.com/photo-1505693416388-ac5ce068fe85?q=80&w=1200&auto=format&fit=crop",
  },
  {
    id: "2",
    clientName: "Glenview Street",
    workOrderNumber: "#W062399-161412",
    description: "Interior repaint - living room and ceiling",
    tags: ["Interior"],
    value: 3100,
    date: "2026-03-18",
    status: "Needs Booking",
    image:
      "https://images.unsplash.com/photo-1484154218962-a197022b5858?q=80&w=1200&auto=format&fit=crop",
  },
  {
    id: "3",
    clientName: "James Carter",
    workOrderNumber: "#W062400-161413",
    description: "Fence paint touch-up and front gate coating",
    tags: ["Fence"],
    value: 1800,
    date: "2026-03-17",
    status: "Booked & Scheduled",
  },
  {
    id: "4",
    clientName: "Olivia Smith",
    workOrderNumber: "#W062401-161414",
    description: "Office repaint in progress",
    tags: ["Commercial"],
    value: 5200,
    date: "2026-03-15",
    status: "In Progress",
  },
  {
    id: "5",
    clientName: "Northside Villa",
    workOrderNumber: "#W062402-161415",
    description: "Exterior trim completed",
    tags: ["Completed"],
    value: 2600,
    date: "2026-03-12",
    status: "Completed",
  },
  {
    id: "6",
    clientName: "Bluebird Homes",
    workOrderNumber: "#W062403-161416",
    description: "Invoice sent for final touch-up work",
    tags: ["Invoiced"],
    value: 1400,
    date: "2026-03-10",
    status: "Invoiced",
  },
];

const emptyForm: JobForm = {
  clientName: "",
  workOrderNumber: "",
  description: "",
  tags: "",
  value: "",
  date: "",
  image: "",
};

function formatCurrency(value: number) {
  return new Intl.NumberFormat("en-AU", {
    style: "currency",
    currency: "AUD",
    maximumFractionDigits: 0,
  }).format(value);
}

function getFirstImageAttachment(
  attachments: EmailAttachment[] = []
): EmailAttachment | undefined {
  return attachments.find(
    (att) => att.contentType?.startsWith("image/") && att.contentBytes
  );
}

function getImageDataUrl(attachment?: EmailAttachment) {
  if (!attachment?.contentType || !attachment?.contentBytes) return "";
  return `data:${attachment.contentType};base64,${attachment.contentBytes}`;
}

export default function Home() {
  const [jobs, setJobs] = useState<Job[]>(initialJobs);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingJobId, setEditingJobId] = useState<string | null>(null);
  const [activeDragId, setActiveDragId] = useState<string | null>(null);
  const [form, setForm] = useState<JobForm>(emptyForm);

  const [emails, setEmails] = useState<InboxEmail[]>([]);
  const [loadingInbox, setLoadingInbox] = useState(false);
  const [selectedEmail, setSelectedEmail] = useState<EmailDetailData | null>(
    null
  );
  const [loadingEmailId, setLoadingEmailId] = useState<string | null>(null);

  const dndId = useId();
  const [isMounted, setIsMounted] = useState(false);

  useEffect(() => {
    setIsMounted(true);
  }, []);

  async function openInbox() {
    try {
      setLoadingInbox(true);
      const res = await fetch("/api/outlook/messages", { cache: "no-store" });
      const data = await res.json();

      if (!res.ok) {
        if (data.error === "Not connected") {
          window.location.href = "/api/outlook/login";
          return;
        }
        console.error("Inbox API Error:", JSON.stringify(data, null, 2));
        alert(data.error || "Failed to load inbox");
        return;
      }

      setEmails(data.value || []);
      setSelectedEmail(null);
    } catch (error) {
      console.error("Inbox fetch exception:", error);
      alert("Failed to load inbox");
    } finally {
      setLoadingInbox(false);
    }
  }

  async function openEmailDetail(emailId: string) {
    try {
      setLoadingEmailId(emailId);

      const res = await fetch(`/api/outlook/messages/${emailId}`, {
        cache: "no-store",
      });
      const data = await res.json();

      if (!res.ok) {
        alert(data.error || "Failed to load email");
        return;
      }

      setSelectedEmail(data);
    } catch (error) {
      console.error("Email detail error:", error);
      alert("Failed to load email");
    } finally {
      setLoadingEmailId(null);
    }
  }

  function addSelectedEmailToJobBoard() {
    if (!selectedEmail?.message) return;

    const message = selectedEmail.message;
    const attachments = selectedEmail.attachments || [];
    const firstImageAttachment = getFirstImageAttachment(attachments);
    const imageUrl = getImageDataUrl(firstImageAttachment);

    setForm({
      clientName: message.from?.emailAddress?.name || "",
      workOrderNumber: message.subject || "",
      description: message.bodyPreview || message.subject || "",
      tags: "Email Inquiry",
      value: "0",
      date: message.receivedDateTime
        ? new Date(message.receivedDateTime).toISOString().slice(0, 10)
        : new Date().toISOString().slice(0, 10),
      image: imageUrl,
    });
    setEditingJobId(null);
    setSelectedEmail(null);
    setIsModalOpen(true);
  }

  const sensors = useSensors(
    useSensor(MouseSensor, {
      activationConstraint: { distance: 8 },
    }),
    useSensor(TouchSensor, {
      activationConstraint: {
        delay: 250,
        tolerance: 5,
      },
    })
  );

  const jobsByColumn = useMemo(() => {
    return columns.reduce((acc, column) => {
      acc[column] = jobs.filter((job) => job.status === column);
      return acc;
    }, {} as Record<JobStatus, Job[]>);
  }, [jobs]);

  const activeJobs = jobs.filter((job) => job.status !== "Invoiced").length;
  const pipelineTotal = jobs
    .filter((job) => job.status !== "Invoiced")
    .reduce((sum, job) => sum + job.value, 0);

  function handleDragStart(event: DragStartEvent) {
    setActiveDragId(String(event.active.id));
  }

  function handleDragEnd(event: DragEndEvent) {
    setActiveDragId(null);

    const { active, over } = event;
    if (!over) return;

    const activeId = String(active.id);
    const overId = String(over.id);

    const activeJob = jobs.find((job) => job.id === activeId);
    if (!activeJob) return;

    const overColumn = columns.find((column) => column === overId);
    if (overColumn) {
      setJobs((prev) =>
        prev.map((job) =>
          job.id === activeId ? { ...job, status: overColumn } : job
        )
      );
      return;
    }

    const overJob = jobs.find((job) => job.id === overId);
    if (!overJob) return;

    setJobs((prev) =>
      prev.map((job) =>
        job.id === activeId ? { ...job, status: overJob.status } : job
      )
    );
  }

  function openAddModal() {
    setForm({
      ...emptyForm,
      date: new Date().toISOString().split("T")[0],
    });
    setEditingJobId(null);
    setIsModalOpen(true);
  }

  function openEditModal(job: Job) {
    setForm({
      clientName: job.clientName,
      workOrderNumber: job.workOrderNumber,
      description: job.description,
      tags: job.tags.join(", "),
      value: String(job.value),
      date: job.date,
      image: job.image || "",
    });
    setEditingJobId(job.id);
    setIsModalOpen(true);
  }

  function closeModal() {
    setIsModalOpen(false);
    setForm(emptyForm);
    setEditingJobId(null);
  }

  function handleSubmit(e: FormEvent<HTMLFormElement>) {
    e.preventDefault();

    if (!form.clientName.trim() || !form.description.trim()) return;

    if (editingJobId) {
      setJobs((prev) =>
        prev.map((job) =>
          job.id === editingJobId
            ? {
              ...job,
              clientName: form.clientName.trim(),
              workOrderNumber: form.workOrderNumber.trim(),
              description: form.description.trim(),
              tags: form.tags
                .split(",")
                .map((tag) => tag.trim())
                .filter(Boolean),
              value: Number(form.value) || 0,
              date: form.date || new Date().toISOString().split("T")[0],
              image: form.image.trim() || undefined,
            }
            : job
        )
      );
    } else {
      const newJob: Job = {
        id: crypto.randomUUID(),
        clientName: form.clientName.trim(),
        workOrderNumber: form.workOrderNumber.trim() || `#W-${Date.now()}`,
        description: form.description.trim(),
        tags: form.tags
          .split(",")
          .map((tag) => tag.trim())
          .filter(Boolean),
        value: Number(form.value) || 0,
        date: form.date || new Date().toISOString().split("T")[0],
        status: "New Work Order",
        image: form.image.trim() || undefined,
      };

      setJobs((prev) => [newJob, ...prev]);
    }

    closeModal();
  }

  const activeDragJob = activeDragId
    ? jobs.find((job) => job.id === activeDragId) || null
    : null;

  return (
    <main className="min-h-screen bg-[#f4f4f5] text-[#111111]">
      <div className="mx-auto max-w-[1600px] p-4 md:p-6">
        <div className="overflow-hidden rounded-[28px] bg-white shadow-xl">
          <Header activeJobs={activeJobs} pipelineTotal={pipelineTotal} />
          <DemoBanner />

          <section className="p-5 md:p-8">
            <div className="mb-6 flex flex-col gap-4 md:flex-row md:items-center md:justify-between">
              <div className="flex items-center gap-3">
                <h1 className="text-3xl font-bold tracking-tight md:text-5xl">
                  Job Orders
                </h1>
                <span className="rounded-full bg-[#f38b5b] px-4 py-1.5 text-sm font-semibold text-white">
                  {jobs.length} total
                </span>
              </div>

              <div className="flex items-center gap-3">
                <button
                  onClick={openInbox}
                  className="rounded-2xl bg-[#f38b5b] px-5 py-3 text-sm font-semibold text-white shadow-sm transition hover:opacity-90"
                >
                  {loadingInbox ? "Loading..." : "📩 View Inbox"}
                </button>
                <button
                  onClick={openAddModal}
                  className="rounded-2xl bg-black px-5 py-3 text-sm font-semibold text-white shadow-sm transition hover:opacity-90"
                >
                  + Add Job
                </button>
              </div>
            </div>

            {emails.length > 0 && !selectedEmail && (
              <div className="mb-6 rounded-2xl border border-gray-200 bg-white p-4">
                <h3 className="mb-3 text-lg font-bold">Inbox</h3>
                <div className="space-y-3">
                  {emails.map((email) => (
                    <button
                      key={email.id}
                      onClick={() => openEmailDetail(email.id)}
                      className="block w-full rounded-xl border border-gray-200 p-3 text-left transition hover:bg-gray-50"
                    >
                      <div className="flex items-start justify-between gap-3">
                        <div>
                          <p className="font-semibold">
                            {loadingEmailId === email.id
                              ? "Loading..."
                              : email.subject || "(No subject)"}
                          </p>
                          <p className="text-sm text-gray-600">
                            {email.from?.emailAddress?.name || "Unknown sender"}{" "}
                            · {email.from?.emailAddress?.address || ""}
                          </p>
                          <p className="mt-1 text-sm text-gray-500">
                            {email.bodyPreview}
                          </p>
                        </div>

                        {email.hasAttachments && (
                          <span className="rounded-full bg-orange-100 px-2 py-1 text-xs font-semibold text-orange-700">
                            Attachment
                          </span>
                        )}
                      </div>
                    </button>
                  ))}
                </div>
              </div>
            )}

            {isMounted ? (
              <DndContext
                id={dndId}
                sensors={sensors}
                collisionDetection={closestCorners}
                onDragStart={handleDragStart}
                onDragEnd={handleDragEnd}
              >
                <KanbanBoard
                  jobsByColumn={jobsByColumn}
                  onEditJob={openEditModal}
                />

                <DragOverlay>
                  {activeDragJob ? (
                    <JobCard job={activeDragJob} onEditJob={() => { }} />
                  ) : null}
                </DragOverlay>
              </DndContext>
            ) : null}
          </section>
        </div>
      </div>

      {isModalOpen && (
        <JobModal
          form={form}
          isEditing={!!editingJobId}
          onChange={setForm}
          onClose={closeModal}
          onSubmit={handleSubmit}
        />
      )}

      {selectedEmail && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 shadow-sm backdrop-blur-sm transition-all duration-300">
          <div className="flex max-h-[90vh] w-full max-w-3xl flex-col overflow-hidden rounded-[28px] bg-white shadow-2xl">
            <div className="flex items-center justify-between border-b border-gray-200 px-6 py-5">
              <div>
                <h2 className="text-2xl font-bold leading-tight">Email Details</h2>
                <p className="text-sm font-medium text-[#f38b5b]">Incoming Inquiry</p>
              </div>
              <button
                onClick={() => setSelectedEmail(null)}
                className="flex h-8 w-8 items-center justify-center rounded-full bg-gray-100 text-sm font-medium text-gray-600 transition hover:bg-gray-200"
              >
                ✕
              </button>
            </div>

            <div className="overflow-y-auto">
              {selectedEmail.attachments?.some(
                (att) =>
                  att.contentType?.startsWith("image/") && att.contentBytes
              ) && (
                  <div className="grid grid-cols-2 gap-2 border-b border-gray-200 p-6 md:grid-cols-4">
                    {selectedEmail.attachments
                      ?.filter(
                        (att) =>
                          att.contentType?.startsWith("image/") &&
                          att.contentBytes
                      )
                      .slice(0, 4)
                      .map((att) => (
                        <img
                          key={att.id}
                          src={getImageDataUrl(att)}
                          alt={att.name || "Attachment"}
                          className="h-32 w-full rounded-xl object-cover"
                        />
                      ))}
                  </div>
                )}

              <div className="p-6 md:p-8">
                <h3 className="text-2xl font-bold leading-tight text-gray-900">
                  {selectedEmail.message?.subject || "No subject"}
                </h3>

                <p className="mt-3 text-sm text-gray-500">
                  From:{" "}
                  <span className="font-semibold text-gray-800">
                    {selectedEmail.message?.from?.emailAddress?.name || "Unknown"}
                  </span>{" "}
                  (
                  {selectedEmail.message?.from?.emailAddress?.address || "No email"}
                  )
                </p>

                <div className="mt-8 rounded-2xl border border-gray-100 bg-white overflow-hidden shadow-inner">
                  {selectedEmail.message?.body?.content ? (
                    <iframe
                      srcDoc={selectedEmail.message.body.content}
                      sandbox="allow-same-origin"
                      className="w-full min-h-[400px] border-0 bg-transparent"
                      title="Email Content"
                    />
                  ) : (
                    <p className="p-6 whitespace-pre-wrap text-[15px] leading-relaxed text-gray-700">
                      {selectedEmail.message?.bodyPreview || "No preview available"}
                    </p>
                  )}
                </div>
              </div>
            </div>

            <div className="border-t border-gray-200 p-6 bg-gray-50/50">
              <button
                onClick={addSelectedEmailToJobBoard}
                className="w-full rounded-2xl bg-[#f38b5b] px-5 py-4 text-[15px] font-bold text-white shadow-sm transition hover:scale-[1.01] hover:bg-[#e07542] hover:shadow-md active:scale-[0.98]"
              >
                + Add to Job Board
              </button>
            </div>
          </div>
        </div>
      )}
    </main>
  );
}

function Header({
  activeJobs,
  pipelineTotal,
}: {
  activeJobs: number;
  pipelineTotal: number;
}) {
  return (
    <header className="bg-[#181818] px-4 py-4 text-white md:px-6">
      <div className="flex flex-col gap-4 md:flex-row md:items-center md:justify-between">
        <div className="flex items-center gap-4">
          <div className="rounded-2xl bg-[#242424] px-4 py-3">
            <div className="flex items-center gap-3">
              <div className="flex h-11 w-11 items-center justify-center rounded-xl bg-[#f38b5b] text-xl">
                🖌️
              </div>
              <div>
                <p className="text-xl font-bold leading-none">BrushWork</p>
                <p className="text-xs uppercase tracking-[0.25em] text-white/45">
                  Job Board
                </p>
              </div>
            </div>
          </div>

          <div className="flex items-center gap-3">
            <StatPill label="Active Jobs" value={String(activeJobs)} />
            <div className="rounded-2xl bg-[#242424] px-5 py-3">
              <p className="text-sm text-white/60">Pipeline:</p>
              <p className="text-xl font-bold text-[#f38b5b]">
                {formatCurrency(pipelineTotal)}
              </p>
            </div>
          </div>
        </div>

        <div className="flex h-12 w-12 items-center justify-center rounded-full bg-[#f38b5b] font-bold">
          JD
        </div>
      </div>
    </header>
  );
}

function StatPill({ label, value }: { label: string; value: string }) {
  return (
    <div className="rounded-2xl bg-[#242424] px-5 py-3">
      <p className="text-sm text-white/60">{label}</p>
      <div className="mt-1 inline-flex h-7 min-w-7 items-center justify-center rounded-full bg-[#f38b5b] px-2 text-sm font-bold text-white">
        {value}
      </div>
    </div>
  );
}

function DemoBanner() {
  return (
    <section className="bg-[#2340a8] px-5 py-5 text-white md:px-8">
      <p className="text-sm font-semibold">Interactive Demo</p>
      <p className="mt-1 text-sm text-white/85">
        — See how email enquiries flow into your job board
      </p>

      <div className="mt-4 flex flex-wrap items-center gap-3 text-sm font-semibold">
        <StepBadge number="1" label="Email arrives" color="bg-[#4e8cff]" />
        <span className="text-white/70">—</span>
        <StepBadge number="2" label="Add to board" color="bg-[#f38b5b]" />
        <span className="text-white/70">—</span>
        <StepBadge number="3" label="Move stages" color="bg-[#2ecc71]" />
      </div>
    </section>
  );
}

function StepBadge({
  number,
  label,
  color,
}: {
  number: string;
  label: string;
  color: string;
}) {
  return (
    <div className="flex items-center gap-2">
      <span
        className={`flex h-7 w-7 items-center justify-center rounded-full text-xs font-bold text-white ${color}`}
      >
        {number}
      </span>
      <span>{label}</span>
    </div>
  );
}

function KanbanBoard({
  jobsByColumn,
  onEditJob,
}: {
  jobsByColumn: Record<JobStatus, Job[]>;
  onEditJob: (job: Job) => void;
}) {
  return (
    <div className="overflow-x-auto">
      <div className="flex min-w-max gap-5 pb-4">
        {columns.map((column) => (
          <KanbanColumn
            key={column}
            title={column}
            jobs={jobsByColumn[column]}
            onEditJob={onEditJob}
          />
        ))}
      </div>
    </div>
  );
}

function KanbanColumn({
  title,
  jobs,
  onEditJob,
}: {
  title: JobStatus;
  jobs: Job[];
  onEditJob: (job: Job) => void;
}) {
  const { setNodeRef, isOver } = useDroppable({
    id: title,
  });

  return (
    <SortableContext
      items={jobs.map((job) => job.id)}
      strategy={rectSortingStrategy}
    >
      <div
        ref={setNodeRef}
        className={`w-[320px] flex-shrink-0 rounded-[24px] p-4 shadow-sm transition ${isOver ? "bg-[#e8edff]" : "bg-[#f3f3f3]"
          }`}
      >
        <div className="mb-4 flex items-center justify-between">
          <div className="flex items-center gap-2">
            <span className="h-3 w-3 rounded-full bg-[#4e8cff]" />
            <h2 className="text-sm font-bold uppercase tracking-[0.18em] text-[#5a80ff]">
              {title}
            </h2>
          </div>
          <span className="flex h-7 min-w-7 items-center justify-center rounded-full bg-[#4e8cff] px-2 text-xs font-bold text-white">
            {jobs.length}
          </span>
        </div>

        <div className="min-h-[140px] space-y-4 rounded-2xl">
          {jobs.length === 0 ? (
            <div className="rounded-2xl border border-dashed border-gray-300 bg-white p-4 text-sm text-gray-400">
              Drop a job here
            </div>
          ) : (
            jobs.map((job) => (
              <SortableJobCard
                key={job.id}
                job={job}
                onEditJob={onEditJob}
              />
            ))
          )}
        </div>
      </div>
    </SortableContext>
  );
}

function SortableJobCard({
  job,
  onEditJob,
}: {
  job: Job;
  onEditJob: (job: Job) => void;
}) {
  const { attributes, listeners, setNodeRef, transform, transition, isDragging } =
    useSortable({ id: job.id });

  const style = {
    transform: CSS.Transform.toString(transform),
    transition,
    opacity: isDragging ? 0.55 : 1,
  };

  return (
    <div ref={setNodeRef} style={style} {...attributes} {...listeners}>
      <JobCard job={job} onEditJob={onEditJob} />
    </div>
  );
}

function JobCard({
  job,
  onEditJob,
}: {
  job: Job;
  onEditJob: (job: Job) => void;
}) {
  return (
    <div
      onClick={() => onEditJob(job)}
      className="cursor-grab overflow-hidden rounded-[22px] border border-[#ef8b61] bg-white shadow-sm transition hover:shadow-md active:cursor-grabbing"
    >
      {job.image ? (
        <img
          src={job.image}
          alt={job.clientName}
          className="h-36 w-full object-cover"
        />
      ) : (
        <div className="flex h-24 items-center justify-center bg-gray-100 text-sm text-gray-400">
          No image
        </div>
      )}

      <div className="p-4">
        <div className="mb-2 flex items-start justify-between gap-3">
          <h3 className="line-clamp-1 text-base font-bold">{job.clientName}</h3>
          <span className="rounded-full bg-gray-100 px-2.5 py-1 text-xs text-gray-500">
            {job.workOrderNumber}
          </span>
        </div>

        <p className="mb-3 line-clamp-2 text-sm text-gray-600">
          {job.description}
        </p>

        <div className="mb-3 flex flex-wrap gap-2">
          {job.tags?.map((tag) => (
            <span
              key={tag}
              className="rounded-full bg-[#f5f5f5] px-2.5 py-1 text-xs font-medium text-gray-600"
            >
              {tag}
            </span>
          ))}
        </div>

        <div className="flex items-center justify-between text-sm">
          <span className="font-semibold text-[#f38b5b]">
            {formatCurrency(job.value)}
          </span>
          <span className="text-gray-500">{job.date}</span>
        </div>
      </div>
    </div>
  );
}

function JobModal({
  form,
  isEditing,
  onChange,
  onClose,
  onSubmit,
}: {
  form: JobForm;
  isEditing: boolean;
  onChange: React.Dispatch<React.SetStateAction<JobForm>>;
  onClose: () => void;
  onSubmit: (e: FormEvent<HTMLFormElement>) => void;
}) {
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
      <div className="w-full max-w-2xl rounded-[28px] bg-white shadow-2xl">
        <div className="flex items-center justify-between border-b border-gray-200 px-6 py-5">
          <div>
            <h2 className="text-2xl font-bold">
              {isEditing ? "Edit Job" : "Add New Job"}
            </h2>
            <p className="mt-1 text-sm text-gray-500">
              {isEditing
                ? "Update building work card details"
                : "Create a job card in New Work Order"}
            </p>
          </div>

          <button
            onClick={onClose}
            className="rounded-full bg-gray-100 px-3 py-2 text-sm font-medium text-gray-600 transition hover:bg-gray-200"
          >
            ✕
          </button>
        </div>

        <form onSubmit={onSubmit} className="space-y-5 px-6 py-6">
          <div className="grid gap-5 md:grid-cols-2">
            <InputField
              label="Client Name"
              value={form.clientName}
              onChange={(value) =>
                onChange((prev) => ({ ...prev, clientName: value }))
              }
              placeholder="Enter client name"
              required
            />

            <InputField
              label="Work Order Number"
              value={form.workOrderNumber}
              onChange={(value) =>
                onChange((prev) => ({ ...prev, workOrderNumber: value }))
              }
              placeholder="e.g. #W062500-161499"
            />

            <InputField
              label="Job Value (AUD)"
              type="number"
              value={form.value}
              onChange={(value) => onChange((prev) => ({ ...prev, value }))}
              placeholder="e.g. 2500"
            />

            <InputField
              label="Date"
              type="date"
              value={form.date}
              onChange={(value) => onChange((prev) => ({ ...prev, date: value }))}
            />
          </div>

          <TextAreaField
            label="Description"
            value={form.description}
            onChange={(value) =>
              onChange((prev) => ({ ...prev, description: value }))
            }
            placeholder="Describe the work order"
            required
          />

          <InputField
            label="Tags"
            value={form.tags}
            onChange={(value) => onChange((prev) => ({ ...prev, tags: value }))}
            placeholder="Exterior, Urgent, Residential"
          />

          <InputField
            label="Image URL"
            value={form.image}
            onChange={(value) =>
              onChange((prev) => ({ ...prev, image: value }))
            }
            placeholder="Paste image URL (optional)"
          />

          <div className="flex flex-col-reverse gap-3 border-t border-gray-200 pt-5 sm:flex-row sm:justify-end">
            <button
              type="button"
              onClick={onClose}
              className="rounded-2xl border border-gray-300 px-5 py-3 text-sm font-semibold text-gray-700 transition hover:bg-gray-50"
            >
              Cancel
            </button>

            <button
              type="submit"
              className="rounded-2xl bg-black px-5 py-3 text-sm font-semibold text-white transition hover:opacity-90"
            >
              {isEditing ? "Save Changes" : "Create Job"}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}

function InputField({
  label,
  value,
  onChange,
  placeholder,
  type = "text",
  required = false,
}: {
  label: string;
  value: string;
  onChange: (value: string) => void;
  placeholder?: string;
  type?: string;
  required?: boolean;
}) {
  return (
    <label className="block">
      <span className="mb-2 block text-sm font-semibold text-gray-700">
        {label}
      </span>
      <input
        type={type}
        value={value}
        required={required}
        onChange={(e) => onChange(e.target.value)}
        placeholder={placeholder}
        className="w-full rounded-2xl border border-gray-300 px-4 py-3 text-sm outline-none transition focus:border-black"
      />
    </label>
  );
}

function TextAreaField({
  label,
  value,
  onChange,
  placeholder,
  required = false,
}: {
  label: string;
  value: string;
  onChange: (value: string) => void;
  placeholder?: string;
  required?: boolean;
}) {
  return (
    <label className="block">
      <span className="mb-2 block text-sm font-semibold text-gray-700">
        {label}
      </span>
      <textarea
        value={value}
        required={required}
        onChange={(e) => onChange(e.target.value)}
        placeholder={placeholder}
        rows={4}
        className="w-full rounded-2xl border border-gray-300 px-4 py-3 text-sm outline-none transition focus:border-black"
      />
    </label>
  );
}