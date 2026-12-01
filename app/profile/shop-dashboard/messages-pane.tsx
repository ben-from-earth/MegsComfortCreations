'use client';

import { useState } from 'react';
import {
  OUTLINED_BUTTON_CLASS,
  PRIMARY_BUTTON_CLASS,
} from '@/components/shared/auth-fields';
import OrderStatusPill from '@/profile/order-status-pill';
import {
  SAMPLE_THREADS,
  SAVED_REPLIES,
  THREADS_NEEDING_REPLY,
  type MessageThread,
  type ThreadOrder,
} from '@/profile/shop-dashboard/sample-data';
import { accountInitials } from 'lib/auth/account-name';

type InboxFilter = 'needs-reply' | 'all';

const CHIP_CLASS =
  'inline-flex h-8 cursor-pointer items-center rounded-full border-0 px-3 text-[13px] font-extrabold';

function chipClass(active: boolean) {
  return `${CHIP_CLASS} ${active ? 'bg-[#1f1b18] text-[#f5eee2]' : 'bg-[#efe6d6] text-[#3a2f28] hover:bg-[#e6dccb]'}`;
}

function Avatar({ thread, size }: { thread: MessageThread; size: 36 | 40 }) {
  return (
    <span
      aria-hidden
      className={`flex flex-none items-center justify-center rounded-full text-sm font-black text-white ${size === 36 ? 'size-9' : 'size-10'}`}
      style={{ backgroundColor: thread.avatarColor }}
    >
      {accountInitials(thread.name)}
    </span>
  );
}

function ThreadRow({
  thread,
  active,
  onSelect,
}: {
  thread: MessageThread;
  active: boolean;
  onSelect: () => void;
}) {
  const latest = thread.messages.at(-1);
  return (
    <li>
      <button
        type="button"
        aria-current={active ? 'true' : undefined}
        onClick={onSelect}
        className={`flex w-full cursor-pointer gap-3 border-0 px-4 py-3 text-left ${
          active
            ? 'bg-[#fbf6ec] shadow-[inset_3px_0_0_#c4452a]'
            : 'bg-transparent hover:bg-[#fbf6ec]/60'
        }`}
      >
        <Avatar thread={thread} size={36} />
        <span className="flex min-w-0 flex-1 flex-col gap-0.5">
          <span className="flex items-center justify-between gap-2">
            <span className="truncate text-sm font-black text-[#1f1b18]">
              {thread.name}
            </span>
            <span className="flex flex-none items-center gap-1.5 text-xs font-bold text-[#7a6d62]">
              {thread.when}
              {thread.needsReply ? (
                <span className="size-2.5 rounded-full bg-[#c4452a]" />
              ) : null}
            </span>
          </span>
          <span className="truncate text-xs font-extrabold text-[#6b4a2a]">
            {thread.orderLine}
          </span>
          <span className="truncate text-[13px] font-semibold text-[#5b5047]">
            {latest?.text}
          </span>
        </span>
      </button>
    </li>
  );
}

function Transcript({ thread }: { thread: MessageThread }) {
  return (
    <ol className="m-0 flex flex-1 list-none flex-col gap-4 overflow-y-auto bg-[#f9f4ea] p-5">
      {thread.messages.map((message) => {
        const mine = message.from === 'shop';
        return (
          <li
            key={message.meta}
            className={`flex max-w-[80%] flex-col gap-1 ${mine ? 'items-end self-end' : 'items-start self-start'}`}
          >
            <p
              className={`m-0 rounded-[14px] px-4 py-3 text-sm leading-normal font-semibold ${
                mine
                  ? 'rounded-br-[4px] bg-[#24493b] text-[#f5eee2]'
                  : 'rounded-bl-[4px] bg-white text-[#1f1b18] shadow-[inset_0_0_0_1px_#e6dccb]'
              }`}
            >
              {message.text}
            </p>
            <span className="text-[11px] font-bold text-[#7a6d62]">
              {message.meta}
            </span>
          </li>
        );
      })}
    </ol>
  );
}

function OrderAside({ order }: { order: ThreadOrder }) {
  return (
    <aside
      aria-label="Order details"
      className="flex max-w-[280px] min-w-0 flex-[1_1_240px] flex-col gap-3 bg-[#fbf6ec] p-5"
    >
      <h3 className="m-0 text-xs font-extrabold tracking-[1px] text-[#5b5047] uppercase">
        Their order
      </h3>
      <div className="flex flex-wrap items-center gap-2">
        <span className="text-sm font-black">{order.number}</span>
        <OrderStatusPill status={order.status} />
      </div>
      <div className="flex flex-col gap-0.5">
        <span className="text-sm font-black">{order.title}</span>
        {order.details.length > 0 ? (
          <span className="text-[13px] font-semibold text-[#5b5047]">
            {order.details.join(' · ')}
          </span>
        ) : null}
      </div>
      <span className="text-[13px] font-bold">Ship by {order.shipBy}</span>
      {order.bookList ? (
        <div className="flex flex-col gap-1 rounded-[10px] bg-white p-3 text-[13px] font-semibold shadow-[inset_0_0_0_1px_#e6dccb]">
          <span className="text-xs font-extrabold tracking-[1px] text-[#5b5047] uppercase">
            Book list
          </span>
          {order.bookList.books.map((book) => (
            <span key={book}>{book}</span>
          ))}
          <span className="text-[#7a6d62]">…{order.bookList.more} more</span>
        </div>
      ) : null}
      <div>
        <button type="button" className={OUTLINED_BUTTON_CLASS}>
          Open order
        </button>
      </div>
      <span className="text-xs font-bold text-[#7a6d62]">
        {order.customerLine}
      </span>
    </aside>
  );
}

export default function MessagesPane() {
  const [filter, setFilter] = useState<InboxFilter>('needs-reply');
  const [activeId, setActiveId] = useState(SAMPLE_THREADS[0]?.id);
  const [reply, setReply] = useState('');

  const visibleThreads =
    filter === 'needs-reply'
      ? SAMPLE_THREADS.filter((thread) => thread.needsReply)
      : SAMPLE_THREADS;
  const active =
    SAMPLE_THREADS.find((thread) => thread.id === activeId) ??
    SAMPLE_THREADS[0];

  function selectThread(id: string) {
    setActiveId(id);
    setReply('');
  }

  function insertReply(text: string) {
    setReply((current) => (current.trim() ? `${current} ${text}` : text));
  }

  if (!active) return null;

  return (
    <div className="flex min-h-[620px] flex-wrap overflow-hidden rounded-[16px] bg-[#fffdf8] shadow-[inset_0_0_0_1px_#e6dccb]">
      <div className="flex max-w-[320px] min-w-0 flex-[1_1_280px] flex-col border-r border-[#ece3d3]">
        <div className="flex gap-2 p-4">
          <button
            type="button"
            aria-pressed={filter === 'needs-reply'}
            onClick={() => setFilter('needs-reply')}
            className={chipClass(filter === 'needs-reply')}
          >
            Needs reply · {THREADS_NEEDING_REPLY}
          </button>
          <button
            type="button"
            aria-pressed={filter === 'all'}
            onClick={() => setFilter('all')}
            className={chipClass(filter === 'all')}
          >
            All
          </button>
        </div>
        <ul className="m-0 flex list-none flex-col p-0">
          {visibleThreads.map((thread) => (
            <ThreadRow
              key={thread.id}
              thread={thread}
              active={thread.id === active.id}
              onSelect={() => selectThread(thread.id)}
            />
          ))}
        </ul>
      </div>

      <section className="flex min-w-0 flex-[2_1_380px] flex-col">
        <header className="flex items-center gap-3 border-b border-[#ece3d3] px-5 py-4">
          <Avatar thread={active} size={40} />
          <div className="flex min-w-0 flex-col">
            <h2 className="m-0 truncate text-base font-black">{active.name}</h2>
            <span className="truncate text-xs font-extrabold text-[#6b4a2a]">
              {active.orderLine}
            </span>
          </div>
        </header>
        <Transcript thread={active} />
        <form
          className="flex flex-col gap-3 border-t border-[#ece3d3] p-4"
          onSubmit={(event) => event.preventDefault()}
        >
          <div className="flex flex-wrap items-center gap-2">
            <span className="text-xs font-extrabold text-[#5b5047]">
              Saved replies:
            </span>
            {SAVED_REPLIES.map((saved) => (
              <button
                key={saved.label}
                type="button"
                onClick={() => insertReply(saved.text)}
                className={chipClass(false)}
              >
                {saved.label}
              </button>
            ))}
            <button
              type="button"
              onClick={() => setReply(active.draft)}
              className={`${CHIP_CLASS} bg-[#24493b] text-[#f5eee2] hover:bg-[#17302a]`}
            >
              ✦ Draft a reply
            </button>
          </div>
          <label htmlFor="message-reply" className="sr-only">
            Reply to {active.name}
          </label>
          <textarea
            id="message-reply"
            value={reply}
            onChange={(event) => setReply(event.target.value)}
            placeholder="Write a reply…"
            rows={4}
            className="w-full resize-y rounded-[11px] border-2 border-[#d8ccb9] bg-white p-3 font-(family-name:--font-nunito) text-[15px] text-[#1f1b18] focus:border-[#24493b] focus:outline-none"
          />
          <div className="w-fit self-end">
            <button type="submit" className={PRIMARY_BUTTON_CLASS}>
              Send
            </button>
          </div>
        </form>
      </section>

      <OrderAside order={active.order} />
    </div>
  );
}
