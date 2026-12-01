'use client';

import {
  useId,
  useRef,
  useState,
  type FormEvent,
  type KeyboardEvent,
} from 'react';
import { trpc } from 'lib/trpc/client';

type AddMessage = { kind: 'error' | 'success'; text: string };

const cardClassName = 'bg-[#fffdf8] shadow-[inset_0_0_0_1px_#e6dccb]';
const outlinedButtonClassName =
  'h-[34px] cursor-pointer rounded-[10px] border bg-transparent px-3 text-[13px] font-extrabold disabled:cursor-not-allowed disabled:opacity-60';
const neutralButtonClassName = `${outlinedButtonClassName} border-[#d8ccb9] text-[#1f1b18]`;
const deleteButtonClassName = `${outlinedButtonClassName} border-[#ead0c6] text-[#9a3b26]`;
const errorInputClassName =
  'border border-[#b0533a] shadow-[0_0_0_1px_#b0533a]';
const inputClassName =
  'min-w-0 rounded-[10px] bg-white px-3 text-[15px] text-[#1f1b18] outline-none';

type OpenRow = { id: string; mode: 'edit' | 'delete' };

function GenrePlaceholderRows() {
  return (
    <>
      {[0, 1, 2].map((row) => (
        <li
          key={row}
          className="flex items-center border-b border-[#f3ece0] px-5 py-3"
        >
          <span className="h-4 w-40 rounded-full bg-[#ece3d3]" />
        </li>
      ))}
    </>
  );
}

function GenreViewRow({
  genre,
  bookCount,
  isAdded,
  disabled,
  onEdit,
  onDelete,
}: {
  genre: string;
  bookCount: number;
  isAdded: boolean;
  disabled: boolean;
  onEdit: () => void;
  onDelete: () => void;
}) {
  return (
    <li
      className={`flex flex-wrap items-center gap-2.5 border-b border-[#f3ece0] px-5 py-3 ${
        isAdded ? 'bg-[#f3f7ef]' : ''
      }`}
    >
      <div className="flex min-w-0 flex-[1_1_180px] flex-wrap items-center gap-2">
        <span className="text-[15px] font-extrabold">{genre}</span>
        <span className="text-[13px] font-semibold text-[#5b5047]">
          {bookCount === 1 ? '1 book' : `${bookCount} books`}
        </span>
        {isAdded ? (
          <span className="inline-flex items-center rounded-full bg-[#e3e9df] px-2 py-0.5 text-[11px] font-black text-[#3f5637]">
            Added
          </span>
        ) : null}
      </div>
      <div className="ml-auto flex gap-2">
        <button
          type="button"
          disabled={disabled}
          onClick={onEdit}
          className={neutralButtonClassName}
        >
          Edit
        </button>
        <button
          type="button"
          disabled={disabled}
          onClick={onDelete}
          className={deleteButtonClassName}
        >
          Delete
        </button>
      </div>
    </li>
  );
}

function GenreEditRow({
  genre,
  bookCount,
  error,
  isPending,
  onCancel,
  onSubmit,
  onDraftChange,
}: {
  genre: string;
  bookCount: number;
  error: string | null;
  isPending: boolean;
  onCancel: () => void;
  onSubmit: (cleaned: string) => void;
  onDraftChange: () => void;
}) {
  const inputId = useId();
  const [draft, setDraft] = useState(genre);
  const [emptyError, setEmptyError] = useState<string | null>(null);
  const shownError = emptyError ?? error;
  const helper =
    bookCount === 0
      ? 'No books use this genre yet.'
      : `Renaming updates the ${bookCount} books tagged with it.`;

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (isPending) {
      return;
    }
    const cleaned = draft.trim().replace(/\s+/g, ' ');
    if (cleaned.length === 0) {
      setEmptyError('A genre needs a name.');
      return;
    }
    if (cleaned === genre) {
      onCancel();
      return;
    }
    onSubmit(cleaned);
  }

  function handleKeyDown(event: KeyboardEvent<HTMLFormElement>) {
    if (event.key === 'Escape' && !isPending) {
      event.preventDefault();
      onCancel();
    }
  }

  return (
    <li className="border-b border-[#f3ece0] bg-[#fbf6ec] px-5 py-3">
      <form
        onSubmit={handleSubmit}
        onKeyDown={handleKeyDown}
        className="flex flex-col gap-2"
      >
        <label
          htmlFor={inputId}
          className="text-[11px] font-extrabold tracking-[1px] text-[#5b5047] uppercase"
        >
          Rename “{genre}”
        </label>
        <div className="flex flex-wrap items-center gap-2.5">
          <input
            id={inputId}
            value={draft}
            autoFocus
            onChange={(event) => {
              setDraft(event.target.value);
              setEmptyError(null);
              onDraftChange();
            }}
            className={`${inputClassName} h-[42px] flex-[1_1_220px] ${
              shownError ? errorInputClassName : 'border border-[#cfc3b1]'
            }`}
          />
          <button
            type="submit"
            disabled={isPending}
            className="h-[42px] cursor-pointer rounded-[10px] border-0 bg-[#24493b] px-4 text-[13px] font-extrabold text-white disabled:cursor-not-allowed disabled:opacity-60"
          >
            Save
          </button>
          <button
            type="button"
            disabled={isPending}
            onClick={onCancel}
            className="h-[42px] cursor-pointer rounded-[10px] border border-[#d8ccb9] bg-transparent px-3 text-[13px] font-extrabold text-[#1f1b18] disabled:cursor-not-allowed disabled:opacity-60"
          >
            Cancel
          </button>
        </div>
        <p
          className={`m-0 text-[13px] ${
            shownError
              ? 'font-extrabold text-[#9a3b26]'
              : 'font-semibold text-[#5b5047]'
          }`}
        >
          {shownError ?? helper}
        </p>
      </form>
    </li>
  );
}

function GenreDeleteRow({
  genre,
  bookCount,
  error,
  isPending,
  onKeep,
  onDelete,
}: {
  genre: string;
  bookCount: number;
  error: string | null;
  isPending: boolean;
  onKeep: () => void;
  onDelete: () => void;
}) {
  const detail =
    bookCount === 0
      ? 'No books use it.'
      : `It comes off ${bookCount} books. The books themselves stay in your Library.`;

  return (
    <li className="flex flex-wrap items-center gap-2.5 border-b border-[#f3ece0] bg-[#fbefea] px-5 py-3">
      <div className="flex min-w-0 flex-[1_1_220px] flex-col gap-1">
        <p className="m-0 text-[15px] font-extrabold">Delete “{genre}”?</p>
        <p
          className={`m-0 text-[13px] ${
            error
              ? 'font-extrabold text-[#9a3b26]'
              : 'font-semibold text-[#5b5047]'
          }`}
        >
          {error ?? detail}
        </p>
      </div>
      <div className="ml-auto flex gap-2">
        <button
          type="button"
          disabled={isPending}
          onClick={onDelete}
          className="h-[34px] cursor-pointer rounded-[10px] border-0 bg-[#c4452a] px-3 text-[13px] font-extrabold text-white disabled:cursor-not-allowed disabled:opacity-60"
        >
          Delete
        </button>
        <button
          type="button"
          disabled={isPending}
          onClick={onKeep}
          className={neutralButtonClassName}
        >
          Keep it
        </button>
      </div>
    </li>
  );
}

export default function GenresPane() {
  const nameId = useId();
  const messageId = useId();
  const headingRef = useRef<HTMLHeadingElement>(null);
  const renamedFromRef = useRef('');
  const deletedNameRef = useRef('');
  const utils = trpc.useUtils();
  const listQuery = trpc.genres.listForEditor.useQuery();
  const [name, setName] = useState('');
  const [addedGenreId, setAddedGenreId] = useState<string | null>(null);
  const [message, setMessage] = useState<AddMessage | null>(null);
  const [openRow, setOpenRow] = useState<OpenRow | null>(null);
  const [rowError, setRowError] = useState<string | null>(null);
  const [listNote, setListNote] = useState<string | null>(null);
  const renameGenre = trpc.genres.rename.useMutation({
    onSuccess: async (renamed) => {
      setListNote(`Renamed “${renamedFromRef.current}” to “${renamed.genre}”.`);
      setOpenRow(null);
      setRowError(null);
      await Promise.all([
        utils.genres.listForEditor.invalidate(),
        utils.genres.getAll.invalidate(),
      ]);
    },
    onError: (error) => {
      setRowError(error.message || 'The genre could not be renamed.');
    },
  });
  const deleteGenre = trpc.genres.delete.useMutation({
    onSuccess: async () => {
      setListNote(`Deleted “${deletedNameRef.current}”.`);
      setOpenRow(null);
      setRowError(null);
      headingRef.current?.focus();
      await Promise.all([
        utils.genres.listForEditor.invalidate(),
        utils.genres.getAll.invalidate(),
      ]);
    },
    onError: (error) => {
      setRowError(error.message || 'The genre could not be deleted.');
    },
  });
  const isRowBusy = renameGenre.isPending || deleteGenre.isPending;
  const createGenre = trpc.genres.create.useMutation({
    onSuccess: async (created) => {
      setName('');
      setAddedGenreId(created.id);
      setMessage({ kind: 'success', text: `Added “${created.genre}”.` });
      await Promise.all([
        utils.genres.listForEditor.invalidate(),
        utils.genres.getAll.invalidate(),
      ]);
    },
    onError: (error) => {
      setMessage({
        kind: 'error',
        text: error.message || 'The genre could not be added.',
      });
    },
  });
  const isError = message?.kind === 'error';
  const genres = listQuery.data ?? [];
  const heading = listQuery.data
    ? genres.length === 1
      ? '1 genre'
      : `${genres.length} genres`
    : 'Genres';

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (createGenre.isPending) {
      return;
    }
    if (name.trim().length === 0) {
      setMessage({ kind: 'error', text: 'Type a genre name first.' });
      return;
    }
    createGenre.mutate({ genre: name });
  }

  return (
    <div className="flex max-w-[760px] flex-col gap-4">
      <form
        onSubmit={handleSubmit}
        className={`${cardClassName} flex flex-col gap-2 rounded-2xl px-5 py-[18px]`}
      >
        <label htmlFor={nameId} className="text-[14px] font-black">
          Add a genre
        </label>
        <div className="flex flex-wrap gap-2.5">
          <input
            id={nameId}
            value={name}
            onChange={(event) => {
              setName(event.target.value);
              setMessage((current) =>
                current?.kind === 'error' ? null : current,
              );
            }}
            placeholder="e.g. Cozy Mystery"
            aria-describedby={messageId}
            className={`h-12 min-w-0 flex-[1_1_260px] rounded-[10px] bg-white px-3 text-[15px] text-[#1f1b18] outline-none ${
              isError
                ? 'border border-[#b0533a] shadow-[0_0_0_1px_#b0533a]'
                : 'border border-[#cfc3b1]'
            }`}
          />
          <button
            type="submit"
            disabled={createGenre.isPending}
            className="h-12 cursor-pointer rounded-[10px] border-0 bg-[#24493b] px-4 text-[15px] font-extrabold text-white shadow-[0_4px_0_#17302a] disabled:cursor-not-allowed disabled:opacity-60"
          >
            Add genre
          </button>
        </div>
        {message ? (
          <p
            id={messageId}
            role={
              message.kind === 'error'
                ? 'alert'
                : message.kind === 'success'
                  ? 'status'
                  : undefined
            }
            className={`m-0 text-[13px] ${
              isError
                ? 'font-extrabold text-[#9a3b26]'
                : message.kind === 'success'
                  ? 'font-extrabold text-[#24493b]'
                  : 'font-semibold text-[#5b5047]'
            }`}
          >
            {message.text}
          </p>
        ) : null}
      </form>

      <section className={`${cardClassName} overflow-hidden rounded-2xl`}>
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#ece3d3] px-5 py-4">
          <h2
            ref={headingRef}
            tabIndex={-1}
            className="m-0 text-lg font-black focus:outline-2 focus:outline-offset-2 focus:outline-[#24493b]"
          >
            {heading}
          </h2>
          <p
            role="status"
            className={`m-0 text-[12px] ${
              listNote
                ? 'font-extrabold text-[#24493b]'
                : 'font-semibold text-[#5b5047]'
            }`}
          >
            {listNote ?? 'A to Z'}
          </p>
        </div>
        <ul className="m-0 list-none p-0">
          {listQuery.isLoading ? (
            <GenrePlaceholderRows />
          ) : listQuery.isError ? (
            <li className="px-5 py-4 text-[13px] font-extrabold text-[#9a3b26]">
              {listQuery.error.message || 'The genre list could not be loaded.'}
            </li>
          ) : (
            genres.map((genre) => {
              if (openRow?.id === genre.id && openRow.mode === 'edit') {
                return (
                  <GenreEditRow
                    key={genre.id}
                    genre={genre.genre}
                    bookCount={genre.bookCount}
                    error={rowError}
                    isPending={renameGenre.isPending}
                    onDraftChange={() => setRowError(null)}
                    onCancel={() => {
                      setOpenRow(null);
                      setRowError(null);
                    }}
                    onSubmit={(cleaned) => {
                      renamedFromRef.current = genre.genre;
                      renameGenre.mutate({ id: genre.id, genre: cleaned });
                    }}
                  />
                );
              }
              if (openRow?.id === genre.id && openRow.mode === 'delete') {
                return (
                  <GenreDeleteRow
                    key={genre.id}
                    genre={genre.genre}
                    bookCount={genre.bookCount}
                    error={rowError}
                    isPending={deleteGenre.isPending}
                    onKeep={() => {
                      setOpenRow(null);
                      setRowError(null);
                    }}
                    onDelete={() => {
                      deletedNameRef.current = genre.genre;
                      deleteGenre.mutate({ id: genre.id });
                    }}
                  />
                );
              }
              return (
                <GenreViewRow
                  key={genre.id}
                  genre={genre.genre}
                  bookCount={genre.bookCount}
                  isAdded={genre.id === addedGenreId}
                  disabled={isRowBusy}
                  onEdit={() => {
                    setOpenRow({ id: genre.id, mode: 'edit' });
                    setRowError(null);
                  }}
                  onDelete={() => {
                    setOpenRow({ id: genre.id, mode: 'delete' });
                    setRowError(null);
                  }}
                />
              );
            })
          )}
        </ul>
      </section>
    </div>
  );
}
