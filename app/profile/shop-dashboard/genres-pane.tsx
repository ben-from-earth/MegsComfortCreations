'use client';

import { useId, useState, type FormEvent } from 'react';
import { trpc } from 'lib/trpc/client';

type AddMessage = { kind: 'error' | 'success'; text: string };

const cardClassName =
  'bg-[#fffdf8] shadow-[inset_0_0_0_1px_#e6dccb]';
const outlinedButtonClassName =
  'h-[34px] cursor-pointer rounded-[10px] bg-transparent px-3 text-[13px] font-extrabold';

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
}: {
  genre: string;
  bookCount: number;
  isAdded: boolean;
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
          className={`${outlinedButtonClassName} border border-[#d8ccb9] text-[#1f1b18]`}
        >
          Edit
        </button>
        <button
          type="button"
          className={`${outlinedButtonClassName} border border-[#ead0c6] text-[#9a3b26]`}
        >
          Delete
        </button>
      </div>
    </li>
  );
}

export default function GenresPane() {
  const nameId = useId();
  const messageId = useId();
  const utils = trpc.useUtils();
  const listQuery = trpc.genres.listForEditor.useQuery();
  const [name, setName] = useState('');
  const [addedGenreId, setAddedGenreId] = useState<string | null>(null);
  const [message, setMessage] = useState<AddMessage | null>(null);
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
        <p
          id={messageId}
          role={
            message?.kind === 'error'
              ? 'alert'
              : message?.kind === 'success'
                ? 'status'
                : undefined
          }
          className={`m-0 text-[13px] ${
            isError
              ? 'font-extrabold text-[#9a3b26]'
              : message?.kind === 'success'
                ? 'font-extrabold text-[#24493b]'
                : 'font-semibold text-[#5b5047]'
          }`}
        >
          {message?.text ??
            'It shows up in the Collector and Library genre pickers right away.'}
        </p>
      </form>

      <section className={`${cardClassName} overflow-hidden rounded-2xl`}>
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#ece3d3] px-5 py-4">
          <h2 className="m-0 text-lg font-black">{heading}</h2>
          <p
            role="status"
            className="m-0 text-[12px] font-semibold text-[#5b5047]"
          >
            A to Z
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
            genres.map((genre) => (
              <GenreViewRow
                key={genre.id}
                genre={genre.genre}
                bookCount={genre.bookCount}
                isAdded={genre.id === addedGenreId}
              />
            ))
          )}
        </ul>
      </section>
    </div>
  );
}
