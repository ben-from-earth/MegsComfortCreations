import { useId, type ReactNode } from 'react';

export const fieldLabelClassName =
  'flex flex-col gap-1.5 text-xs font-bold text-[#6b645d]';

export const inputClassName =
  'h-10 rounded-lg border border-[#e0d9d0] bg-[#fcfbf9] px-3 text-sm text-[#2b2826] focus-visible:outline-3 focus-visible:outline-offset-2 focus-visible:outline-[#3d3935]';

export function EditorCard({
  title,
  children,
}: {
  title: string;
  children: ReactNode | ((headingId: string) => ReactNode);
}) {
  const headingId = useId();
  return (
    <section
      aria-labelledby={headingId}
      className="flex flex-col gap-3.5 rounded-2xl border border-[#e6e0d8] bg-white p-5"
    >
      <h2 id={headingId} className="m-0 text-base font-black">
        {title}
      </h2>
      {typeof children === 'function' ? children(headingId) : children}
    </section>
  );
}

export function FieldError({ message }: { message: string | undefined }) {
  if (!message) {
    return null;
  }
  return (
    <span className="text-xs font-bold text-[#9a3b26]">{message}</span>
  );
}
