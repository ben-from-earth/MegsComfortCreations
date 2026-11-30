const STEPS = ['1. Your details', '2. All set'] as const;

export default function AccountStepper({ current }: { current: 0 | 1 }) {
  return (
    <ol className="m-0 flex list-none gap-3 p-0">
      {STEPS.map((label, index) => (
        <li
          key={label}
          aria-current={index === current ? 'step' : undefined}
          className="flex flex-1 flex-col gap-1.5"
        >
          <span
            aria-hidden="true"
            className={`h-1.5 rounded-full ${index <= current ? 'bg-[#24493b]' : 'bg-[#e3d8c6]'}`}
          />
          <span
            className={`text-[13px] font-extrabold ${index <= current ? 'text-[#24493b]' : 'text-[#6b645d]'}`}
          >
            {label}
          </span>
        </li>
      ))}
    </ol>
  );
}
