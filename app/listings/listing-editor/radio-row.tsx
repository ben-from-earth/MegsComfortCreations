export default function RadioRow({
  label,
  help,
  checked,
  onSelect,
}: {
  label: string;
  help: string;
  checked: boolean;
  onSelect: () => void;
}) {
  return (
    <button
      type="button"
      role="radio"
      aria-checked={checked}
      onClick={onSelect}
      className={`flex min-h-14 w-full cursor-pointer items-center gap-3 rounded-xl px-3 py-2 text-left ${
        checked
          ? 'border border-[#3d3935] bg-[#fcfbf9] shadow-[0_0_0_1px_#3d3935]'
          : 'border border-[#e0d9d0] bg-white'
      }`}
    >
      <span
        aria-hidden="true"
        className={`h-[18px] w-[18px] shrink-0 rounded-full bg-white ${
          checked ? 'border-[5px] border-[#3d3935]' : 'border-2 border-[#b3aaa0]'
        }`}
      />
      <span className="flex flex-col gap-px">
        <span className="text-sm font-extrabold text-[#2b2826]">{label}</span>
        <span className="text-xs font-semibold text-[#6b645d]">{help}</span>
      </span>
    </button>
  );
}
