import ColorizeIcon from '@mui/icons-material/Colorize';

export interface AlbumCodeColorRowProps {
  codeColor: string | null | undefined;
  palette: string[];
  coverNumber: number | null;
  isLocked: boolean;
  isChanged: boolean;
  onApply: (hex: string) => void;
}

export default function AlbumCodeColorRow({
  codeColor,
  palette,
  coverNumber,
  isLocked,
  isChanged,
  onApply,
}: AlbumCodeColorRowProps) {
  const hasCover = coverNumber !== null;
  const chosenColor = codeColor?.toLowerCase() ?? null;
  const caption = !hasCover
    ? 'Add a cover first'
    : isChanged
      ? 'Changed'
      : chosenColor
        ? `For cover ${coverNumber}`
        : `Not set · cover ${coverNumber}`;
  const isCaptionAmber = hasCover && (isChanged || chosenColor === null);

  const handleColorPick = async () => {
    if (!window.EyeDropper) {
      console.log('EyeDropper API not supported in this browser');
      return;
    }
    try {
      const { sRGBHex } = await new window.EyeDropper().open();
      onApply(sRGBHex.toLowerCase());
    } catch (error) {
      console.log(error);
    }
  };

  return (
    <div
      className={`mx-4.5 mb-3.5 flex flex-nowrap items-center gap-2.5 rounded-xl px-3 py-2.5 ${
        isChanged
          ? 'bg-[#fffaf0] shadow-[inset_0_0_0_1.5px_#c9973f]'
          : 'bg-[#f7f4f0]'
      }`}
    >
      <div className="flex min-w-0 flex-1 flex-col gap-px">
        <span className="text-xs font-extrabold">Code color</span>
        <span
          className={`truncate text-[11px] font-extrabold ${
            isCaptionAmber ? 'text-[#8a5a22]' : 'text-[#6b645d]'
          }`}
        >
          {caption}
        </span>
      </div>
      {hasCover && palette.length > 0 ? (
        <div
          role="radiogroup"
          aria-label="Code colors from cover"
          className="flex shrink-0 gap-1.5"
        >
          {palette.map((hex) => {
            const isChosen = hex.toLowerCase() === chosenColor;
            return (
              <button
                key={hex}
                type="button"
                role="radio"
                aria-checked={isChosen}
                aria-label={`Code color ${hex}`}
                disabled={isLocked}
                onClick={() => onApply(hex.toLowerCase())}
                className={`h-7 w-7 cursor-pointer rounded-full p-0 disabled:cursor-not-allowed ${
                  isChosen
                    ? 'border-0 shadow-[0_0_0_2px_#ffffff,0_0_0_4px_#2b2826]'
                    : 'border border-[rgba(0,0,0,0.15)]'
                } ${isLocked && !isChosen ? 'opacity-35' : ''}`}
                style={{ backgroundColor: hex }}
              />
            );
          })}
        </div>
      ) : null}
      <button
        type="button"
        aria-label="Pick code color with eyedropper"
        disabled={!hasCover || isLocked}
        onClick={() => void handleColorPick()}
        className="flex h-9 w-9 shrink-0 cursor-pointer items-center justify-center rounded-lg border border-[#e0d9d0] bg-white p-0 text-[#2b2826] disabled:cursor-not-allowed disabled:text-[#b3aaa0]"
      >
        <ColorizeIcon fontSize="small" />
      </button>
    </div>
  );
}
