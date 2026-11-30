'use client';

import Image from 'next/image';
import { useRef, useState, type KeyboardEvent, type PointerEvent } from 'react';
import type { ShopListingImage } from 'lib/shop/shop-queries';

const SWIPE_THRESHOLD_PX = 40;

type ListingGalleryProps = {
  images: ShopListingImage[];
  title: string;
};

export default function ListingGallery({ images, title }: ListingGalleryProps) {
  const [currentIndex, setCurrentIndex] = useState(0);
  const swipeStartX = useRef<number | null>(null);
  const total = images.length;
  const current = images[currentIndex];

  function showOffset(offset: number) {
    setCurrentIndex((index) => (index + offset + total) % total);
  }

  function handleKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (total < 2) return;
    if (event.target instanceof HTMLInputElement) return;
    if (event.key === 'ArrowLeft') {
      event.preventDefault();
      showOffset(-1);
    } else if (event.key === 'ArrowRight') {
      event.preventDefault();
      showOffset(1);
    }
  }

  function handlePointerDown(event: PointerEvent<HTMLDivElement>) {
    swipeStartX.current = event.clientX;
  }

  function handlePointerUp(event: PointerEvent<HTMLDivElement>) {
    const startX = swipeStartX.current;
    swipeStartX.current = null;
    if (startX === null || total < 2) return;
    const distance = event.clientX - startX;
    if (Math.abs(distance) < SWIPE_THRESHOLD_PX) return;
    showOffset(distance < 0 ? 1 : -1);
  }

  if (!current) {
    return (
      <div className="aspect-square w-full rounded-[14px] bg-[#e6dccb] shadow-[0_12px_28px_rgba(60,40,25,.2)]" />
    );
  }

  return (
    <div
      onKeyDown={handleKeyDown}
      className="flex flex-col gap-3.5 min-[720px]:flex-row-reverse"
    >
      <div
        onPointerDown={handlePointerDown}
        onPointerUp={handlePointerUp}
        onPointerCancel={() => {
          swipeStartX.current = null;
        }}
        className="relative aspect-square min-w-0 flex-1 touch-pan-y overflow-hidden rounded-[14px] bg-[#e6dccb] shadow-[0_12px_28px_rgba(60,40,25,.2)] select-none"
      >
        <Image
          key={current.id}
          src={current.url}
          alt={current.altText || title}
          fill
          unoptimized
          priority={currentIndex === 0}
          draggable={false}
          sizes="(min-width: 1320px) 520px, (min-width: 960px) 45vw, 100vw"
          className="object-cover"
        />
        {total > 1 ? (
          <>
            <button
              type="button"
              aria-label="Previous photo"
              onClick={() => showOffset(-1)}
              className="absolute top-1/2 left-3 -mt-5.5 flex size-11 cursor-pointer items-center justify-center rounded-full border-0 bg-[rgba(245,238,226,.92)] text-[22px] font-black text-[#1f1b18] shadow-[0_2px_8px_rgba(0,0,0,.2)]"
            >
              ‹
            </button>
            <button
              type="button"
              aria-label="Next photo"
              onClick={() => showOffset(1)}
              className="absolute top-1/2 right-3 -mt-5.5 flex size-11 cursor-pointer items-center justify-center rounded-full border-0 bg-[rgba(245,238,226,.92)] text-[22px] font-black text-[#1f1b18] shadow-[0_2px_8px_rgba(0,0,0,.2)]"
            >
              ›
            </button>
            <span className="absolute right-3.5 bottom-3.5 inline-flex h-6.5 items-center rounded-full bg-[rgba(20,16,12,.6)] px-2.5 text-xs font-extrabold text-[#f5eee2]">
              {currentIndex + 1} / {total}
            </span>
          </>
        ) : null}
      </div>

      {total > 1 ? (
        <div
          role="radiogroup"
          aria-label="Photos"
          className="flex shrink-0 gap-2.5 overflow-x-auto p-1 min-[720px]:w-[92px] min-[720px]:flex-col min-[720px]:overflow-visible"
        >
          {images.map((image, index) => (
            <label
              key={image.id}
              className="relative block size-21 shrink-0 cursor-pointer overflow-hidden rounded-lg bg-[#e6dccb] opacity-80 has-checked:opacity-100 has-checked:shadow-[0_0_0_2px_#f5eee2,0_0_0_4px_#1f1b18] has-focus-visible:outline-3 has-focus-visible:outline-offset-4 has-focus-visible:outline-[#1f1b18]"
            >
              <input
                type="radio"
                name="listing-photo"
                aria-label={`Show photo ${index + 1}`}
                checked={index === currentIndex}
                onChange={() => setCurrentIndex(index)}
                className="sr-only"
              />
              <Image
                src={image.url}
                alt=""
                fill
                unoptimized
                sizes="84px"
                className="object-cover"
              />
            </label>
          ))}
        </div>
      ) : null}
    </div>
  );
}
