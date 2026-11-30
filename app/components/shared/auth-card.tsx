import Image from 'next/image';
import type { ReactNode } from 'react';

type AuthCardProps = {
  noteHeading: string;
  noteBody: string;
  children: ReactNode;
};

export default function AuthCard({
  noteHeading,
  noteBody,
  children,
}: AuthCardProps) {
  return (
    <div className="min-h-screen bg-[#f5eee2] font-(family-name:--font-nunito) text-[#1f1b18]">
      <main className="mx-auto max-w-[1040px] px-8 pt-14 pb-20">
        <div className="flex flex-wrap overflow-hidden rounded-[20px] bg-[#fffdf8] shadow-[0_24px_60px_rgba(60,40,25,.16)]">
          <div className="flex min-h-[300px] flex-[1_1_380px] items-center justify-center bg-[url(/home/paper-pink.png)] bg-cover bg-center px-10 py-12">
            <div className="w-full max-w-[330px] -rotate-2 bg-[#f6efe3] px-7 pt-7 pb-[30px] shadow-[0_10px_24px_rgba(60,30,15,.2)]">
              <Image
                src="/logo-mark.png"
                alt=""
                aria-hidden="true"
                width={160}
                height={146}
                className="block h-auto w-16"
              />
              <p className="mt-3 mb-0 font-(family-name:--font-just-another-hand) text-[46px] leading-[0.9]">
                {noteHeading}
              </p>
              <p className="mt-3 mb-0 text-base leading-[1.55] text-[#3a2f28]">
                {noteBody}
              </p>
            </div>
          </div>
          <div className="flex min-w-0 flex-[1_1_420px] flex-col px-12 pt-12 pb-11">
            {children}
          </div>
        </div>
      </main>
    </div>
  );
}
