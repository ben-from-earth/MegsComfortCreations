'use client';

import { useEffect, useState } from 'react';
import { CartProvider } from 'lib/cart/cart-context';
import GenreContext from 'lib/context/genre-context';
import { trpc } from 'lib/trpc/client';

export default function Providers({ children }: { children: React.ReactNode }) {
  const [genres, setGenres] = useState<string[]>([]);
  const { data } = trpc.genres.getAll.useQuery(undefined, {
    staleTime: 5 * 60 * 1000,
  });
  useEffect(() => {
    if (data?.genres) setGenres(data.genres);
  }, [data]);
  return (
    <GenreContext.Provider value={genres}>
      <CartProvider>{children}</CartProvider>
    </GenreContext.Provider>
  );
}
