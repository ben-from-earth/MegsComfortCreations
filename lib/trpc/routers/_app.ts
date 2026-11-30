import { router } from 'lib/trpc/trpc';
import { genresRouter } from './genres/_';
import { pngRouter } from './png';
import { databaseRouter } from './database/_';
import { collectRouter } from './collect/_';
import { listingsRouter } from './listings/_';
import { ordersRouter } from './orders/_';
import { shopRouter } from './shop/_';

export const appRouter = router({
  database: databaseRouter,
  collect: collectRouter,
  genres: genresRouter,
  png: pngRouter,
  listings: listingsRouter,
  orders: ordersRouter,
  shop: shopRouter,
});

export type AppRouter = typeof appRouter;
