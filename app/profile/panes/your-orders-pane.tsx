import OrderCard from '@/profile/order-card';
import { SAMPLE_ORDERS } from '@/profile/sample-orders';

export default function YourOrdersPane() {
  return (
    <div className="flex flex-col gap-4">
      {SAMPLE_ORDERS.map((order) => (
        <OrderCard key={order.orderNumber} order={order} />
      ))}
    </div>
  );
}
