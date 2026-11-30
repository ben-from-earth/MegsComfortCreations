// Later callers: password reset, change-email confirmation, order and shipping mail, message notices.
export const emailDeliveryConfigured = false;

export function requestPasswordResetEmail(): { delivered: false } {
  return { delivered: emailDeliveryConfigured };
}
