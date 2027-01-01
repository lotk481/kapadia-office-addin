import { AuthCallbackGate } from "@/components/AuthCallbackGate";
import { KapadiaApp } from "@/components/KapadiaApp";

export default function HomePage() {
  return (
    <AuthCallbackGate>
      <KapadiaApp />
    </AuthCallbackGate>
  );
}
