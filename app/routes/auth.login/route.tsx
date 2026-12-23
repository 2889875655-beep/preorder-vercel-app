import { redirect } from "react-router";
import type { LoaderFunctionArgs } from "react-router";

export async function loader({ request }: LoaderFunctionArgs) {
  const url = new URL(request.url);
  const shop = url.searchParams.get("shop");
  const host = url.searchParams.get("host");

  if (shop) {
    const params = new URLSearchParams();
    params.set("shop", shop);
    if (host) params.set("host", host);
    return redirect(`/app?${params.toString()}`);
  }

  return redirect("/app");
}

export default function Auth() {
  return null;
}