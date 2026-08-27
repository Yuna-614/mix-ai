import { UploadForm } from "@/components/UploadForm";

export default function Home() {
  return (
    <main className="flex-1 flex flex-col items-center px-6 py-16 gap-10">
      <div className="text-center">
        <h1 className="text-2xl font-semibold">Performance MIX AI</h1>
        <p className="text-sm text-black/50 dark:text-white/50 mt-1">
          Upload last month&apos;s Structure or Mix file to get started.
        </p>
      </div>
      <UploadForm />
    </main>
  );
}
