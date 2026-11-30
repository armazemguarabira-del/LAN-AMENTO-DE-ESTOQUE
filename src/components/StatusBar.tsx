export function StatusBar({ st1, st2 }: { st1: string; st2: string }) {
  return (
    <div className="sb">
      <span>{st1}</span>
      <span>{st2}</span>
    </div>
  );
}
